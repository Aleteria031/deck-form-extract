"""Validate linked evidence and summarize each deck without recomputing scores."""
import os
import sys

from faithful_profile import AXES, load, outputs, require, sha, write

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def collect(file):
    result = load(file)
    axes = result["axes"]
    require(axes and len(set(axes))==len(axes) and set(axes)<=set(AXES)
            and set(axes)==result["files"].keys(), "Missing or conflicting axes")
    identity = result["identity"]
    expected = [(r["slide"], r["doc"], r["page"]) for r in result["scope"]]
    require(expected and len({n for n,_,_ in expected})==len(expected), "Invalid scope")
    details = {}
    for axis in axes:
        entry = result["files"][axis]
        path = file.parent/(axis+".json")
        require(entry["file"] == path.name and sha(path)==entry["sha256"], f"Invalid link {axis}")
        data = load(path)
        require(data["command"] == axis and all(data[key]==result[key] for key in
                ("identity","metric","deck_sha256","mask_sha256")), "Different run")
        rows = data["slides"]
        require([(r["now"],r["doc"],r["source"]) for r in rows]==expected and
                all(r["design"]==identity["id"] and r["kind"]==identity["kind"]
                    and r["source_sha256"]==identity["documents"][r["doc"]]["sha256"] for r in rows),
                "Scope mismatch")
        summary = data["summary"]
        failures = [dict(slide=r["now"], reasons=r["reasons"]+r.get("regressions",[]))
                    for r in rows if not r["passed"]]
        require(summary["slides"]==len(rows) and summary["failed"]==len(failures) and
                entry["passed"] is data["passed"] is (not failures and not data["reasons"]),
                "Contradictory axis verdict")
        info = dict(summary=summary,failed_slides=failures,passed=data["passed"],reasons=data["reasons"])
        if axis == "score":
            diffs = [dict(slide=r["now"],delta=r["delta"]) for r in rows if r.get("delta") is not None]
            info["deltas"] = diffs
            info["worst_drop"] = min((r for r in diffs if r["delta"]<0),key=lambda r:r["delta"],default=None)
        else:
            info["unmatched"] = summary["eligible"] - summary["matched"]
            info["low_coverage"] = [r["now"] for r in rows if r["warnings"]]
        details[axis] = info
    passed = all(info["passed"] for info in details.values())
    require(result["passed"] is passed and result["rc"]==int(not passed), "Result verdict mismatch")
    return dict(result=str(file), result_sha256=sha(file), identity=identity, metric=result["metric"],
                deck_sha256=result["deck_sha256"], details=details, checked=len(expected),
                omitted=[a for a in AXES if a not in axes], passed=passed)


def describe(axis, info):
    s = info["summary"]
    if axis == "score":
        drop = info["worst_drop"]
        detail = (f"mean {s['mean_score']} · masked {s['masked_count']} · auxiliary {s['aux_count']}"
                  f" · missing {s['slides']-s['masked_count']-s['aux_count']}")
        if "baseline_mean" in s:
            detail += f" · baseline mean {s['baseline_mean']}"
            detail += f" · largest drop on slide {drop['slide']} ({drop['delta']:+.6g})" if drop else " · no drop"
        else:
            detail += " · no baseline"
        return detail
    detail = f"matched {s['matched']}/{s['eligible']} · unmatched {info['unmatched']}"
    if axis == "aspect":
        detail += f" · ratios outside tolerance {s['outside']}"
    elif axis == "shape":
        detail += f" · inversions {s['inversions']} · mean order agreement {s['mean_order']}"
    else:
        detail += f" · mismatched pairs {s['failed_pairs']} · mean size error {s['mean_abs_delta_pt']} pt"
    if info["low_coverage"]:
        detail += f" · slides with low coverage {info['low_coverage']}"
    return detail


def report(files, out, summary):
    outputs((out,".md"), (summary,".json"))
    decks = [collect(p) for p in files]
    keys = {(d["identity"]["id"], d["identity"]["kind"]) for d in decks}
    require(len(keys)==len(decks), "Duplicate deck key")
    passed = all(d["passed"] for d in decks)
    lines = ["# Source fidelity report", "", "Overall PASS" if passed else "Overall FAIL"]
    for deck in decks:
        identity = deck["identity"]
        label = " ".join(identity["id"].splitlines())
        lines.extend(["", f"## {label} · {identity['kind']}", "",
                      f"Checked {deck['checked']} of {identity['count']} slides",
                      "", f"Deck SHA-256 {deck['deck_sha256']}", "",
                      "| Check | Verdict | Evidence |", "|---|---|---|"])
        for axis in AXES:
            if axis not in deck["details"]:
                lines.append(f"| {axis} | Not checked | Not selected |")
                continue
            info = deck["details"][axis]
            verdict = "PASS" if info["passed"] else "FAIL"
            reasons = list(info["reasons"])
            reasons.extend(f"Slide {r['slide']} {', '.join(r['reasons'])}" for r in info["failed_slides"])
            lines.append(f"| {axis} | {verdict} | {' · '.join([describe(axis, info), *reasons])} |")
        try:
            link = os.path.relpath(deck["result"],out.parent).replace(os.sep,"/")
        except ValueError:
            link = deck["result"]
        lines.extend(["",f"Evidence [{os.path.basename(link)}](<{link}>)"])
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("x",encoding="utf-8",newline="\n") as f:
        f.write("\n".join(lines)+"\n")
    if summary:
        write(summary, dict(decks=decks,passed=passed,rc=int(not passed)))
    print(f"decks={len(decks)} passed={passed}")
    return int(not passed)
