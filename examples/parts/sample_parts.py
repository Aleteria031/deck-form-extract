"""Seven example parts with invented content about a fictional city library. Copy this file and change it."""
PARTS = []


def part(category, name, use):
    def add(draw):
        PARTS.append((category, name, use, draw))
        return draw
    return add


HEAD = dict(fill="primary_dark", bold=True)


@part("Table", "Budget with two header rows", "Compare two years by group, with a total row")
def budget(p):
    rows = [["Area", "", "Last year", "", "This year", ""], ["", "", "Items", "Cost", "Items", "Cost"]]
    for area in ("Reading room", "Workshops"):
        rows += [[area, "Equipment", "12", "4,200", "15", "5,100"], ["", "Materials", "30", "1,800", "28", "1,750"]]
    rows.append(["Total", "", "84", "12,000", "86", "13,700"])

    def cell(r, c):
        if r < 2:
            return HEAD
        if r == len(rows)-1:
            return dict(fill="primary", bold=True)
        return dict(fill="surface", bold=True) if c == 0 else dict(align="left" if c == 1 else "right")
    p.table(.5, 1.6, [2.3, 2.6, 1.85, 1.85, 1.85, 1.85], [.5, .5]+[.62]*5, rows, 15,
            [(0, 0, 1, 1), (0, 2, 0, 3), (0, 4, 0, 5), (2, 0, 3, 0), (4, 0, 5, 0), (6, 0, 6, 1)], cell)


@part("Table", "Conditions side by side", "Compare several options against the same conditions")
def conditions(p):
    rows = [["", "Option A", "Option B", "Option C"]]
    rows += [[k]+[v]*3 for k, v in (("Who can join", "Members"), ("Length", "0 weeks"), ("Seats", "00"), ("Starts", "00 Month"))]
    p.table(.5, 1.6, [2.7, 3.2, 3.2, 3.2], [.65]+[.8]*4, rows, 16,
            cell=lambda r, c: HEAD if r == 0 else dict(fill="muted", bold=True) if c == 0 else dict(fill="surface" if r % 2 else "white"))


@part("Chart", "Stacked columns with totals", "Show the mix and the total for each year")
def stacked(p):
    a, b, c = [40, 42, 45, 48, 52], [12, 13, 14, 18, 20], [5, 7, 9, 12, 16]
    chart = p.chart("stacked", .5, 1.4, 12.3, 5.5, ["Year 1", "Year 2", "Year 3", "Year 4", "Year 5"],
                    [("Books", a), ("Events", b), ("Online", c), ("Total", [sum(v) for v in zip(a, b, c)])],
                    ["secondary", "primary", "line", "text"], labels=True, size=14, legend=True, maximum=110)
    p.last_series_to_line(chart, "text", visible=False, size=15)
    p.last_series_is_sum(chart)


@part("Chart", "Columns and a line on two axes", "Show two trends that use different units")
def two_axes(p):
    chart = p.chart("column", .5, 1.7, 12.3, 5.2, [f"Year {i}" for i in range(1, 9)],
                    [("Visits (thousand)", [120, 180, 260, 340, 420, 500, 560, 610]), ("Workshops", [12, 18, 22, 30, 41, 46, 52, 60])],
                    ["line", "primary"], size=13, legend=True, axis=True, maximum=1000)
    p.last_series_to_line(chart, "primary", second_axis_max=80, size=13)


@part("Compare", "Before and after", "Set two states against each other")
def before_after(p):
    left = p.box(.5, 1.7, 5.6, 4.6, "surface", line="line")
    right = p.box(7.2, 1.7, 5.6, 4.6, "surface", line="primary", line_width=2)
    p.box(.5, 1.7, 5.6, .7, "muted", "Before", size=20, bold=True)
    p.box(7.2, 1.7, 5.6, .7, "primary", "After", size=20, bold=True)
    p.text(.8, 2.7, 5.0, 2.6, "- Paper sign-up sheets\n- One person counts seats\n- Changes arrive *two days* late", 18, gap=10)
    p.text(7.5, 2.7, 5.0, 2.6, "v Sign-up on the website\nv Seats counted by the system\nv Changes shown *at once*", 18, gap=10)
    p.line(color="primary", width=3, arrow=True, start=(left, 3), end=(right, 1))


@part("Process", "Four steps", "Explain an order of work")
def steps(p):
    last = None
    for i, (head, body) in enumerate((("Ask", "Collect wishes"), ("Plan", "Choose topics"), ("Run", "Hold sessions"), ("Review", "Read feedback"))):
        x = .5+i*3.2
        card = p.box(x, 2.2, 2.7, 2.9, "white", line="primary", line_width=1.5)
        p.box(x+.95, 2.45, .8, .8, "primary", str(i+1), "oval", size=20, bold=True)
        p.text(x+.1, 3.45, 2.5, .5, head, 20, "center", bold=True, color="primary_dark")
        p.text(x+.1, 4.05, 2.5, .7, body, 15, "center")
        if last is not None:
            p.line(color="primary", width=2, arrow=True, start=(last, 3), end=(card, 1))
        last = card


@part("List", "Three points with a summary", "State a claim and the reasons for it")
def points(p):
    p.box(.5, 1.6, 12.3, .8, "primary_dark", "Members read more when *events* and *books* match", size=20, bold=True)
    for i, line in enumerate(("Put the reading list next to the event page", "Keep the books on one shelf for a month", "Ask one question after each event")):
        y = 2.8+i*1.2
        p.box(.5, y, .9, .95, "primary", str(i+1), size=24, bold=True)
        p.box(1.4, y, 11.4, .95, "surface", line, size=18, align="left", inset=.25)
