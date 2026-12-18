"""Fixed v1 comparison. Keep array dtypes, window order and masks unchanged."""
import itertools
import math
import sys

import fitz
import numpy as np

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

W, H = 960, 540
METRIC = 'v1-960-540-ssim11-sobel80-ciede2000-20'


def matrix(page):
    scale = H / page.rect.height
    return fitz.Matrix(scale, 0, 0, scale, (W - scale * page.rect.width)/2, 0)


def box(page, rect):
    return tuple(fitz.Rect(rect) * page.rotation_matrix * matrix(page))


def raster(page):
    pix = page.get_pixmap(matrix=matrix(page), colorspace=fitz.csRGB, alpha=False)
    rgb = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3)
    result = np.full((H, W, 3), 255, np.uint8)
    x, y = max(0, pix.x), max(0, pix.y)
    w, h = min(W-x, pix.width+min(0,pix.x)), min(H-y, pix.height+min(0,pix.y))
    result[y:y+h, x:x+w] = rgb[y-pix.y:y-pix.y+h, x-pix.x:x-pix.x+w]
    return result


def region(rect, pad=0):
    x, y, x1, y1 = rect
    return (slice(max(0, math.floor(y)-pad), max(0, math.ceil(y1)+pad)),
            slice(max(0, math.floor(x)-pad), max(0, math.ceil(x1)+pad)))


def flatten(shapes, transform=(0,0,1/12700,1/12700)):
    ox, oy, sx, sy = transform
    for s in shapes:
        x, y = ox+s.left*sx, oy+s.top*sy
        w, h = s.width*sx, s.height*sy
        if hasattr(s, 'shapes'):
            xf = s._element.xpath('p:grpSpPr/a:xfrm')[0]
            off, ext = xf.xpath('./a:chOff')[0], xf.xpath('./a:chExt')[0]
            ax, ay = w/max(1,int(ext.get('cx'))), h/max(1,int(ext.get('cy')))
            yield from flatten(s.shapes, (x-int(off.get('x'))*ax, y-int(off.get('y'))*ay, ax, ay))
        else:
            yield s, (x,y,x+w,y+h)


def frames(objects):
    for s, b in objects:
        if s.has_text_frame and s.text.strip():
            yield s.text_frame, b
        if s.has_table:
            y = b[1]
            for row in s.table.rows:
                x = b[0]
                for col, cell in zip(s.table.columns, row.cells):
                    if cell.text.strip():
                        yield cell.text_frame, (x,y,x+col.width/12700,y+row.height/12700)
                    x += col.width/12700
                y += row.height/12700


def spans(page):
    for block in page.get_text('dict', flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']:
        for line in block.get('lines', []):
            for sp in line['spans']:
                # Some PDF structure trees return sentinel boxes +/-2^31 for single glyphs.
                if sp['text'].strip() and max(map(abs, sp['bbox'])) < 1e6:
                    yield sp, box(page, sp['bbox'])


def lab(rgb):
    # sRGB -> CIE Lab, D65 reference white.
    t = np.asarray(rgb, dtype=float)/255
    linear = np.where(t <= .04045, t/12.92, ((t+.055)/1.055)**2.4)
    xyz = linear @ np.array([[.4124564,.2126729,.0193339],
                             [.3575761,.7151522,.1191920],
                             [.1804375,.0721750,.9503041]]) / [.95047,1,1.08883]
    d = 6/29
    x,y,z = np.where(xyz > d**3, np.cbrt(xyz), xyz/(3*d*d)+4/29).T
    return np.array([116*y-16,500*(x-y),200*(y-z)]).T


def de00(a, b):
    """CIEDE2000 with kL=kC=kH=1, including zero chroma and hue wrap."""
    l1,a1,b1 = a.T
    l2,a2,b2 = b.T
    def g(c):
        return np.sqrt(c**7/(c**7+25**7))
    adj = 1 + .5*(1-g((np.hypot(a1,b1)+np.hypot(a2,b2))/2))
    a1, a2 = a1*adj, a2*adj
    c1, c2 = np.hypot(a1,b1), np.hypot(a2,b2)
    h1, h2 = (np.degrees(np.arctan2(y,x)) % 360 for x,y in ((a1,b1),(a2,b2)))
    diff, total = h2-h1, h1+h2
    zero = c1*c2 == 0
    dh = np.where(zero, 0, np.where(abs(diff)<=180, diff, diff-np.sign(diff)*360))
    h = np.where(zero, total, (total+np.where(abs(diff)<=180,0,np.where(total<360,360,-360)))/2)
    c, ll = (c1+c2)/2, (l1+l2)/2-50
    cos = lambda v: np.cos(np.radians(v))
    t = 1-.17*cos(h-30)+.24*cos(2*h)+.32*cos(3*h+6)-.20*cos(4*h-63)
    rt = -2*g(c)*np.sin(np.radians(60*np.exp(-((h-275)/25)**2)))
    dl = (l2-l1)/(1+.015*ll*ll/np.sqrt(20+ll*ll))
    dc = (c2-c1)/(1+.045*c)
    da = 2*np.sqrt(c1*c2)*np.sin(np.radians(dh/2))/(1+.015*c*t)
    return np.sqrt(dl*dl+dc*dc+da*da+rt*dc*da)


def gray(rgb):
    a = rgb.astype(np.float32)
    return .299*a[:,:,0]+.587*a[:,:,1]+.114*a[:,:,2]


def edge(x):
    a = x[:,2:]-x[:,:-2]
    b = x[2:,:]-x[:-2,:]
    gx, gy = a[:-2]+2*a[1:-1]+a[2:], b[:,:-2]+2*b[:,1:-1]+b[:,2:]
    return gx*gx+gy*gy >= 80**2


def metrics(src, res, valid):
    # Sample local SSIM every 4 pixels. Only valid pixels enter each window.
    if not valid.any():
        return None
    x,y = gray(src), gray(res)

    def sums(arr):
        ii = np.pad(arr, ((1,0),(1,0))).cumsum(0, dtype=float).cumsum(1)
        return ii[11::4,11::4]-ii[:-11:4,11::4]-ii[11::4,:-11:4]+ii[:-11:4,:-11:4]

    count = sums(valid)
    use = (count >= 61) & valid[5:-5:4,5:-5:4]
    if not use.any():
        return None
    def avg(z):
        return sums(z*valid)[use]/count[use]
    a,b = avg(x), avg(y)
    v1,v2,cov = avg(x*x)-a*a, avg(y*y)-b*b, avg(x*y)-a*b
    c1,c2 = 2.55**2,7.65**2
    ssim = np.mean((2*a*b+c1)*(2*cov+c2)/((a*a+b*b+c1)*(v1+v2+c2)))
    # Require the complete 3x3 Sobel support, no synthetic mask contours.
    ok = np.logical_and.reduce([valid[i:i+H-2,j:j+W-2] for i in range(3) for j in range(3)])
    e1,e2 = edge(x)&ok, edge(y)&ok
    union = int((e1|e2).sum())
    iou = float((e1&e2).sum()/union) if union else None
    # 20 pt cells. Corresponding cells use the identical set of valid samples.
    def cells(z):
        return z.reshape(H//20,20,W//20,20).sum(axis=(1,3),dtype=float)
    n = cells(valid)
    def colors(im):
        return lab(np.stack([cells(im[:,:,j]*valid)[n>0]/n[n>0] for j in range(3)], axis=1))
    delta = float(de00(colors(src),colors(res)).mean())
    # Exploratory only. Do not treat an empty edge union as a perfect match.
    parts = [float(ssim), 1/(1+delta/10)]
    if iou is not None:
        parts.append(iou)
    return dict(ssim=float(ssim),edge_iou=iou,edge_union=union,delta_e00=delta,
                cells=int((n>0).sum()),score=sum(parts)/len(parts))


def score(page, out, objects):
    src, res = raster(page), raster(out)
    text_free = np.ones((H,W), dtype=bool)
    for _, b in itertools.chain(spans(page), frames(objects), spans(out)):
        text_free[region(b,1)] = False
    valid = text_free.copy()
    for item in page.get_image_info():
        valid[region(box(page,item['bbox']))] = False
    footprint = region(tuple(page.rect * matrix(page)))
    # Avoid reporting a match on the white side margins alone.
    inside = int(valid[footprint].sum())
    strict = metrics(src,res,valid) if inside>=61 else None
    aux = None
    if strict is None:
        aux = metrics(src,res,text_free)
    chosen = strict or aux
    return dict(masked=strict, text_only_aux=aux, valid_pixels=int(valid.sum()),
                raster_colors=raster_colors(page,src,res,objects),
                source_valid_pixels=inside, text_free_pixels=int(text_free.sum()),
                basis='masked' if strict else ('text_only_aux' if aux else 'no_support'),
                score=chosen['score'] if chosen else None)


def geometry(b):
    x,y,r,t = b
    return ((x+r)/2, (y+t)/2, r-x, t-y)


def near(b, d, tolerance=1.0):
    return max(abs(u-v) for u,v in zip(b,d)) <= tolerance


def raster_colors(page, src, res, objects):
    # Secondary diagnostic for raster bands entirely hidden by a text-box mask.
    # Compare median rendered RGB, never mix these samples into masked SSIM.
    targets = [(s, b) for s,b in objects if not (s.has_text_frame and s.text.strip())]
    matches = {}
    for i, item in enumerate(page.get_image_info()):
        b = box(page,item['bbox'])
        if min(geometry(b)[2:]) >= 8 and any(near(b,d) for _,d in targets):
            matches[i] = b
    if not matches:
        return []
    result = []
    for i, b in matches.items():
        rect = region(b,-2)
        if not src[rect].size:
            continue
        colors = [np.median(im[rect].reshape(-1,3),axis=0) for im in (src,res)]
        diff = float(de00(lab(colors[0]),lab(colors[1])))
        result.append(dict(image=i+1,box=b,source=colors[0].tolist(),actual=colors[1].tolist(),
                           delta_e00=diff))
    return result


def mean(values):
    a = [v for v in values if v is not None]
    return sum(a)/len(a) if a else None


# Separate metric for the optional bilateral exclusion policy.
def score_masked(page, out, objects, masks):
    src, res = raster(page), raster(out)
    text_free = np.ones((H,W), dtype=bool)
    for _, b in itertools.chain(spans(page), frames(objects), spans(out)):
        text_free[region(b,1)] = False
    for b in masks:
        text_free[region(b)] = False
    valid = text_free.copy()
    for item in page.get_image_info():
        valid[region(box(page,item['bbox']))] = False
    footprint = region(tuple(page.rect * matrix(page)))
    # Avoid reporting a match on the white side margins alone.
    inside = int(valid[footprint].sum())
    strict = metrics(src,res,valid) if inside>=61 else None
    aux = None
    if strict is None:
        aux = metrics(src,res,text_free)
    chosen = strict or aux
    return dict(masked=strict, text_only_aux=aux, valid_pixels=int(valid.sum()),
                raster_colors=raster_colors(page,src,res,objects),
                source_valid_pixels=inside, text_free_pixels=int(text_free.sum()),
                basis='masked' if strict else ('text_only_aux' if aux else 'no_support'),
                score=chosen['score'] if chosen else None)
