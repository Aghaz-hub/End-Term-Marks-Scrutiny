"""Offline reader for MRU answer-sheet cover pages (no API, no internet at run time).
Steps: find the marks table -> straighten the photo -> cut each cell -> isolate red ink ->
recognise digits with a small numpy network -> (optional) read Roll No with Tesseract."""
import io, os, re, difflib
import cv2, numpy as np
from PIL import Image, ImageOps

try:
    import pytesseract
except Exception:
    pytesseract = None

QS = range(1, 11)
PARTS = "abcdefghij"
CELLS = [f"{q}{p}" for q in QS for p in PARTS]

# rectified table size and canvas (table sits at offset OX,OY so name/roll stub is also visible)
TW, TH = 800, 1166
OX, OY = 60, 180
CW, CH = int(OX + TW * 2.05), int(OY + TH + 40)

CONF_OK = 0.97
_MODEL = None
LAST_VECS = {}
def _model():
    global _MODEL
    if _MODEL is None:
        _MODEL = np.load(os.path.join(os.path.dirname(__file__), "digit_model.npz"))
    return _MODEL

# ------------------------------------------------------------------ loading
def load_image(data: bytes, max_side=2200) -> np.ndarray:
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
    im.thumbnail((max_side, max_side), Image.LANCZOS)
    return np.array(im)[:, :, ::-1].copy()          # BGR

# ------------------------------------------------------------------ table finding
def _order(pts):
    pts = np.array(pts, np.float32).reshape(4, 2)
    s, d = pts.sum(1), np.diff(pts, axis=1).ravel()
    return np.array([pts[np.argmin(s)], pts[np.argmin(d)], pts[np.argmax(s)], pts[np.argmax(d)]], np.float32)  # TL TR BR BL

def find_table(img):
    """Return 4 corners (TL,TR,BR,BL) of the marks table border, or None."""
    h, w = img.shape[:2]
    gray = cv2.GaussianBlur(cv2.cvtColor(img, cv2.COLOR_BGR2GRAY), (5, 5), 0)
    best, best_score = None, 0
    for blk in (31, 51, 21):
        th = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, blk, 10)
        th = cv2.morphologyEx(th, cv2.MORPH_CLOSE, np.ones((5, 5), np.uint8))
        cnts, _ = cv2.findContours(th, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        for c in cnts:
            a = cv2.contourArea(c)
            if a < 0.04 * w * h or a > 0.6 * w * h: continue
            hull = cv2.convexHull(c)
            peri = cv2.arcLength(hull, True)
            ap = cv2.approxPolyDP(hull, 0.02 * peri, True)
            if len(ap) != 4: continue
            q = _order(ap)
            ww = (np.linalg.norm(q[1] - q[0]) + np.linalg.norm(q[2] - q[3])) / 2
            hh = (np.linalg.norm(q[3] - q[0]) + np.linalg.norm(q[2] - q[1])) / 2
            ratio = ww / max(hh, 1)
            if not (0.55 < ratio < 0.85): continue
            # the real table is full of grid lines -> lots of dark pixels inside
            M = np.zeros(th.shape, np.uint8); cv2.fillConvexPoly(M, q.astype(np.int32), 255)
            density = th[M > 0].mean() / 255
            score = a * (1 if 0.04 < density < 0.5 else 0.2) * (1 - abs(ratio - 0.686))
            if score > best_score: best, best_score = q, score
        if best is not None: break
    return best

def rectify(img, quad):
    dst = np.array([[OX, OY], [OX + TW, OY], [OX + TW, OY + TH], [OX, OY + TH]], np.float32)
    Hm = cv2.getPerspectiveTransform(quad, dst)
    return cv2.warpPerspective(img, Hm, (CW, CH), flags=cv2.INTER_CUBIC, borderValue=(255, 255, 255))

# ------------------------------------------------------------------ grid
# expected geometry as fractions of the table box (measured on the standard MRU cover)
FX0, FX1 = 0.126, 0.808          # parts a..j span (x)
FY0, FY1 = 0.116, 0.8746         # question rows 1..10 span (y)

def _peaks(profile, expected, tol):
    """snap each expected position to the strongest peak within +-tol"""
    out = []
    for e in expected:
        lo, hi = int(max(e - tol, 0)), int(min(e + tol + 1, len(profile)))
        seg = profile[lo:hi]
        if seg.size and seg.max() > 0.35 * profile.max():
            out.append(lo + int(np.argmax(seg)))
        else:
            out.append(int(round(e)))
    return out

def grid(rect):
    """x lines (11: left of a .. right of j) and y lines (11: top of Q1 .. bottom of Q10) in canvas coords"""
    tab = rect[OY:OY + TH, OX:OX + TW]
    g = cv2.cvtColor(tab, cv2.COLOR_BGR2GRAY)
    dark = cv2.adaptiveThreshold(cv2.GaussianBlur(g, (3, 3), 0), 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                                 cv2.THRESH_BINARY_INV, 31, 12)
    vert = cv2.morphologyEx(dark, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(TH * 0.12))))
    hori = cv2.morphologyEx(dark, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (int(TW * 0.12), 1)))
    pv = np.convolve(vert.sum(0).astype(float), np.ones(5), "same")
    ph = np.convolve(hori.sum(1).astype(float), np.ones(5), "same")
    ex = [TW * (FX0 + (FX1 - FX0) * i / 10) for i in range(11)]
    ey = [TH * (FY0 + (FY1 - FY0) * i / 10) for i in range(11)]
    xs = _peaks(pv, ex, TW * 0.012)
    ys = _peaks(ph, ey, TH * 0.012)
    # keep lines monotone & evenly plausible: fall back to expected if a snap broke ordering
    if any(b - a < TW * 0.04 for a, b in zip(xs, xs[1:])): xs = [int(round(v)) for v in ex]
    if any(b - a < TH * 0.04 for a, b in zip(ys, ys[1:])): ys = [int(round(v)) for v in ey]
    return [x + OX for x in xs], [y + OY for y in ys]

# ------------------------------------------------------------------ red ink
def red_mask(rect):
    a = rect.astype(np.int16)
    redness = a[:, :, 2] - np.maximum(a[:, :, 1], a[:, :, 0])
    strong = (redness >= 28).astype(np.uint8)
    weak = (redness >= 14).astype(np.uint8)
    # hysteresis: keep weak pixels that touch strong ones
    n, lab = cv2.connectedComponents(weak, connectivity=8)
    keep = np.unique(lab[strong > 0]); keep = keep[keep > 0]
    m = np.isin(lab, keep).astype(np.uint8) * 255
    return m

# ------------------------------------------------------------------ digits
def _norm28(bin_img, thick=1.0):
    """binary (0/255) crop of ONE digit -> 28x28 float vector, MNIST style"""
    ys, xs = np.where(bin_img > 0)
    if len(xs) == 0: return None
    c = bin_img[ys.min():ys.max() + 1, xs.min():xs.max() + 1]
    h, w = c.shape
    k = max(1, int(round(max(h, w) / 22 * thick)))                       # thicken pen to MNIST-like width
    c = cv2.dilate(c, np.ones((k, k), np.uint8))
    h, w = c.shape
    s = 20.0 / max(h, w)
    c = cv2.resize(c, (max(1, int(round(w * s))), max(1, int(round(h * s)))), interpolation=cv2.INTER_AREA)
    canvas = np.zeros((28, 28), np.float32)
    h, w = c.shape
    canvas[(28 - h) // 2:(28 - h) // 2 + h, (28 - w) // 2:(28 - w) // 2 + w] = c
    yy, xx = np.indices(canvas.shape); tot = canvas.sum()
    if tot > 0:
        cy, cx = (yy * canvas).sum() / tot, (xx * canvas).sum() / tot
        M = np.float32([[1, 0, 13.5 - cx], [0, 1, 13.5 - cy]])
        canvas = cv2.warpAffine(canvas, M, (28, 28))
    canvas = cv2.GaussianBlur(canvas, (3, 3), 0.6)
    return (canvas / max(canvas.max(), 1)).reshape(-1)

def _probs(vec):
    m = _model()
    h = np.maximum(vec @ m["W1"] + m["b1"], 0)
    h = np.maximum(h @ m["W2"] + m["b2"], 0)
    z = h @ m["W3"] + m["b3"]
    z = np.exp(z - z.max()); return z / z.sum()

def classify(bin_img):
    """binary crop of one digit -> (digit, confidence); averages 3 pen-thickness variants (test-time augmentation)"""
    ps = []
    for t in (0.5, 1.0, 1.6):
        v = _norm28(bin_img, t)
        if v is not None: ps.append(_probs(v))
    if not ps: return None, 0.0
    p = np.mean(ps, 0)
    return int(p.argmax()), float(p.max())

def read_marks(rect, xs, ys):
    """-> dict cell->(value or None), dict cell->confidence, list of notes"""
    mask = red_mask(rect)
    cw = np.mean(np.diff(xs)); rh = np.mean(np.diff(ys))
    n, lab, stats, cent = cv2.connectedComponentsWithStats(mask, connectivity=8)
    comps = []
    for i in range(1, n):
        x, y, w, h, a = stats[i]
        cx, cy = cent[i]
        if not (xs[0] - cw * 0.4 < cx < xs[-1] + cw * 0.4 and ys[0] - rh * 0.4 < cy < ys[-1] + rh * 0.4): continue
        comps.append(dict(i=i, x=x, y=y, w=w, h=h, a=a, cx=cx, cy=cy))
    # assign to rows by centroid y (use nearest row band), then to columns later
    def row_of(cy):
        for r in range(10):
            if ys[r] - rh * 0.15 <= cy < ys[r + 1] + rh * 0.15 and abs(cy - (ys[r] + ys[r + 1]) / 2) <= rh * 0.62:
                return r
        return None
    rows = {}
    for c in comps:
        r = row_of(c["cy"])
        if r is not None: rows.setdefault(r, []).append(c)
    vals, conf, notes = {k: None for k in CELLS}, {}, []
    global LAST_VECS
    LAST_VECS = {}
    for r, cs in rows.items():
        # drop specks, then merge pieces that overlap horizontally into one "glyph"
        big = [c for c in cs if c["h"] >= rh * 0.22 or c["a"] >= 0.02 * rh * rh]
        small = [c for c in cs if c not in big]
        big.sort(key=lambda c: c["x"])
        glyphs = []
        for c in big:
            if glyphs and c["x"] <= glyphs[-1]["x1"] - 0.25 * min(c["w"], glyphs[-1]["x1"] - glyphs[-1]["x0"]):
                g = glyphs[-1]; g["ids"].append(c["i"]); g["x1"] = max(g["x1"], c["x"] + c["w"])
                g["x0"] = min(g["x0"], c["x"]); g["y0"] = min(g["y0"], c["y"]); g["y1"] = max(g["y1"], c["y"] + c["h"])
            else:
                glyphs.append(dict(ids=[c["i"]], x0=c["x"], x1=c["x"] + c["w"], y0=c["y"], y1=c["y"] + c["h"]))
        # glyph -> column; glyphs falling in the same column are digits of one number
        cols = {}
        for g in glyphs:
            cxm = (g["x0"] + g["x1"]) / 2
            col = int(np.clip(np.searchsorted(xs, cxm) - 1, 0, 9))
            cols.setdefault(col, []).append(g)
        for col, gs in cols.items():
            gs.sort(key=lambda g: g["x0"])
            txt, confs, flag = "", [], False
            for k, g in enumerate(gs):
                sub = np.isin(lab[g["y0"]:g["y1"], g["x0"]:g["x1"]], g["ids"]).astype(np.uint8) * 255
                d, p = classify(sub)
                if d is None: continue
                fill = (sub > 0).sum() / max(sub.shape[0] * sub.shape[1], 1)
                if fill > 0.48 and (g["x1"] - g["x0"]) > 0.45 * (g["y1"] - g["y0"]): p = min(p, 0.5)          # very heavy blob = overwritten / struck-out digit
                txt += str(d); confs.append(p)
                # decimal point between two digits (small blob low in the row, between them)
                if k + 1 < len(gs):
                    for s in small:
                        if g["x1"] - 2 <= s["cx"] <= gs[k + 1]["x0"] + 2 and s["cy"] > (g["y0"] + g["y1"]) / 2:
                            txt += "."; flag = True; break
            if not txt: continue
            try: v = float(txt)
            except ValueError: continue
            cell = f"{r + 1}{PARTS[col]}"
            vals[cell] = v if v % 1 else int(v)
            if len(gs) == 1:
                LAST_VECS[cell] = _norm28(np.isin(lab[gs[0]["y0"]:gs[0]["y1"], gs[0]["x0"]:gs[0]["x1"]], gs[0]["ids"]).astype(np.uint8) * 255)
            conf[cell] = min(confs) if confs else 0
            if len(gs) > 1 and not flag: pass
            if flag: notes.append(f"{cell}: decimal?")
    return vals, conf, notes

# ------------------------------------------------------------------ roll / name
def _blue_ink(rect, box):
    x0, y0, x1, y1 = box
    c = rect[max(y0, 0):y1, max(x0, 0):x1].astype(np.int16)
    blue = (c[:, :, 0] - (c[:, :, 1] + c[:, :, 2]) // 2) > 12
    dark = c.sum(2) < 330
    m = (blue | (dark & (c[:, :, 0] >= c[:, :, 2] - 5))).astype(np.uint8) * 255
    m = cv2.morphologyEx(m, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    return 255 - cv2.dilate(m, np.ones((2, 2), np.uint8))

def roll_suffix(rect, box, n=3):
    """read the last n handwritten digits of the roll no with the digit recogniser -> (digits, confs)"""
    x0, y0, x1, y1 = box
    c = rect[y0:y1, x0:x1].astype(np.int16)
    m = (((c[:, :, 0] - (c[:, :, 1] + c[:, :, 2]) // 2) > 18) & (c.sum(2) < 560)).astype(np.uint8) * 255
    m = cv2.morphologyEx(m, cv2.MORPH_CLOSE, np.ones((3, 3), np.uint8))
    cnt, lab, st_, _ = cv2.connectedComponentsWithStats(m, connectivity=8)
    comps = [(st_[i], i) for i in range(1, cnt) if st_[i][3] >= 0.12 * (y1 - y0) and st_[i][4] > 50]
    if not comps: return "", []
    mh = max(s[0][3] for s in comps)
    comps = [(s, i) for s, i in comps if s[3] >= 0.35 * mh]
    comps.sort(key=lambda t: t[0][0])
    out, confs = "", []
    for s, i in comps[-n:]:
        d, p = classify((lab[s[1]:s[1] + s[3], s[0]:s[0] + s[2]] == i).astype(np.uint8) * 255)
        if d is not None: out += str(d); confs.append(p)
    return out, confs

def match_by_suffix(digits, confs, class_list, n=3):
    """pick the class-list roll whose last digits agree best with what was read (needs a clear winner)"""
    if len(digits) < n or not class_list: return None
    scored = []
    for roll, name in class_list:
        tail = re.sub(r"\D", "", roll)[-n:].zfill(n)
        s = sum((c if a == b else 0) for a, b, c in zip(tail, digits, confs))
        scored.append((s, roll, name))
    scored.sort(reverse=True)
    # accept only if EVERY digit agrees and the winner is unique (a wrong auto-match is worse than asking)
    if scored[0][0] >= sum(confs) - 1e-9 and (len(scored) == 1 or scored[0][0] - scored[1][0] > 0.15):
        return scored[0][1], scored[0][2]
    return None

def stub_boxes():
    # relative to the table box (measured on the standard MRU cover)
    def b(fx0, fx1, fy0, fy1):
        return (int(OX + TW * fx0), int(OY + TH * fy0), int(OX + TW * fx1), int(OY + TH * fy1))
    return dict(name=b(1.36, 1.94, -0.115, -0.035), roll=b(1.25, 1.94, -0.040, 0.030))

def ocr_field(rect, box, whitelist=None):
    if pytesseract is None: return ""
    img = _blue_ink(rect, box)
    img = cv2.copyMakeBorder(img, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
    cfg = "--psm 7" + (f" -c tessedit_char_whitelist={whitelist}" if whitelist else "")
    try:
        return re.sub(r"\s+", " ", pytesseract.image_to_string(img, config=cfg)).strip()
    except Exception:
        return ""

def match_roll(text, class_list):
    """class_list: list of (roll, name). Return best (roll, name, score) by fuzzy match."""
    if not class_list or not text: return None
    t = re.sub(r"[^A-Z0-9]", "", text.upper())
    best = max(class_list, key=lambda rn: difflib.SequenceMatcher(None, t, re.sub(r"[^A-Z0-9]", "", rn[0].upper())).ratio())
    sc = difflib.SequenceMatcher(None, t, re.sub(r"[^A-Z0-9]", "", best[0].upper())).ratio()
    return best[0], best[1], sc

# ------------------------------------------------------------------ one page
def process_page(data: bytes, class_list=None):
    out = dict(name="", roll="", marks={k: None for k in CELLS}, conf={}, notes=[], status="ok")
    try:
        img = load_image(data)
        quad = find_table(img)
        if quad is None:
            out["status"] = "error"; out["notes"] = ["marks table not found – retake photo (whole table visible, flat, good light)"]
            return out
        rect = rectify(img, quad)
        xs, ys = grid(rect)
        vals, conf, notes = read_marks(rect, xs, ys)
        out["marks"], out["conf"], out["notes"] = vals, conf, notes
        out["vecs"] = {k: v.astype(np.float16) for k, v in LAST_VECS.items() if v is not None}
        out["preview"] = annotate(rect, xs, ys, vals, conf)
        boxes = stub_boxes()
        roll_txt = ocr_field(rect, boxes["roll"], "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789")
        name_txt = ocr_field(rect, boxes["name"])
        out["roll_raw"], out["name_raw"] = roll_txt, name_txt
        m = match_roll(roll_txt, class_list)
        ms = match_by_suffix(*roll_suffix(rect, boxes["roll"]), class_list)
        out["roll_digits"] = roll_suffix(rect, boxes["roll"])[0]
        if ms:
            out["roll"], out["name"] = ms
        elif m and m[2] >= 0.75:
            out["roll"], out["name"] = m[0], m[1]
        else:
            out["roll"] = re.sub(r"[^A-Z0-9]", "", roll_txt.upper())
            out["name"] = name_txt.title()
            out["notes"].append("roll/name uncertain – pick from list")
        low = [c for c, p in conf.items() if p < CONF_OK]
        if low: out["notes"].append("check: " + ", ".join(sorted(low, key=lambda c: (int(c[:-1]), c[-1]))))
        if out["notes"]: out["status"] = "review"
    except Exception as e:
        out["status"] = "error"; out["notes"] = [f"{type(e).__name__}: {e}"[:200]]
    return out


# ------------------------------------------------------------------ preview image
def annotate(rect, xs, ys, vals, conf):
    """JPEG of the table with the recognised values drawn on every cell (orange = please check)"""
    vis = rect[max(ys[0] - 60, 0):ys[-1] + 40, max(xs[0] - 130, 0):xs[-1] + 20].copy()
    ox, oy = max(xs[0] - 130, 0), max(ys[0] - 60, 0)
    for x in xs: cv2.line(vis, (x - ox, ys[0] - oy), (x - ox, ys[-1] - oy), (200, 120, 0), 1)
    for y in ys: cv2.line(vis, (xs[0] - ox, y - oy), (xs[-1] - ox, y - oy), (200, 120, 0), 1)
    for cell, v in vals.items():
        if v is None: continue
        r, c = int(cell[:-1]) - 1, PARTS.index(cell[-1])
        col = (0, 140, 255) if conf.get(cell, 1) < CONF_OK else (0, 160, 0)
        cv2.putText(vis, f"{v:g}", (xs[c] - ox + 4, ys[r + 1] - oy - 4), cv2.FONT_HERSHEY_SIMPLEX, 1.1, col, 3, cv2.LINE_AA)
    s = 760 / vis.shape[1]
    vis = cv2.resize(vis, None, fx=s, fy=s, interpolation=cv2.INTER_AREA)
    return cv2.imencode(".jpg", vis, [cv2.IMWRITE_JPEG_QUALITY, 80])[1].tobytes()

# ------------------------------------------------------------------ teach the model (runs on the faculty's own handwriting)
def finetune(vecs, labels, epochs=12, lr=0.01):
    """vecs: (n,784) float 0..1, labels: (n,) ints -> dict of new weights. Mixes in replay data to avoid forgetting."""
    m = {k: _model()[k].astype(np.float32).copy() for k in ("W1", "b1", "W2", "b2", "W3", "b3")}
    rp = np.load(os.path.join(os.path.dirname(__file__), "replay.npz"))
    rng = np.random.default_rng(0)
    vecs = np.asarray(vecs, np.float32); labels = np.asarray(labels)
    X = np.concatenate([rp["X"].astype(np.float32) / 255] + [vecs] * 25)
    y = np.concatenate([rp["y"]] + [labels] * 25)
    V = {k: np.zeros_like(v) for k, v in m.items()}
    for _ in range(epochs):
        order = rng.permutation(len(X))
        for i in range(0, len(X), 64):
            b = order[i:i + 64]; xb = X[b]
            h1 = np.maximum(xb @ m["W1"] + m["b1"], 0); h2 = np.maximum(h1 @ m["W2"] + m["b2"], 0)
            z = h2 @ m["W3"] + m["b3"]; z = np.exp(z - z.max(1, keepdims=True)); p = z / z.sum(1, keepdims=True)
            p[np.arange(len(b)), y[b]] -= 1; p /= len(b)
            g3 = h2.T @ p; gb3 = p.sum(0)
            d2 = (p @ m["W3"].T) * (h2 > 0); g2 = h1.T @ d2; gb2 = d2.sum(0)
            d1 = (d2 @ m["W2"].T) * (h1 > 0); g1 = xb.T @ d1; gb1 = d1.sum(0)
            for k, g in (("W3", g3), ("b3", gb3), ("W2", g2), ("b2", gb2), ("W1", g1), ("b1", gb1)):
                V[k] = 0.9 * V[k] - lr * g; m[k] += V[k]
    return m

def set_model(weights):
    global _MODEL
    _MODEL = {k: np.asarray(v) for k, v in weights.items()}
