"""Train the tiny offline digit recogniser (MNIST + stroke/shape augmentation).
Output: digit_model.npz (numpy weights, ~1 MB). Run once: python train_digits.py
MNIST files (train-images-idx3-ubyte.gz etc.) must sit in the same folder or in MNIST_DIR."""
import gzip, os, sys, numpy as np, cv2
from sklearn.neural_network import MLPClassifier

D = os.environ.get("MNIST_DIR", ".")
def idx(fn, off):
    with gzip.open(os.path.join(D, fn)) as f:
        return np.frombuffer(f.read(), np.uint8, offset=off)
Xtr = idx("train-images-idx3-ubyte.gz", 16).reshape(-1, 28, 28)
ytr = idx("train-labels-idx1-ubyte.gz", 8)
Xte = idx("t10k-images-idx3-ubyte.gz", 16).reshape(-1, 28, 28)
yte = idx("t10k-labels-idx1-ubyte.gz", 8)

rng = np.random.default_rng(0)

# ---- synthetic digits from many installed fonts (adds writing-style variety: serif/slab/italic/bold 7s, 1s, 4s ...)
import glob
from PIL import Image, ImageDraw, ImageFont
FONTS = [f for f in glob.glob("/usr/share/fonts/**/*", recursive=True) if f.lower().endswith((".ttf", ".otf"))
         and not any(k in f.lower() for k in ("emoji", "symbol", "dingbat", "icon", "math", "mono-"))]
def norm28(c):
    ys, xs = np.where(c > 0)
    if len(xs) == 0: return None
    c = c[ys.min():ys.max() + 1, xs.min():xs.max() + 1]
    h, w = c.shape; s_ = 20.0 / max(h, w)
    c = cv2.resize(c, (max(1, int(round(w * s_))), max(1, int(round(h * s_)))), interpolation=cv2.INTER_AREA)
    cv = np.zeros((28, 28), np.float32); h, w = c.shape
    cv[(28 - h) // 2:(28 - h) // 2 + h, (28 - w) // 2:(28 - w) // 2 + w] = c
    yy, xx = np.indices(cv.shape); t = cv.sum()
    if t > 0:
        M = np.float32([[1, 0, 13.5 - (xx * cv).sum() / t], [0, 1, 13.5 - (yy * cv).sum() / t]])
        cv = cv2.warpAffine(cv, M, (28, 28))
    return np.clip(cv, 0, 255).astype(np.uint8)
def font_sample():
    while True:
        try:
            d = int(rng.integers(0, 10)); f = ImageFont.truetype(FONTS[rng.integers(len(FONTS))], int(rng.integers(40, 70)))
            im = Image.new("L", (110, 110), 0); ImageDraw.Draw(im).text((25, 15), str(d), fill=255, font=f)
            a = np.array(im)
            if a.max() == 0: continue
            ang = rng.uniform(-20, 20); sh = rng.uniform(-0.35, 0.35); sx = rng.uniform(0.75, 1.15)
            M = cv2.getRotationMatrix2D((55, 55), ang, 1.0); M[0, 1] += sh; M[0, 0] *= sx
            a = cv2.warpAffine(a, M, (110, 110))
            k = rng.integers(0, 3)
            if k == 1: a = cv2.erode(a, np.ones((int(rng.integers(2, 5)),) * 2, np.uint8))   # thin
            if k == 2: a = cv2.dilate(a, np.ones((int(rng.integers(2, 6)),) * 2, np.uint8))  # fat
            a = (a > 100).astype(np.uint8) * 255
            if rng.random() < 0.6:   # wobble: handwriting-like stroke jitter
                a = cv2.GaussianBlur(a, (0, 0), rng.uniform(1.0, 2.5)); a = (a > rng.uniform(70, 140)).astype(np.uint8) * 255
            v = norm28(a)
            if v is not None: return v, d
        except Exception:
            continue
def bbox(a):
    ys, xs = np.where(a > 60)
    return (xs.min(), xs.max(), ys.min(), ys.max()) if len(xs) else None

def style(a, y):
    """synthetic handwriting variants common in Indian exam scripts"""
    b = bbox(a)
    if b is None: return a
    x0, x1, y0, y1 = b; w, h = x1 - x0 + 1, y1 - y0 + 1
    if y == 7 and rng.random() < 0.45:                      # crossbar through the stem
        yy = int(y0 + h * rng.uniform(0.45, 0.65)); cv2.line(a, (int(x0 + w * 0.2), yy), (int(x1 - w * 0.2), yy), 255, int(rng.integers(1, 3)))
    if y == 1 and rng.random() < 0.3:                       # base serif
        cv2.line(a, (int(x0 - w * 0.5 - 2), y1), (int(x1 + w * 0.5 + 2), y1), 255, 1)
    if y == 1 and rng.random() < 0.3:                       # flag
        cv2.line(a, (x0, y0 + 3), (int(x0 - 4), y0 + 8), 255, 1)
    if y == 4 and rng.random() < 0.3:                       # closed top
        cv2.line(a, (x0, y0 + h // 2), (int(x0 + w * 0.5), y0), 255, 1)
    return a

def augment(img, y=None):
    a = img.copy()
    if y is not None: a = style(a, y)
    k = rng.integers(0, 3)
    if k == 1: a = cv2.dilate(a, np.ones((2, 2), np.uint8))       # thicker pen
    if k == 2: a = cv2.erode(a, np.ones((2, 2), np.uint8))         # thinner pen
    ang = rng.uniform(-25, 25); sh = rng.uniform(-0.4, 0.4); sc = rng.uniform(0.75, 1.2)
    M = np.array([[sc * rng.uniform(0.8, 1.2), sh, 0], [0, sc, 0]], np.float32)
    R = cv2.getRotationMatrix2D((14, 14), ang, 1.0)
    M = (np.vstack([R, [0, 0, 1]]) @ np.vstack([M, [0, 0, 1]]))[:2]
    M[:, 2] += rng.uniform(-2, 2, 2) + (14 - M[:, :2] @ [14, 14])
    a = cv2.warpAffine(a, M, (28, 28))
    if rng.random() < 0.3: a = cv2.GaussianBlur(a, (3, 3), 0.7)
    if rng.random() < 0.3: a = np.clip(a.astype(np.int16) + rng.integers(0, 40, a.shape), 0, 255).astype(np.uint8)
    return a

idxs = np.concatenate([rng.permutation(60000), rng.permutation(60000)[:50000]])
Xa = np.stack([augment(Xtr[i], int(ytr[i])) for i in idxs]); ya = ytr[idxs]
fs = [font_sample() for _ in range(70000)]
Xf = np.stack([a for a, _ in fs]); yf = np.array([b for _, b in fs])
X = np.concatenate([Xtr, Xa, Xf]).reshape(-1, 784).astype(np.float32) / 255
y = np.concatenate([ytr, ya, yf])
clf = MLPClassifier(hidden_layer_sizes=(384, 192), activation="relu", early_stopping=False,
                    max_iter=18, batch_size=256, learning_rate_init=1e-3, random_state=0, verbose=False)
clf.fit(X, y)
acc = clf.score(Xte.reshape(-1, 784) / 255.0, yte)
print("MNIST test accuracy:", acc)
np.savez_compressed("digit_model.npz",
    W1=clf.coefs_[0].astype(np.float32), b1=clf.intercepts_[0].astype(np.float32),
    W2=clf.coefs_[1].astype(np.float32), b2=clf.intercepts_[1].astype(np.float32),
    W3=clf.coefs_[2].astype(np.float32), b3=clf.intercepts_[2].astype(np.float32))
