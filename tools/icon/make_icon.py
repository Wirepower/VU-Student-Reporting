# Builds V4 app icon from Frank's chosen Option A (19 Dec 2026).
from PIL import Image, ImageFilter
import numpy as np, struct, io
from collections import deque

src = np.asarray(Image.open('optionA-source.jpg').convert('RGB')).astype(np.float64)
h, w, _ = src.shape
mn = src.min(axis=2)

# 1) flood-fill near-white background from the 4 corners (never reaches white inside the badge)
nearwhite = mn >= 246
bg = np.zeros((h, w), bool)
dq = deque()
for y, x in [(0, 0), (0, w-1), (h-1, 0), (h-1, w-1)]:
    if nearwhite[y, x]:
        bg[y, x] = True; dq.append((y, x))
while dq:
    y, x = dq.popleft()
    for dy in (-1, 0, 1):
        for dx in (-1, 0, 1):
            ny, nx = y+dy, x+dx
            if 0 <= ny < h and 0 <= nx < w and not bg[ny, nx] and nearwhite[ny, nx]:
                bg[ny, nx] = True; dq.append((ny, nx))

# 2) edge band: non-background pixels touching the background (anti-aliased rim edge)
def dilate(m, r=1):
    out = m.copy()
    for _ in range(r):
        p = np.pad(out, 1)
        out = (p[:-2,1:-1] | p[2:,1:-1] | p[1:-1,:-2] | p[1:-1,2:] | p[:-2,:-2] | p[:-2,2:] | p[2:,:-2] | p[2:,2:] | out)
    return out
edge = dilate(bg, 2) & ~bg

alpha = np.where(bg, 0.0, 1.0)
rgb = src.copy()
# estimate local foreground colour = darkest nearby non-edge, non-background pixel (the rim outline)
cand = ~bg & ~edge
# simple: for each edge pixel take min over 5x5 of candidate pixels' luminance
lum = src.mean(axis=2)
fg = src.copy()
best = np.where(cand, lum, 1e9)
# propagate darkest candidate within radius 3 via min filter on luminance
from numpy.lib.stride_tricks import sliding_window_view
R = 3
bp = np.pad(best, R, constant_values=1e9)
fp = np.pad(src, ((R, R), (R, R), (0, 0)), constant_values=0)
win_b = sliding_window_view(bp, (2*R+1, 2*R+1))
win_f = sliding_window_view(fp, (2*R+1, 2*R+1), axis=(0, 1)).reshape(h, w, 3, -1)
idx = win_b.reshape(h, w, -1).argmin(axis=2)
fg = np.take_along_axis(win_f, idx[:, :, None, None], axis=3)[..., 0]

fg_l = fg.mean(axis=2)
obs_l = lum
denom = 255.0 - fg_l
a = np.where(denom > 20, (255.0 - obs_l) / np.maximum(denom, 1), 1.0)
a = np.clip(a, 0.0, 1.0)
use = edge & (denom > 20)
alpha[use] = a[use]
# un-mix white background from partially covered edge pixels (removes white fringe)
au = alpha[..., None]
safe = au > 0.05
unmix = (src - (1 - au) * 255.0) / np.where(safe, au, 1)
rgb = np.where(use[..., None] & safe, np.clip(unmix, 0, 255), rgb)
rgb[alpha == 0] = 0

out = np.dstack([rgb, alpha * 255.0]).round().clip(0, 255).astype(np.uint8)
img = Image.fromarray(out, 'RGBA')

# 3) crop tightly around badge with ~2% even padding, square canvas
A = out[..., 3]
ys, xs = np.nonzero(A > 8)
x0, x1, y0, y1 = xs.min(), xs.max() + 1, ys.min(), ys.max() + 1
print('badge bbox', x0, y0, x1, y1)
crop = img.crop((int(x0), int(y0), int(x1), int(y1)))
side = max(crop.size)
pad = int(round(side * 0.02))
canvas = Image.new('RGBA', (side + 2*pad, side + 2*pad), (0, 0, 0, 0))
canvas.paste(crop, (pad + (side - crop.size[0]) // 2, pad + (side - crop.size[1]) // 2))
icon512 = canvas.resize((512, 512), Image.LANCZOS)
# ensure fully transparent where alpha tiny after resampling
arr = np.array(icon512); arr[arr[..., 3] < 3] = 0; icon512 = Image.fromarray(arr, 'RGBA')
icon512.save('../../src/VUSR.V4.App/Assets/app-icon.png', optimize=True)

# 4) multi-size ICO, LANCZOS frames; PNG-compressed frames (Vista+), which Windows handles at all sizes
sizes = [16, 24, 32, 48, 64, 128, 256]
frames = []
for s in sizes:
    f = canvas.resize((s, s), Image.LANCZOS)
    fa = np.array(f); fa[fa[..., 3] < 3] = 0
    frames.append(Image.fromarray(fa, 'RGBA'))
blobs = []
for f in frames:
    b = io.BytesIO(); f.save(b, 'PNG', optimize=True); blobs.append(b.getvalue())
hdr = struct.pack('<HHH', 0, 1, len(frames))
dirn = b''; off = 6 + 16 * len(frames)
for s, b in zip(sizes, blobs):
    d = 0 if s == 256 else s
    dirn += struct.pack('<BBBBHHII', d, d, 0, 0, 1, 32, len(b), off); off += len(b)
open('../../src/VUSR.V4.App/Assets/app-icon.ico', 'wb').write(hdr + dirn + b''.join(blobs))
for s, f in zip(sizes, frames):
    f.save(f'frame-{s}.png')
print('done')
