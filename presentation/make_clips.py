# -*- coding: utf-8 -*-
"""Short clips for the slides. Every picture is a REAL competition frame (LTS-P training videos, which have true labels).
  python make_clips.py <out dir> <ffmpeg.exe>
Orange box = our output (thresholded, held-out videos). White box / yellow circle = true position."""
import os
import subprocess
import sys
from concurrent.futures import ProcessPoolExecutor

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, r'F:\seminar\code\SiamDT_MOT')
from make_submission import convert

O, FF = sys.argv[1], sys.argv[2]
R = r'C:\Users\noapartosh01\siamdt_data\bsb\Train'
RAW = r'F:\seminar\results\competition\raw_heldout20'
ORG, YEL, WHT, GRN, RED, INK, BG = (15, 87, 212), (0, 200, 255), (255, 255, 255), (90, 200, 90), (60, 60, 235), (36, 39, 43), (240, 247, 251)
FONT = ImageFont.truetype('C:/Windows/Fonts/arialbd.ttf', 40)


class Seq:
    def __init__(self, n):
        d = os.path.join(R, 'TrainImages', n)
        self.n, self.F = n, [os.path.join(d, f) for f in sorted(os.listdir(d))]
        self.L = np.loadtxt(os.path.join(R, 'TrainLabels', n + '.txt'), delimiter=',', ndmin=2)

    def im(self, f):
        return cv2.imread(self.F[f - 1])

    def gt(self, f, i=None):
        r = self.L[self.L[:, 0] == f]
        if i is None:
            return r[:, 1:6]
        r = r[r[:, 1] == i]
        return r[0, 2:6] if len(r) else None

    def out(self, tau):
        return convert(os.path.join(RAW, self.n + '.txt'), tau, len(self.F), 4)


def iou(a, b):
    a, b = np.asarray(a, float).reshape(-1, 4), np.asarray(b, float).reshape(-1, 4)
    lt, rb = np.maximum(a[:, None, :2], b[None, :, :2]), np.minimum(a[:, None, :2] + a[:, None, 2:], b[None, :, :2] + b[None, :, 2:])
    i = np.prod(np.clip(rb - lt, 0, None), 2)
    return i / (np.prod(a[:, 2:], 1)[:, None] + np.prod(b[:, 2:], 1)[None] - i)


def rect(im, b, c, s=1., o=(0, 0), pad=2, th=2):
    x, y, w, h = (b[0] - o[0]) * s, (b[1] - o[1]) * s, b[2] * s, b[3] * s
    cv2.rectangle(im, (int(x - pad), int(y - pad)), (int(x + w + pad), int(y + h + pad)), c, th, cv2.LINE_AA)


def crop(im, c, w, h, W, H):
    x, y = int(np.clip(c[0] - w / 2, 0, 640 - w)), int(np.clip(c[1] - h / 2, 0, 512 - h))
    return cv2.resize(im[y:y + h, x:x + w], (W, H), interpolation=cv2.INTER_CUBIC), (x, y), W / w


def words(im, items):
    """items: (x, y, text, bgr, anchor); Hebrew is reversed by hand because PIL draws left to right"""
    p = Image.fromarray(im[:, :, ::-1])
    d = ImageDraw.Draw(p)
    for x, y, t, c, a in items:
        d.text((x, y), t[::-1] if any('\u05d0' <= q <= '\u05ea' for q in t) else t, font=FONT, fill=c[::-1], anchor=a)
    return np.array(p)[:, :, ::-1].copy()


def save(name, frames, fps=25, poster=.5):
    frames = list(frames)
    h, w = frames[0].shape[:2]
    p = subprocess.Popen([FF, '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'bgr24', '-s', '%dx%d' % (w, h), '-r', str(fps), '-i', '-',
                          '-c:v', 'libx264', '-pix_fmt', 'yuv420p', '-crf', '21', '-movflags', '+faststart', '%s/%s.mp4' % (O, name)], stdin=subprocess.PIPE)
    for f in frames:
        p.stdin.write(f.tobytes())
    p.stdin.close()
    assert p.wait() == 0, name
    cv2.imwrite('%s/%s.png' % (O, name), frames[int(poster * (len(frames) - 1))])
    return '%-10s %4d frames %.1f s %dx%d %d KB' % (name, len(frames), len(frames) / fps, w, h, os.path.getsize('%s/%s.mp4' % (O, name)) / 1024)


def pair(name, A, B, n, fps=20, poster=.5):
    """two challenges side by side; each panel = whole frame, circle on the true position, close-up in the corner"""
    def panel(seq, i, a, b, rep=1, step=1, zw=60):
        s, out = Seq(seq), []
        fs = list(range(a, b + 1, step))
        G = {f: s.gt(f, i) for f in fs}
        kf = [f for f in fs if G[f] is not None]
        cx, cy = (np.interp(fs, kf, [G[f][q] + G[f][q + 2] / 2 for f in kf]) for q in (0, 1))
        last = None
        for k, f in enumerate(fs):
            im, r = s.im(f), G[f]
            c = (cx[k], cy[k]) if r is not None or seq != 'T_24' or i != 1 else last
            last = c
            L = cv2.resize(im, (710, 568), interpolation=cv2.INTER_CUBIC)
            z, o, q = crop(im, c, zw, zw, 220, 220)
            if r is not None:
                cv2.circle(L, (int(c[0] * 710 / 640), int(c[1] * 568 / 512)), 30, YEL, 3, cv2.LINE_AA)
                rect(z, r, YEL, q, o, 4, 2)
            L[-226:, :226] = YEL
            L[-223:-3, 3:223] = z
            out.append(L)
        out = out * rep
        return (out + [out[-1]] * n)[:n]
    P, Q = panel(*A), panel(*B)
    return save(name, [np.hstack([q, np.full((568, 20, 3), BG, np.uint8), p]) for p, q in zip(P, Q)], fps, poster)


def pick():
    """one held-out drone that is large, tracked well, and then leaves the picture"""
    best = None
    for n in sorted(os.listdir(RAW)):
        n = n[:-4]
        s = Seq(n)
        q = s.out(.6)
        for i in np.unique(s.L[:, 1]):
            t = s.L[s.L[:, 1] == i]
            f1 = int(t[-1, 0]) if len(t) else 0
            if len(t) < 90 or f1 > len(s.F) - 45 or np.sqrt(t[-60, 4] * t[-60, 5]) < 9:
                continue
            x, y, w, h = t[-1, 2:6]
            if min(x, y, 640 - x - w, 512 - y - h) > 6:
                continue
            sc, ids = [], []
            for f in range(f1 - 80, f1 + 1):
                g, r = s.gt(f, i), q[q[:, 0] == f]
                v = iou(g, r[:, 2:6])[0] if g is not None and len(r) else np.zeros(1)
                sc.append(v.max())
                if v.max() > .3:
                    ids.append(int(r[v.argmax(), 1]))
            if len(ids) < 60:
                continue
            m = np.bincount(ids).argmax()
            same = np.mean(np.array(ids) == m)
            after = np.sum((q[:, 1] == m) & (q[:, 0] > f1))
            v = np.mean(sc) * same - after / 40
            if best is None or v > best[0]:
                best = (v, n, int(i), int(m), f1, int(after), round(float(np.mean(sc)), 2))
    return best


def sa():
    _, n, i, m, f1, after, _ = P = pick()
    s, out, S = Seq(n), [], []
    q = s.out(.6)
    q = q[q[:, 1] == m]
    a, b = f1 - 80, f1 + 40
    W, H, last = 900, 470, None
    for f in range(a, b + 1):
        g, r = s.gt(f, i), q[q[:, 0] == f]
        p = r[0, 2:6] if len(r) else None
        v = (iou(g, p)[0, 0] if p is not None else 0.) if g is not None else float(p is None)
        S.append(v)
        last = (g[0] + g[2] / 2, g[1] + g[3] / 2) if g is not None else last
        z, o, k = crop(s.im(f), last, 90, 47, W, H)
        if g is not None:
            rect(z, g, WHT, k, o, 0, 3)
        if p is not None:
            rect(z, p, ORG, k, o, 0, 4)
        G = np.full((170, W, 3), BG, np.uint8)
        for j, u in enumerate(S):
            x = int(20 + j * (W - 40) / (b - a + 1))
            cv2.rectangle(G, (x, 160 - int(140 * u)), (x + 6, 160), GRN if s.gt(a + j, i) is None else ORG, -1)
        cv2.line(G, (20, 161), (W - 20, 161), INK, 2)
        z = np.vstack([z, G])
        cv2.rectangle(z, (0, 0), (W, 62), INK, -1)
        z = words(z, [(W - 24, 31, 'הציון בפריים', WHT, 'rm'), (W - 270, 31, '%.2f' % v, ORG if g is not None else GRN, 'rm'),
                      (330, 31, 'הממוצע', WHT, 'rm'), (180, 31, '%.2f' % np.mean(S), YEL, 'rm')])
        out += [z] * 2
    out += [out[-1]] * 25
    return save('sa', out, 25, .55) + '  %s vis=%.3f all=%.3f' % (P, np.mean(S[:81]), np.mean(S))


def iou_clip():
    """a large drone (L_07): the overlap of the true box and our box, live"""
    s = Seq('L_07')
    q, best = s.out(.6), None
    for i in np.unique(s.L[:, 1]):
        v = {}
        for f in s.L[s.L[:, 1] == i][:, 0].astype(int):
            g, r = s.gt(f, i), q[q[:, 0] == f]
            if len(r) and g[2] * g[3] > 220 and 30 < g[0] < 580 and 30 < g[1] < 450:
                u = iou(g, r[:, 2:6])[0]
                if u.max() > .2:
                    v[f] = (u.max(), r[u.argmax(), 2:6], g)
        for f in v:
            if all(f + k in v for k in range(75)):
                w = [v[f + k][0] for k in range(75)]
                sc = np.ptp(w) - (min(w) > .65)
                if best is None or sc > best[0]:
                    best = (sc, i, f, {k: v[f + k] for k in range(75)})
    out = []
    for k in range(75):
        u, p, g = best[3][k]
        z, o, c = crop(s.im(best[2] + k), (g[0] + g[2] / 2, g[1] + g[3] / 2), 48, 36, 800, 600)
        l, t, e = z.copy(), np.maximum(p[:2], g[:2]), np.minimum(p[:2] + p[2:], g[:2] + g[2:])
        cv2.rectangle(l, tuple(int(x) for x in (t - o) * c), tuple(int(x) for x in (e - o) * c), ORG, -1)
        z = cv2.addWeighted(l, .45, z, .55, 0)
        rect(z, g, WHT, c, o, 0, 4)
        rect(z, p, ORG, c, o, 0, 5)
        cv2.rectangle(z, (0, 0), (800, 66), INK, -1)
        z = words(z, [(400, 33, 'IoU = %.2f' % u, YEL, 'mm')])
        out += [z] * 2
    return save('iou', out, 25, .3) + '  id %d from %d, IoU %.2f-%.2f' % (best[1], best[2], min(x[0] for x in best[3].values()), max(x[0] for x in best[3].values()))


def det():
    """baseline output on L_02: found (green), superfluous (red), missed (yellow)"""
    from scipy.optimize import linear_sum_assignment
    s = Seq('L_02')
    q, out, N = s.out(0), [], []
    for f in range(60, 260):
        g, r = s.gt(f)[:, 1:], q[q[:, 0] == f][:, 2:6]
        M = iou(g, r)
        a, b = linear_sum_assignment(-M)
        ok = [(x, y) for x, y in zip(a, b) if M[x, y] >= .5]
        z = cv2.resize(s.im(f), (960, 768), interpolation=cv2.INTER_CUBIC)[:660]
        hit, used = {x for x, _ in ok}, {y for _, y in ok}
        for y in range(len(r)):
            rect(z, r[y], GRN if y in used else RED, 1.5, (0, 0), 5, 3)
        for x in range(len(g)):
            if x not in hit:
                rect(z, g[x], YEL, 1.5, (0, 0), 9, 3)
        n = (len(ok), len(r) - len(ok), len(g) - len(ok))
        N.append(n)
        bar = np.full((70, 960, 3), INK, np.uint8)
        bar = words(bar, [(930, 35, 'נמצאו', GRN, 'rm'), (790, 35, str(n[0]), WHT, 'rm'), (630, 35, 'מיותרים', RED, 'rm'), (450, 35, str(n[1]), WHT, 'rm'),
                          (300, 35, 'פוספסו', YEL, 'rm'), (140, 35, str(n[2]), WHT, 'rm')])
        out.append(np.vstack([bar, z]))
    q = int(np.argmax([(x[1] + 3 * min(x[2], 3)) * (x[0] >= 14) for x in N]))
    k = N[q]
    return save('det', out, 25, q / 199) + '  mean TP/FP/FN %s poster %s' % (np.mean(N, 0).round(1), k)


def ids():
    """L_02: the box stays on the same drone, but its number changes"""
    s = Seq('L_02')
    q = s.out(.6)
    r = [x for x in q if x[0] == 689 and int(x[1]) == 175][0]
    g = s.gt(689)
    i = g[iou(r[2:6], g[:, 1:])[0].argmax(), 0]
    out, seen = [], []
    for f in range(650, 736):
        b, r = s.gt(f, i), q[q[:, 0] == f]
        if b is None:
            continue
        z, o, c = crop(s.im(f), (b[0] + b[2] / 2, b[1] + b[3] / 2), 96, 72, 800, 600)
        u = iou(b, r[:, 2:6])[0]
        if len(u) and u.max() > .3:
            k = int(r[u.argmax(), 1])
            if k not in seen:
                seen.append(k)
            col = (GRN, ORG, YEL, RED)[seen.index(k) % 4]
            rect(z, r[u.argmax(), 2:6], col, c, o, 6, 5)
            cv2.rectangle(z, (0, 0), (800, 70), INK, -1)
            z = words(z, [(400, 35, 'ID %d' % k, col, 'mm')])
        out += [z] * (14 if 689 <= f <= 693 else 2)
    return save('ids', out, 25, .35) + '  gt %d ids %s' % (i, seen)


def many():
    s, out = Seq('L_07'), []
    N = []
    for f in range(130, 290):
        z = cv2.resize(s.im(f), (960, 768), interpolation=cv2.INTER_CUBIC)
        for b in s.gt(f):
            rect(z, b[1:], ORG, 1.5, (0, 0), 5, 2)
        N.append(len(s.gt(f)))
        out.append(z)
    return save('many', out, 25, 71 / 159) + '  drones %d-%d, poster %d' % (min(N), max(N), N[71])


# in each pair the FIRST challenge is on the right side (Hebrew reading order)
JOBS = [(pair, 'see', ('BB2_05', 5, 200, 390), ('BB1_01', 7, 230, 420), 190),
        (pair, 'gone', ('T_24', 3, 90, 235, 1, 1, 70), ('T_24', 1, 325, 440, 1, 1, 70), 150, 20, .2),
        (pair, 'move', ('T_12', 12, 262, 301, 4), ('L_02', 19, 440, 748, 1, 2, 60), 160, 20, .93),
        (sa,), (iou_clip,), (det,), (ids,), (many,)]
if len(sys.argv) > 3:
    JOBS = [q for q in JOBS if q[0].__name__ in sys.argv[3:]]


def run(j):
    try:
        return j[0](*j[1:])
    except Exception as e:
        import traceback
        return 'FAILED %s\n%s' % (j, traceback.format_exc())


if __name__ == '__main__':
    os.makedirs(O, exist_ok=True)
    with ProcessPoolExecutor(5) as ex:
        for r in ex.map(run, JOBS):
            print(r)
