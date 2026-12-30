"""Raw tracker output -> competition files. NOA'S EXPERIMENT is the --tau argument and nothing else.

  python make_submission.py --raw <dir> --images <dir> --out <dir> --tau 0      baseline
  python make_submission.py --raw <dir> --images <dir> --out <dir> --tau 0.4    + confidence threshold
Steps: (1) drop boxes whose "is it a drone at all?" score is below tau; (2) the tracker looked at every
STRIDE-th frame, so frames in between are filled by a straight line between two neighbouring processed
frames of the same identity (never across a longer gap); (3) write 98 flat txt files + submission.zip.
"""
import argparse
import os
import zipfile
from concurrent.futures import ThreadPoolExecutor

import numpy as np


def convert(raw, tau, n_frames, stride, w=640, h=512):
    a = np.loadtxt(raw, delimiter=',', ndmin=2) if os.path.getsize(raw) else np.zeros((0, 9))
    a = a[a[:, 6] >= tau] if len(a) else a
    out = []
    for i in np.unique(a[:, 1]) if len(a) else []:
        r = a[a[:, 1] == i]
        r = r[np.argsort(r[:, 0])]
        for k in range(len(r)):
            out.append(r[k, :7])
            if k + 1 < len(r) and 1 < r[k + 1, 0] - r[k, 0] <= stride:
                g = int(r[k + 1, 0] - r[k, 0])
                out += [r[k, :7] + (r[k + 1, :7] - r[k, :7]) * s / g for s in range(1, g)]
    if not out:
        return np.zeros((0, 7))
    o = np.array(out)
    x2, y2 = np.minimum(o[:, 2] + o[:, 4], w), np.minimum(o[:, 3] + o[:, 5], h)
    o[:, 2:4] = o[:, 2:4].clip(0)
    o[:, 4], o[:, 5] = x2 - o[:, 2], y2 - o[:, 3]
    o = o[(o[:, 4] > 0.5) & (o[:, 5] > 0.5) & (o[:, 0] <= n_frames)]
    return o[np.lexsort((o[:, 1], o[:, 0]))]


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    for k in ('--raw', '--images', '--out'):
        p.add_argument(k, required=True)
    p.add_argument('--tau', type=float, required=True)
    p.add_argument('--stride', type=int, default=4)
    p.add_argument('--expect', type=int, default=98)
    a = p.parse_args()
    names = sorted(os.listdir(a.images))
    miss = [n for n in names if not os.path.exists(os.path.join(a.raw, n + '.txt'))]
    assert not miss, 'not tracked yet: %s' % miss
    os.makedirs(a.out, exist_ok=True)

    def one(n):
        o = convert(os.path.join(a.raw, n + '.txt'), a.tau, len(os.listdir(os.path.join(a.images, n))), a.stride)
        assert len(o) == len({(int(r[0]), int(r[1])) for r in o}), 'duplicate id in a frame: ' + n
        m = int(np.bincount(o[:, 0].astype(int)).max()) if len(o) else 0
        return n, ''.join('%d,%d,%.2f,%.2f,%.2f,%.2f,1,1,1.0\n' % tuple(r[:6]) for r in o), len(o), m

    with ThreadPoolExecutor(8) as ex:
        R = list(ex.map(one, names))
    z = os.path.join(a.out, 'submission.zip')
    with zipfile.ZipFile(z, 'w', zipfile.ZIP_DEFLATED) as f:
        for n, t, _, _ in R:
            f.writestr(n + '.txt', t)
    with zipfile.ZipFile(z) as f:
        L = f.namelist()
    assert len(L) == a.expect and not any('/' in q for q in L), 'wrong number of files: %d' % len(L)
    print('tau %.2f | files %d | rows %d | max drones in a frame %d (site limit ~200) | empty %s | %.1f MB -> %s' % (
        a.tau, len(L), sum(r[2] for r in R), max(r[3] for r in R), [r[0] for r in R if not r[2]], os.path.getsize(z) / 2 ** 20, z))
