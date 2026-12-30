"""Integrity check of the extracted BSB data, and statistics for the slides.
  python check_data.py <bsb folder with Train, Test>"""
import glob
import os
import sys
from concurrent.futures import ThreadPoolExecutor

import numpy as np

import bsb_data as B

R = sys.argv[1]


def find(part, name):
    h = glob.glob(os.path.join(R, part, '**', name), recursive=False) or \
        glob.glob(os.path.join(R, part, '*', name)) or glob.glob(os.path.join(R, part, name))
    return h[0]


for part, im, la, want_v, want_f in (('Train', 'TrainImages', 'TrainLabels', 102, 77293),
                                     ('Test', 'TestImages', 'TestLabels_FirstFrameOnly', 98, 74537)):
    I, L = find(part, im), find(part, la)
    names = sorted(os.listdir(I))
    with ThreadPoolExecutor(16) as ex:
        n = list(ex.map(lambda v: len(glob.glob(os.path.join(I, v, '*.jpg'))), names))
        labs = list(ex.map(lambda v: B.load_labels(os.path.join(L, v + '.txt')), names))
    print('%s: %s\n  videos %d (expected %d)  frames %d (expected %d)  labels missing %d' % (
        part, os.path.dirname(I), len(names), want_v, sum(n), want_f,
        sum(not os.path.exists(os.path.join(L, v + '.txt')) for v in names)))
    bx = np.concatenate([b for l in labs for _, b in l.values()])
    side = np.sqrt(np.prod(bx[:, 2:] - bx[:, :2], 1))
    print('  boxes %d  side px p10/p50/p90 %s  smaller than 10px in w or h: %.1f%%' % (
        len(bx), np.percentile(side, [10, 50, 90]).round(1), 100 * np.mean((bx[:, 2:] - bx[:, :2]).min(1) < 10)))
    bad = [v for v, l, k in zip(names, labs, n) if l and max(l) >= k]
    print('  label frame index beyond last image:', bad)
    if part == 'Train':
        tot = sum(n)
        lab = sum(len(l) for l in labs)
        print('  drones per labelled frame %.1f | frames without any label %d (%.2f%%)' % (len(bx) / lab, tot - lab, 100 * (tot - lab) / tot))
        tr, va = B.split(names)
        print('  local split: train %d, held-out %d ->' % (len(tr), len(va)), ' '.join(va))
