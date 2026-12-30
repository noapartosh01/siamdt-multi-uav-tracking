"""LOCAL evaluation on the 20 held-out training videos (NOT an official score).
Metrics come from TrackEval (HOTA, CLEAR, Identity); all boxes are pooled over the videos, as LTS-P (S0) describes.
  python eval_local.py --raw <dir> --labels <TrainLabels> --images <TrainImages> --tau 0 [0.1 0.2 ...] --out file.csv
"""
import argparse
import csv
import os
import sys
from concurrent.futures import ProcessPoolExecutor

import numpy as np

sys.path.insert(0, r'C:\Users\noapartosh01\siamdt_data\trackeval\TrackEval-master')
np.float, np.int, np.bool = float, int, bool
import bsb_data as B  # noqa: E402
from make_submission import convert  # noqa: E402


def iou(a, b):
    lt, rb = np.maximum(a[:, None, :2], b[None, :, :2]), np.minimum(a[:, None, 2:], b[None, :, 2:])
    i = np.prod(np.clip(rb - lt, 0, None), 2)
    return i / (np.prod(a[:, 2:] - a[:, :2], 1)[:, None] + np.prod(b[:, 2:] - b[:, :2], 1)[None] - i + 1e-9)


def one(job):
    raw, lab, n_frames, tau, stride = job
    from trackeval.metrics import CLEAR, HOTA, Identity
    gt, o = B.load_labels(lab), convert(raw, tau, n_frames, stride)
    gid = {v: k for k, v in enumerate(sorted({i for q in gt.values() for i in q[0]}))}
    tid = {v: k for k, v in enumerate(np.unique(o[:, 1]))}
    G, T, S = [], [], []
    for f in range(n_frames):
        gi, gb = gt.get(f, (np.zeros(0, int), np.zeros((0, 4))))
        r = o[o[:, 0] == f + 1]
        tb = np.c_[r[:, 2:4], r[:, 2:4] + r[:, 4:6]]
        G.append(np.array([gid[i] for i in gi], int)); T.append(np.array([tid[i] for i in r[:, 1]], int))
        S.append(iou(gb.astype(float), tb))
    d = dict(gt_ids=G, tracker_ids=T, similarity_scores=S, num_timesteps=n_frames, num_gt_ids=len(gid),
             num_tracker_ids=len(tid), num_gt_dets=sum(map(len, G)), num_tracker_dets=sum(map(len, T)))
    q = {'PRINT_CONFIG': False}
    return HOTA().eval_sequence(d), CLEAR(q).eval_sequence(d), Identity(q).eval_sequence(d)


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    for k in ('--raw', '--labels', '--images', '--out'):
        p.add_argument(k, required=True)
    p.add_argument('--tau', type=float, nargs='+', default=[0.])
    p.add_argument('--stride', type=int, default=4)
    a = p.parse_args()
    from trackeval.metrics import CLEAR, HOTA, Identity
    names = sorted(f[:-4] for f in os.listdir(a.raw) if f.endswith('.txt'))
    n = {s: len(os.listdir(os.path.join(a.images, s))) for s in names}
    jobs = [(os.path.join(a.raw, s + '.txt'), os.path.join(a.labels, s + '.txt'), n[s], t, a.stride) for t in a.tau for s in names]
    with ProcessPoolExecutor(12) as ex:
        res = list(ex.map(one, jobs))
    q, rows = {'PRINT_CONFIG': False}, []
    for k, t in enumerate(a.tau):
        R = dict(zip(names, res[k * len(names):(k + 1) * len(names)]))
        h, c, i = [M.combine_sequences({s: r[j] for s, r in R.items()}) for j, M in enumerate((HOTA(), CLEAR(q), Identity(q)))]
        row = dict(tau=t, videos=len(names), **{m: round(float(np.mean(h[m])), 4) for m in ('HOTA', 'DetA', 'AssA', 'DetRe', 'DetPr')},
                   MOTA=round(float(c['MOTA']), 4), IDF1=round(float(i['IDF1']), 4), TP=int(c['CLR_TP']), FP=int(c['CLR_FP']),
                   FN=int(c['CLR_FN']), IDSW=int(c['IDSW']))
        rows.append(row)
        print(row, flush=True)
    with open(a.out, 'w', newline='') as f:
        w = csv.DictWriter(f, rows[0].keys()); w.writeheader(); w.writerows(rows)
