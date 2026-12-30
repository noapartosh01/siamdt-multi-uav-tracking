"""Train the multi-drone SiamDT from scratch on the BSB training videos only.

  python train_mot.py --data <dir with TrainImages, TrainLabels> --out <dir> --iters 6000 [--minutes 90]
Every --eval-every iterations: detection AP50 / recall on held-out TRAINING videos (local validation).
Logs: <out>/log.csv, <out>/val.csv; checkpoint: <out>/last.pth (contains optimizer -> --resume works).
"""
import argparse
import csv
import json
import math
import os
import time

import cv2
import numpy as np
import torch
from torch.utils.data import DataLoader

import bsb_data as B


def ap50(dets, gts, thr=0.5):
    """dets: list of (boxes, scores); gts: list of boxes. All-point AP, plus recall and precision at score>=0.5."""
    rec, n = [], sum(len(g) for g in gts)
    for (b, s), g in zip(dets, gts):
        used = np.zeros(len(g), bool)
        for i in np.argsort(-s):
            tp = False
            if len(g):
                lt, rb = np.maximum(b[i, :2], g[:, :2]), np.minimum(b[i, 2:], g[:, 2:])
                inter = np.prod(np.clip(rb - lt, 0, None), 1)
                iou = inter / (np.prod(b[i, 2:] - b[i, :2]) + np.prod(g[:, 2:] - g[:, :2], 1) - inter)
                iou[used] = -1
                j = iou.argmax()
                if iou[j] >= thr:
                    used[j] = tp = True
            rec.append((s[i], tp))
    if not rec:
        return 0., 0., 0.
    rec.sort(key=lambda t: -t[0])
    s, tp = np.array([r[0] for r in rec]), np.cumsum([r[1] for r in rec])
    p, r = tp / np.arange(1, len(tp) + 1), tp / max(n, 1)
    env = np.maximum.accumulate(p[::-1])[::-1]
    ap = float(np.sum(np.diff(np.r_[0, r]) * env))
    k = int((s >= 0.5).sum())
    return ap, (float(r[k - 1]) if k else 0.), (float(p[k - 1]) if k else 0.)


@torch.no_grad()
def evaluate(m, S, frames):
    m.eval()
    D, G = [], []
    for path, g in frames:
        t, meta, _ = B.prepare(cv2.imread(path))
        b, s, _, _ = S.detect(m, S.feats(m, t[None].cuda()), meta)
        D.append((b.cpu().numpy(), s.cpu().numpy()))
        G.append(g)
    m.train()
    return ap50(D, G)


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--data', required=True)
    p.add_argument('--out', required=True)
    p.add_argument('--iters', type=int, default=6000)
    p.add_argument('--minutes', type=float, default=1e9, help='hard wall-clock limit')
    p.add_argument('--lr', type=float, default=1e-4)
    p.add_argument('--accum', type=int, default=2, help='pairs per optimizer step')
    p.add_argument('--workers', type=int, default=8)
    p.add_argument('--eval-every', type=int, default=1000)
    p.add_argument('--eval-frames', type=int, default=150)
    p.add_argument('--resume', action='store_true')
    a = p.parse_args()
    a.data, a.out = os.path.abspath(a.data), os.path.abspath(a.out)
    os.makedirs(a.out, exist_ok=True)

    import siamdt_mot as S
    torch.manual_seed(0)
    np.random.seed(0)
    torch.backends.cudnn.benchmark = True
    I, L = os.path.join(a.data, 'TrainImages'), os.path.join(a.data, 'TrainLabels')
    names = sorted(f[:-4] for f in os.listdir(L) if f.endswith('.txt'))
    tr, va = B.split(names)
    json.dump(dict(train=tr, val=va), open(os.path.join(a.out, 'split.json'), 'w'), indent=1)
    vf = []
    for n in va:
        lab = B.load_labels(os.path.join(L, n + '.txt'))
        files = sorted(os.listdir(os.path.join(I, n)))
        vf += [(os.path.join(I, n, files[f]), lab[f][1]) for f in sorted(lab) if f < len(files)]
    vf = [vf[i] for i in np.linspace(0, len(vf) - 1, a.eval_frames).astype(int)]

    m = S.build().cuda().train()
    decay = [q for q in m.parameters() if q.ndim > 1]
    rest = [q for q in m.parameters() if q.ndim <= 1]
    opt = torch.optim.AdamW([dict(params=decay, weight_decay=0.05), dict(params=rest, weight_decay=0.)], lr=a.lr)
    scaler = torch.cuda.amp.GradScaler(init_scale=1024)
    it0 = 0
    if a.resume:
        c = torch.load(os.path.join(a.out, 'last.pth'), map_location='cpu')
        m.load_state_dict(c['model']); opt.load_state_dict(c['opt']); scaler.load_state_dict(c['scaler'])
        it0 = c['it']
    print('train videos %d | held-out videos %d | params %.1fM | start it %d' % (
        len(tr), len(va), sum(q.numel() for q in m.parameters()) / 1e6, it0), flush=True)
    ds = B.BSBPairs(I, L, tr, (a.iters - it0), seed=1 + it0)
    dl = DataLoader(ds, 1, shuffle=False, num_workers=a.workers, collate_fn=B.first, pin_memory=False,
                    worker_init_fn=B.worker_init, prefetch_factor=4)
    lf, vfh = open(os.path.join(a.out, 'log.csv'), 'a', newline=''), open(os.path.join(a.out, 'val.csv'), 'a', newline='')
    lw, vw = csv.writer(lf), csv.writer(vfh)
    if not it0:
        lw.writerow(['it', 'minutes', 'lr', 'rpn_cls', 'rpn_box', 'fs_cls', 'fs_box', 'ms', 'sec_per_it'])
        vw.writerow(['it', 'minutes', 'AP50', 'recall@0.5', 'precision@0.5'])

    def save(it):
        torch.save(dict(model=m.state_dict(), opt=opt.state_dict(), scaler=scaler.state_dict(), it=it),
                   os.path.join(a.out, 'last.pth'))

    t0 = tl = time.time()
    acc, bad, it = {}, 0, it0
    for it, d in enumerate(dl, it0 + 1):
        lr = a.lr * min(1., it / 500.) * (0.5 * (1 + math.cos(math.pi * it / a.iters)) * 0.98 + 0.02)
        for g in opt.param_groups:
            g['lr'] = lr
        ls = S.losses(m, d)
        loss = sum(ls.values()) / a.accum
        if torch.isfinite(loss):
            scaler.scale(loss).backward()
        else:
            bad += 1
        if it % a.accum == 0:
            scaler.unscale_(opt)
            torch.nn.utils.clip_grad_norm_(m.parameters(), 10.)
            scaler.step(opt); scaler.update(); opt.zero_grad()
        for k, v in ls.items():
            acc[k] = acc.get(k, 0.) + float(v)
        if it % 50 == 0:
            now = time.time()
            row = [it, round((now - t0) / 60, 2), '%.2e' % lr] + [round(acc[k] / 50, 4) for k in
                   ('rpn_cls', 'rpn_box', 'fs_cls', 'fs_box', 'ms')] + [round((now - tl) / 50, 3)]
            lw.writerow(row); lf.flush()
            print(row, 'bad', bad, 'mem %.1fGB' % (torch.cuda.max_memory_allocated() / 2 ** 30), flush=True)
            acc, tl = {}, now
        over = (time.time() - t0) / 60 > a.minutes
        if it % a.eval_every == 0 or it == a.iters or over:
            r = evaluate(m, S, vf)
            vw.writerow([it, round((time.time() - t0) / 60, 2)] + [round(v, 4) for v in r]); vfh.flush()
            print('VAL it %d  AP50 %.3f  recall@0.5 %.3f  precision@0.5 %.3f' % ((it,) + r), flush=True)
            save(it)
            tl = time.time()
            if over:
                break
    print('done', it, 'minutes %.1f' % ((time.time() - t0) / 60))


if __name__ == '__main__':
    main()
