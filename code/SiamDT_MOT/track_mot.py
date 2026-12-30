"""Multi-drone tracking with SiamDT. One run -> ONE raw result; baseline and experiment both come from it.

  python track_mot.py --ckpt last.pth --images <dir of sequences> --first <dir of first-frame labels>
                      --out <dir> [--seqs A B] [--max-frames N]
Raw line: frame,id,x,y,w,h,FS,class,visibility   (FS = "is it a drone at all?" probability, 0..1)

FROM THE PAPER (siamdt_rcnn.py):  whole-frame search; MS score "my drone?"; FS score "a drone at all?";
  subtract similarity to stored background distractors; the two answers support each other;
  template update of 1% only when FS + MS > 1.9.
OUR ADAPTATION TO MANY DRONES:    one template per drone; Hungarian one-to-one assignment with a motion
  gate; a new track for an unmatched candidate with FS >= BIRTH; a track ends after MAX_LOST frames
  without any candidate inside its gate.
NOA'S EXPERIMENT is not in this file: it is a filter on FS applied to the raw result (make_submission.py),
  so weights, run, association and identities are the same in both versions.
"""
import argparse
import glob
import os
import time
from concurrent.futures import ThreadPoolExecutor

import cv2
import numpy as np
import torch
from scipy.optimize import linear_sum_assignment

import bsb_data as B

BIRTH, MAX_LOST = 0.5, 30          # fixed for baseline AND experiment
CANDIDATES = 100                   # paper config: max_per_img = 100, score_thr = 0
N_DISTRACTORS = 11                 # what the authors' code really keeps
UPDATE_SUM, UPDATE_RATE = 1.9, 0.01
GATE_SCALE = 1.                    # set to sqrt(stride): drones move further between processed frames


class Track:
    def __init__(self, tid, box, tmpl):
        self.id, self.box, self.t, self.v, self.lost = tid, box, tmpl, np.zeros(2), 0

    def predict(self):
        n = self.lost + 1
        return self.box + np.r_[self.v, self.v] * n

    def gate(self):                # pixels; grows while the drone is missing
        s = np.sqrt(max(1., np.prod(self.box[2:] - self.box[:2])))
        return GATE_SCALE * (max(12., 2. * s) + 3. * self.lost)

    def hit(self, box):
        c = (box[:2] + box[2:] - self.box[:2] - self.box[2:]) / 2 / (self.lost + 1)
        self.v = 0.7 * self.v + 0.3 * c
        self.box, self.lost = box, 0


@torch.no_grad()
def pair_scores(m, zt, xt, jj, ii, chunk=2048):
    """Head score of (template jj[k], region ii[k]) for a list of pairs, computed in batches.
    Same formula as RCNN_Similarity_Learning: proj_out(proj_x(x) * proj_z(z)) -> shared R-CNN head."""
    r, head = m.rcnn_similarity_learning, m.roi_head.bbox_head
    zq, xq = r.proj_z(zt), r.proj_x(xt)
    out = [head(r.proj_out(xq[ii[k:k + chunk]] * zq[jj[k:k + chunk]]))[0].softmax(-1)[:, 0]
           for k in range(0, len(jj), chunk)]
    return torch.cat(out) if out else zt.new_zeros(0)


def distractor_similarity(m, cand, bg):
    """Paper's BDS: how much does each candidate look like a stored piece of background? (max over bg)"""
    if bg is None or not len(cand):
        return np.zeros(len(cand))
    n, k = len(cand), len(bg)
    jj, ii = torch.arange(n).repeat_interleave(k).cuda(), torch.arange(k).repeat(n).cuda()
    return pair_scores(m, cand, bg, jj, ii).view(n, k).max(1)[0].cpu().numpy()

@torch.no_grad()
def run_sequence(m, S, files, first_boxes, first_ids, max_frames=None, stride=1):
    rows, tracks, bg, nxt = [], [], None, 1
    pool = ThreadPoolExecutor(3)                         # read and resize the next frames in the background
    files, ahead = files[:max_frames][::stride], []         # stride 4: look at every 4th frame
    for f in range(len(files)):
        while len(ahead) < 6 and f + len(ahead) < len(files):
            ahead.append(pool.submit(lambda q: B.prepare(cv2.imread(q)), files[f + len(ahead)]))
        t, meta, _ = ahead.pop(0).result()
        raw = S.feats(m, t[None].cuda())
        sf = torch.as_tensor(meta['scale_factor']).cuda()
        if f == 0 and len(first_boxes):
            b = torch.from_numpy(first_boxes).float().cuda()
            tm = S.roi_feats(m, raw, S.bbox2roi([b * sf]))
            tracks = [Track(int(i), bb.astype(float), tm[k]) for k, (i, bb) in enumerate(zip(first_ids, first_boxes))]
            nxt = max(t.id for t in tracks) + 1
            rows += [(1, t.id, *t.box, 1.0) for t in tracks]
            # background distractors of frame 1: strongest proposals that touch no drone
            _, _, bs, x = S.detect(m, raw, meta, tm, score=0.0, max_det=CANDIDATES)
            o = (torch.min(bs[:, None, 2:], (b * sf)[None, :, 2:]) - torch.max(bs[:, None, :2], (b * sf)[None, :, :2])).clamp(min=0).prod(-1)
            bs = bs[o.sum(1) == 0][:N_DISTRACTORS]
            bg = S.roi_feats(m, x, S.bbox2roi([bs])) if len(bs) else None
            continue

        tm = torch.stack([t.t for t in tracks]) if tracks else None
        det, fs, bs, x = S.detect(m, raw, meta, tm, score=0.0, max_det=CANDIDATES)
        det, fs = det.cpu().numpy().astype(float), fs.cpu().numpy()
        cand = S.roi_feats(m, x, S.bbox2roi([bs])) if len(bs) else []
        used = set()
        if tracks and len(det):
            c = (det[:, :2] + det[:, 2:]) / 2
            P, G = np.array([tr.predict() for tr in tracks]), np.array([tr.gate() for tr in tracks])
            d = np.linalg.norm(c[None] - ((P[:, :2] + P[:, 2:]) / 2)[:, None], axis=2)
            jj, ii = np.where(d <= G[:, None])           # only pairs inside the gate can be assigned
            ms, pen, cost = np.zeros(d.shape), np.zeros(len(det)), np.full(d.shape, 1e3)
            if len(jj):
                near = np.unique(ii)
                pen[near] = distractor_similarity(m, cand[torch.from_numpy(near).cuda()], bg)
                ms[jj, ii] = pair_scores(m, tm, cand, torch.from_numpy(jj).cuda(), torch.from_numpy(ii).cuda()).cpu().numpy()
                # paper: my-drone score - distractor similarity + support of the other question; ours: distance
                cost[jj, ii] = -(ms - pen + fs)[jj, ii] + 2. * d[jj, ii] / G[jj]
            for j, i in zip(*linear_sum_assignment(cost)):
                if cost[j, i] < 1e3:
                    tr = tracks[j]
                    tr.hit(det[i])
                    used.add(i)
                    rows.append((f * stride + 1, tr.id, *det[i], float(fs[i])))
                    tr.seen = f
                    if fs[i] + ms[j, i] > UPDATE_SUM:
                        fz = S.roi_feats(m, raw, S.bbox2roi([bs[i:i + 1]]))[0]
                        tr.t = (1 - UPDATE_RATE) * tr.t + UPDATE_RATE * fz
        for tr in tracks:
            if getattr(tr, 'seen', -1) != f:
                tr.lost += 1
        tracks = [t for t in tracks if t.lost * stride <= MAX_LOST]
        for i in np.argsort(-fs):
            if fs[i] < BIRTH:
                break
            if i in used:
                continue
            tr = Track(nxt, det[i], S.roi_feats(m, raw, S.bbox2roi([bs[i:i + 1]]))[0])
            tr.seen = f
            nxt += 1
            tracks.append(tr)
            rows.append((f * stride + 1, tr.id, *det[i], float(fs[i])))
    return rows


def main():
    p = argparse.ArgumentParser()
    for k in ('--ckpt', '--images', '--first', '--out'):
        p.add_argument(k, required=True)
    p.add_argument('--seqs', nargs='*')
    p.add_argument('--max-frames', type=int)
    p.add_argument('--stride', type=int, default=1)
    p.add_argument('--shard', default='0/1', help='i/n: this process handles every n-th video')
    a = p.parse_args()
    for k in ('ckpt', 'images', 'first', 'out'):
        setattr(a, k, os.path.abspath(getattr(a, k)))
    os.makedirs(a.out, exist_ok=True)
    global GATE_SCALE
    GATE_SCALE = a.stride ** 0.5
    import siamdt_mot as S
    m = S.build(a.ckpt).cuda().eval()
    si, sn = map(int, a.shard.split('/'))
    for n in (a.seqs or sorted(os.listdir(a.images)))[si::sn]:
        dst = os.path.join(a.out, n + '.txt')
        if os.path.exists(dst):
            print(n, 'exists, skipped')
            continue
        files, t0 = sorted(glob.glob(os.path.join(a.images, n, '*.jpg'))), time.time()
        ids, box = B.load_labels(os.path.join(a.first, n + '.txt')).get(0, (np.zeros(0, int), np.zeros((0, 4), np.float32)))
        rows = run_sequence(m, S, files, box, ids, a.max_frames, a.stride)
        with open(dst + '.tmp', 'w') as fh:
            for f, i, x1, y1, x2, y2, s in rows:
                fh.write('%d,%d,%.2f,%.2f,%.2f,%.2f,%.4f,1,1.0\n' % (f, i, x1, y1, x2 - x1, y2 - y1, s))
        os.replace(dst + '.tmp', dst)
        k = min(len(files), a.max_frames or 10 ** 9)
        print('%s frames %d rows %d ids %d  %.3f s/frame' % (n, k, len(rows), len({r[1] for r in rows}), (time.time() - t0) / k), flush=True)


if __name__ == '__main__':
    main()
