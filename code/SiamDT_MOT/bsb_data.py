"""Beyond-Strong-Baseline (BSB) competition data for SiamDT: pairs of frames from the same video.

Why not the authors' loader (libs/data/datasets/structure.py)?
  * its _filter() drops every box smaller than 10 px; the median drone in the competition is ~9 px
  * it expects ONE drone per video (Anti-UAV410); here a frame holds ~20 drones
Labels are MOT format: frame(1-based), id, x, y, w, h, conf, class, visibility.
No external data and no pretrained weights are used anywhere in this file.
"""
import glob
import os
import random

import cv2
import numpy as np
import torch
from torch.utils.data import Dataset

MEAN = np.array([123.675, 116.28, 103.53], np.float32)
STD = np.array([58.395, 57.12, 57.375], np.float32)
SCALE = (1333, 800)          # same input size rule as the paper's config: 640x512 -> 1000x800


def scene(name):
    return name.rsplit('_', 1)[0]


def split(names, every=5):
    """Hold out every 5th video of each scene type for LOCAL validation (fixed, no randomness).
    Scenes with fewer than 3 videos stay in training."""
    val = []
    for sc in sorted({scene(n) for n in names}):
        v = sorted(n for n in names if scene(n) == sc)
        if len(v) >= 3:
            val += v[every // 2::every] or [v[-1]]
    return [n for n in sorted(names) if n not in val], sorted(val)


def load_labels(path):
    """-> {frame_index_0based: (ids[int], boxes[x1,y1,x2,y2])}"""
    a = np.loadtxt(path, delimiter=',', ndmin=2) if os.path.getsize(path) else np.zeros((0, 9))
    out = {}
    if len(a):
        a = a[(a[:, 4] > 1) & (a[:, 5] > 1)]
        for f in np.unique(a[:, 0]):
            r = a[a[:, 0] == f]
            b = r[:, 2:6].astype(np.float32).copy()
            b[:, 2:] += b[:, :2]
            out[int(f) - 1] = (r[:, 1].astype(int), b)
    return out


def prepare(img, boxes=None, flip=False, gain=1.0, bias=0.0):
    """BGR uint8 image -> normalised, padded CHW tensor + mmdet meta (+ scaled boxes)."""
    h, w = img.shape[:2]
    s = min(max(SCALE) / max(h, w), min(SCALE) / min(h, w))
    nw, nh = int(w * s + 0.5), int(h * s + 0.5)
    im = cv2.resize(img, (nw, nh), interpolation=cv2.INTER_LINEAR)[:, :, ::-1].astype(np.float32)
    im = np.clip(im * gain + bias, 0, 255)
    sf = np.array([nw / w, nh / h, nw / w, nh / h], np.float32)
    b = None if boxes is None else boxes * sf
    if flip:
        im = im[:, ::-1]
        if b is not None:
            b = np.stack([nw - b[:, 2], b[:, 1], nw - b[:, 0], b[:, 3]], 1)
    im = (im - MEAN) / STD
    ph, pw = (nh + 31) // 32 * 32, (nw + 31) // 32 * 32
    pad = np.zeros((ph, pw, 3), np.float32)
    pad[:nh, :nw] = im
    meta = dict(ori_shape=img.shape, img_shape=(nh, nw, 3), pad_shape=pad.shape, scale_factor=sf, flip=flip)
    if b is not None:
        b[:, 0::2] = b[:, 0::2].clip(0, nw)
        b[:, 1::2] = b[:, 1::2].clip(0, nh)
    return torch.from_numpy(pad.transpose(2, 0, 1).copy()), meta, b


class BSBPairs(Dataset):
    """Each item: template frame z and search frame x (<= max_gap frames apart, same video)."""

    def __init__(self, img_root, lab_root, names, length, max_gap=30, max_templates=4, seed=0):
        self.length, self.max_gap, self.k, self.seed = length, max_gap, max_templates, seed
        self.vids = []
        for n in names:
            files = sorted(glob.glob(os.path.join(img_root, n, '*.jpg')))
            lab = load_labels(os.path.join(lab_root, n + '.txt'))
            frames = [f for f in sorted(lab) if f < len(files)]
            if len(frames) >= 2:
                self.vids.append((n, files, lab, frames))
        # videos are sampled in proportion to sqrt(#frames): long videos do not dominate
        self.w = np.sqrt([len(v[3]) for v in self.vids])
        self.w /= self.w.sum()

    def __len__(self):
        return self.length

    def __getitem__(self, i):
        rng = np.random.RandomState((self.seed * 1000003 + i) % (2 ** 31))
        while True:
            _, files, lab, frames = self.vids[rng.choice(len(self.vids), p=self.w)]
            fz = frames[rng.randint(len(frames))]
            near = [f for f in frames if abs(f - fz) <= self.max_gap]
            fx = near[rng.randint(len(near))]
            (iz, bz), (ix, bx) = lab[fz], lab[fx]
            common = [t for t in ix if t in set(iz)]
            if not common:
                continue
            pick = rng.permutation(common)[:self.k]
            im_z, im_x = cv2.imread(files[fz]), cv2.imread(files[fx])
            if im_z is None or im_x is None:
                continue
            flip = bool(rng.randint(2))
            g, b = rng.uniform(0.8, 1.2), rng.uniform(-15, 15)
            tz, mz, bz = prepare(im_z, bz, flip, g, b)
            tx, mx, bx = prepare(im_x, bx, flip, g, b)
            zi = [int(np.where(iz == t)[0][0]) for t in pick]
            xi = [int(np.where(ix == t)[0][0]) for t in pick]     # index of the same drone in frame x
            return dict(z=tz, x=tx, mz=mz, mx=mx, bz=torch.from_numpy(bz[zi]).float(),
                        bx=torch.from_numpy(bx).float(), match=torch.tensor(xi))


def first(batch):
    return batch[0]


def worker_init(_):
    cv2.setNumThreads(0)
    random.seed(torch.initial_seed() % 2 ** 31)
