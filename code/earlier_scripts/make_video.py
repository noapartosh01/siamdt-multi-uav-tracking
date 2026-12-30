"""Render SiamFC (red) vs ground truth (green) boxes onto an Anti-UAV410 sequence.
Usage: python make_video.py <seq_dir> <pred_txt> <out_mp4> <title> [scale] [fps]
"""
import glob, json, os, sys
import cv2
import numpy as np

seq_dir, pred_txt, out_mp4, title = sys.argv[1:5]
scale = float(sys.argv[5]) if len(sys.argv) > 5 else 1.0
fps = float(sys.argv[6]) if len(sys.argv) > 6 else 25.0

imgs = sorted(glob.glob(os.path.join(seq_dir, '*.jpg')))
with open(os.path.join(seq_dir, 'IR_label.json')) as f:
    lab = json.load(f)
preds = []
with open(pred_txt) as f:
    for line in f:
        vals = [float(v) for v in line.replace(',', ' ').split()]
        preds.append(vals)
assert len(imgs) == len(lab['gt_rect']) == len(preds), (len(imgs), len(lab['gt_rect']), len(preds))

def iou(a, b):
    ax1, ay1, ax2, ay2 = a[0], a[1], a[0] + a[2], a[1] + a[3]
    bx1, by1, bx2, by2 = b[0], b[1], b[0] + b[2], b[1] + b[3]
    iw, ih = max(0, min(ax2, bx2) - max(ax1, bx1)), max(0, min(ay2, by2) - max(ay1, by1))
    inter = iw * ih
    u = a[2] * a[3] + b[2] * b[3] - inter
    return inter / u if u > 0 else 0.0

def box(img, r, color):
    x, y, w, h = [v * scale for v in r]
    # pad tiny boxes so they stay visible after scaling
    cv2.rectangle(img, (int(x) - 2, int(y) - 2), (int(x + w) + 2, int(y + h) + 2), color, 2)

h0, w0 = cv2.imread(imgs[0]).shape[:2]
W, H = int(w0 * scale) // 2 * 2, int(h0 * scale) // 2 * 2
vw = cv2.VideoWriter(out_mp4, cv2.VideoWriter_fourcc(*'mp4v'), fps, (W, H))
for i, (p, gt, ex, pr) in enumerate(zip(imgs, lab['gt_rect'], lab['exist'], preds)):
    img = cv2.resize(cv2.imread(p), (W, H)) if scale != 1.0 else cv2.imread(p)
    has_gt = ex and len(gt) == 4 and sum(gt) > 0
    if has_gt:
        box(img, gt, (0, 200, 0))
    if len(pr) == 4:
        box(img, pr, (0, 0, 255))
    txt = 'IoU %.2f' % iou(pr, gt) if has_gt and len(pr) == 4 else 'target not visible'
    cv2.rectangle(img, (0, 0), (W, 46), (0, 0, 0), -1)
    cv2.putText(img, title, (6, 18), cv2.FONT_HERSHEY_SIMPLEX, 0.5, (255, 255, 255), 1, cv2.LINE_AA)
    cv2.putText(img, 'frame %d/%d  %s' % (i + 1, len(imgs), txt), (6, 38),
                cv2.FONT_HERSHEY_SIMPLEX, 0.5, (255, 255, 255), 1, cv2.LINE_AA)
    cv2.putText(img, 'SiamFC', (W - 150, 18), cv2.FONT_HERSHEY_SIMPLEX, 0.5, (0, 0, 255), 2, cv2.LINE_AA)
    cv2.putText(img, 'Ground truth', (W - 150, 38), cv2.FONT_HERSHEY_SIMPLEX, 0.5, (0, 200, 0), 2, cv2.LINE_AA)
    vw.write(img)
vw.release()
print('wrote', out_mp4, '%.1f MB' % (os.path.getsize(out_mp4) / 1e6))
