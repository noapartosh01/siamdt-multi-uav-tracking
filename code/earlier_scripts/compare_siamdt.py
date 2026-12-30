"""Our SiamDT run vs. the paper: per-video SA next to the authors' official SiamDT results.

  ours     : code/Anti-UAV410/trackers/SiamDT/results/<dataset>/siamdt_swin_tiny_sgd/<seq>.txt
  official : results/SA_per_video_all_trackers.json ['SiamDT']  (computed by score_all_trackers.py
             from the result files the authors published; overall 0.6818 = paper Table IV 68.19)
SA formula is the same as Evaluation_for_SA.py / score_all_trackers.py.
Usage: python compare_siamdt.py
"""
import glob, json, os
import numpy as np

SEM = r'F:\seminar'
A = os.path.join(SEM, r'code\Anti-UAV410\annos\test')
OURS = glob.glob(os.path.join(SEM, r'code\Anti-UAV410\trackers\SiamDT\results\*\siamdt_swin_tiny_sgd'))
OFFICIAL = json.load(open(os.path.join(SEM, r'results\SA_per_video_all_trackers.json')))['SiamDT']
PAPER = 68.19


def iou(a, b):
    ow = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    oh = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if ow <= 0 or oh <= 0:
        return 0.0
    return ow * oh / (a[2] * a[3] + b[2] * b[3] - ow * oh)


def sa(pred, gt):
    m = []
    for p, g in zip(pred, gt):
        if sum(g) == 0:                       # drone not visible: reward an empty prediction
            m.append(1.0 if len(p) <= 1 else 0.0)
        else:
            m.append(iou(p, g) if len(p) == 4 else 0.0)
    return float(np.mean(m))


assert len(OURS) == 1, 'expected exactly one SiamDT results folder, found %s' % OURS
rows = []
for f in sorted(glob.glob(os.path.join(OURS[0], '*.txt'))):
    s = os.path.basename(f)[:-4]
    gt = [[float(v) for v in l.replace(',', ' ').split()] for l in open(os.path.join(A, s + '.txt')) if l.strip()]
    rows.append((s, sa(json.load(open(f))['res'], gt), OFFICIAL[s]))

print('%-28s %8s %9s %8s' % ('video', 'ours', 'official', 'diff'))
for s, o, r in rows:
    print('%-28s %8.4f %9.4f %+8.4f' % (s, o, r, o - r))
ours, off = np.mean([r[1] for r in rows]), np.mean([r[2] for r in rows])
print('\n%d videos | ours %.2f | official results on the same videos %.2f | diff %+.2f'
      % (len(rows), 100 * ours, 100 * off, 100 * (ours - off)))
if len(rows) == 120:
    print('full test set -> compare with the paper (Table IV): %.2f' % PAPER)
else:
    print('subset only -> compare with "official on the same videos", not with the paper\'s %.2f' % PAPER)
