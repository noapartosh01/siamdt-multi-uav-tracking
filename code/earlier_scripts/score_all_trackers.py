"""Per-sequence SA score for every tracker in the official results, same formula as Evaluation_for_SA.py.
GT comes from annos/test/<seq>.txt (a 0,0,0,0 line = target not visible)."""
import glob, io, json, os, sys
import numpy as np

A = r'F:\seminar\code\Anti-UAV410\annos\test'
T = r'D:\noa_seminar\tr\tracking_results\Trained_with_antiuav410'
MINE = r'F:\seminar\code\Anti-UAV410\results\AntiUAV410\test\SiamFC'
OUT = sys.argv[1]

TRACKERS = {  # name -> (folder, mode)  mode 2 = x1,y1,x2,y2
    'SiamDT': ('SiamDT', 1), 'KeepTrack': ('KeepTrack', 1), 'AiATrack': ('AiATrack/baseline', 1),
    'Stark-ST101': ('Stark-ST101', 1), 'ToMP101': ('ToMP/tomp101', 1), 'ToMP50': ('ToMP/tomp50', 1),
    'DropTrack': ('DropTrack/ostrack/vitb_384_mae_ce_32x4_got10k_ep100', 1),
    'MixFormerV2': ('MixFormerV2/mixformer2_vit_online/288_depth8_score', 1),
    'SiamBAN': ('SiamBAN', 1), 'SiamCAR': ('SiamCAR', 1), 'TCTrack': ('TCTrack', 1),
    'GlobalTrack': ('GlobalTrack', 2), 'ATOM': ('ATOM/default', 1), 'DiMP50': ('DiMP/dimp50', 1),
    'PrDiMP50': ('DiMP/prdimp50', 1), 'SuperDiMP': ('DiMP/super_dimp', 1), 'KYS': ('KYS/default', 1),
    'ROAM': ('ROAM', 1),
    'SwinTrack-Tiny': ('SwinTrack-Tiny/test_metrics/anti-uav410-test/{}/bounding_box.txt', 2),
    'SwinTrack-Base': ('SwinTrack-Base/test_metrics/anti-uav410-test/{}/bounding_box.txt', 2),
}


def iou(a, b):
    ax2, ay2, bx2, by2 = a[0] + a[2], a[1] + a[3], b[0] + b[2], b[1] + b[3]
    ow, oh = min(ax2, bx2) - max(a[0], b[0]), min(ay2, by2) - max(a[1], b[1])
    if ow <= 0 or oh <= 0:
        return 0.0
    inter = ow * oh
    return inter / (a[2] * a[3] + b[2] * b[3] - inter)


def load_pred(path, mode):
    txt = open(path).read()
    try:
        res = json.loads(txt)['res']
    except Exception:
        res = [[float(v) for v in l.replace(',', ' ').split()] for l in txt.strip().splitlines()]
    res = [list(r) for r in res]
    if mode == 2:
        res = [[r[0], r[1], r[2] - r[0] + 1, r[3] - r[1] + 1] if len(r) == 4 else r for r in res]
    return res


def load_gt(seq):
    return [[float(v) for v in l.replace(',', ' ').split()] for l in open(os.path.join(A, seq + '.txt')) if l.strip()]


def sa(pred, gt):
    m = []
    for p, g in zip(pred, gt):
        if sum(g) == 0:            # target not visible
            m.append(1.0 if len(p) <= 1 else 0.0)
        else:
            m.append(iou(p, g) if len(p) == 4 else 0.0)
    return float(np.mean(m))


seqs = sorted(os.path.basename(f)[:-4] for f in glob.glob(os.path.join(A, '*.txt')))
table = {}
for name, (folder, mode) in TRACKERS.items():
    table[name] = {}
    for s in seqs:
        p = os.path.join(T, folder.format(s)) if '{}' in folder else os.path.join(T, folder, s + '.txt')
        if os.path.exists(p):
            table[name][s] = sa(load_pred(p, mode), load_gt(s))
table['SiamFC (mine)'] = {}
for s in seqs:
    p = os.path.join(MINE, s + '.txt')
    if os.path.exists(p):
        table['SiamFC (mine)'][s] = sa(load_pred(p, 1), load_gt(s))

print('--- check vs. eval_details.txt (my SiamFC run) ---')
for s, v in table['SiamFC (mine)'].items():
    print('%-28s %.4f' % (s, v))
print('\n--- overall SA on the 120 test videos (official results) ---')
for n in sorted(TRACKERS, key=lambda n: -np.mean(list(table[n].values()))):
    print('%-16s %3d seqs  SA %.4f' % (n, len(table[n]), np.mean(list(table[n].values()))))
json.dump(table, open(OUT, 'w'), indent=1)
