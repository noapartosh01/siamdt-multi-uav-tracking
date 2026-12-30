"""Seminar version of tracking_test_demo.py: run the official SiamDT checkpoint on the Anti-UAV410 test set.

Differences from tracking_test_demo.py (paths only, the tracker is untouched):
  * dataset root and checkpoint path are arguments instead of the authors' hard-coded Linux paths
  * optional list of sequences (to run on a subset, e.g. the 15 videos used for SiamFC)
Results: results/<dataset>/siamdt_swin_tiny_sgd/<seq>.txt (one file per video, x,y,w,h per frame).
A video that already has a result file is skipped -> the run can be stopped and resumed.

Usage (from trackers/SiamDT):
  python run_siamdt_test.py --data D:/siamdt/data/Anti-UAV410 --ckp D:/siamdt/checkpoints/siamdt_swin_tiny_sgd.pth
  python run_siamdt_test.py ... --seqs new10_train_newfix 20190925_124612_1_6
"""
import argparse
import init_paths  # noqa: F401  (paths + mmcv GPU patch + module registration)
import libs.data as data
from trackers import SiamDTTracker

p = argparse.ArgumentParser()
p.add_argument('--data', required=True, help='folder that contains test/<seq>/IR_label.json')
p.add_argument('--ckp', required=True, help='siamdt_swin_tiny_sgd.pth from the authors')
p.add_argument('--cfg', default='configs/siamdt_swin_tiny_sgd.py')
p.add_argument('--seqs', nargs='*', default=['ALL'])
a = p.parse_args()

tracker = SiamDTTracker(a.cfg, a.ckp, data.BasicPairTransforms(train=False),
                        name_suffix=a.cfg[8:-3], visualize=False)
e = data.EvaluatorUAVtir(root_dir=a.data.rstrip('/\\') + '/', subset='test')
for s in a.seqs:
    e.run(tracker, selected_seq=s)
