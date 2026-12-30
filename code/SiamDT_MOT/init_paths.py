import sys
sys.path.insert(0, 'libs/swintransformer')

# seminar fix: the prebuilt Windows mmcv-full 1.4.0 has no kernels for the lab GPU (RTX A4000, sm_86);
# nms / RoIAlign on CUDA tensors are computed with torchvision instead (see mmcv_gpu_patch.py)
import mmcv_gpu_patch  # noqa: F401

# register modules
from trackers import *
from datasets import *
