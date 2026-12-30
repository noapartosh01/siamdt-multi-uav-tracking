"""Make SiamDT run on GPUs that the prebuilt mmcv-full 1.4.0 Windows wheel was not compiled for
(e.g. RTX A4000 = sm_86 -> "CUDA error: no kernel image is available for execution on the device").

SiamDT needs only two compiled mmcv GPU ops (see configs/siamdt_swin_tiny_sgd.py):
  * nms        - RPN proposals and final detections
  * RoIAlign   - cropping each candidate box out of the feature map (avg pooling, aligned=True)
For CUDA tensors we compute them with torchvision (whose wheel does include sm_86 kernels);
CPU tensors and any variant torchvision does not cover still go to the original mmcv kernel.
check_patch() compares the two implementations on random data.

Usage: `import mmcv_gpu_patch` before building the model."""
import sys
import torch
import torchvision
import mmcv.ops  # noqa: F401  (loads the submodules)

# `mmcv.ops.nms` / `mmcv.ops.roi_align` are shadowed by functions of the same name -> use sys.modules
_nms_mod = sys.modules['mmcv.ops.nms']
_ra_mod = sys.modules['mmcv.ops.roi_align']

_orig = _nms_mod.ext_module


class _ExtProxy:
    def __getattr__(self, name):          # every other op -> unchanged
        return getattr(_orig, name)

    @staticmethod
    def nms(bboxes, scores, iou_threshold, offset=0):
        if bboxes.is_cuda and offset == 0:
            return torchvision.ops.nms(bboxes, scores, float(iou_threshold))
        if bboxes.is_cuda:                # offset=1 variant: exact mmcv kernel on CPU
            return _orig.nms(bboxes.cpu(), scores.cpu(), iou_threshold=iou_threshold,
                             offset=offset).to(bboxes.device)
        return _orig.nms(bboxes, scores, iou_threshold=iou_threshold, offset=offset)

    @staticmethod
    def roi_align_forward(input, rois, output, argmax_y, argmax_x, aligned_height, aligned_width,
                          spatial_scale, sampling_ratio, pool_mode, aligned):
        if input.is_cuda and pool_mode == 1:  # 1 = 'avg' in mmcv
            output.copy_(torchvision.ops.roi_align(
                input, rois, (aligned_height, aligned_width), spatial_scale,
                sampling_ratio, aligned))
            return
        dev = input.device
        out, ay, ax = output.cpu(), argmax_y.cpu(), argmax_x.cpu()
        _orig.roi_align_forward(input.cpu(), rois.cpu(), out, ay, ax,
                                aligned_height=aligned_height, aligned_width=aligned_width,
                                spatial_scale=spatial_scale, sampling_ratio=sampling_ratio,
                                pool_mode=pool_mode, aligned=aligned)
        output.copy_(out.to(dev)); argmax_y.copy_(ay.to(dev)); argmax_x.copy_(ax.to(dev))


_nms_mod.ext_module = _ExtProxy()
_ra_mod.ext_module = _nms_mod.ext_module


def check_patch(seed=0):
    """GPU (torchvision) vs. CPU (original mmcv kernel) on random inputs."""
    from mmcv.ops import nms, RoIAlign
    g = torch.Generator().manual_seed(seed)
    xy = torch.rand(3000, 2, generator=g) * 600
    wh = torch.rand(3000, 2, generator=g) * 60 + 2
    boxes, scores = torch.cat([xy, xy + wh], 1), torch.rand(3000, generator=g)
    for thr in (0.5, 0.7):
        _, k_cpu = nms(boxes, scores, thr)
        _, k_gpu = nms(boxes.cuda(), scores.cuda(), thr)
        print('nms thr=%.1f  kept %d vs %d  identical: %s' % (
            thr, len(k_cpu), len(k_gpu), torch.equal(k_cpu, k_gpu.cpu())))
    feat = torch.rand(1, 256, 64, 80, generator=g)
    rois = torch.cat([torch.zeros(500, 1), boxes[:500] / 2], 1)
    for scale in (1 / 4, 1 / 8):
        layer = RoIAlign(7, scale, 0)     # same settings as the SiamDT config
        a, b = layer(feat, rois), layer(feat.cuda(), rois.cuda()).cpu()
        print('RoIAlign scale=1/%d  max abs diff %.2e' % (round(1 / scale), (a - b).abs().max()))


if __name__ == '__main__':
    check_patch()
