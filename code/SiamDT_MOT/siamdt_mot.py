"""SiamDT adapted from one drone (SOT) to many drones (MOT). The network modules are the authors' own.

What is kept from the paper: Swin-Tiny + FPN, DS-RPN (x + correlation with a template), the versatile
R-CNN head shared by the two semantic branches, global search over the whole frame.
What changes:
  1. FS branch ("is it a drone at all?")  is trained on ALL drones in the frame -> detection
  2. MS branch ("is it MY drone?")        positives = the template's drone only, the other drones are
                                           negatives -> identity
  3. DS-RPN is modulated by the MEAN template of the drones -> one pass per frame, not one per drone.
     No template (no drone seen yet) -> plain features, i.e. a pure detector.
  4. Smaller anchors: the paper's smallest anchor is 32 px, a 9 px drone is ~14 px after resizing.
  5. Random initialisation (competition rule: train from scratch).
"""
import os
import sys

import torch
import torchvision

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
sys.path.insert(0, HERE)
import init_paths  # noqa: E402,F401
from mmcv import Config, ConfigDict  # noqa: E402
from mmdet.core import bbox2roi, build_assigner, build_sampler  # noqa: E402
from mmdet.models import build_detector  # noqa: E402

# mmcv's prebuilt RoIAlign has no kernel (forward OR backward) for this GPU; torchvision's has both
_ra = sys.modules['mmcv.ops.roi_align']


def _roi_align(self, input, rois):
    return torchvision.ops.roi_align(input, rois.type_as(input), self.output_size, self.spatial_scale,
                                     self.sampling_ratio, self.aligned)


_ra.RoIAlign.forward = _roi_align


def build(ckpt=None, anchor_scales=(3, 6)):
    cfg = Config.fromfile('configs/siamdt_swin_tiny_sgd.py')
    cfg.model.pretrained = None                      # from scratch
    cfg.model.rpn_head.anchor_generator.scales = list(anchor_scales)
    m = build_detector(cfg.model, train_cfg=None, test_cfg=None)
    m.init_weights(pretrained=None)
    m.rpn_similarity_learning.init_weights()
    m.rcnn_similarity_learning.init_weights()
    if ckpt:
        m.load_state_dict(torch.load(ckpt, map_location='cpu')['model'])
    m.assigner = build_assigner(m.train_cfg.rcnn.assigner)
    m.sampler = build_sampler(m.train_cfg.rcnn.sampler, context=m)
    return m


def feats(m, img, amp=True):
    with torch.cuda.amp.autocast(enabled=amp):
        f = m.extract_feat(img)
    return [t.float() for t in f]


def roi_feats(m, f, rois):
    e = m.roi_head.bbox_roi_extractor
    return e(f[:e.num_inputs], rois)


def modulate(m, x, templates):
    """DS-RPN input: x + corr(x, mean template)."""
    if templates is None or len(templates) == 0:
        return x
    c = next(m.rpn_similarity_learning([templates.mean(0, keepdim=True)], x))[0]
    return [a + b for a, b in zip(x, c)]


def losses(m, d, no_template_p=0.2):
    """One training step on a pair (template frame z, search frame x)."""
    bx, bz = d['bx'].cuda(), d['bz'].cuda()
    both = feats(m, torch.stack([d['z'], d['x']]).cuda())
    z, x = [t[:1] for t in both], [t[1:] for t in both]
    tz = roi_feats(m, z, bbox2roi([bz]))
    x = modulate(m, x, None if torch.rand(1).item() < no_template_p else tz)

    out = {}
    rpn = m.rpn_head(x)
    lr = m.rpn_head.loss(*rpn, [bx], [d['mx']])
    out['rpn_cls'], out['rpn_box'] = sum(lr['loss_rpn_cls']), sum(lr['loss_rpn_bbox'])
    with torch.no_grad():
        props = m.rpn_head.get_bboxes(*rpn, [d['mx']], m.train_cfg.rpn_proposal)[0]
    lab = bx.new_zeros(len(bx)).long()
    s = m.sampler.sample(m.assigner.assign(props, bx, None, lab), props, bx, lab)
    rois = bbox2roi([s.bboxes])
    fx = roi_feats(m, x, rois)
    head = m.roi_head.bbox_head
    labels, lw, bt, bw = head.get_targets([s], [bx], [lab], m.train_cfg.rcnn)

    # FS branch: every drone is a positive
    c, r = head(fx)
    lf = head.loss(c, r, rois, labels, lw, bt, bw)
    out['fs_cls'], out['fs_box'] = lf['loss_cls'], lf['loss_bbox']

    # MS branch: only the template's own drone is a positive; other drones become negatives
    npos = len(s.pos_inds)
    keep = torch.arange(len(rois), device=rois.device)[:npos + 64]
    ms = 0.
    for j, gi in enumerate(d['match'].tolist()):
        mine = s.pos_assigned_gt_inds == gi
        lj, bj = labels.clone(), bw.clone()
        lj[:npos][~mine] = 1                          # 1 = background (num_classes = 1)
        bj[:npos][~mine] = 0
        w = lw.clone()
        w[:npos][mine] = max(1., (len(keep) - int(mine.sum())) / 3. / max(1, int(mine.sum())))
        cj, rj = head(m.rcnn_similarity_learning(tz[j:j + 1], fx[keep]))
        l = head.loss(cj, rj, rois[keep], lj[keep], w[keep], bt[keep], bj[keep])
        ms = ms + l['loss_cls'] + l['loss_bbox']
    out['ms'] = ms / len(d['match'])
    return out


@torch.no_grad()
def detect(m, x_raw, meta, templates=None, score=0.05, nms=0.5, max_det=150):
    """FS branch on the whole frame -> boxes in ORIGINAL pixels, scores, and modulated features."""
    x = modulate(m, x_raw, templates)
    props = m.rpn_head.get_bboxes(*m.rpn_head(x), [meta], m.test_cfg.rpn)[0]
    rois = bbox2roi([props])
    head = m.roi_head.bbox_head
    c, r = head(roi_feats(m, x, rois))
    b, _ = head.get_bboxes(rois, c, r, meta['img_shape'], meta['scale_factor'], rescale=False,
                           cfg=ConfigDict(score_thr=score, nms=dict(type='nms', iou_threshold=nms),
                                    max_per_img=max_det))
    sf = torch.as_tensor(meta['scale_factor'], device=b.device)
    return b[:, :4] / sf, b[:, 4], b[:, :4], x


@torch.no_grad()
def match_scores(m, templates, x, boxes_scaled):
    """MS branch: [num_templates, num_boxes] probability that box i is the template's drone."""
    if len(boxes_scaled) == 0 or len(templates) == 0:
        return boxes_scaled.new_zeros(len(templates), len(boxes_scaled))
    f = roi_feats(m, x, bbox2roi([boxes_scaled]))
    head = m.roi_head.bbox_head
    return torch.stack([head(m.rcnn_similarity_learning(t[None], f))[0].softmax(-1)[:, 0] for t in templates])
