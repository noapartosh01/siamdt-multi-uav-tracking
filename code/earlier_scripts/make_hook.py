"""Opening "hook" video for the Anti-UAV410 presentation.

Shows 4 trackers on the same Anti-UAV410 test video (new10_train_newfix): a ~11x9 pixel drone
in thermal IR over mountains. Every tracker loses it within the first second; only SiamDT
(the paper's method) finds it again and holds it for 96% of the video.

  * DropTrack, MixFormerV2, AiATrack, SiamDT - official result files released by the paper's authors
    (README step 5, folder Trained_with_antiuav410 = all re-trained on Anti-UAV410).
    The three baselines are among the strongest in the paper's comparison (SA on the 120 test
    videos: DropTrack 0.601, MixFormerV2 0.596, AiATrack 0.595; SiamDT 0.682).
  * white box     - ground truth (annos/test/<seq>.txt)

Usage:
  python make_hook.py <frames_dir> <official_results_dir> <out.mp4>
"""
import glob, json, os, sys
import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFont

FRAMES, OFFICIAL, OUT = sys.argv[1:4]
SEQ = 'new10_train_newfix'
HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.join(HERE, 'Anti-UAV410')

TRACKERS = [  # (label, sub-label, result file, box colour BGR)
    ('DropTrack', 'CVPR 2023', os.path.join(OFFICIAL, 'DropTrack/ostrack/vitb_384_mae_ce_32x4_got10k_ep100', SEQ + '.txt'), (255, 160, 0)),
    ('MixFormerV2', 'NeurIPS 2023', os.path.join(OFFICIAL, 'MixFormerV2/mixformer2_vit_online/288_depth8_score', SEQ + '.txt'), (255, 0, 200)),
    ('AiATrack', 'ECCV 2022', os.path.join(OFFICIAL, 'AiATrack/baseline', SEQ + '.txt'), (0, 165, 255)),
    ('SiamDT', 'this paper', os.path.join(OFFICIAL, 'SiamDT', SEQ + '.txt'), (0, 230, 255)),
]
ON_IOU = 0.2                       # "on target" = IoU with ground truth >= 0.2
W, H = 1920, 1080
TOP = 148                          # y of the first panel row (title + legend above it)
PW, PH = 480, 384                  # one panel (frames are 640x512 -> scale 0.75)
SC = PW / 640.0
ZOOM_SRC = (120, 96)               # crop around the drone shown in the zoom row (x4)
FPS = 25
SLOW_END = 130                     # frames 0..130 at half speed, the rest fast-forward
FAST_STEP = 10

FONT = 'C:/Windows/Fonts/segoeui.ttf'
FONTB = 'C:/Windows/Fonts/segoeuib.ttf'
f = lambda size, bold=False: ImageFont.truetype(FONTB if bold else FONT, size)


def load(p):
    txt = open(p).read()
    try:
        return json.loads(txt)['res']
    except Exception:
        return [[float(v) for v in l.replace(',', ' ').split()] for l in txt.strip().splitlines()]


def iou(a, b):
    if len(a) != 4 or sum(b) == 0:
        return 0.0
    ow = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]); oh = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if ow <= 0 or oh <= 0:
        return 0.0
    return ow * oh / (a[2] * a[3] + b[2] * b[3] - ow * oh)


imgs = sorted(glob.glob(os.path.join(FRAMES, '*.jpg')))
gt = [[float(v) for v in l.split(',')] for l in open(os.path.join(REPO, 'annos/test', SEQ + '.txt')) if l.strip()]
preds = [load(t[2]) for t in TRACKERS]
N = len(imgs)
assert N == len(gt) and all(len(p) == N for p in preds), (N, len(gt), [len(p) for p in preds])
on = np.array([[iou(p[i], gt[i]) >= ON_IOU for i in range(N)] for p in preds])
# SA score exactly as in Evaluation_for_SA.py (this video has no "target not visible" frames)
SA = [float(np.mean([iou(p[i], gt[i]) for i in range(N)])) for p in preds]
for t, o, s in zip(TRACKERS, on, SA):
    print('%-12s on target %.0f%% of frames   SA %.4f' % (t[0], 100 * o.mean(), s))


def rect(img, r, color, s=1.0, off=(0, 0), pad=2, th=2):
    x, y, w, h = [(v - o) * s for v, o in zip(r, (off[0], off[1], 0, 0))]
    cv2.rectangle(img, (int(x) - pad, int(y) - pad), (int(x + w) + pad, int(y + h) + pad), color, th, cv2.LINE_AA)


def draw_caption(im, text, highlight=None):
    """Big on-screen hint telling the viewer what to look at. highlight = panel index to frame in yellow."""
    d = ImageDraw.Draw(im, 'RGBA')
    if highlight is not None:
        x0 = highlight * PW
        d.rectangle((x0 + 4, TOP - 34, x0 + PW - 5, TOP + 2 * PH + 4), outline=(255, 220, 90, 255), width=7)
    fnt = f(40, True)
    tw = d.textlength(text, font=fnt)
    cy = TOP + PH - 4                      # on the border between the full-view row and the zoom row
    d.rounded_rectangle((W / 2 - tw / 2 - 28, cy - 36, W / 2 + tw / 2 + 28, cy + 36), 14, fill=(0, 0, 0, 215),
                        outline=(255, 220, 90, 255), width=3)
    d.text((W / 2, cy), text, font=fnt, fill=(255, 220, 90), anchor='mm')


def render(i, speed_txt, overlay=None, caption=None, highlight=None):
    frame = cv2.imread(imgs[i])
    g = gt[i]
    canvas = np.full((H, W, 3), 18, np.uint8)
    top, zy = TOP, TOP + PH + 8
    cx, cy = g[0] + g[2] / 2, g[1] + g[3] / 2
    zx0 = int(np.clip(cx - ZOOM_SRC[0] / 2, 0, 640 - ZOOM_SRC[0])); zy0 = int(np.clip(cy - ZOOM_SRC[1] / 2, 0, 512 - ZOOM_SRC[1]))
    zs = PW / ZOOM_SRC[0]
    for k, (name, sub, _, col) in enumerate(TRACKERS):
        x0 = k * PW
        p = preds[k][i]
        # full view
        full = cv2.resize(frame, (PW, PH), interpolation=cv2.INTER_AREA)
        rect(full, g, (255, 255, 255), SC, th=1)
        if len(p) == 4:
            rect(full, p, col, SC, th=2)
        cv2.rectangle(full, (int(zx0 * SC), int(zy0 * SC)), (int((zx0 + ZOOM_SRC[0]) * SC), int((zy0 + ZOOM_SRC[1]) * SC)), (120, 120, 120), 1)
        canvas[top:top + PH, x0:x0 + PW] = full
        # zoom view (x4 around the true drone position)
        crop = frame[zy0:zy0 + ZOOM_SRC[1], zx0:zx0 + ZOOM_SRC[0]]
        zoom = cv2.resize(crop, (PW, PH), interpolation=cv2.INTER_CUBIC)
        rect(zoom, g, (255, 255, 255), zs, (zx0, zy0), pad=3, th=1)
        if len(p) == 4:
            rect(zoom, p, col, zs, (zx0, zy0), pad=3, th=3)
        canvas[zy:zy + PH, x0:x0 + PW] = zoom
        # status border
        ok = on[k, i]
        cv2.rectangle(canvas, (x0 + 1, top - 38), (x0 + PW - 2, zy + PH - 1), (60, 200, 60) if ok else (50, 50, 230), 3)
    # ribbon (timeline so far)
    rb_y, rb_h, rb_x0, rb_x1 = zy + PH + 16, 16, 250, W - 40
    for k in range(len(TRACKERS)):
        y = rb_y + k * (rb_h + 6)
        cv2.rectangle(canvas, (rb_x0, y), (rb_x1, y + rb_h), (45, 45, 45), -1)
        xs = rb_x0 + (np.arange(i + 1) / (N - 1)) * (rb_x1 - rb_x0)
        for j in range(i + 1):
            c = (60, 190, 60) if on[k, j] else (50, 50, 210)
            cv2.line(canvas, (int(xs[j]), y), (int(xs[j]), y + rb_h - 1), c, 2)
    px = int(rb_x0 + i / (N - 1) * (rb_x1 - rb_x0))
    cv2.line(canvas, (px, rb_y - 6), (px, rb_y + 4 * (rb_h + 6)), (255, 255, 255), 2)

    # ---- text (PIL for nicer fonts) ----
    im = Image.fromarray(cv2.cvtColor(canvas, cv2.COLOR_BGR2RGB)); d = ImageDraw.Draw(im)
    d.text((24, 14), 'A drone the size of 11 × 9 pixels.  Thermal camera, mountain background.', font=f(38, True), fill=(255, 255, 255))
    d.text((24, 64), 'white box = where the drone really is          green frame = tracker is on the drone          red frame = lost',
           font=f(24), fill=(200, 200, 200))
    d.text((W - 24, 20), speed_txt, font=f(30, True), fill=(255, 220, 90), anchor='ra')
    for k, (name, sub, _, col) in enumerate(TRACKERS):
        x0 = k * PW
        rgb = (col[2], col[1], col[0])
        d.text((x0 + 12, top - 34), name, font=f(26, True), fill=rgb)
        d.text((x0 + 14 + d.textlength(name, font=f(26, True)), top - 28), '  ' + sub, font=f(20), fill=(190, 190, 190))
        ok = on[k, i]
        d.text((x0 + PW - 12, top - 34), 'ON TARGET' if ok else 'LOST', font=f(24, True),
               fill=(110, 230, 110) if ok else (255, 90, 90), anchor='ra')
        d.text((x0 + 10, zy + 6), 'zoom ×4', font=f(18), fill=(220, 220, 220))
        d.text((24, rb_y + k * 22 - 5), name, font=f(18, True), fill=rgb)
    d.text((24, H - 34), 'Anti-UAV410 (TPAMI 2023) test video "%s"   frame %d / %d   ·   official tracking results released by the authors, all trackers re-trained on Anti-UAV410'
           % (SEQ, i + 1, N), font=f(19), fill=(150, 150, 150))
    if caption:
        draw_caption(im, caption, highlight)
    if overlay:
        overlay(im, d)
    return cv2.cvtColor(np.array(im), cv2.COLOR_RGB2BGR)


def end_card(im, d):
    dark = Image.new('RGBA', im.size, (0, 0, 0, 170)); im.paste(Image.alpha_composite(im.convert('RGBA'), dark).convert('RGB'))
    d = ImageDraw.Draw(im)
    d.text((W // 2, 360), 'Every tracker lost the drone in under 1 second.', font=f(54, True), fill=(255, 255, 255), anchor='mm')
    d.text((W // 2, 450), 'Only SiamDT found it again — and held it for %.0f%% of the video.' % (100 * on[3].mean()),
           font=f(54, True), fill=(0x5f, 0xe6, 0xff), anchor='mm')
    d.text((W // 2, 600), 'How?', font=f(110, True), fill=(255, 220, 90), anchor='mm')
    scores = '     '.join('%s %.2f' % (t[0], SA[k]) for k, t in enumerate(TRACKERS))
    d.text((W // 2, 760), 'SA score on this video:     ' + scores, font=f(30), fill=(200, 200, 200), anchor='mm')


def intro_card(im, d):
    g = gt[0]
    zx0 = int(np.clip(g[0] + g[2] / 2 - ZOOM_SRC[0] / 2, 0, 640 - ZOOM_SRC[0])); zy0 = int(np.clip(g[1] + g[3] / 2 - ZOOM_SRC[1] / 2, 0, 512 - ZOOM_SRC[1]))
    zs = PW / ZOOM_SRC[0]
    cx = (g[0] + g[2] / 2 - zx0) * zs; cy = (g[1] + g[3] / 2 - zy0) * zs + TOP + PH + 8
    for k in range(4):
        d.ellipse((k * PW + cx - 60, cy - 60, k * PW + cx + 60, cy + 60), outline=(255, 220, 90), width=4)
    d.text((W // 2, TOP + PH + 8 + PH - 40), 'this is the drone', font=f(34, True), fill=(255, 220, 90), anchor='mm')


# ---- key moments, computed from the data (not hard-coded) ----
DT = len(TRACKERS) - 1                                         # SiamDT panel index
ALL_LOST = int(np.argmax(~on.any(axis=0)))                     # first frame where nobody is on the drone
DT_BACK = ALL_LOST + int(np.argmax(on[DT, ALL_LOST:]))         # SiamDT re-acquires
DT_LOST2 = DT_BACK + int(np.argmax(~on[DT, DT_BACK:]))
# the long loss: first off-segment of SiamDT after DT_BACK that lasts >= 10 frames
j = DT_BACK
while j < N:
    if not on[DT, j]:
        k = j
        while k < N and not on[DT, k]:
            k += 1
        if k - j >= 10:
            DT_LOST2, DT_BACK2 = j, k
            break
        j = k
    j += 1
others_never_back = not on[:DT, ALL_LOST:].any()
print('all lost @%d, SiamDT back @%d, lost again %d-%d, back @%d, others never back: %s'
      % (ALL_LOST, DT_BACK, DT_LOST2, DT_BACK2 - 1, DT_BACK2, others_never_back))
assert others_never_back and DT_BACK2 <= SLOW_END


def caption_for(i):
    if i < ALL_LOST:
        return 'Watch the coloured box: does it stay on the drone?', None
    if i < DT_BACK:
        return 'All 4 trackers lost the drone!', None
    if i < DT_LOST2:
        return 'Only SiamDT finds it again', DT
    if i < DT_BACK2:
        return 'SiamDT loses it again...', DT
    return '...and finds it again', DT


tmp = OUT[:-4] + '_mp4v.mp4'
vw = cv2.VideoWriter(tmp, cv2.VideoWriter_fourcc(*'mp4v'), FPS, (W, H))
intro = render(0, 'start', intro_card)
for _ in range(int(2.5 * FPS)):
    vw.write(intro)
# slow part: split into caption segments; every caption stays on screen >= MIN_CAPTION_SEC
# (each frame is shown 'reps' times: 2 = x0.5, 4 = x0.25, many = practically a freeze)
MIN_CAPTION_SEC = 3.0
segs = []
for i in range(0, SLOW_END + 1):
    c = caption_for(i)
    if segs and segs[-1][0] == c:
        segs[-1][1].append(i)
    else:
        segs.append((c, [i]))
for (cap, hl), frames in segs:
    reps = max(2, int(np.ceil(MIN_CAPTION_SEC * FPS / len(frames))))
    speed = 'paused' if reps >= 10 else 'slow motion ×%g' % (1.0 / reps if reps in (2, 4, 5, 8) else round(1.0 / reps, 2))
    print('%-55s frames %4d-%-4d  x%d  -> %.1f s' % (cap, frames[0], frames[-1], reps, reps * len(frames) / FPS))
    for i in frames:
        fr = render(i, speed, caption=cap, highlight=hl)
        for _ in range(reps):
            vw.write(fr)
for i in range(SLOW_END + 1, N, FAST_STEP):            # fast forward
    vw.write(render(i, 'fast forward ×%d' % FAST_STEP, caption='The other three never find it again', highlight=DT))
last = render(N - 1, 'fast forward ×%d' % FAST_STEP)
for _ in range(int(0.7 * FPS)):
    vw.write(last)
end = render(N - 1, '', end_card)
for _ in range(int(5.0 * FPS)):
    vw.write(end)
vw.release()

# re-encode to H.264 so it plays inside PowerPoint
try:
    import imageio_ffmpeg, subprocess
    subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), '-y', '-loglevel', 'error', '-i', tmp, '-c:v', 'libx264',
                    '-pix_fmt', 'yuv420p', '-crf', '20', '-movflags', '+faststart', OUT], check=True)
    os.remove(tmp)
except Exception as e:
    print('H.264 re-encode skipped (%s); keeping mp4v file' % e)
    os.replace(tmp, OUT)
print('wrote', OUT, '%.1f MB' % (os.path.getsize(OUT) / 1e6))
