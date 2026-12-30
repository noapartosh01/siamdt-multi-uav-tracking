"""Copy the model weights (without optimizer, float16, ~125 MB) from the run folder to the permanent F: drive.
The lab machine is wiped at night; F: is a network drive that is kept.
  python backup_weights.py <run dir> <backup dir> [--watch]   (--watch: after every new checkpoint, until the run ends)
"""
import json
import os
import shutil
import sys
import time

import torch

run, dst = os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])
os.makedirs(dst, exist_ok=True)
out, done = os.path.join(dst, 'siamdt_mot_fp16.pth'), None
t_end = time.time() + 3 * 3600


def once():
    global done
    src = os.path.join(run, 'last.pth')
    if not os.path.exists(src) or os.path.getmtime(src) == done or time.time() - os.path.getmtime(src) < 20:
        return None
    stamp = os.path.getmtime(src)
    c = torch.load(src, map_location='cpu')
    w = {k: (v.half() if v.is_floating_point() else v) for k, v in c['model'].items()}
    tmp = os.path.join(run, 'fp16.tmp')                       # build on C:, then copy
    torch.save(dict(model=w, it=c['it']), tmp)
    free = shutil.disk_usage(dst).free + (os.path.getsize(out) if os.path.exists(out) else 0)
    if free < os.path.getsize(tmp) + 5 * 2 ** 20:
        print('NOT SAVED: only %.0f MB free on the backup drive' % (free / 2 ** 20), flush=True)
        return None
    if os.path.exists(out):
        os.remove(out)                                       # no room for two copies; C: still has it
    shutil.copyfile(tmp, out)
    ok = torch.load(out, map_location='cpu')['it'] == c['it'] and os.path.getsize(out) == os.path.getsize(tmp)
    for f in ('log.csv', 'val.csv', 'split.json'):
        shutil.copyfile(os.path.join(run, f), os.path.join(dst, f))
    json.dump(dict(it=c['it'], saved=time.strftime('%d/%m/%Y %H:%M'), verified=bool(ok)), open(os.path.join(dst, 'info.json'), 'w'))
    done = stamp
    print('saved it %d  %.0f MB  verified %s  %s' % (c['it'], os.path.getsize(out) / 2 ** 20, ok, time.strftime('%H:%M')), flush=True)
    return c['it']


while True:
    try:
        it = once()
    except Exception as e:                                   # e.g. checkpoint is being written right now
        print('retry:', repr(e)[:150], flush=True)
        it = None
    if '--watch' not in sys.argv or it == 16000 or time.time() > t_end:
        break
    time.sleep(20)
