"""Download a public Google Drive file, passing the 'large file / virus scan' confirmation page.
gdown fails on these files ("Too many users"), but the confirmation form on
drive.usercontent.google.com still works.  Usage: python gdrive_dl.py <file_id> <out_dir>"""
import os, re, sys, urllib.parse, urllib.request

fid, out_dir = sys.argv[1], sys.argv[2]
base = 'https://drive.usercontent.google.com/download'
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor())
resp = opener.open(f'{base}?id={fid}&export=download')
if 'text/html' in resp.headers.get('Content-Type', ''):
    html = resp.read().decode('utf8', 'replace')
    fields = dict(re.findall(r'name="([^"]+)" value="([^"]*)"', html))
    if 'confirm' not in fields:
        sys.exit('no confirm form:\n' + re.sub(r'<[^>]+>', ' ', html)[:800])
    resp = opener.open(base + '?' + urllib.parse.urlencode(fields))
    if 'text/html' in resp.headers.get('Content-Type', ''):  # e.g. "Quota exceeded"
        title = re.search(r'<title>(.*?)</title>', resp.read().decode('utf8', 'replace'))
        sys.exit('FAILED %s: %s' % (fid, title.group(1) if title else 'html page instead of file'))
cd = resp.headers.get('Content-Disposition', '')
m = re.search(r"filename\*=UTF-8''([^;]+)", cd) or re.search(r'filename="([^"]+)"', cd)
name = urllib.parse.unquote(m.group(1)) if m else fid
total = int(resp.headers.get('Content-Length', 0))
path, done, step = os.path.join(out_dir, name), 0, 0
with open(path, 'wb') as f:
    while chunk := resp.read(1 << 22):
        f.write(chunk)
        done += len(chunk)
        if done >> 29 > step:  # progress line every 512MB
            step = done >> 29
            print(f'{name}: {done / 2**30:.1f} / {total / 2**30:.1f} GB', flush=True)
print(f'OK {path} {done / 2**20:.0f} MB')
