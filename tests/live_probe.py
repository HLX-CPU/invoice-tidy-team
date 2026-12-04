"""对本机运行中的服务做一次真实 HTTP 冒烟验证（不是单元测试）。

用法：先启动服务，再运行 `python tests/live_probe.py`。
会写入一笔随机命名的「冒烟-xxxxxxxx」批次，用于验证真实 socket 链路。
"""
import io
import json
import os
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from pathlib import Path

import pymupdf as fitz
from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
BASE = os.environ.get('INVOICETIDY_URL', 'http://127.0.0.1:18765')
INVOICE_NO = '12345678901234567890'
AMOUNT = '31.72'

ACCESS = Path(os.environ.get('INVOICETIDY_ACCESS', ROOT / 'data/access.json'))
cfg = json.loads(ACCESS.read_text(encoding='utf-8'))


def call(path, body=None, token='team_token', content_type=None):
    headers = {'Authorization': 'Bearer ' + cfg[token]}
    if content_type:
        headers['Content-Type'] = content_type
    try:
        with urllib.request.urlopen(urllib.request.Request(BASE + path, data=body, headers=headers), timeout=120) as r:
            return r.read()
    except urllib.error.HTTPError as exc:
        raise RuntimeError(exc.read().decode('utf-8', errors='replace')) from exc


def invoice_pdf():
    doc = fitz.open()
    page = doc.new_page(width=600, height=400)
    page.insert_text((40, 60), INVOICE_NO + '\nTotal: ¥31.72', fontsize=14)
    data = doc.tobytes()
    doc.close()
    return data


def photo_jpeg():
    img = Image.new('RGB', (1200, 900), (214, 202, 188))
    draw = ImageDraw.Draw(img)
    for i in range(24):
        x, y = (i * 97) % 1200, (i * 61) % 900
        draw.rectangle([x, y, x + 130, y + 90], fill=((i * 31) % 256, (i * 57) % 256, (i * 83) % 256))
    buf = io.BytesIO()
    img.save(buf, 'JPEG', quality=88)
    return buf.getvalue()


assert json.loads(call('/health'))['ok']
assert '发票和实物'.encode() in call('/')

boundary = uuid.uuid4().hex
batch = '冒烟-' + uuid.uuid4().hex[:8]
parts = []
for key, val in {'person': '冒烟', 'batch': batch}.items():
    parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"\r\n\r\n{val}\r\n'.encode())
for key, name, mime, payload in [
    ('invoice', 'invoice.pdf', 'application/pdf', invoice_pdf()),
    ('photos', 'physical.jpg', 'image/jpeg', photo_jpeg()),
]:
    parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"; filename="{name}"\r\n'
                 f'Content-Type: {mime}\r\n\r\n'.encode() + payload + b'\r\n')
parts.append(f'--{boundary}--\r\n'.encode())

d = json.loads(call('/api/prepare', b''.join(parts), content_type='multipart/form-data; boundary=' + boundary))
assert d['fields']['amount'] == AMOUNT, d['fields']
assert d['fields']['invoice_no'] == INVOICE_NO, d['fields']

body = json.dumps({'id': d['id'], 'receipt': d['receipt'], 'amount': AMOUNT, 'invoice_no': INVOICE_NO}).encode()
r = json.loads(call('/api/submit', body, content_type='application/json'))
assert r['files'] == ['1-31.72/1-31.72.png', '1-31.72/1-31.72-实物.jpg'], r

z = call('/api/admin/export?batch=' + urllib.parse.quote(batch), token='admin_token')
with zipfile.ZipFile(io.BytesIO(z)) as f:
    assert len(f.namelist()) == 2, f.namelist()

print('HTTP health / homepage / upload / parse / submit / export: PASS')
print(json.dumps(r, ensure_ascii=False))
