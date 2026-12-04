"""团队发票收集入口。原件、账本与纯图片交付目录分离。"""
from __future__ import annotations
import hashlib
import io
import json
import logging
import os
from pathlib import Path
import re
import secrets
import shutil
import sqlite3
import sys
import uuid
import zipfile
from datetime import datetime
from decimal import Decimal, InvalidOperation

import pymupdf as fitz
from flask import Flask, request, jsonify, render_template, send_file, abort
from PIL import Image, ImageOps
from werkzeug.exceptions import HTTPException

ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT / 'app' / 'vendor'))
import invoice_kit as kit


class ClosingConnection(sqlite3.Connection):
    def __exit__(self, *args):
        try:
            return super().__exit__(*args)
        finally:
            self.close()


def create_app(root=ROOT):
    root = Path(root)
    data, archive = root / 'data', root / '归档'
    data.mkdir(parents=True, exist_ok=True)
    archive.mkdir(parents=True, exist_ok=True)
    cfgfile = data / 'access.json'
    if not cfgfile.exists():
        cfgfile.write_text(json.dumps({'team_token': secrets.token_urlsafe(24),
                                      'admin_token': secrets.token_urlsafe(32)}, indent=2), encoding='utf-8')
    cfg = json.loads(cfgfile.read_text(encoding='utf-8'))
    cfg['team_token'] = os.getenv('TEAM_TOKEN') or cfg['team_token']
    cfg['admin_token'] = os.getenv('ADMIN_TOKEN') or cfg['admin_token']
    app = Flask(__name__)
    app.config.update(MAX_CONTENT_LENGTH=60 * 1024 * 1024, MAX_FORM_PARTS=40, TOKENS=cfg)

    def db():
        con = sqlite3.connect(data / 'ledger.sqlite3', timeout=60, factory=ClosingConnection)
        con.row_factory = sqlite3.Row
        return con

    with db() as con:
        con.executescript('''
        PRAGMA journal_mode=WAL;
        CREATE TABLE IF NOT EXISTS submissions (
          id TEXT PRIMARY KEY, receipt TEXT NOT NULL, batch TEXT NOT NULL, person TEXT NOT NULL,
          status TEXT NOT NULL, fields TEXT NOT NULL, digest TEXT NOT NULL,
          invoice_no TEXT, amount TEXT, seq INTEGER, files TEXT, created TEXT NOT NULL);
        CREATE UNIQUE INDEX IF NOT EXISTS uniq_seq ON submissions(batch,seq) WHERE seq IS NOT NULL;
        CREATE UNIQUE INDEX IF NOT EXISTS uniq_digest ON submissions(batch,digest) WHERE status='done';
        CREATE UNIQUE INDEX IF NOT EXISTS uniq_invoice ON submissions(batch,invoice_no)
          WHERE status='done' AND invoice_no!='';
        ''')

    def authorize(admin=False):
        token = request.headers.get('Authorization', '').removeprefix('Bearer ')
        allowed = [cfg['admin_token']] if admin else [cfg['admin_token'], cfg['team_token']]
        if not any(secrets.compare_digest(token, t) for t in allowed):
            abort(401, '入口口令不正确')
        if request.headers.get('Sec-Fetch-Site') == 'cross-site':
            abort(403, '请从入口页面提交')

    def own(sid, receipt):
        with db() as con:
            row = con.execute('SELECT * FROM submissions WHERE id=?', (sid,)).fetchone()
        if not row or not secrets.compare_digest(row['receipt'], receipt or ''):
            abort(404, '提交记录不存在')
        return row

    def result(row):
        return {'id': row['id'], 'batch': row['batch'], 'person': row['person'],
                'status': row['status'], 'amount': row['amount'], 'seq': row['seq'],
                'files': json.loads(row['files'] or '[]')}

    @app.errorhandler(Exception)
    def error(exc):
        if isinstance(exc, HTTPException):
            return jsonify(error=exc.description), exc.code
        app.logger.exception('处理提交失败')
        return jsonify(error='处理失败，原件已保留；请重试或联系管理员查看日志'), 500

    @app.after_request
    def headers(resp):
        resp.headers['X-Content-Type-Options'] = 'nosniff'
        resp.headers['Cache-Control'] = 'no-store'
        resp.headers['Content-Security-Policy'] = "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' blob:; frame-ancestors 'none'"
        return resp

    @app.get('/')
    def home():
        return render_template('index.html')

    @app.get('/health')
    def health():
        return jsonify(ok=True)

    @app.post('/api/prepare')
    def prepare():
        authorize()
        person = request.form.get('person', '').strip()
        batch = request.form.get('batch', '').strip()
        if not person or len(person) > 40:
            abort(400, '请填写提交人（不超过40字）')
        if not re.fullmatch(r'[\w\u4e00-\u9fff-]{1,60}', batch) or batch.endswith(('.', ' ')):
            abort(400, '批次名称请用汉字、字母、数字、横线或下划线')
        invs = request.files.getlist('invoice')
        photos = request.files.getlist('photos')
        if len(invs) != 1 or not 1 <= len(photos) <= 12:
            abort(400, '每笔需一张发票文件和1至12张实物照片，多张发票请分笔提交')
        suffix = Path(invs[0].filename or '').suffix.lower()
        if suffix not in {'.pdf', '.png', '.jpg', '.jpeg', '.webp'}:
            abort(400, '发票支持 PDF、PNG、JPG、WebP')
        sid, receipt = uuid.uuid4().hex, secrets.token_urlsafe(24)
        folder = data / 'originals' / sid
        folder.mkdir(parents=True)
        src = folder / ('invoice' + suffix)
        invs[0].save(src)
        try:
            if suffix == '.pdf':
                with fitz.open(src) as doc:
                    if doc.needs_pass or not 1 <= len(doc) <= 10:
                        abort(400, '发票PDF需未加密，且为1至10页')
                    if any(p.rect.width > 2000 or p.rect.height > 2000 for p in doc):
                        abort(400, 'PDF页面尺寸过大')
                    txt = '\n'.join(p.get_text() for p in doc)
                    doc[0].get_pixmap(dpi=200).save(folder / 'preview.png')
            else:
                with Image.open(src) as im:
                    im.verify()
                with Image.open(src) as im:
                    ImageOps.exif_transpose(im).convert('RGB').save(folder / 'preview.png')
                txt = ''
            fields = kit._extract_fields_from_text(txt)
            if not fields.get('amount') or not fields.get('invoice_no'):
                text, err = kit._ocr_image_text(folder / 'preview.png')
                if text:
                    ocr = kit._extract_fields_from_text(text, is_ocr=True)
                    if not fields.get('amount') and ocr.get('amount'):
                        fields['confidence'] = ocr['confidence']
                    for k, v in ocr.items():
                        if not fields.get(k) and v:
                            fields[k] = v
                fields['ocr_note'] = err
            for i, photo in enumerate(photos):
                # 内容解码校验，不信任客户端后缀；保留原件并生成纠正方向的JPEG。
                raw = folder / f'photo-{i}.original'
                photo.save(raw)
                with Image.open(raw) as im:
                    im.verify()
                with Image.open(raw) as im:
                    ImageOps.exif_transpose(im).convert('RGB').save(folder / f'photo-{i}.jpg', quality=95)
        except HTTPException:
            raise
        except Exception as exc:
            app.logger.info('上传文件无效: %s', exc)
            abort(400, '文件无法读取，请检查PDF或照片是否完整')
        fields['photo_count'] = len(photos)
        fields['source'] = src.name
        with db() as con:
            con.execute('INSERT INTO submissions(id,receipt,batch,person,status,fields,digest,created) VALUES(?,?,?,?,?,?,?,?)',
                        (sid, receipt, batch, person, 'review', json.dumps(fields, ensure_ascii=False),
                         hashlib.sha256(src.read_bytes()).hexdigest(), datetime.now().isoformat()))
        return jsonify(id=sid, receipt=receipt, fields=fields)

    @app.get('/api/preview/<sid>')
    def preview(sid):
        authorize()
        own(sid, request.headers.get('X-Receipt'))
        return send_file(data / 'originals' / sid / 'preview.png', mimetype='image/png')

    @app.post('/api/submit')
    def submit():
        authorize()
        body = request.get_json() or {}
        row = own(body.get('id'), body.get('receipt'))
        if row['status'] == 'done':
            return jsonify(result(row))
        try:
            val = str(body.get('amount', ''))
            if not re.fullmatch(r'\d{1,9}(?:\.\d{1,2})?', val):
                raise ValueError()
            amount = format(Decimal(val).quantize(Decimal('.01')), '.2f')
            if Decimal(amount) <= 0:
                raise ValueError()
        except (InvalidOperation, ValueError):
            abort(400, '请核对价税合计，填写大于0且最多两位小数的金额')
        invno = str(body.get('invoice_no', '')).strip()
        if not re.fullmatch(r'\d{20}', invno):
            abort(400, '请核对并填写20位全电发票号码，以便跨成员查重')
        folder = data / 'originals' / row['id']
        fields = json.loads(row['fields'])
        target = archive / row['batch']
        # 持有数据库写锁直至图片目录原子提交，避免多队员同时提交撞号。
        con = db()
        staging = data / 'staging' / row['id']
        try:
            con.execute('BEGIN IMMEDIATE')
            latest = con.execute('SELECT * FROM submissions WHERE id=?', (row['id'],)).fetchone()
            if latest['status'] == 'done':
                return jsonify(result(latest))
            duplicate = con.execute("SELECT id FROM submissions WHERE batch=? AND status='done' AND (digest=? OR invoice_no=?)",
                                    (row['batch'], row['digest'], invno)).fetchone()
            if duplicate:
                abort(409, '本批次已收录该发票，未分配新序号；原件保留')
            seq = con.execute('SELECT COALESCE(MAX(seq),0)+1 FROM submissions WHERE batch=?', (row['batch'],)).fetchone()[0]
            # 文件系统也扫描，保护手工放入与中断后留下的目录。
            for p in target.rglob('*') if target.exists() else []:
                m = kit.STD_NAME_RE.match(p.stem)
                if m:
                    seq = max(seq, int(m['seq']) + 1)
            prefix = f'{seq}-{amount}'
            staging.mkdir(parents=True, exist_ok=True)
            src = folder / fields['source']
            names = []
            if src.suffix == '.pdf':
                with fitz.open(src) as doc:
                    for i, page in enumerate(doc):
                        name = f'{prefix}.png' if len(doc) == 1 else f'{prefix}-{i+1:02}.png'
                        page.get_pixmap(dpi=250).save(staging / name)
                        names.append(name)
            else:
                name = prefix + '.png'
                shutil.copy2(folder / 'preview.png', staging / name)
                names.append(name)
            for i in range(fields['photo_count']):
                name = prefix + ('-实物.jpg' if i == 0 else f'-实物-{i+1}.jpg')
                shutil.copy2(folder / f'photo-{i}.jpg', staging / name)
                names.append(name)
            target.mkdir(parents=True, exist_ok=True)
            # 每笔一个纯图片文件夹，目录rename保证不会暴露半套交付物。
            dest = target / prefix
            if dest.exists():
                abort(409, '归档目录已存在，请联系管理员核对')
            staging.rename(dest)
            con.execute("UPDATE submissions SET status='done', invoice_no=?,amount=?,seq=?,files=? WHERE id=?",
                        (invno, amount, seq, json.dumps([prefix + '/' + n for n in names], ensure_ascii=False), row['id']))
            con.commit()
            return jsonify(result(own(row['id'], body['receipt'])))
        finally:
            con.close()

    @app.get('/api/admin/batches')
    def batches():
        authorize(True)
        with db() as con:
            rows = con.execute("SELECT batch,person,seq,amount,created FROM submissions WHERE status='done' ORDER BY batch,seq").fetchall()
        groups = {}
        for row in rows:
            b = groups.setdefault(row['batch'], {'batch': row['batch'], 'count': 0, 'total': Decimal('0'), 'entries': []})
            b['count'] += 1
            b['total'] += Decimal(row['amount'])
            b['entries'].append(dict(row))
        return jsonify(batches=[{**b, 'total': format(b['total'], '.2f')} for b in groups.values()])

    @app.get('/api/admin/export')
    def export():
        authorize(True)
        batch = request.args.get('batch', '')
        with db() as con:
            rows = con.execute("SELECT files FROM submissions WHERE batch=? AND status='done' ORDER BY seq", (batch,)).fetchall()
        if not rows:
            abort(404, '批次暂无已归档发票')
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
            for row in rows:
                for name in json.loads(row['files']):
                    z.write(archive / batch / name, batch + '/' + Path(name).name)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=batch + '.zip', mimetype='application/zip')

    return app


if __name__ == '__main__':
    from waitress import serve
    logging.basicConfig(filename=ROOT / 'data' / 'server.log', level=logging.INFO, encoding='utf-8')
    serve(create_app(), host=os.getenv('HOST', '127.0.0.1'), port=int(os.getenv('PORT', '18765')),
          threads=6, max_request_body_size=60 * 1024 * 1024)
