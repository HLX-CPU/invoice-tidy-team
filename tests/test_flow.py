import concurrent.futures
import io
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import pymupdf as fitz
from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'app'))
import server

ROOT = Path(__file__).resolve().parents[1]
INVOICE_NO = '12345678901234567890'
AMOUNT = '31.72'


def make_photo(w=1200, h=900):
    """生成一张合成实物照，测试不依赖任何真实票据。"""
    img = Image.new('RGB', (w, h), (214, 202, 188))
    draw = ImageDraw.Draw(img)
    for i in range(24):
        x, y = (i * 97) % w, (i * 61) % h
        draw.rectangle([x, y, x + 130, y + 90], fill=((i * 31) % 256, (i * 57) % 256, (i * 83) % 256))
    buf = io.BytesIO()
    img.save(buf, 'JPEG', quality=88)
    return buf.getvalue()


class Flow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        (ROOT / 'data').mkdir(parents=True, exist_ok=True)
        cls.tmp = tempfile.TemporaryDirectory(dir=ROOT / 'data', prefix='verification-')
        cls.app = server.create_app(cls.tmp.name)
        cls.headers = {'Authorization': 'Bearer ' + cls.app.config['TOKENS']['team_token']}
        cls.admin = {'Authorization': 'Bearer ' + cls.app.config['TOKENS']['admin_token']}
        cls.photo = make_photo()

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def prepare(self, batch, number=INVOICE_NO, pages=1, photo_count=1, raw=None):
        if raw is None:
            doc = fitz.open()
            for _ in range(pages):
                p = doc.new_page(width=600, height=400)
                p.insert_text((40, 60), number + '\nTotal: ¥31.72', fontsize=14)
            raw = doc.tobytes()
            doc.close()
        with self.app.test_client() as c, patch.object(server.kit, '_ocr_image_text', return_value=('', 'test-no-ocr')):
            r = c.post('/api/prepare', headers=self.headers, data={
                'person': '测试队员', 'batch': batch, 'invoice': (io.BytesIO(raw), 'invoice.pdf'),
                'photos': [(io.BytesIO(self.photo), '实物.jpg') for _ in range(photo_count)]})
        self.assertEqual(r.status_code, 200, r.json)
        return r.json

    def submit(self, d, amount=AMOUNT, number=INVOICE_NO):
        with self.app.test_client() as c:
            return c.post('/api/submit', headers=self.headers, json={
                'id': d['id'], 'receipt': d['receipt'], 'amount': amount, 'invoice_no': number})

    def test_pdf_multipage_multiphoto_zip_idempotence(self):
        d = self.prepare('多页验收', pages=2, photo_count=2)
        self.assertEqual(d['fields']['amount'], AMOUNT)
        self.assertEqual(d['fields']['invoice_no'], INVOICE_NO)
        r = self.submit(d)
        self.assertEqual(r.status_code, 200, r.json)
        self.assertEqual(r.json['files'], ['1-31.72/1-31.72-01.png', '1-31.72/1-31.72-02.png',
                                         '1-31.72/1-31.72-实物.jpg', '1-31.72/1-31.72-实物-2.jpg'])
        self.assertEqual(self.submit(d).json, r.json)
        with Image.open(Path(self.tmp.name) / '归档/多页验收/1-31.72/1-31.72-01.png') as im:
            self.assertGreater(im.width, 2000)
            self.assertAlmostEqual(im.info['dpi'][0], 250, delta=1)
        dup = self.prepare('多页验收', pages=1)
        self.assertEqual(self.submit(dup).status_code, 409)
        with self.app.test_client() as c:
            self.assertEqual(c.get('/api/admin/batches', headers=self.headers).status_code, 401)
            batches = c.get('/api/admin/batches', headers=self.admin).json['batches']
            b = next(b for b in batches if b['batch'] == '多页验收')
            self.assertEqual((b['count'], b['total']), (1, '31.72'))
            z = c.get('/api/admin/export?batch=多页验收', headers=self.admin)
            with zipfile.ZipFile(io.BytesIO(z.data)) as f:
                self.assertEqual(len(f.namelist()), 4)
                self.assertTrue(all(n.endswith(('.png', '.jpg')) for n in f.namelist()))

    def test_concurrent_numbering_and_restart(self):
        ds = [self.prepare('并发验收', number=str(12345678901234567890 + i)) for i in range(4)]
        def send(pair):
            i, d = pair
            r = self.submit(d, amount='18.00', number=str(12345678901234567890 + i))
            self.assertEqual(r.status_code, 200, r.json)
            return r.json['seq']
        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
            seqs = list(pool.map(send, enumerate(ds)))
        self.assertEqual(sorted(seqs), [1, 2, 3, 4])
        self.assertTrue((Path(self.tmp.name) / '归档/并发验收/4-18.00/4-18.00.png').is_file())
        restarted = server.create_app(self.tmp.name)
        with restarted.test_client() as c:
            self.assertEqual(c.get('/api/admin/batches', headers=self.admin).status_code, 200)

    def test_invalid_auth_files_amount_receipt(self):
        with self.app.test_client() as c:
            self.assertEqual(c.post('/api/prepare').status_code, 401)
        d = self.prepare('校验验收')
        self.assertEqual(self.submit(d, amount='NaN').status_code, 400)
        self.assertEqual(self.submit(d, number='123').status_code, 400)
        bad = dict(d, receipt='wrong')
        self.assertEqual(self.submit(bad).status_code, 404)
        with self.app.test_client() as c:
            r = c.post('/api/prepare', headers=self.headers, data={'person': '张三', 'batch': '../escape'})
            self.assertEqual(r.status_code, 400)
        with self.app.test_client() as c:
            r = c.post('/api/prepare', headers=self.headers, data={'person': '张三', 'batch': '坏文件',
                     'invoice': (io.BytesIO(b'not a pdf'), 'x.pdf'),
                     'photos': (io.BytesIO(self.photo), 'x.jpg')})
            self.assertEqual(r.status_code, 400)


if __name__ == '__main__':
    unittest.main(verbosity=2)
