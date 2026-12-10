import hashlib
import tempfile
import threading
import unittest
from pathlib import Path
from openpyxl import Workbook
from extractor import extract
from app import generate

class ExtractionTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.src = self.root / '原始数据'
        self.dst = self.root / '恢复目录'
        self.src.mkdir()
        self.dst.mkdir()
        (self.src / 'Real').mkdir()
        (self.src / 'Real' / '001.wav').write_bytes(b'real-data')
        (self.src / 'Fake').mkdir()
        (self.src / 'Fake' / '002.wav').write_bytes(b'fake-data')
        self.xlsx = self.root / 'manifest.xlsx'
        self.cancel = threading.Event()
        generate(str(self.src), str(self.xlsx), self.cancel, lambda _: None)
    def tearDown(self):
        self.tmp.cleanup()
    def run_extract(self, alt=''):
        return extract(str(self.xlsx), str(self.dst), str(alt), self.cancel, lambda _: None)
    def test_roundtrip_and_repeat(self):
        r = self.run_extract()
        self.assertEqual(r['counts']['提取成功'], 2)
        for p in self.src.rglob('*.wav'):
            self.assertEqual((self.dst / p.relative_to(self.src)).read_bytes(), p.read_bytes())
        self.assertEqual(self.run_extract()['counts']['已存在且一致'], 2)
    def test_conflict(self):
        (self.dst/'Real').mkdir()
        p = self.dst/'Real'/'001.wav'
        p.write_bytes(b'conflict')
        self.assertEqual(self.run_extract()['counts']['失败'], 1)
        self.assertEqual(p.read_bytes(), b'conflict')
    def test_modified_source(self):
        (self.src/'Real'/'001.wav').write_bytes(b'bad!-data')
        self.assertEqual(self.run_extract()['counts']['失败'], 1)
        self.assertFalse((self.dst/'Real'/'001.wav').exists())
        self.assertFalse(list(self.dst.rglob('*.part')))
    def test_relocated_source(self):
        alt = self.root/'归档数据'
        self.src.rename(alt)
        self.assertEqual(self.run_extract(alt)['counts']['提取成功'], 2)
    def test_traversal_rejected(self):
        wb = Workbook()
        ws = wb.active
        ws.title = '提交明细'
        ws.append(['提交相对路径','MD5','字节数','源数据完整路径'])
        p=self.src/'Real'/'001.wav'
        ws.append(['../bad.wav',hashlib.md5(p.read_bytes()).hexdigest(),p.stat().st_size,str(p)])
        wb.save(self.xlsx)
        wb.close()
        with self.assertRaises(ValueError):
            self.run_extract()
        self.assertFalse((self.root/'bad.wav').exists())

if __name__ == '__main__':
    unittest.main()
