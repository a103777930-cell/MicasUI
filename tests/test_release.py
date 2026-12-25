"""Offline checks for the checked-in release. No browser or external service required."""
import base64
import io
from pathlib import Path
import re
import sys
import unittest
from zipfile import ZipFile

from lxml import etree, html

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from build import build


def unpack(data):
    with ZipFile(io.BytesIO(data)) as package:
        if package.testzip() is not None:
            raise ValueError('Damaged template archive')
        return {name: package.read(name) for name in package.namelist()}


class ReleaseChecks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = (ROOT / 'dist' / 'MicasUI.html').read_bytes()
        cls.page = html.fromstring(cls.data.decode('utf-8'))

    def test_source_matches_distribution(self):
        # Compressors can encode identical data differently on different platforms.
        rebuilt = build().decode('utf-8')
        expected = self.data.decode('utf-8')
        pattern = r'(<script type="application/octet-stream" id="data-[a-z]+">)[^<]+'
        self.assertTrue(re.sub(pattern, r'\1', rebuilt) == re.sub(pattern, r'\1', expected),
                        'Rebuild dist/MicasUI.html after editing the source')
        fresh = html.fromstring(rebuilt)
        for kind in ('docx', 'pptx', 'xlsx'):
            actual = self.parts(self.page, kind)
            self.assertTrue(actual == self.parts(fresh, kind), kind + ' is outdated')

    @staticmethod
    def parts(page, kind):
        return unpack(base64.b64decode(page.get_element_by_id('data-' + kind).text, validate=True))

    def test_template_contents(self):
        for kind, main in [('docx', 'word/document.xml'), ('xlsx', 'xl/worksheets/sheet1.xml'),
                           ('pptx', 'ppt/slideMasters/slideMaster1.xml')]:
            parts = self.parts(self.page, kind)
            self.assertIn(main, parts)
            self.assertFalse(any(k.startswith('docProps/') for k in parts))
            for name, data in parts.items():
                if name.endswith(('.xml', '.rels')):
                    etree.fromstring(data)
                    self.assertFalse(b'file:///' in data or b'/Users/' in data, name)
            if kind == 'pptx':
                self.assertEqual(23, sum(bool(re.fullmatch(r'ppt/slideLayouts/slideLayout\d+\.xml', k)) for k in parts))
            if kind == 'xlsx':
                self.assertEqual(2, len(etree.fromstring(parts[main]).findall('.//{*}f')))
            if kind == 'docx':
                self.assertEqual(2, len(etree.fromstring(parts[main]).findall('.//{*}sectPr')))

    def test_offline_assets(self):
        self.assertFalse(self.page.xpath('//script[@src]|//link[not(starts-with(@href,"data:"))]|//img[not(starts-with(@src,"data:"))]'))
        policy = self.page.xpath('//meta[@http-equiv="Content-Security-Policy"]/@content')
        self.assertIn("connect-src 'none'", policy[0])
        js = '\n'.join(self.page.xpath('//script[not(@type)]/text()'))
        self.assertIsNone(re.search(r'\b(fetch|XMLHttpRequest|WebSocket|EventSource|sendBeacon)\b', js))
        for name in ('inspect', 'applyExcel', 'applySlides', 'applyWord', 'exportFiles'):
            self.assertIn('function ' + name + '(', js)


if __name__ == '__main__':
    unittest.main()
