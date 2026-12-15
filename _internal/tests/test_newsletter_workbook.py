"""Package/source checks; these do not substitute for Windows Excel execution."""
import io
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import olefile
from oletools.olevba import VBA_Project

ROOT = Path(__file__).resolve().parents[1]
BOOK = ROOT.parent / 'assets/newsletterDB.xlsm'
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


class WorkbookTests(unittest.TestCase):
    def test_year_logic_uses_clock_and_allows_later_centuries(self):
        source = (ROOT / '0_excel_macro/src/NewsletterParser.bas').read_text(encoding='utf-8')
        start = source.index('Private Function FormatNewsletterDate(')
        end = source.index('End Function', start)
        formatter = source[start:end]
        self.assertIn('Year(value) <> Year(Date)', formatter)
        self.assertIn('CStr(Year(value))', formatter)
        self.assertEqual(source.count('<= 2100'), 0)

    def test_sources_match_embedded_code_and_force_recompile(self):
        with zipfile.ZipFile(BOOK) as archive, olefile.OleFileIO(archive.read('xl/vbaProject.bin')) as ole:
            project = VBA_Project(ole, '', 'PROJECT', 'VBA/dir', relaxed=False)
            project.parse_project_stream()
            list(project.parse_modules())
            self.assertEqual(project.codepage, 949)
            self.assertEqual(len(project.modules), 3)
            for module in project.modules:
                name = 'ThisWorkbook.cls' if module.name == '현재_통합_문서' else module.filename
                source = (ROOT / '0_excel_macro/src' / name).read_text(encoding='utf-8')
                self.assertEqual(module.code.replace('\r\n', '\n'), source)
                self.assertEqual(module.textoffset, 0)
            self.assertEqual(ole.openstream('VBA/_VBA_PROJECT').read(), bytes.fromhex('CC61FFFF000300'))
            self.assertFalse(any(p[-1].startswith('__SRP_') for p in ole.listdir()))

    def test_unmerged_input_and_existing_output_slots(self):
        with zipfile.ZipFile(BOOK) as archive:
            self.assertIsNone(archive.testzip())
            book = ET.fromstring(archive.read('xl/workbook.xml'))
            self.assertEqual([s.get('name') for s in book.findall('m:sheets/m:sheet',NS)], ['최종 업로드'])
            sheet = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            self.assertIsNone(sheet.find('m:mergeCells', NS))
            strings = [''.join(si.itertext()) for si in ET.fromstring(archive.read('xl/sharedStrings.xml'))]
            def value(address):
                cell = sheet.find(f'.//m:c[@r="{address}"]',NS)
                if cell is None: return None
                item = cell.find('m:v',NS)
                if cell.get('t') == 's': return strings[int(item.text)]
                if cell.get('t') == 'inlineStr': return ''.join(cell.find('m:is',NS).itertext())
                return item.text if item is not None else None
            for cell, expected in {'A3':'사업안내형','A15':'아카데미','A23':'배너형','A5':'연번','A17':'연번','A25':'연번','B27':'해외정보팀 담당 영역'}.items():
                self.assertEqual(value(cell),expected)
            self.assertIsNone(value('B1'))
            for start, count in [(6,8),(18,4),(26,3)]:
                for index in range(count): self.assertEqual(value(f'A{start+index}'),str(index+1))


if __name__ == '__main__':
    unittest.main()
