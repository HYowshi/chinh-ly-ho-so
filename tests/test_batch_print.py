import io
import sys
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import app
import docx_exporter as exp

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'


def _read_docx_xml(docx_bytes, member='word/document.xml'):
    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
        return ET.fromstring(zf.read(member))


def _all_text(elem):
    raw = ''.join(t.text or '' for t in elem.findall(f'.//{W}t'))
    return raw.replace('\u00A0', ' ').replace('\u2011', '-').replace('\u2060', '')


class TestBatchPrintDocx(unittest.TestCase):
    def _sample_tab(self, idx):
        return {
            'tab_name': f'Tab {idx}',
            'titles': [
                {'text': f'MỤC LỤC VĂN BẢN TAB {idx}', 'bold': True, 'size': 14, 'align': 'center'},
                {'text': f'Chủ đề thử nghiệm {idx}', 'bold': False, 'size': 13, 'align': 'center'},
            ],
            'rows': [
                {
                    'so_ky_hieu': f'{idx}-CV/DU',
                    'ngay_thang': f'0{idx}/05/2024',
                    'trich_yeu': f'Nội dung trích yếu hồ sơ số {idx}',
                    'tac_gia': 'Đảng ủy',
                    'ban_goc_chinh': 'x',
                    'ban_sao': '',
                    'do_mat': '',
                    'so_trang': str(idx),
                    'ghi_chu': '',
                },
                {
                    'so_ky_hieu': f'{idx + 10}-QĐ/DU',
                    'ngay_thang': f'1{idx}/05/2024',
                    'trich_yeu': f'Quyết định bổ sung số {idx}',
                    'tac_gia': 'Đảng ủy',
                    'ban_goc_chinh': 'x',
                    'ban_sao': '',
                    'do_mat': '',
                    'so_trang': '12',
                    'ghi_chu': '',
                },
            ],
            'use_ditto': True,
        }

    def test_render_mlvb_batch_three_tabs(self):
        payload = {
            'tabs': [self._sample_tab(1), self._sample_tab(2), self._sample_tab(3)],
            'orientation': 'portrait',
            'paper_size': 'A4',
            'margins_cm': {'top': 2.0, 'bottom': 2.0, 'left': 2.0, 'right': 1.4},
            'page_numbers': True,
            'start_page': 1,
        }
        docx_bytes = exp.render_mlvb_batch(payload)
        self.assertIsInstance(docx_bytes, bytes)
        self.assertTrue(zipfile.is_zipfile(io.BytesIO(docx_bytes)))

        root = _read_docx_xml(docx_bytes, 'word/document.xml')
        body = root.find(f'{W}body')
        self.assertIsNotNone(body)

        # Exactly 1 sectPr across the whole merged document (no section breaks)
        sect_prs = root.findall(f'.//{W}sectPr')
        self.assertEqual(len(sect_prs), 1)

        # Exactly 2 explicit page breaks separating 3 tabs
        page_breaks = [
            br for br in body.findall(f'.//{W}br')
            if br.attrib.get(f'{W}type') == 'page'
        ]
        self.assertEqual(len(page_breaks), 2)

        # Exactly 3 tables (one per tab)
        tables = body.findall(f'{W}tbl')
        self.assertEqual(len(tables), 3)

        # All 3 tab titles and rows are present
        full_txt = _all_text(body)
        for idx in (1, 2, 3):
            self.assertIn(f'MỤC LỤC VĂN BẢN TAB {idx}', full_txt)
            self.assertIn(f'Nội dung trích yếu hồ sơ số {idx}', full_txt)
            self.assertIn(f'Quyết định bổ sung số {idx}', full_txt)

        # Footer uses plain { PAGE } (not IF NUMPAGES > 1)
        with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
            self.assertIn('word/footer_pagenum.xml', zf.namelist())
            ftr_xml = zf.read('word/footer_pagenum.xml').decode('utf-8')
        self.assertIn('PAGE', ftr_xml)
        self.assertNotIn('NUMPAGES', ftr_xml)

    def test_render_mlvb_batch_start_page(self):
        payload = {
            'tabs': [self._sample_tab(1)],
            'page_numbers': True,
            'start_page': 21,
        }
        docx_bytes = exp.render_mlvb_batch(payload)
        root = _read_docx_xml(docx_bytes, 'word/document.xml')
        sect_pr = root.find(f'{W}body').find(f'{W}sectPr')
        self.assertIsNotNone(sect_pr)
        pg_num_type = sect_pr.find(f'{W}pgNumType')
        self.assertIsNotNone(pg_num_type)
        self.assertEqual(pg_num_type.attrib.get(f'{W}start'), '21')

        # Even with 1 tab, start_page > 1 must use plain { PAGE } so page 21 is never hidden
        with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
            ftr_xml = zf.read('word/footer_pagenum.xml').decode('utf-8')
        self.assertIn('PAGE', ftr_xml)
        self.assertNotIn('NUMPAGES', ftr_xml)

    def test_render_mlvb_batch_no_page_numbers(self):
        payload = {
            'tabs': [self._sample_tab(1), self._sample_tab(2)],
            'page_numbers': False,
            'start_page': 1,
        }
        docx_bytes = exp.render_mlvb_batch(payload)
        root = _read_docx_xml(docx_bytes, 'word/document.xml')
        sect_pr = root.find(f'{W}body').find(f'{W}sectPr')
        self.assertEqual(len(sect_pr.findall(f'{W}footerReference')), 0)

    def test_render_mlvb_batch_empty_tabs_raises(self):
        with self.assertRaises(ValueError):
            exp.render_mlvb_batch({'tabs': []})

    def test_render_mlvb_single_tab_regression(self):
        payload = {
            'titles': [
                {'text': 'MỤC LỤC ĐƠN LẺ', 'bold': True, 'size': 14, 'align': 'center'},
            ],
            'rows': [
                {
                    'so_ky_hieu': '5-CV/DU',
                    'ngay_thang': '01/03/2024',
                    'trich_yeu': 'Văn bản kiểm thử hồi quy',
                    'tac_gia': 'Văn phòng',
                    'so_trang': '3',
                },
                {
                    'so_ky_hieu': '6-CV/DU',
                    'ngay_thang': '02/03/2024',
                    'trich_yeu': 'Văn bản tiếp theo',
                    'tac_gia': 'Văn phòng',
                    'so_trang': '10',
                },
            ],
            'use_ditto': True,
        }
        docx_bytes = exp.render_mlvb(payload)
        root = _read_docx_xml(docx_bytes, 'word/document.xml')
        body = root.find(f'{W}body')
        full_txt = _all_text(body)
        self.assertIn('MỤC LỤC ĐƠN LẺ', full_txt)
        self.assertIn('05-CV/DU', full_txt)
        self.assertIn('03', full_txt)
        self.assertIn('//', full_txt)
        with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
            ftr_xml = zf.read('word/footer_pagenum.xml').decode('utf-8')
        self.assertIn('NUMPAGES', ftr_xml)


class TestPrintBridgeValidation(unittest.TestCase):
    def test_validate_doc_id(self):
        self.assertEqual(app.validate_doc_id('batch_0123abcd'), 'batch_0123abcd')
        self.assertEqual(app.validate_doc_id('doc-99_A'), 'doc-99_A')
        for bad in ('', '   ', '../secret', 'a/b', 'a\\b', 'doc.docx', 'id;calc', 'id with space'):
            with self.assertRaises(ValueError, msg=f'Should reject doc_id={bad!r}'):
                app.validate_doc_id(bad)

    def test_validate_pages_range(self):
        self.assertEqual(app.validate_pages_range('1-20'), '1-20')
        self.assertEqual(app.validate_pages_range('1, 3, 5-10'), '1, 3, 5-10')
        self.assertEqual(app.validate_pages_range(' 21-40 '), '21-40')
        for bad in ('', '   ', '---', 'abc', '1-20; calc', "1' OR '1", '1..20'):
            with self.assertRaises(ValueError, msg=f'Should reject pages_range={bad!r}'):
                app.validate_pages_range(bad)


if __name__ == '__main__':
    unittest.main()
