import io
import sys
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import docx_exporter as exp
import xlsx_exporter as xexp
import xlsx_importer as ximp

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'
S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
S = f'{{{S_NS}}}'


class TestMlhs8Col(unittest.TestCase):
    def _sample_rows(self):
        return [
            {
                'hop': '01',
                'so_hoso': '01',
                'tieu_de': 'Hồ sơ Nghị quyết Đại hội nhiệm kỳ 2020-2025',
                'thoi_gian': '01/01/2020 - 31/12/2025',
                'so_trang': '48',
                'so_tailieu': '05',
                'thoi_han': 'Vĩnh viễn',
                'ghi_chu': 'Bản chính',
            },
            {
                'hop': '01',
                'so_hoso': '02',
                'tieu_de': 'Hồ sơ công tác cán bộ năm 2024',
                'thoi_gian': '05/01/2024 - 20/12/2024',
                'so_trang': '120',
                'so_tailieu': '12',
                'thoi_han': '70 năm ĐG',
                'ghi_chu': '',
            },
        ]

    def test_render_mlhs_docx_default_8_cols(self):
        docx_bytes = exp.render_mlhs({'rows': self._sample_rows()})
        with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
            root = ET.fromstring(zf.read('word/document.xml'))

        tbl = root.find(f'{W}body').find(f'{W}tbl')
        self.assertIsNotNone(tbl)
        trs = tbl.findall(f'{W}tr')
        self.assertEqual(len(trs), 4)  # 1 header + 1 index row (1..8) + 2 data rows

        hdr_tcs = trs[0].findall(f'{W}tc')
        self.assertEqual(len(hdr_tcs), 8)
        hdr_texts = [''.join(t.text or '' for t in tc.findall(f'.//{W}t')) for tc in hdr_tcs]
        self.assertIn('Hộp/Cặp', hdr_texts[0])
        self.assertIn('ký', hdr_texts[1])
        self.assertIn('Tên hồ sơ', hdr_texts[2])
        self.assertIn('Thời hạn bảo quản', hdr_texts[6])
        self.assertIn('Ghi', hdr_texts[7])

        # Verify 1..8 index row right below header with <w:tblHeader/>
        idx_tr = trs[1]
        idx_trPr = idx_tr.find(f'{W}trPr')
        self.assertIsNotNone(idx_trPr)
        self.assertIsNotNone(idx_trPr.find(f'{W}tblHeader'))
        idx_vals = [''.join(t.text or '' for t in tc.findall(f'.//{W}t')) for tc in idx_tr.findall(f'{W}tc')]
        self.assertEqual(idx_vals, ['1', '2', '3', '4', '5', '6', '7', '8'])

        row1_tcs = trs[2].findall(f'{W}tc')
        row2_tcs = trs[3].findall(f'{W}tc')
        _norm_nb = lambda s: s.replace('\u00A0', ' ').replace('\u2011', '-').replace('\u2060', '')
        self.assertEqual(_norm_nb(''.join(t.text or '' for t in row1_tcs[6].findall(f'.//{W}t'))), 'Vĩnh viễn')
        self.assertEqual(_norm_nb(''.join(t.text or '' for t in row1_tcs[7].findall(f'.//{W}t'))), 'Bản chính')
        self.assertEqual(_norm_nb(''.join(t.text or '' for t in row2_tcs[6].findall(f'.//{W}t'))), '70 năm ĐG')

        # Default fallback titles match official template
        body_txt = ''.join(t.text or '' for t in root.find(f'{W}body').findall(f'.//{W}t'))
        self.assertIn('MỤC LỤC HỒ SƠ, TÀI LIỆU NỘP LƯU', body_txt)

    def test_render_mlhs_docx_legacy_7_cols_custom(self):
        legacy_cols = [
            {'key': 'hop', 'label': 'Hộp', 'width_pct': 7.5, 'align': 'center'},
            {'key': 'so_hoso', 'label': 'Số hồ sơ', 'width_pct': 8.5, 'align': 'center'},
            {'key': 'tieu_de', 'label': 'Tiêu đề', 'width_pct': 41.0, 'align': 'left'},
            {'key': 'thoi_gian', 'label': 'Thời gian', 'width_pct': 16.0, 'align': 'center'},
            {'key': 'so_trang', 'label': 'Số trang', 'width_pct': 8.5, 'align': 'center'},
            {'key': 'so_tailieu', 'label': 'Số tài liệu', 'width_pct': 8.5, 'align': 'center'},
            {'key': 'ghi_chu', 'label': 'Ghi chú', 'width_pct': 10.0, 'align': 'center'},
        ]
        docx_bytes = exp.render_mlhs({'columns': legacy_cols, 'rows': self._sample_rows()})
        with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
            root = ET.fromstring(zf.read('word/document.xml'))
        trs = root.find(f'{W}body').find(f'{W}tbl').findall(f'{W}tr')
        self.assertEqual(len(trs[0].findall(f'{W}tc')), 7)

    def test_render_xlsx_mlhs_default_8_cols(self):
        xlsx_bytes = xexp.render_xlsx_mlhs({'title1': 'MỤC LỤC HỒ SƠ', 'rows': self._sample_rows()})
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r') as zf:
            sheet_root = ET.fromstring(zf.read('xl/worksheets/sheet1.xml'))

        all_texts = [''.join(t.text or '' for t in row.findall(f'.//{S}t')) for row in sheet_root.findall(f'.//{S}row')]
        joined = '\n'.join(all_texts)
        self.assertIn('Thời hạn bảo quản', joined)
        self.assertIn('Vĩnh viễn', joined)
        self.assertIn('70 năm ĐG', joined)

        # Verify header row + 1..8 index row below it, and freeze pane includes index row
        rows_el = sheet_root.findall(f'.//{S}row')
        eight_cell_rows = [r for r in rows_el if len(r.findall(f'{S}c')) == 8]
        self.assertEqual(len(eight_cell_rows), 4)  # header + index (1..8) + 2 data rows
        hdr_cells = [''.join(t.text or '' for t in c.findall(f'.//{S}t')) for c in eight_cell_rows[0].findall(f'{S}c')]
        self.assertEqual(hdr_cells[0], 'Hộp/Cặp số')
        self.assertEqual(hdr_cells[1], 'Số, ký hiệu hồ sơ')
        self.assertEqual(hdr_cells[2], 'Tên hồ sơ (đvbq)')
        self.assertEqual(hdr_cells[6], 'Thời hạn bảo quản')
        self.assertEqual(hdr_cells[7], 'Ghi chú')

        idx_cells = [''.join(t.text or '' for t in c.findall(f'.//{S}t')) for c in eight_cell_rows[1].findall(f'{S}c')]
        self.assertEqual(idx_cells, ['1', '2', '3', '4', '5', '6', '7', '8'])

        pane = sheet_root.find(f'.//{S}pane')
        self.assertIsNotNone(pane)
        self.assertEqual(pane.attrib.get('ySplit'), str(int(eight_cell_rows[1].attrib['r'])))

    def test_import_xlsx_mlhs_8_col_and_legacy_7_col(self):
        # 1. Round-trip 8-col exported .xlsx (skips 1..8 index row, maps all official headers)
        xlsx_8 = xexp.render_xlsx_mlhs({'title1': 'MỤC LỤC HỒ SƠ, TÀI LIỆU NỘP LƯU', 'rows': self._sample_rows()})
        res_8 = ximp.parse_xlsx_bytes(xlsx_8, mold='mlhs')
        self.assertTrue(res_8['ok'])
        self.assertEqual(res_8['row_count'], 2)
        r0 = res_8['payload']['rows'][0]
        r1 = res_8['payload']['rows'][1]
        self.assertEqual(r0['hop'], '01')
        self.assertEqual(r0['so_hoso'], '01')
        self.assertEqual(r0['tieu_de'], 'Hồ sơ Nghị quyết Đại hội nhiệm kỳ 2020-2025')
        self.assertEqual(r0['thoi_han'], 'Vĩnh viễn')
        self.assertEqual(r0['ghi_chu'], 'Bản chính')
        self.assertEqual(r1['thoi_han'], '70 năm ĐG')

        # 1b. Round-trip 8-col exported .docx (skips 1..8 index row, maps official headers)
        docx_8 = exp.render_mlhs({'rows': self._sample_rows()})
        res_doc = ximp.parse_docx_bytes(docx_8, mold='mlhs')
        self.assertTrue(res_doc['ok'])
        self.assertEqual(res_doc['row_count'], 2)
        self.assertEqual(res_doc['payload']['rows'][0]['hop'], '01')
        self.assertEqual(res_doc['payload']['rows'][0]['so_hoso'], '01')
        self.assertEqual(res_doc['payload']['rows'][0]['thoi_han'], 'Vĩnh viễn')

        # 2. Legacy 7-col .xlsx (with headers, no thoi_han)
        legacy_cols = [
            {'key': 'hop', 'label': 'Hộp', 'width_pct': 7.5},
            {'key': 'so_hoso', 'label': 'Số hồ sơ', 'width_pct': 8.5},
            {'key': 'tieu_de', 'label': 'Nhiệm kỳ và tiêu đề hồ sơ', 'width_pct': 41.0, 'align': 'left'},
            {'key': 'thoi_gian', 'label': 'Thời gian bắt đầu và kết thúc', 'width_pct': 16.0},
            {'key': 'so_trang', 'label': 'Số trang', 'width_pct': 8.5},
            {'key': 'so_tailieu', 'label': 'Số tài liệu', 'width_pct': 8.5},
            {'key': 'ghi_chu', 'label': 'Ghi chú', 'width_pct': 10.0},
        ]
        xlsx_7 = xexp.render_xlsx_mlhs({'title1': 'MỤC LỤC HỒ SƠ CŨ', 'columns': legacy_cols, 'rows': self._sample_rows()})
        res_7 = ximp.parse_xlsx_bytes(xlsx_7, mold='mlhs')
        self.assertTrue(res_7['ok'])
        self.assertEqual(res_7['row_count'], 2)
        self.assertEqual(res_7['payload']['rows'][0]['ghi_chu'], 'Bản chính')
        self.assertNotIn('thoi_han', res_7['payload']['rows'][0])

        # 3. Headerless positional fallback: 8-col vs 7-col
        mat_8 = [['01', '01', 'Hồ sơ Đại hội Đảng bộ', '2020-2025', '48', '05', '20 năm ĐG', 'Bản chính']]
        p8, n8 = ximp._parse_matrix_to_mold(mat_8, mold='mlhs')
        self.assertEqual(n8, 1)
        self.assertEqual(p8['rows'][0]['thoi_han'], '20 năm ĐG')
        self.assertEqual(p8['rows'][0]['ghi_chu'], 'Bản chính')

        mat_7 = [['01', '01', 'Hồ sơ Đại hội Đảng bộ', '2020-2025', '48', '05', 'Bản sao']]
        p7, n7 = ximp._parse_matrix_to_mold(mat_7, mold='mlhs')
        self.assertEqual(n7, 1)
        self.assertEqual(p7['rows'][0]['ghi_chu'], 'Bản sao')
        self.assertNotIn('thoi_han', p7['rows'][0])


if __name__ == '__main__':
    unittest.main()
