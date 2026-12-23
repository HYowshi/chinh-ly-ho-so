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

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'
S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
S = f'{{{S_NS}}}'


def _read_docx_tbl(docx_bytes):
    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
        root = ET.fromstring(zf.read('word/document.xml'))
    return root.find(f'{W}body').find(f'{W}tbl')


def _read_xlsx_sheet(xlsx_bytes):
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r') as zf:
        return ET.fromstring(zf.read('xl/worksheets/sheet1.xml'))


class TestMergeCells(unittest.TestCase):
    def test_docx_mlhs_horizontal_vertical_and_2d_merges(self):
        rows = [
            # Row 0: horizontal full-width merge (cs=8, rs=1)
            {'hop': 'TIÊU ĐỀ GỘP NGANG', '_merges': {'hop': {'cs': 8, 'rs': 1}}},
            # Rows 1-3: vertical merge (cs=1, rs=3) where rows 2 & 3 are completely blank
            {'hop': '01', 'so_hoso': '01', 'tieu_de': 'Hồ sơ A', '_merges': {'hop': {'cs': 1, 'rs': 3}}},
            {},
            {},
            # Rows 4-5: 2D merge (cs=2, rs=2) starting at col 0 ('hop')
            {'hop': 'GỘP 2D', 'tieu_de': 'Hồ sơ B', '_merges': {'hop': {'cs': 2, 'rs': 2}}},
            {'tieu_de': 'Hồ sơ C'},
        ]
        tbl = _read_docx_tbl(exp.render_mlhs({'rows': rows}))
        trs = tbl.findall(f'{W}tr')
        # 1 header + 1 index (1..8) + 6 kept data rows (blank rows 2 & 3 retained!)
        self.assertEqual(len(trs), 8)

        # Row 0 (tr index 2): horizontal gridSpan=8, single <w:tc>
        r0_tcs = trs[2].findall(f'{W}tc')
        self.assertEqual(len(r0_tcs), 1)
        gs0 = r0_tcs[0].find(f'{W}tcPr').find(f'{W}gridSpan')
        self.assertIsNotNone(gs0)
        self.assertEqual(gs0.attrib.get(f'{W}val'), '8')

        # Rows 1-3 (tr indices 3,4,5): vertical vMerge restart / continuation / continuation
        vm1 = trs[3].findall(f'{W}tc')[0].find(f'{W}tcPr').find(f'{W}vMerge')
        vm2 = trs[4].findall(f'{W}tc')[0].find(f'{W}tcPr').find(f'{W}vMerge')
        vm3 = trs[5].findall(f'{W}tc')[0].find(f'{W}tcPr').find(f'{W}vMerge')
        self.assertIsNotNone(vm1)
        self.assertEqual(vm1.attrib.get(f'{W}val'), 'restart')
        self.assertIsNotNone(vm2)
        self.assertNotIn(f'{W}val', vm2.attrib)
        self.assertIsNotNone(vm3)
        self.assertNotIn(f'{W}val', vm3.attrib)

        # Rows 4-5 (tr indices 6,7): 2D merge cs=2, rs=2 -> 7 <w:tc> each
        r4_tcs = trs[6].findall(f'{W}tc')
        r5_tcs = trs[7].findall(f'{W}tc')
        self.assertEqual(len(r4_tcs), 7)
        self.assertEqual(len(r5_tcs), 7)
        r4_tcpr = r4_tcs[0].find(f'{W}tcPr')
        r5_tcpr = r5_tcs[0].find(f'{W}tcPr')
        self.assertEqual(r4_tcpr.find(f'{W}gridSpan').attrib.get(f'{W}val'), '2')
        self.assertEqual(r5_tcpr.find(f'{W}gridSpan').attrib.get(f'{W}val'), '2')
        self.assertEqual(r4_tcpr.find(f'{W}vMerge').attrib.get(f'{W}val'), 'restart')
        self.assertIsNotNone(r5_tcpr.find(f'{W}vMerge'))
        self.assertNotIn(f'{W}val', r5_tcpr.find(f'{W}vMerge').attrib)

    def test_docx_mlvb_vertical_and_2d_merges(self):
        rows = [
            {
                'so_ky_hieu': '01-CV/DU',
                'trich_yeu': 'Văn bản 1',
                'tac_gia': 'Đảng ủy',
                '_merges': {'tac_gia': {'cs': 2, 'rs': 2}},
            },
            {},
            {
                'so_ky_hieu': '02-CV/DU',
                'trich_yeu': 'Văn bản 2',
                'tac_gia': 'Đảng ủy',
                '_merges': {'so_ky_hieu': {'cs': 1, 'rs': 3}},
            },
            {},
            {},
        ]
        tbl = _read_docx_tbl(exp.render_mlvb({'rows': rows}))
        trs = tbl.findall(f'{W}tr')
        # 1 header + 1 index (1..10) + 5 kept data rows
        self.assertEqual(len(trs), 7)

        # 2D merge on col 4 ('tac_gia') covers col 4..5 across rows 0..1 -> 9 <w:tc> each
        self.assertEqual(len(trs[2].findall(f'{W}tc')), 9)
        self.assertEqual(len(trs[3].findall(f'{W}tc')), 9)
        anchor_pr = trs[2].findall(f'{W}tc')[4].find(f'{W}tcPr')
        cont_pr = trs[3].findall(f'{W}tc')[4].find(f'{W}tcPr')
        self.assertEqual(anchor_pr.find(f'{W}gridSpan').attrib.get(f'{W}val'), '2')
        self.assertEqual(cont_pr.find(f'{W}gridSpan').attrib.get(f'{W}val'), '2')
        self.assertEqual(anchor_pr.find(f'{W}vMerge').attrib.get(f'{W}val'), 'restart')
        self.assertIsNotNone(cont_pr.find(f'{W}vMerge'))
        self.assertNotIn(f'{W}val', cont_pr.find(f'{W}vMerge').attrib)

        # Vertical merge on col 1 ('so_ky_hieu') across rows 2..4
        self.assertEqual(trs[4].findall(f'{W}tc')[1].find(f'{W}tcPr').find(f'{W}vMerge').attrib.get(f'{W}val'), 'restart')
        self.assertIsNotNone(trs[5].findall(f'{W}tc')[1].find(f'{W}tcPr').find(f'{W}vMerge'))
        self.assertIsNotNone(trs[6].findall(f'{W}tc')[1].find(f'{W}tcPr').find(f'{W}vMerge'))

    def test_docx_hop_and_bangke_group_clamp(self):
        hop_rows = [
            {'noi_dung': 'Mục 1', 'so_dvbq': '01', '_merges': {'noi_dung': {'cs': 2, 'rs': 1}}},
            {'noi_dung': 'Mục 2', 'so_dvbq': '02'},
        ]
        hop_tbl = _read_docx_tbl(exp.render_hop({'rows': hop_rows}))
        hop_trs = hop_tbl.findall(f'{W}tr')
        self.assertEqual(len(hop_trs), 3)  # 1 header + 2 data rows
        self.assertEqual(len(hop_trs[1].findall(f'{W}tc')), 2)
        self.assertEqual(hop_trs[1].findall(f'{W}tc')[1].find(f'{W}tcPr').find(f'{W}gridSpan').attrib.get(f'{W}val'), '2')

        bk_rows = [
            {'so_hop': '01', 'ten_dvbq': 'Hồ sơ 1', '_merges': {'so_hop': {'cs': 1, 'rs': 3}}},
            {'is_group': True, 'ten_dvbq': 'I. NHÓM MỚI'},
            {'so_hop': '02', 'ten_dvbq': 'Hồ sơ 2'},
        ]
        bk_tbl = _read_docx_tbl(exp.render_bangke({'rows': bk_rows}))
        bk_trs = bk_tbl.findall(f'{W}tr')
        self.assertEqual(len(bk_trs), 5)  # 1 header + 1 index + 3 kept rows
        # Vertical merge clamped to 1 row because next row is a group header!
        self.assertIsNone(bk_trs[2].findall(f'{W}tc')[0].find(f'{W}tcPr').find(f'{W}vMerge'))

    def test_xlsx_mlhs_horizontal_and_vertical_merges(self):
        rows = [
            {'hop': 'GỘP NGANG', '_merges': {'hop': {'cs': 8, 'rs': 1}}},
            {'hop': '01', 'so_hoso': '01', 'tieu_de': 'Hồ sơ A', '_merges': {'hop': {'cs': 1, 'rs': 3}}},
            {},
            {},
            {'hop': 'GỘP 2D', 'tieu_de': 'Hồ sơ B', '_merges': {'hop': {'cs': 2, 'rs': 2}}},
            {'tieu_de': 'Hồ sơ C'},
        ]
        sheet = _read_xlsx_sheet(xexp.render_xlsx_mlhs({'title1': 'MỤC LỤC HỒ SƠ', 'rows': rows}))
        merge_refs = [mc.attrib.get('ref') for mc in sheet.findall(f'.//{S}mergeCell')]
        # Row 1: title merge A1:H1
        # Row 2: blank spacer
        # Row 3: header
        # Row 4: index (1..8)
        # Row 5: data row 0 -> horizontal A5:H5
        # Rows 6..8: data rows 1..3 -> vertical A6:A8
        # Rows 9..10: data rows 4..5 -> 2D A9:B10
        self.assertIn('A1:H1', merge_refs)
        self.assertIn('A5:H5', merge_refs)
        self.assertIn('A6:A8', merge_refs)
        self.assertIn('A9:B10', merge_refs)


if __name__ == '__main__':
    unittest.main()
