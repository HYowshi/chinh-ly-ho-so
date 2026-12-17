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


def _read_docx_root(docx_bytes):
    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
        return ET.fromstring(zf.read('word/document.xml'))


class TestTypographyAndJustify(unittest.TestCase):
    def test_norm_w_jc_maps_justify_to_both(self):
        self.assertEqual(exp._norm_w_jc('justify'), 'both')
        self.assertEqual(exp._norm_w_jc('JUSTIFY'), 'both')
        self.assertEqual(exp._norm_w_jc('both'), 'both')
        self.assertEqual(exp._norm_w_jc('left'), 'left')
        self.assertEqual(exp._norm_w_jc('center'), 'center')
        self.assertEqual(exp._norm_w_jc('right'), 'right')
        self.assertEqual(exp._norm_w_jc('', default='center'), 'center')
        self.assertEqual(exp._norm_w_jc('invalid', default='left'), 'left')

    def test_render_mlvb_and_batch_emit_jc_both_never_justify(self):
        tab_payload = {
            'titles': [
                {'text': 'MỤC LỤC VĂN BẢN CĂN ĐỀU', 'bold': True, 'size': 14, 'align': 'justify'},
            ],
            'rows': [
                {
                    'so_ky_hieu': '170-QĐ/TW',
                    'ngay_thang': '07/03/2013',
                    'trich_yeu': 'Quyết định về việc chuyển đảng viên dự bị Công ty TNHH Bến xe TMT Đồng Nai ngày 07/03/2013',
                    'tac_gia': 'Đảng ủy',
                    'so_trang': '01',
                    '_styles': {'trich_yeu': {'align': 'justify'}},
                },
            ],
        }

        for label, docx_bytes in (
            ('single', exp.render_mlvb(tab_payload)),
            ('batch', exp.render_mlvb_batch({'tabs': [tab_payload]})),
        ):
            root = _read_docx_root(docx_bytes)
            jc_vals = [el.attrib.get(f'{W}val') for el in root.findall(f'.//{W}jc')]
            self.assertIn('both', jc_vals, msg=f'{label}: expected <w:jc w:val="both"/>')
            self.assertNotIn('justify', jc_vals, msg=f'{label}: must never emit w:val="justify"')

            # Verify protected text inside rendered XML
            full_txt = ''.join(t.text or '' for t in root.findall(f'.//{W}t'))
            self.assertIn('170\u2011QĐ/\u2060TW', full_txt, msg=f'{label}: doc code not protected')
            self.assertIn('Bến\u00A0xe', full_txt, msg=f'{label}: compound not protected')
            self.assertIn('dự\u00A0bị', full_txt, msg=f'{label}: compound not protected')

    def test_protect_vi_text_breaks_cases(self):
        fn = exp.protect_vi_text_breaks
        self.assertEqual(fn('170-QĐ/TW'), '170\u2011QĐ/\u2060TW')
        self.assertEqual(fn('02 - QĐ/ĐUK'), '02\u00A0\u2011\u00A0QĐ/\u2060ĐUK')
        self.assertEqual(fn('12/TB-ĐUK'), '12/\u2060TB\u2011ĐUK')
        self.assertEqual(fn('05/2020/QĐ-UBND'), '05/\u20602020/\u2060QĐ\u2011UBND')
        self.assertEqual(fn('ngày 07/03/2013'), 'ngày\u00A007/03/2013')
        self.assertEqual(fn('số 170-QĐ/TW'), 'số\u00A0170\u2011QĐ/\u2060TW')
        self.assertEqual(
            fn('Công ty TNHH Bến xe TMT Đồng Nai'),
            'Công\u00A0ty\u00A0TNHH Bến\u00A0xe TMT Đồng\u00A0Nai',
        )
        self.assertEqual(fn('đảng viên dự bị'), 'đảng\u00A0viên dự\u00A0bị')
        self.assertEqual(fn(''), '')

    def test_protect_vi_text_breaks_five_layers_and_idempotency(self):
        fn = exp.protect_vi_text_breaks

        # Enterprise compounds, old tone placement, Cty CP, Title-Case proper nouns
        r1 = fn('Công ty Chế biến xuất nhập khẩu NSTP Đồng Nai')
        self.assertIn('Chế\u00A0biến', r1)
        self.assertIn('xuất\u00A0nhập', r1)
        self.assertIn('Đồng\u00A0Nai', r1)

        r2 = fn('Đảng uỷ Cty CP Đồng Tiến')
        self.assertIn('Đảng\u00A0uỷ', r2)
        self.assertIn('Cty\u00A0CP', r2)
        self.assertIn('Đồng\u00A0Tiến', r2)

        r3 = fn('Điều lệ Đảng Đảng uỷ')
        self.assertIn('Điều\u00A0lệ', r3)
        self.assertIn('Đảng\u00A0uỷ', r3)
        self.assertNotIn('Đảng\u00A0Đảng', r3)

        r4 = fn('Công ty TNHH VTĐB Phú Cường A')
        self.assertIn('Phú\u00A0Cường\u00A0A', r4)

        r5 = fn('Công ty Dây đồng Việt Nam CFT')
        self.assertIn('Dây\u00A0đồng', r5)
        self.assertIn('Việt\u00A0Nam', r5)

        r6 = fn('trong 6 tháng đầu năm 2014')
        self.assertIn('6\u00A0tháng', r6)
        self.assertIn('năm\u00A02014', r6)

        self.assertEqual(fn('v/v triển khai'), 'v/\u2060v triển\u00A0khai')
        self.assertEqual(fn('nhiệm kỳ 2020-2025'), 'nhiệm\u00A0kỳ 2020\u20112025')

        # Idempotency & clean round-trip stripping
        for sample in (
            'Công ty Chế biến xuất nhập khẩu NSTP Đồng Nai',
            'Đảng uỷ Cty CP Đồng Tiến',
            'Công ty TNHH VTĐB Phú Cường A',
            '170-QĐ/TW v/v báo cáo trong 6 tháng đầu năm 2014',
        ):
            once = fn(sample)
            twice = fn(once)
            self.assertEqual(twice, once, msg=f'Not idempotent on: {sample}')
            self.assertEqual(exp.strip_vi_break_chars(once), sample)

    def test_goi2_corpus_doc_codes_enterprise_and_compounds(self):
        fn = exp.protect_vi_text_breaks

        # All new real-corpus Layer 1 doc-code patterns
        self.assertEqual(fn('28b-QĐ/ĐU'), '28b\u2011QĐ/\u2060ĐU')
        self.assertEqual(fn('126b - QĐ/ĐU'), '126b\u00A0\u2011\u00A0QĐ/\u2060ĐU')
        self.assertEqual(fn('33b/TB-ĐU'), '33b/\u2060TB\u2011ĐU')
        self.assertEqual(fn('155a-QĐ-/ĐUK'), '155a\u2011QĐ\u2011/\u2060ĐUK')
        self.assertEqual(fn('01: GXN/ĐUK'), '01:\u00A0GXN/\u2060ĐUK')
        self.assertEqual(fn('29=QĐ/ĐU'), '29=QĐ/\u2060ĐU')
        self.assertEqual(fn('74 - QĐ /ĐU'), '74\u00A0\u2011\u00A0QĐ\u00A0/\u2060ĐU')
        self.assertEqual(fn('1419CV/ĐUK'), '1419CV/\u2060ĐUK')
        self.assertEqual(fn('01-QCPH/ĐU-BQLKCN'), '01\u2011QCPH/\u2060ĐU\u2011BQLKCN')

        # Numeric math ranges & dates must NOT be mangled by Layer 1
        self.assertEqual(fn('10 - 20'), '10 - 20')
        self.assertIn('10 - 20', fn('từ 10 - 20 người'))
        self.assertEqual(fn('ngày 07/03/2013'), 'ngày\u00A007/03/2013')

        # Roman numeral + year & prefix
        self.assertEqual(fn('Quý I/2004'), 'Quý\u00A0I/\u20602004')
        self.assertEqual(fn('II/2017'), 'II/\u20602017')

        # Enterprise / bank abbreviations
        self.assertEqual(fn('Công ty CP Đồng Tiến'), 'Công\u00A0ty\u00A0CP Đồng\u00A0Tiến')
        self.assertEqual(fn('Công ty TNHH MTV'), 'Công\u00A0ty\u00A0TNHH\u00A0MTV')
        self.assertEqual(fn('Ngân hàng TMCP Công thương'), 'Ngân\u00A0hàng\u00A0TMCP Công\u00A0thương')

        # New corpus compounds + qui/quy variant
        self.assertEqual(fn('chấp thuận chủ nhiệm'), 'chấp\u00A0thuận chủ\u00A0nhiệm')
        self.assertEqual(fn('qui chế dự thảo chỉ định'), 'qui\u00A0chế dự\u00A0thảo chỉ\u00A0định')

        # Idempotency & exact round-trip across all new patterns
        samples = (
            '28b-QĐ/ĐU',
            '126b - QĐ/ĐU',
            '33b/TB-ĐU',
            '155a-QĐ-/ĐUK',
            '01: GXN/ĐUK',
            '29=QĐ/ĐU',
            '74 - QĐ /ĐU',
            '1419CV/ĐUK',
            'Quý I/2004 Công ty CP Đồng Tiến chấp thuận dự thảo qui chế',
            'Ngân hàng TMCP Công thương Công ty TNHH MTV chỉ định chủ nhiệm II/2017',
        )
        for sample in samples:
            once = fn(sample)
            self.assertEqual(fn(once), once, msg=f'Not idempotent on: {sample}')
            self.assertEqual(exp.strip_vi_break_chars(once), sample, msg=f'Round-trip mismatch on: {sample}')

    def test_xlsx_exporter_strips_invisible_break_chars(self):
        protected = exp.protect_vi_text_breaks('170-QĐ/TW Công ty Chế biến Đồng Tiến 2020-2025')
        xlsx_bytes = xexp.render_xlsx_mlvb({
            'title1': protected,
            'rows': [{
                'so_ky_hieu': '170\u2011QĐ/\u2060TW',
                'trich_yeu': protected,
                'so_trang': '01',
            }],
        })
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r') as zf:
            xml_txt = zf.read('xl/worksheets/sheet1.xml').decode('utf-8')
        self.assertNotIn('\u00A0', xml_txt)
        self.assertNotIn('\u2011', xml_txt)
        self.assertNotIn('\u2060', xml_txt)
        self.assertIn('170-QĐ/TW', xml_txt)
        self.assertIn('Công ty Chế biến Đồng Tiến 2020-2025', xml_txt)


if __name__ == '__main__':
    unittest.main()
