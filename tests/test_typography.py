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

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'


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
            'Công\u00A0ty TNHH Bến\u00A0xe TMT Đồng\u00A0Nai',
        )
        self.assertEqual(fn('đảng viên dự bị'), 'đảng\u00A0viên dự\u00A0bị')
        self.assertEqual(fn(''), '')


if __name__ == '__main__':
    unittest.main()
