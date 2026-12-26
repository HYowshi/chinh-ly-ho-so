"""
1:1 Template-Cloning OOXML (.docx) Exporter for Archival Cataloging.
Enforces exact A4 (21cm x 29.7cm), Margins (Top 2cm, Bottom 2cm, Left 2cm, Right 1.4cm, Gutter 0cm),
Times New Roman typography, automatic Word STT numbering (1., 2., 3.), and centered bottom page numbers.
"""
import copy
import io
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

TEMPLATES_DIR = Path(__file__).resolve().parent / 'templates'

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W = f'{{{W_NS}}}'
R = f'{{{R_NS}}}'

NAMESPACES = {
    'wpc': 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    'cx': 'http://schemas.microsoft.com/office/drawing/2014/chartex',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'o': 'urn:schemas-microsoft-com:office:office',
    'r': R_NS,
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'v': 'urn:schemas-microsoft-com:vml',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'w': W_NS,
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingml',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordprocessingml',
    'w16se': 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    'w16cid': 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wpi': 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
    'wne': 'http://schemas.microsoft.com/office/word/2006/wordml',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
}
for _prefix, _uri in NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)

# Footer with conditional Word field: { IF { NUMPAGES } > 1 "{ PAGE }" "" }
# Shows page numbers (1, 2, ...) ONLY when document has 2 or more pages!
_RPR_FTR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
FOOTER_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:p>'
    '<w:pPr><w:jc w:val="center"/></w:pPr>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="begin"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="begin"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="separate"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:t>1</w:t></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="end"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve"> &gt; 1 "</w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="begin"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="separate"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:t>1</w:t></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="end"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve">" "" </w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="separate"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:t></w:t></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="end"/></w:r>'
    '</w:p>'
    '</w:ftr>'
).encode('utf-8')


FOOTER_PLAIN_PAGE_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:p>'
    '<w:pPr><w:jc w:val="center"/></w:pPr>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="begin"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="separate"/></w:r>'
    f'<w:r>{_RPR_FTR}<w:t>1</w:t></w:r>'
    f'<w:r>{_RPR_FTR}<w:fldChar w:fldCharType="end"/></w:r>'
    '</w:p>'
    '</w:ftr>'
).encode('utf-8')


PAPER_SIZES_TWIPS = {
    'A4': (11906, 16838),
    'A3': (16838, 23811),
    'A5': (8391, 11906),
    'LETTER': (12240, 15840),
    'LEGAL': (12240, 20160),
    'B4': (14173, 20013),
    'B5': (9979, 14173),
}


def _paper_dims_twips(paper_size='A4', landscape=False):
    w, h = PAPER_SIZES_TWIPS.get(str(paper_size or 'A4').strip().upper(), (11906, 16838))
    return (h, w) if landscape else (w, h)


def _load_template(tpl_name):
    path = TEMPLATES_DIR / tpl_name
    entries = {}
    with zipfile.ZipFile(path, 'r') as zf:
        for info in zf.infolist():
            entries[info.filename] = zf.read(info.filename)
    root = ET.fromstring(entries['word/document.xml'])
    return entries, root


MC_IGNORABLE = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'


def _save_cloned_docx(entries, root):
    for _prefix, _uri in NAMESPACES.items():
        ET.register_namespace(_prefix, _uri)
    if MC_IGNORABLE in root.attrib:
        del root.attrib[MC_IGNORABLE]
    xml_bytes = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for fname, data in entries.items():
            if fname == 'word/document.xml':
                zf.writestr(fname, xml_bytes)
            else:
                zf.writestr(fname, data)
    return buf.getvalue()


def _enforce_a4_margins(root, landscape=False, top=1134, bottom=1134, left=1134, right=794, paper_size='A4'):
    """Enforce exact paper size (default A4: 21cm x 29.7cm) and margins (default: Top 2cm, Bottom 2cm, Left 2cm, Right 1.4cm, Gutter 0cm)."""
    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')
    if sectPr is None:
        sectPr = ET.SubElement(body, f'{W}sectPr')
    pgSz = sectPr.find(f'{W}pgSz')
    if pgSz is None:
        pgSz = ET.SubElement(sectPr, f'{W}pgSz')
    pw, ph = _paper_dims_twips(paper_size, landscape=landscape)
    pgSz.set(f'{W}w', str(pw))
    pgSz.set(f'{W}h', str(ph))
    if landscape:
        pgSz.set(f'{W}orient', 'landscape')
    else:
        if f'{W}orient' in pgSz.attrib:
            del pgSz.attrib[f'{W}orient']

    pgMar = sectPr.find(f'{W}pgMar')
    if pgMar is None:
        pgMar = ET.SubElement(sectPr, f'{W}pgMar')
    pgMar.set(f'{W}top', str(top))
    pgMar.set(f'{W}bottom', str(bottom))
    pgMar.set(f'{W}left', str(left))
    pgMar.set(f'{W}right', str(right))
    pgMar.set(f'{W}gutter', '0')


def _add_page_number_footer(entries, root, plain_page=False, start_page=1):
    """Attach a centered Times New Roman page number footer (1, 2, ...) to the document."""
    entries['word/footer_pagenum.xml'] = FOOTER_PLAIN_PAGE_XML if plain_page else FOOTER_XML

    # 1. Register content type
    ct_ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    ET.register_namespace('', ct_ns)
    ct_root = ET.fromstring(entries['[Content_Types].xml'])
    exists = any(el.attrib.get('PartName') == '/word/footer_pagenum.xml' for el in ct_root)
    if not exists:
        ov = ET.SubElement(ct_root, f'{{{ct_ns}}}Override')
        ov.set('PartName', '/word/footer_pagenum.xml')
        ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml')
    entries['[Content_Types].xml'] = ET.tostring(ct_root, encoding='utf-8', xml_declaration=True)

    # 2. Add relationship in word/_rels/document.xml.rels
    rel_ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    ET.register_namespace('', rel_ns)
    rels_root = ET.fromstring(entries['word/_rels/document.xml.rels'])
    rid = 'rIdFooterPageNum'
    if not any(el.attrib.get('Id') == rid for el in rels_root):
        rel = ET.SubElement(rels_root, f'{{{rel_ns}}}Relationship')
        rel.set('Id', rid)
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer')
        rel.set('Target', 'footer_pagenum.xml')
    entries['word/_rels/document.xml.rels'] = ET.tostring(rels_root, encoding='utf-8', xml_declaration=True)

    # 3. Reference in sectPr (+ optional starting page number)
    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')
    if sectPr is not None:
        for old_ref in list(sectPr.findall(f'{W}footerReference')):
            sectPr.remove(old_ref)
        fref = ET.Element(f'{W}footerReference')
        fref.set(f'{W}type', 'default')
        fref.set(f'{R}id', rid)
        sectPr.insert(0, fref)

        sp_int = max(1, int(start_page or 1))
        pg_num = sectPr.find(f'{W}pgNumType')
        if sp_int > 1:
            if pg_num is None:
                pg_num = ET.SubElement(sectPr, f'{W}pgNumType')
            pg_num.set(f'{W}start', str(sp_int))
        elif pg_num is not None and f'{W}start' in pg_num.attrib:
            del pg_num.attrib[f'{W}start']

    # 4. Ensure Word auto-updates fields (so IF NUMPAGES > 1 / PAGE calculates immediately on open/print)
    if 'word/settings.xml' in entries:
        for _prefix, _uri in NAMESPACES.items():
            ET.register_namespace(_prefix, _uri)
        set_root = ET.fromstring(entries['word/settings.xml'])
        if MC_IGNORABLE in set_root.attrib:
            del set_root.attrib[MC_IGNORABLE]
        if set_root.find(f'{W}updateFields') is None:
            uf = ET.SubElement(set_root, f'{W}updateFields')
            uf.set(f'{W}val', 'true')
        entries['word/settings.xml'] = ET.tostring(set_root, encoding='utf-8', xml_declaration=True)


def _get_first_rpr(p_elem):
    for r in p_elem.findall(f'{W}r'):
        rpr = r.find(f'{W}rPr')
        if rpr is not None:
            return copy.deepcopy(rpr)
    ppr = p_elem.find(f'{W}pPr')
    if ppr is not None:
        rpr = ppr.find(f'{W}rPr')
        if rpr is not None:
            return copy.deepcopy(rpr)
    return None


_XML_ILLEGAL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def _clean_xml_text(text):
    return _XML_ILLEGAL_RE.sub('', str(text))


_VALID_W_JC = {'left', 'center', 'right', 'both'}


def _norm_w_jc(align, default='left'):
    """Normalize CSS/UI alignment ('left'|'center'|'right'|'justify'|'both') to valid OOXML w:jc value."""
    a = str(align or '').strip().lower()
    if a in ('justify', 'both'):
        return 'both'
    if a in _VALID_W_JC:
        return a
    return default


# Non-breaking typography protection (5-layer idempotent engine) for Vietnamese archival documents
_VI_DOC_CODE_DASH_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ0-9])'
    r'(\d+[A-Za-zÀ-ỹ]?)'
    r'(\s*[-–=]\s*)'
    r'([A-Za-zÀ-ỹ0-9]+(?:(?:-?\/|\s+\/|\/|-)[A-Za-zÀ-ỹ0-9]+)*)'
    r'(?![A-Za-zÀ-ỹ0-9])'
)
_VI_DOC_CODE_COLON_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ0-9])'
    r'(\d+[A-Za-zÀ-ỹ]?\s*:\s*[A-ZÀ-Ỹ][A-Za-zÀ-ỹ0-9]*/[A-Za-zÀ-ỹ0-9\-]+)'
    r'(?![A-Za-zÀ-ỹ0-9])'
)
_VI_DOC_CODE_SLASH_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ0-9])'
    r'(\d+[A-Za-zÀ-ỹ]*(?:/\d{4})?/[A-Za-zÀ-ỹ][A-Za-zÀ-ỹ0-9\-]*(?:/[A-Za-zÀ-ỹ0-9\-]+)*)'
    r'(?![A-Za-zÀ-ỹ0-9])'
)
_VI_ROMAN_YEAR_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ0-9])([IVX]{1,4})/((?:19|20)\d{2})(?![A-Za-zÀ-ỹ0-9])'
)
_VI_SLASH_ABBR_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ])(v/v|đ/c)(?![A-Za-zÀ-ỹ])',
    re.IGNORECASE,
)
_VI_YEAR_RANGE_RE = re.compile(
    r'(?<![0-9])((?:19|20)\d{2})\s*[-–—\u2011]\s*((?:19|20)\d{2})(?![0-9])'
)
_VI_DATE_RANGE_RE = re.compile(
    r'(?<![0-9/])(\d{1,2}/\d{2,4}(?:/\d{2,4})?)\s*[-–—\u2011]\s*(\d{1,2}/\d{2,4}(?:/\d{2,4})?)(?![0-9/])'
)
_VI_PREFIX_NUM_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ\u00A0])'
    r'(số|ngày|tháng|năm|khóa|khoá|lần\s+thứ|tập|đợt|hộp|quý|quí|mục|phần|quyển|điều|khoản|điểm)\s+'
    r'(?=[0-9]|(?-i:[IVXLCDM]+)(?![A-Za-zÀ-ỹ]))',
    re.IGNORECASE,
)
_VI_NUM_UNIT_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ0-9\u00A0])(\d{1,4}) (tháng|năm|ngày|tuần|giờ)(?![A-Za-zÀ-ỹ\u00A0])',
    re.IGNORECASE,
)
_VI_ENTERPRISE_ABBR_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ\u00A0])'
    r'(Công\s+ty|Cty|Ngân\s+hàng)\s+'
    r'((?-i:CP|TNHH(?:\s+MTV)?|TMCP|CNTP))'
    r'(?![A-Za-zÀ-ỹ\u00A0])',
    re.IGNORECASE,
)

_VI_TONE_SWAP_PAIRS = (
    ('ủy', 'uỷ'), ('úy', 'uý'), ('ũy', 'uỹ'), ('ụy', 'uỵ'),
    ('òa', 'oà'), ('óa', 'oá'), ('ỏa', 'oả'), ('ọa', 'oạ'),
    ('òe', 'oè'), ('óe', 'oé'), ('ỏe', 'oẻ'), ('ọe', 'oẹ'),
    ('kỷ', 'kỉ'), ('kỹ', 'kĩ'), ('lý', 'lí'), ('mỹ', 'mĩ'),
    ('quy', 'qui'),
)


def expand_vi_tone_variants(phrase):
    """Auto-generate old/new Vietnamese tone-placement & i/y variants for a phrase."""
    variants = {phrase}
    for a, b in _VI_TONE_SWAP_PAIRS:
        added = set()
        for v in variants:
            if a in v:
                added.add(v.replace(a, b))
            if b in v:
                added.add(v.replace(b, a))
        variants |= added
    return variants


_BASE_VI_COMPOUNDS = (
    'bến xe', 'dự bị', 'chính thức', 'công ty', 'đồng nai', 'bình phước', 'việt nam',
    'chi bộ', 'đảng ủy', 'đảng bộ', 'đảng viên', 'tỉnh ủy', 'thành ủy', 'huyện ủy',
    'bí thư', 'trung ương', 'chính phủ', 'quốc hội', 'nhà nước', 'ủy ban', 'hội đồng',
    'hội nghị', 'đại hội', 'tổ chức', 'cơ sở', 'doanh nghiệp', 'kinh tế', 'chính trị',
    'xã hội', 'văn hóa', 'giáo dục', 'y tế', 'quốc phòng', 'an ninh', 'cán bộ',
    'công chức', 'viên chức', 'quần chúng', 'nhân dân', 'đoàn viên', 'hội viên',
    'lãnh đạo', 'quản lý', 'chỉ đạo', 'hướng dẫn', 'kiểm tra', 'giám sát',
    'khen thưởng', 'kỷ luật', 'kỉ luật', 'kết nạp', 'thành lập', 'giải thể',
    'kiện toàn', 'sáp nhập', 'bổ nhiệm', 'miễn nhiệm', 'điều động', 'luân chuyển',
    'quy hoạch', 'đào tạo', 'bồi dưỡng', 'tổng kết', 'sơ kết', 'báo cáo', 'kế hoạch',
    'chương trình', 'nghị quyết', 'quyết định', 'quy định', 'quy chế', 'kết luận',
    'thông báo', 'tờ trình', 'công văn', 'chỉ thị', 'đề án', 'dự án', 'giấy mời',
    'biên bản', 'hồ sơ', 'tài liệu', 'lưu trữ', 'văn thư', 'hành chính', 'nhiệm kỳ',
    'chủ tịch', 'giám đốc', 'thành viên', 'quản trị', 'kiểm soát', 'cổ phần',
    'trách nhiệm', 'hữu hạn', 'nhà máy', 'xí nghiệp', 'chi nhánh', 'văn phòng',
    'đại diện', 'trung tâm', 'bệnh viện', 'trường học', 'ngân hàng', 'xây dựng',
    'giao thông', 'vận tải', 'tài chính', 'tư pháp', 'nội vụ', 'thông tin',
    'truyền thông', 'khoa học', 'công nghệ', 'thực hiện', 'triển khai', 'hoạt động',
    'công tác', 'phát triển', 'nâng cao', 'chất lượng', 'hiệu quả', 'công nhận',
    'đánh giá', 'xếp loại', 'tiêu chuẩn', 'thẩm định', 'xác minh', 'xóa tên',
    'phát thẻ', 'huy hiệu', 'tập thể', 'cá nhân', 'đơn vị', 'cơ quan', 'địa phương',
    'toàn quốc', 'nhiệm vụ', 'quyền hạn', 'mục tiêu', 'giải pháp', 'kết quả',
    'tình hình', 'chuyên đề', 'vấn đề', 'thường trực', 'thường vụ', 'chấp hành',
    'mở rộng', 'định kỳ', 'đột xuất', 'trực tuyến', 'trực tiếp', 'dân chủ',
    'công khai', 'bảo vệ', 'bí mật', 'nội bộ', 'tư tưởng', 'đạo đức', 'lối sống',
    'phong cách', 'tham nhũng', 'tiêu cực', 'tiết kiệm', 'cải cách', 'tăng cường',
    'đẩy mạnh', 'tiếp tục', 'an toàn', 'trật tự', 'vệ sinh', 'thi đua',
    'tuyên truyền', 'vận động', 'đối ngoại', 'hợp tác', 'kinh doanh', 'sản xuất',
    'thương mại', 'dịch vụ', 'đầu tư', 'bảo hiểm', 'ngân sách', 'tài sản',
    'đảng phí', 'kinh phí', 'thanh tra', 'giải quyết', 'khiếu nại', 'tố cáo',
    'pháp luật', 'chính sách', 'chế độ', 'tiền lương', 'phụ cấp', 'giấy khen',
    'bằng khen', 'danh hiệu', 'hoàn thành', 'xuất sắc', 'tiêu biểu', 'vững mạnh',
    'trong sạch', 'vi phạm', 'xử lý', 'khiển trách', 'cảnh cáo', 'cách chức',
    'khai trừ', 'đình chỉ', 'thi hành', 'đoàn kết', 'kỷ cương', 'phê bình',
    'chỉnh đốn', 'đổi mới', 'hội nhập', 'đất nước', 'cộng sản', 'cách mạng',
    'truyền thống', 'lịch sử', 'kỷ niệm', 'bầu cử', 'kỳ họp', 'phiên họp',
    'cuộc họp', 'giao ban', 'chuyên môn', 'nghiệp vụ', 'hội thảo', 'tọa đàm',
    'tập huấn', 'tổng hợp', 'thống kê', 'rà soát', 'đối chiếu', 'bàn giao',
    'tiếp nhận', 'công bố', 'phối hợp', 'hiệp y', 'ký kết', 'hợp đồng', 'bảo đảm',
    'khắc phục', 'chấn chỉnh', 'ngăn chặn', 'đấu tranh', 'phản bác', 'quan điểm',
    'sai trái', 'thù địch', 'nền tảng', 'tuyển dụng', 'nghỉ hưu', 'thôi việc',
    'điều chỉnh', 'bổ sung', 'sửa đổi', 'thay thế', 'bãi bỏ', 'ban hành',
    'phê duyệt', 'thông qua', 'đề nghị', 'kiến nghị', 'yêu cầu', 'tiểu ban',
    'văn kiện', 'nhân sự', 'hậu cần', 'vĩnh viễn', 'tối mật', 'tuyệt mật',
    'bản gốc', 'bản chính', 'bản sao', 'cấp ủy', 'chức vụ', 'chức danh',
    'biên chế', 'cơ cấu', 'thủ tục', 'nguyên tắc', 'nội dung', 'phạm vi',
    'đối tượng', 'thẩm quyền', 'cơ chế', 'thường xuyên', 'nghiêm túc', 'kịp thời',
    'chính xác', 'khách quan', 'công bằng', 'hợp pháp', 'chính đáng', 'độc lập',
    'hạnh phúc',
    # Enterprise, archival & Đồng Nai compounds
    'chế biến', 'chế tạo', 'chế xuất', 'chế phẩm', 'xuất nhập', 'nhập khẩu', 'xuất khẩu',
    'dây đồng', 'điều lệ', 'đối với', 'về việc', 'tháng đầu', 'tháng cuối',
    'đầu năm', 'cuối năm', 'giữa năm', 'hằng năm', 'hàng năm', 'sáu tháng', 'chín tháng',
    'công thương', 'bưu điện', 'viễn thông', 'điện lực', 'cấp nước', 'môi trường',
    'bê tông', 'cơ điện', 'vật liệu', 'nông sản', 'lâm sản', 'thủy sản', 'hải sản',
    'khoáng sản', 'thực phẩm', 'lương thực', 'cao su', 'cà phê', 'gốm sứ', 'bao bì',
    'may mặc', 'giày da', 'da giày', 'dệt may', 'xăng dầu', 'dầu khí', 'dược phẩm',
    'khai thác', 'chăn nuôi', 'hàng hải', 'đường bộ', 'đường sắt', 'hàng không',
    'cơ khí', 'điện tử', 'phần mềm', 'bảo hộ', 'tiền thưởng', 'phúc lợi', 'đoàn thể',
    'chính quyền', 'quốc doanh', 'tư nhân', 'trực thuộc', 'chủ chốt', 'cốt cán',
    'tập sự', 'thử việc', 'bình xét', 'thẩm tra', 'sinh hoạt', 'lý lịch', 'con dấu',
    'chữ ký', 'bảo mật', 'đại biểu', 'danh sách', 'phụ lục', 'kèm theo', 'giai đoạn',
    'thời kỳ', 'thực trạng', 'nguyên nhân', 'hạn chế', 'khuyết điểm', 'thành tích',
    'chỉ tiêu', 'đề xuất', 'tiêu chí', 'điều kiện', 'trình tự', 'bộ máy', 'nhân lực',
    'vật chất', 'thiết bị', 'máy móc', 'trụ sở', 'nhà xưởng', 'phân xưởng', 'sáng kiến',
    'ứng dụng', 'số hóa', 'tuyên giáo', 'dân vận', 'nội chính', 'đồng chí', 'bản thân',
    'nhất trí', 'chặt chẽ', 'sâu sắc', 'thiết thực', 'chủ động', 'tích cực', 'tự giác',
    'gương mẫu', 'khó khăn', 'thách thức', 'thuận lợi', 'cơ hội', 'tiềm năng',
    'chiến lược', 'định hướng', 'chủ trương', 'đường lối', 'quan hệ', 'phổ biến',
    'quán triệt', 'trao đổi', 'làm việc', 'khảo sát', 'công trình', 'dân dụng',
    'chuyên trách', 'kiêm nhiệm', 'chính quy', 'đại học', 'thạc sĩ', 'tiến sĩ',
    'cử nhân', 'kỹ sư', 'bác sĩ', 'giáo viên', 'chuyên viên', 'công nhân', 'nhân viên',
    'kế toán', 'thủ quỹ', 'thư ký', 'hội trường', 'phòng họp',
    'biên hòa', 'long thành', 'long khánh', 'nhơn trạch', 'trảng bom', 'vĩnh cửu',
    'thống nhất', 'cẩm mỹ', 'xuân lộc', 'định quán', 'tân phú', 'bình dương',
    'hà nội', 'đà nẵng', 'cần thơ', 'hải phòng', 'nha trang', 'đà lạt', 'vũng tàu',
    'tây ninh', 'long an', 'chí minh', 'sài gòn',
    # Top missing compounds from 383-tab corpus audit (Gói 2)
    'chấp thuận', 'chủ nhiệm', 'chỉ định', 'dự thảo', 'xác nhận', 'công nghiệp',
    'triệu tập', 'tham gia', 'kiểm điểm', 'học tập', 'hỗ trợ', 'đăng ký', 'sao gửi',
    'giới thiệu', 'lý luận', 'kỹ thuật', 'kiến thức', 'đóng dấu', 'xem xét',
    'nông nghiệp', 'thời gian', 'gói thầu', 'lao động', 'phục vụ', 'nhận xét',
    'sử dụng', 'tấm gương', 'đổi tên', 'chào mừng', 'phòng chống', 'thay đổi',
    'hệ thống', 'sửa chữa', 'xét tặng', 'ngoại thương', 'chuyển giao', 'mua sắm',
    'phong trào', 'văn bản', 'phê chuẩn', 'điện máy', 'bảo lãnh', 'hướng tới',
    'xây lắp', 'đại diện', 'tổng cục', 'tiếp nhận', 'bàn giao', 'ban hành',
)

_EXPANDED_VI_COMPOUNDS = set()
for _phrase in _BASE_VI_COMPOUNDS:
    _EXPANDED_VI_COMPOUNDS |= expand_vi_tone_variants(_phrase)

_VI_COMPOUNDS = sorted(_EXPANDED_VI_COMPOUNDS, key=len, reverse=True)
_VI_COMPOUNDS_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ\u00A0])(' + '|'.join(re.escape(w) for w in _VI_COMPOUNDS) + r')(?![A-Za-zÀ-ỹ\u00A0])',
    re.IGNORECASE,
)
_VI_TITLE_PAIR_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ\u00A0])'
    r'([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ][a-zàáâãèéêìíòóôõùúăđĩũơưạ-ỹ]+) '
    r'([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ][a-zàáâãèéêìíòóôõùúăđĩũơưạ-ỹ]+)'
    r'(?![A-Za-zÀ-ỹ\u00A0])'
)
_VI_TRAILING_LETTER_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ])([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\u00A0]+) ([A-Z])(?![A-Za-zÀ-ỹ0-9])'
)
# Keep narrow columns (so_ky_hieu, tac_gia, ghi_chu) OUT of PROTECT_BREAK_KEYS so non-breaking spaces/hyphens NEVER force Word to split mid-word (e.g. BTC/TU, UBK/TTU, VPT/U, mộc đ/ỏ, DOANH NG/HIỆP)!
PROTECT_BREAK_KEYS = {'trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung'}


_TNR_12_TWIPS = {
    ' ': 60, '!': 80, '"': 98, '#': 120, '$': 120, '%': 200, '&': 187, "'": 43,
    '(': 80, ')': 80, '*': 120, '+': 135, ',': 60, '-': 80, '.': 60, '/': 67,
    '0': 120, '1': 120, '2': 120, '3': 120, '4': 120, '5': 120, '6': 120, '7': 120, '8': 120, '9': 120,
    ':': 67, ';': 67, '<': 135, '=': 135, '>': 135, '?': 107, '@': 221,
    'A': 173, 'B': 160, 'C': 160, 'D': 173, 'E': 147, 'F': 133, 'G': 173, 'H': 173,
    'I': 80,  'J': 93,  'K': 173, 'L': 147, 'M': 213, 'N': 173, 'O': 173, 'P': 133,
    'Q': 173, 'R': 160, 'S': 133, 'T': 147, 'U': 173, 'V': 173, 'W': 227, 'X': 173,
    'Y': 173, 'Z': 147, '_': 120,
    'a': 107, 'b': 120, 'c': 107, 'd': 120, 'e': 107, 'f': 80,  'g': 120, 'h': 120,
    'i': 67,  'j': 67,  'k': 120, 'l': 67,  'm': 184, 'n': 120, 'o': 120, 'p': 120,
    'q': 120, 'r': 80,  's': 93,  't': 67,  'u': 120, 'v': 120, 'w': 173, 'x': 120,
    'y': 120, 'z': 107,
    'Đ': 173, 'đ': 120, 'Ơ': 173, 'ơ': 127, 'Ư': 186, 'ư': 130,
}


def _est_code_width_twips(text, font_pt=12.0):
    """Exact Times New Roman rendered width (twips) calibrated against Win32 GDI times.ttf."""
    scale = float(font_pt or 12.0) / 12.0
    w = 0.0
    for ch in text:
        if ch in _TNR_12_TWIPS:
            w += _TNR_12_TWIPS[ch]
        elif ch == '\u00A0':
            w += 60.0
        elif ch == '\u2011':
            w += 80.0
        elif ch in ('\u200B', '\u2060'):
            continue
        else:
            decomp = unicodedata.normalize('NFD', ch)
            base = decomp[0] if decomp else ch
            if '\u031B' in decomp:
                base = {'o': 'ơ', 'O': 'Ơ', 'u': 'ư', 'U': 'Ư'}.get(base, base)
            w += _TNR_12_TWIPS.get(base, 160.0 if ch.isupper() else 115.0)
    return w * scale


_BASE_AUTHOR_ATOMIC_PHRASES = (
    # Party / governance / archival roles (strictly 2-word atomic units so narrow columns never split the core!)
    'Đảng ủy', 'Đảng bộ', 'Chi bộ', 'Tỉnh Ủy', 'Tỉnh đoàn', 'Cơ quan', 'Tiểu ban',
    'Nhân sự', 'Văn phòng', 'Tổ chức', 'Tuyên giáo', 'Chỉ đạo', 'Quản lý', 'Thẩm tra',
    'Giúp việc', 'Kiểm tra', 'Thực hiện', 'Tư cách', 'Đại biểu', 'Xác minh',
    'Giải quyết', 'Khiếu nại', 'Trung ương', 'Trung tâm', 'BCH Đoàn', 'Hội CCB', 'Đoàn KT',
    # Organizations & user-mandated semantic pairs
    'Công đoàn', 'Doanh nghiệp', 'Công ty', 'Cổ phần', 'Tín Nghĩa', 'Đô thị',
    'Công nghiệp', 'Thực phẩm', 'Phát triển', 'Điện lực', 'Viễn thông', 'Xăng dầu',
    'Đầu tư', 'Xây dựng', 'Vật liệu', 'Chi nhánh', 'Bến xe', 'Dịch vụ', 'Vận tải',
    'Bột giặt', 'Điện tử', 'Ô tô', 'Xổ số', 'Kiến thiết', 'Tổng hợp', 'Thành viên',
    'Bưu chính', 'Tập đoàn', 'TNHH MTV',
    # Places & proper brands
    'Đồng Nai', 'Biên Hòa', 'Việt Nam', 'Chí Minh',
    'Cường Thuận', 'Đinh Thuận', 'Trường Hải', 'Phú Cường',
)
_EXPANDED_AUTHOR_ATOMIC = set()
for _ap in _BASE_AUTHOR_ATOMIC_PHRASES:
    _EXPANDED_AUTHOR_ATOMIC |= expand_vi_tone_variants(_ap)
_AUTHOR_ATOMIC_PHRASES = sorted(_EXPANDED_AUTHOR_ATOMIC, key=len, reverse=True)
_AUTHOR_ATOMIC_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ])('
    + '|'.join(re.escape(p) for p in _AUTHOR_ATOMIC_PHRASES)
    + r'|(?:Chi bộ|Số|Đoàn)\s+\d+'
    + r')(?![A-Za-zÀ-ỹ])',
    re.IGNORECASE,
)
_AUTHOR_FORWARD_MODIFIERS = {
    'tổng', 'ban', 'tổ', 'khối', 'quỹ', 'khu', 'một', 'nam', 'các', 'và', 'tại',
}


def _format_author_for_word(author_text, col_w_twips, font_pt=12.0):
    """
    Wrap normalized Author column by Vietnamese semantic phrases so 2-word pairs like
    'Công đoàn', 'Doanh nghiệp', 'Tỉnh đoàn', 'Đồng Nai', 'Công ty', 'Tín Nghĩa',
    'Đô thị', 'Công nghiệp', 'Thực phẩm' NEVER split across lines, '&' breaks as
    'NHNN / &PTNT', '-' breaks cleanly right after '-' ('BCH- / ĐUKDN', 'KCN- / ĐBKDN'),
    and forward modifiers ('Tổng', 'Ban', 'Khối', 'Khu', 'và', ...) never dangle at line-end.
    """
    s = strip_vi_break_chars(author_text).strip()
    if not s or '\n' in s:
        return s
    avail_w = max(720.0, float(col_w_twips or 1500) - 96.0)
    pack_w = avail_w * 0.94  # slight safety margin so Word never unexpectedly re-wraps a packed line

    # Always glue 2-word atomic phrases with NBSP first (never split inside a semantic pair)
    glued = _AUTHOR_ATOMIC_RE.sub(lambda m: re.sub(r'\s+', '\u00A0', m.group(1)), s)

    if _est_code_width_twips(glued, font_pt) <= pack_w:
        if len(s) <= 8 and '-' in glued:
            return glued.replace('-', '\u2011')
        return glued

    # Tokenize into wrappable units respecting '-', '&', and regular spaces (keeping \u00A0 glued inside phrases)
    raw_units = []
    for sp_tok in glued.split(' '):
        if not sp_tok:
            continue
        dash_parts = sp_tok.split('-')
        for di, dp in enumerate(dash_parts):
            piece = dp + ('-' if di < len(dash_parts) - 1 else '')
            if not piece:
                continue
            if '&' in piece and _est_code_width_twips(piece, font_pt) > avail_w * 0.80:
                amp_parts = piece.split('&')
                for ai, ap in enumerate(amp_parts):
                    sub = ('&' if ai > 0 else '') + ap
                    if sub:
                        raw_units.append((sub, ai > 0))
            else:
                raw_units.append((piece, di > 0))

    # Greedy semantic phrase-packing with forward-modifier lookahead
    lines = []
    cur = ''
    n_u = len(raw_units)
    for idx_u, (unit_txt, attached_prev) in enumerate(raw_units):
        if not cur:
            cur = unit_txt
            continue
        is_tight_join = attached_prev and (cur.endswith('-') or unit_txt.startswith('&'))
        sep = '' if is_tight_join else ' '
        cand = cur + sep + unit_txt
        limit_w = (avail_w * 0.88) if is_tight_join else pack_w

        # Never strand a forward-binding modifier (Tổng, Ban, Khối, Khu, và, ...) at the end of a non-empty line,
        # UNLESS `cur` itself is a short connector ('và', 'các', 'tại') so 'và Khu' / 'các Khu' / 'tại TP.' stay paired!
        cur_low = cur.replace('\u00A0', ' ').rstrip(',:;.').lower()
        unit_low = unit_txt.replace('\u00A0', ' ').rstrip(',:;.').lower()
        if (not is_tight_join) and (cur_low not in ('và', 'các', 'tại')) and (unit_low in _AUTHOR_FORWARD_MODIFIERS or unit_low == 'hồ') and (idx_u + 1 < n_u):
            nxt_txt, nxt_att = raw_units[idx_u + 1]
            nxt_sep = '' if (nxt_att and (unit_txt.endswith('-') or nxt_txt.startswith('&'))) else ' '
            if _est_code_width_twips(cand + nxt_sep + nxt_txt, font_pt) > pack_w:
                lines.append(cur)
                cur = unit_txt
                continue

        if _est_code_width_twips(cand, font_pt) <= limit_w:
            cur = cand
        else:
            lines.append(cur)
            cur = unit_txt
    if cur:
        lines.append(cur)
    return '\n'.join(lines)


def _fit_cell_lines_to_width(tc_elem, col_w_twips, font_pt=12.0):
    """
    Safety guard for narrow columns (`tac_gia`, `so_ky_hieu`): if any single explicit line
    (such as an atomic 2-word phrase `Doanh\u00A0nghiệp-` when user narrows the column) slightly
    exceeds the inner cell width, split into 1 `<w:r>` per line and apply subtle OOXML `<w:w>`
    horizontal scale (clamped 80–97%) ONLY on the overflowing line so Word NEVER splits mid-phrase.
    """
    p_el = tc_elem.find(f'{W}p')
    if p_el is None:
        return
    runs = p_el.findall(f'{W}r')
    if len(runs) != 1:
        return
    src_r = runs[0]
    t_elems = src_r.findall(f'{W}t')
    if not t_elems:
        return
    lines = [(t.text or '') for t in t_elems]
    avail_w = max(720.0, float(col_w_twips or 1500) - 94.0)
    scales = []
    needs_split = False
    for ln in lines:
        lw = _est_code_width_twips(ln, font_pt)
        if lw > avail_w and lw > 0:
            pct = max(80, min(97, int((avail_w / lw) * 99.0)))
            scales.append(pct)
            needs_split = True
        else:
            scales.append(100)
    if not needs_split:
        return
    base_rpr = src_r.find(f'{W}rPr')
    p_el.remove(src_r)
    for idx_l, (ln, pct) in enumerate(zip(lines, scales)):
        new_r = ET.SubElement(p_el, f'{W}r')
        rpr = copy.deepcopy(base_rpr) if base_rpr is not None else ET.Element(f'{W}rPr')
        new_r.append(rpr)
        if pct < 100:
            w_el = rpr.find(f'{W}w')
            if w_el is None:
                w_el = ET.Element(f'{W}w')
                sz_el = rpr.find(f'{W}sz')
                if sz_el is not None:
                    rpr.insert(list(rpr).index(sz_el), w_el)
                else:
                    rpr.append(w_el)
            w_el.set(f'{W}val', str(pct))
        t_el = ET.SubElement(new_r, f'{W}t')
        t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t_el.text = ln
        if idx_l < len(lines) - 1:
            ET.SubElement(new_r, f'{W}br')


def _format_doc_code_for_word(raw_code, col_w_twips, font_pt=12.5):
    """
    Format column `so_ky_hieu` cleanly for Word:
    - Fits on 1 line -> keep on 1 line with regular '-' and '/\u2060' (never locks '-' with \u2011!).
    - Too wide for column -> break right after first '-' (e.g. `6314-\nCV/BTCTU`, `2048-\nCV/UBKTTU`, `3915-\nCV/VPTU`, `4102-\nCV/BTGTU`)!
    - If RHS after '-' is still too wide -> break at '/' or secondary '-' so acronyms NEVER split mid-word.
    """
    code = strip_vi_break_chars(raw_code).strip()
    if not code or '\n' in code:
        return code
    avail_w = max(700.0, float(col_w_twips or 1500) - 105.0)
    if _est_code_width_twips(code, font_pt) <= avail_w:
        # Fits on 1 line: leave '-' breakable (fallback) and glue '/' to acronym so it never breaks mid-acronym
        return code.replace('/', '/\u2060') if '-' in code else code

    # Too wide for 1 line -> prefer breaking cleanly right after leading number + '-' (e.g. 6314-\nCV/BTCTU)
    m_dash = re.match(r'^(\d+[A-Za-zÀ-ỹ]?-)(\S+)$', code)
    if m_dash:
        head, tail = m_dash.group(1), m_dash.group(2)
        if _est_code_width_twips(tail, font_pt) <= avail_w * 1.04:
            return head + '\n' + tail.replace('/', '/\u2060')
        # Tail itself is still very long (e.g. 189-BC/BTCĐUK-KNĐ) -> break after '/' first
        if '/' in tail:
            p1, p2 = tail.split('/', 1)
            cand_top = head + p1 + '/'
            if _est_code_width_twips(cand_top, font_pt) <= avail_w * 1.04:
                return cand_top + '\n' + p2
            return head + '\n' + p1 + '/\n' + p2
        return head + '\n' + tail

    # No leading '-' (e.g. 05/2020/QĐ-UBND) -> break cleanly at '/' or '-'
    if '/' in code:
        parts = code.split('/')
        lines = []
        cur = parts[0]
        for idx_p, part in enumerate(parts[1:], 1):
            sep = '/'
            cand = cur + sep + part
            if _est_code_width_twips(cand, font_pt) <= avail_w:
                cur = cand
            else:
                lines.append(cur + sep)
                cur = part
        lines.append(cur)
        return '\n'.join(lines)
    return code


def strip_vi_break_chars(text):
    """Strip invisible break-protection characters back to plain ASCII space/hyphen."""
    return str(text or '').replace('\u00A0', ' ').replace('\u2011', '-').replace('\u2060', '')


def _protect_doc_code_dash_match(m):
    rhs = m.group(3)
    # Require at least one letter in RHS so numeric math ranges like '10 - 20' are untouched
    if not re.search(r'[A-Za-zÀ-ỹ]', rhs):
        return m.group(0)
    tok = m.group(0)
    tok = tok.replace('-', '\u2011').replace('–', '\u2011').replace(' ', '\u00A0').replace('/', '/\u2060')
    return tok


def _protect_doc_code_colon_match(m):
    return m.group(1).replace(' ', '\u00A0').replace('-', '\u2011').replace('/', '/\u2060')


def _protect_doc_code_slash_match(m):
    return m.group(1).replace('/', '/\u2060').replace('-', '\u2011')


def _protect_title_pair_match(m):
    w1, w2 = m.group(1), m.group(2)
    if w1.lower() == w2.lower():
        return m.group(0)
    return w1 + '\u00A0' + w2


def _protect_trailing_letter_match(m):
    head, tail = m.group(1), m.group(2)
    if len(head) <= 14:
        return head + '\u00A0' + tail
    return m.group(0)


def _protect_orphan_line(line):
    tokens = line.split(' ')
    if len(tokens) < 4:
        return line
    last_tok = tokens[-1]
    prev_tok = tokens[-2]
    if (
        last_tok
        and prev_tok
        and len(last_tok) <= 8
        and '\u00A0' not in last_tok
        and '\u00A0' not in prev_tok
        and (len(prev_tok) + 1 + len(last_tok)) <= 15
    ):
        tokens[-2] = prev_tok + '\u00A0' + last_tok
        tokens.pop()
    return ' '.join(tokens)


def protect_vi_text_breaks(text):
    """
    5-layer idempotent Vietnamese non-breaking typography engine:
      1. Document reference codes (170-QĐ/TW), v/v, đ/c, tight year ranges (2020-2025)
      2. Archival prefixes + numbers/dates, number + time unit (6 tháng), Cty CP/TNHH
      3. Curated 2-syllable Vietnamese compounds with auto old/new tone variants
      4. Structural Title-Case 2-word proper nouns (Đồng Tiến, Phú Cường A)
      5. Last-2-word orphan (widow) guard per line
    """
    s = unicodedata.normalize('NFC', str(text or ''))
    if not s:
        return s
    # Idempotency reset: normalize any prior invisible break-protection chars first
    s = strip_vi_break_chars(s)
    # Layer 1: doc codes (-/=, :, /, attached letters), Roman/year, v/v, đ/c, tight year ranges
    s = _VI_DOC_CODE_DASH_RE.sub(_protect_doc_code_dash_match, s)
    s = _VI_DOC_CODE_COLON_RE.sub(_protect_doc_code_colon_match, s)
    s = _VI_DOC_CODE_SLASH_RE.sub(_protect_doc_code_slash_match, s)
    s = _VI_ROMAN_YEAR_RE.sub(lambda m: m.group(1) + '/\u2060' + m.group(2), s)
    s = _VI_SLASH_ABBR_RE.sub(lambda m: m.group(1)[0] + '/\u2060' + m.group(1)[2], s)
    s = _VI_YEAR_RANGE_RE.sub(lambda m: m.group(1) + '\u2011' + m.group(2), s)
    s = _VI_DATE_RANGE_RE.sub(lambda m: m.group(1).replace('/', '/\u2060') + '\u2011' + m.group(2).replace('/', '/\u2060'), s)
    # Layer 2: prefixes + numbers/Roman, number + time units, enterprise/bank abbreviations
    s = _VI_PREFIX_NUM_RE.sub(lambda m: re.sub(r'\s+', '\u00A0', m.group(1)) + '\u00A0', s)
    s = _VI_NUM_UNIT_RE.sub(lambda m: m.group(1) + '\u00A0' + m.group(2), s)
    s = _VI_ENTERPRISE_ABBR_RE.sub(lambda m: re.sub(r'\s+', '\u00A0', m.group(0)), s)
    # Layer 3: expanded 2-syllable compounds (with tone variants)
    s = _VI_COMPOUNDS_RE.sub(lambda m: m.group(1).replace(' ', '\u00A0'), s)
    # Layer 4: structural Title-Case proper noun pairs + trailing single uppercase letter
    s = _VI_TITLE_PAIR_RE.sub(_protect_title_pair_match, s)
    s = _VI_TRAILING_LETTER_RE.sub(_protect_trailing_letter_match, s)
    # Layer 5: last-2-word orphan guard per line
    if '\n' in s:
        s = '\n'.join(_protect_orphan_line(ln) for ln in s.split('\n'))
    else:
        s = _protect_orphan_line(s)
    return s


def _set_para_text(p_elem, text, strip_numpr=False):
    rpr = _get_first_rpr(p_elem)
    ppr = p_elem.find(f'{W}pPr')
    if strip_numpr and ppr is not None:
        numpr = ppr.find(f'{W}numPr')
        if numpr is not None:
            ppr.remove(numpr)

    for child in list(p_elem):
        if child.tag != f'{W}pPr':
            p_elem.remove(child)

    if text is not None and str(text) != '':
        clean = _clean_xml_text(text)
        run = ET.SubElement(p_elem, f'{W}r')
        if rpr is not None:
            run.append(rpr)
        lines = clean.split('\n')
        for idx, line in enumerate(lines):
            if idx > 0:
                ET.SubElement(run, f'{W}br')
            t = ET.SubElement(run, f'{W}t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = line


_MLVB_NO_BREAK_PHRASES = [
    r'ĐẢNG ỦY KHỐI DOANH NGHIỆP(?:\s+TỈNH)?',
    r'ĐẢNG BỘ KHỐI DOANH NGHIỆP(?:\s+TỈNH)?',
    r'ĐẠI HỘI ĐẠI BIỂU',
    r'BAN CHẤP HÀNH',
    r'BAN THƯỜNG VỤ',
    r'BAN THƯỜNG TRỰC',
    r'TIỂU BAN NHÂN SỰ',
    r'PHÓ BÍ THƯ',
    r'CHỦ NHIỆM',
    r'LẦN THỨ\s+[IVX\d]+',
    r'KHÓA\s+[IVX\d]+',
    r'NHIỆM KỲ\s+\d{4}\s*[–\-]\s*\d{4}',
    r'\d{4}\s*[–\-]\s*\d{4}',
    r'TỪ\s+(?:THÁNG|NGÀY|NĂM)\s+[\d/]+',
    r'ĐẾN\s+(?:THÁNG|NGÀY|NĂM)\s+[\d/]+',
    r'THÁNG,\s*QUÝ,\s*6\s*THÁNG(?:,\s*9\s*THÁNG)?(?:,\s*NĂM)?',
    r'TIÊU CHUẨN CHÍNH TRỊ',
    r'CÔNG TÁC CÁN BỘ',
    r'XÂY DỰNG ĐẢNG',
    r'CHƯƠNG TRÌNH HÀNH ĐỘNG',
    r'BÁO CÁO CHÍNH TRỊ',
    r'BÁO CÁO KIỂM ĐIỂM',
    r'HƯỚNG DẪN',
    r'CHUẨN BỊ',
]

_MLVB_PREFER_BEFORE = [
    (r'^(?:TRÌNH|CHUẨN BỊ|DỰ)\s+ĐẠI HỘI\b', -650.0),
    (r'^LẦN THỨ\s+[IVX\d]+,\s*NHIỆM KỲ\b', -620.0),
    (r'^KHÓA\s+[IVX\d]+,\s*NHIỆM KỲ\b', -580.0),
    (r'^NHIỆM KỲ\s+\d{4}\b', -420.0),
    (r'^TỪ\s+(?:THÁNG|NGÀY|NĂM)\s+\d', -550.0),
    (r'^VÀ\s+TIỂU BAN\b', -520.0),
    (r'^VÀ\s+CÁC\b', -320.0),
    (r'^HƯỚNG DẪN\b', -380.0),
    (r'^VỀ\s+(?:VIỆC|CÔNG TÁC|TIÊU CHUẨN|THÀNH LẬP|KẾT LUẬN|KIỂM TRA|SƠ KẾT|CHUYÊN ĐỀ|CHẾ ĐỘ|BIÊN SOẠN|NHẬN XÉT|BAN HÀNH)\b', -340.0),
    (r'^VỀ\s+', -220.0),
]


def _smart_wrap_mlvb_title(raw_text, is_landscape=True):
    """Force UPPERCASE and apply balanced semantic Vietnamese line-wrapping for MLVB headings."""
    s = str(raw_text or '').strip().upper()
    if not s:
        return ''
    max_chars = 92 if is_landscape else 60
    out_lines = []
    for raw_para in s.split('\n'):
        para = re.sub(r'\s+', ' ', raw_para).strip()
        if not para:
            continue
        if len(para) <= max_chars:
            out_lines.append(para)
            continue

        words = para.split(' ')
        n = len(words)
        starts, ends = [], []
        pos = 0
        for w in words:
            starts.append(pos)
            pos += len(w)
            ends.append(pos)
            pos += 1

        protected = set()
        for pat in _MLVB_NO_BREAK_PHRASES:
            for m in re.finditer(pat, para):
                ms, me = m.start(), m.end()
                for wi in range(1, n):
                    if ms < starts[wi] < me:
                        protected.add(wi)

        break_bonus = [0.0] * (n + 1)
        for wi in range(1, n):
            prev_w = words[wi - 1]
            tail_str = para[starts[wi]:]
            b = 0.0
            if prev_w.endswith(';'):
                b -= 950.0
            elif prev_w.endswith(','):
                b -= 380.0
            elif prev_w.endswith(':'):
                b -= 300.0
            for pat, bonus in _MLVB_PREFER_BEFORE:
                if re.match(pat, tail_str):
                    b = min(b, bonus) if b < 0 else (b + bonus)
                    break
            if wi in protected and not prev_w.endswith(';') and not prev_w.endswith(','):
                b += 900.0
            break_bonus[wi] = b

        def _solve_k(k_lines):
            INF = 1e18
            dp = [[INF] * (n + 1) for _ in range(k_lines + 1)]
            parent = [[-1] * (n + 1) for _ in range(k_lines + 1)]
            dp[0][0] = 0.0
            target = len(para) / float(k_lines)
            for l in range(1, k_lines + 1):
                for j in range(l, n + 1):
                    for i in range(l - 1, j):
                        if dp[l - 1][i] >= INF:
                            continue
                        line_len = ends[j - 1] - starts[i]
                        if line_len > max_chars:
                            continue
                        diff = line_len - target
                        cost = dp[l - 1][i] + (diff * diff) * 0.22
                        if line_len < 22 and l == k_lines and not re.match(r'^(?:LẦN THỨ|KHÓA|NHIỆM KỲ|TỪ\s+THÁNG)', para[starts[i]:]):
                            cost += 1200.0
                        elif line_len < 28:
                            cost += 450.0
                        if j < n:
                            cost += break_bonus[j]
                        if cost < dp[l][j]:
                            dp[l][j] = cost
                            parent[l][j] = i
            if dp[k_lines][n] >= INF:
                return None, INF
            lines = []
            cur = n
            for l in range(k_lines, 0, -1):
                prev = parent[l][cur]
                lines.append(' '.join(words[prev:cur]))
                cur = prev
            lines.reverse()
            return lines, dp[k_lines][n]

        min_k = max(2, (len(para) + max_chars - 1) // max_chars)
        best_lines = None
        for k_try in range(min_k, min_k + 4):
            cand, c_val = _solve_k(k_try)
            if cand is not None:
                best_lines = cand
                if k_try < 4 and len(para) >= max_chars * (k_try - 0.15):
                    cand2, c_val2 = _solve_k(k_try + 1)
                    if cand2 is not None and c_val2 + 250.0 < c_val:
                        best_lines = cand2
                break
        if best_lines:
            out_lines.extend(best_lines)
        else:
            out_lines.append(para)
    # Keep year ranges (2015 – 2020, 2015 - 2020, 2015-2020) glued on one line inside Word
    joined = '\n'.join(out_lines)
    joined = re.sub(
        r'(\b(?:19|20)\d{2})\s*([–—\-])\s*((?:19|20)\d{2}\b)',
        lambda m: f'{m.group(1)}\u2011{m.group(3)}',
        joined,
    )
    return joined


def _normalize_mlvb_titles(titles_list, is_landscape=True):
    """Normalize MLVB title objects: force UPPERCASE + semantic line-wrap + crisp compact spacing."""
    out = []
    for item in (titles_list or []):
        if isinstance(item, str):
            it = {'text': item, 'bold': True, 'size': 14, 'align': 'center'}
        elif isinstance(item, dict):
            it = dict(item)
        else:
            continue
        raw = str(it.get('text', '') or '').strip()
        if not raw:
            continue
        it['text'] = _smart_wrap_mlvb_title(raw, is_landscape=is_landscape)
        if 'bold' not in it:
            it['bold'] = True
        if not it.get('size'):
            it['size'] = 14
        out.append(it)
    return out


def _build_styled_title_para(proto_p, item):
    """Build a single styled title paragraph cloned from proto_p."""
    txt = str(item.get('text', '')).strip()
    if not txt:
        return None
    p_el = copy.deepcopy(proto_p)
    _set_para_text(p_el, txt)
    pPr = p_el.find(f'{W}pPr')
    if pPr is None:
        pPr = ET.Element(f'{W}pPr')
        p_el.insert(0, pPr)
    jc = pPr.find(f'{W}jc')
    if jc is None:
        jc = ET.SubElement(pPr, f'{W}jc')
    jc.set(f'{W}val', _norm_w_jc(item.get('align'), 'center'))
    sp = pPr.find(f'{W}spacing')
    if sp is None:
        sp = ET.SubElement(pPr, f'{W}spacing')
    sp.set(f'{W}before', '0')
    sp.set(f'{W}after', '40')
    sp.set(f'{W}line', '264')
    sp.set(f'{W}lineRule', 'auto')

    sz_val = str(int(round(float(item.get('size', 14)) * 2)))
    for r_el in p_el.findall(f'{W}r'):
        rPr = r_el.find(f'{W}rPr')
        if rPr is None:
            rPr = ET.Element(f'{W}rPr')
            r_el.insert(0, rPr)
        for b_tag in (f'{W}b', f'{W}bCs'):
            b_el = rPr.find(b_tag)
            if item.get('bold', True):
                if b_el is None:
                    b_el = ET.SubElement(rPr, b_tag)
                elif f'{W}val' in b_el.attrib:
                    del b_el.attrib[f'{W}val']
            else:
                if b_el is None:
                    b_el = ET.SubElement(rPr, b_tag)
                b_el.set(f'{W}val', '0')
        for i_tag in (f'{W}i', f'{W}iCs'):
            i_el = rPr.find(i_tag)
            if item.get('italic', False):
                if i_el is None:
                    ET.SubElement(rPr, i_tag)
            elif i_el is not None:
                rPr.remove(i_el)
        u_el = rPr.find(f'{W}u')
        if item.get('underline', False):
            if u_el is None:
                u_el = ET.SubElement(rPr, f'{W}u')
            u_el.set(f'{W}val', 'single')
        elif u_el is not None:
            rPr.remove(u_el)
        for s_tag in (f'{W}sz', f'{W}szCs'):
            s_el = rPr.find(s_tag)
            if s_el is None:
                s_el = ET.SubElement(rPr, s_tag)
            s_el.set(f'{W}val', sz_val)
        col_hex = str(item.get('color') or '').lstrip('#').upper()
        if len(col_hex) == 6:
            c_el = rPr.find(f'{W}color')
            if c_el is None:
                c_el = ET.SubElement(rPr, f'{W}color')
            c_el.set(f'{W}val', col_hex)
        font_name = str(item.get('font') or '').strip()
        if font_name:
            rf = rPr.find(f'{W}rFonts')
            if rf is None:
                rf = ET.SubElement(rPr, f'{W}rFonts')
            for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
                rf.set(f'{W}{a}', font_name)
    return p_el


def _apply_styled_titles(body, titles_list):
    """
    Replace all title paragraphs before the first <w:tbl> with the dynamic styled list:
    titles_list = [{'text': ..., 'bold': True, 'italic': False, 'underline': False, 'size': 14, 'align': 'center'}, ...]
    """
    if not titles_list:
        return
    tbl = body.find(f'{W}tbl')
    if tbl is None:
        return
    existing = []
    for ch in list(body):
        if ch is tbl:
            break
        if ch.tag == f'{W}p':
            txt = ''.join(x.text or '' for x in ch.findall(f'.//{W}t')).strip()
            if txt:
                existing.append(ch)
    if not existing:
        return
    proto_p = copy.deepcopy(existing[0])
    insert_idx = list(body).index(existing[0])
    for p in existing:
        body.remove(p)

    inserted = 0
    for item in titles_list:
        p_el = _build_styled_title_para(proto_p, item)
        if p_el is not None:
            body.insert(insert_idx + inserted, p_el)
            inserted += 1


def _set_cell_text(tc_elem, text, strip_numpr=False):
    paras = tc_elem.findall(f'{W}p')
    if not paras:
        p = ET.SubElement(tc_elem, f'{W}p')
        _set_para_text(p, text, strip_numpr=strip_numpr)
        return
    first_p = paras[0]
    for extra_p in paras[1:]:
        tc_elem.remove(extra_p)
    _set_para_text(first_p, text, strip_numpr=strip_numpr)


def _set_tc_width(tc_elem, width_twips):
    tcPr = tc_elem.find(f'{W}tcPr')
    if tcPr is None:
        tcPr = ET.Element(f'{W}tcPr')
        tc_elem.insert(0, tcPr)
    tcW = tcPr.find(f'{W}tcW')
    if tcW is None:
        tcW = ET.SubElement(tcPr, f'{W}tcW')
    tcW.set(f'{W}w', str(int(width_twips)))
    tcW.set(f'{W}type', 'dxa')


def _set_tc_align(tc_elem, align):
    p = tc_elem.find(f'{W}p')
    if p is None:
        return
    pPr = p.find(f'{W}pPr')
    if pPr is None:
        pPr = ET.Element(f'{W}pPr')
        p.insert(0, pPr)
    jc = pPr.find(f'{W}jc')
    if jc is None:
        jc = ET.SubElement(pPr, f'{W}jc')
    jc.set(f'{W}val', _norm_w_jc(align, 'left'))


def _compute_twip_widths(columns, total_twips):
    """Distribute total_twips proportionally across columns based on width_pct."""
    pcts = [max(3.5, float(c.get('width_pct') or 10.0)) for c in columns]
    s = sum(pcts) or 100.0
    widths = [int(round(total_twips * p / s)) for p in pcts]
    if widths:
        widths[-1] += total_twips - sum(widths)
    return widths


def _rebuild_tbl_grid(tbl, col_widths, tbl_ind=0, center_tbl=True, tight_cell_mar=True):
    total_w = sum(col_widths)
    tblPr = tbl.find(f'{W}tblPr')
    if tblPr is not None:
        tblW = tblPr.find(f'{W}tblW')
        if tblW is None:
            tblW = ET.SubElement(tblPr, f'{W}tblW')
        tblW.set(f'{W}w', str(total_w))
        tblW.set(f'{W}type', 'dxa')
        if center_tbl:
            jc = tblPr.find(f'{W}jc')
            if jc is None:
                jc = ET.SubElement(tblPr, f'{W}jc')
            jc.set(f'{W}val', 'center')
        ind_el = tblPr.find(f'{W}tblInd')
        if tbl_ind is not None:
            if ind_el is not None:
                ind_el.set(f'{W}w', str(tbl_ind))
                ind_el.set(f'{W}type', 'dxa')
        layout = tblPr.find(f'{W}tblLayout')
        if layout is None:
            layout = ET.SubElement(tblPr, f'{W}tblLayout')
        layout.set(f'{W}type', 'fixed')
        if tight_cell_mar:
            # Tighten cell padding (45 twips ~0.8mm L/R instead of Word default 108 twips ~1.9mm) -> reclaims >2.2cm across 10 cols!
            for old_cm in list(tblPr.findall(f'{W}tblCellMar')):
                tblPr.remove(old_cm)
            cm = ET.SubElement(tblPr, f'{W}tblCellMar')
            for side, val in (('top', '40'), ('left', '45'), ('bottom', '40'), ('right', '45')):
                s_el = ET.SubElement(cm, f'{W}{side}')
                s_el.set(f'{W}w', val)
                s_el.set(f'{W}type', 'dxa')
    tblGrid = tbl.find(f'{W}tblGrid')
    if tblGrid is not None:
        for ch in list(tblGrid):
            tblGrid.remove(ch)
        for w in col_widths:
            gc = ET.SubElement(tblGrid, f'{W}gridCol')
            gc.set(f'{W}w', str(w))


_COMPACT_HDR_LABELS = {
    'so_ky_hieu': ('Số, ký hiệu', 'Số,\nký hiệu'),
    'ngay_thang': ('Ngày tháng', 'Ngày\ntháng'),
    'ban_goc_chinh': ('Bản gốc/Bản chính', 'Bản gốc/\nBản chính'),
    'ban_sao': ('Bản sao', 'Bản\nsao'),
    'do_mat': ('Độ mật', 'Độ\nmật'),
    'so_trang': ('Trang số', 'Trang\nsố'),
    'ghi_chu': ('Ghi chú', 'Ghi\nchú'),
}


def _build_dynamic_header_row(orig_hdr_tr, columns, col_widths, force_sz_val=None):
    """Rebuild header row with exact column count, custom titles, crisp multi-line narrow headers, and widths."""
    tcs = orig_hdr_tr.findall(f'{W}tc')
    proto_tc = copy.deepcopy(tcs[1] if len(tcs) > 1 else tcs[0])
    for old_tc in tcs:
        orig_hdr_tr.remove(old_tc)
    for col, w in zip(columns, col_widths):
        tc = copy.deepcopy(proto_tc)
        _set_tc_width(tc, w)
        raw_lbl = str(col.get('label', '') or '')
        if '\n' not in raw_lbl:
            ck = str(col.get('key', '') or '')
            if ck in _COMPACT_HDR_LABELS and re.sub(r'\s+', ' ', raw_lbl.strip()).lower() == _COMPACT_HDR_LABELS[ck][0].lower():
                raw_lbl = _COMPACT_HDR_LABELS[ck][1]
            elif ck == 'ban_goc_chinh' and '/' in raw_lbl:
                raw_lbl = re.sub(r'\s*/\s*', '/\n', raw_lbl.strip(), count=1)
        _set_cell_text(tc, raw_lbl, strip_numpr=True)
        _set_tc_align(tc, 'center')
        _set_tc_valign(tc, 'center')
        if force_sz_val:
            for r_el in tc.findall(f'.//{W}r'):
                rPr = r_el.find(f'{W}rPr')
                if rPr is None:
                    rPr = ET.Element(f'{W}rPr')
                    r_el.insert(0, rPr)
                for tag in (f'{W}sz', f'{W}szCs'):
                    sz_el = rPr.find(tag)
                    if sz_el is None:
                        sz_el = ET.SubElement(rPr, tag)
                    sz_el.set(f'{W}val', str(force_sz_val))
        orig_hdr_tr.append(tc)


def _apply_cell_style_docx(tc_elem, st):
    """Apply custom per-cell formatting (bold, italic, underline, color, size, align) to a Word table cell."""
    if not st:
        return
    if st.get('align'):
        _set_tc_align(tc_elem, st['align'])
    if st.get('lineHeight'):
        try:
            lh_val = str(int(round(float(st['lineHeight']) * 240)))
            for p_el in tc_elem.findall(f'{W}p'):
                pPr = p_el.find(f'{W}pPr')
                if pPr is None:
                    pPr = ET.Element(f'{W}pPr')
                    p_el.insert(0, pPr)
                sp = pPr.find(f'{W}spacing')
                if sp is None:
                    sp = ET.SubElement(pPr, f'{W}spacing')
                sp.set(f'{W}line', lh_val)
                sp.set(f'{W}lineRule', 'auto')
        except Exception:
            pass
    for r_el in tc_elem.findall(f'.//{W}r'):
        rPr = r_el.find(f'{W}rPr')
        if rPr is None:
            rPr = ET.Element(f'{W}rPr')
            r_el.insert(0, rPr)
        if 'bold' in st:
            for b_tag in (f'{W}b', f'{W}bCs'):
                b_el = rPr.find(b_tag)
                if st['bold']:
                    if b_el is None:
                        ET.SubElement(rPr, b_tag)
                    elif f'{W}val' in b_el.attrib:
                        del b_el.attrib[f'{W}val']
                else:
                    if b_el is None:
                        b_el = ET.SubElement(rPr, b_tag)
                    b_el.set(f'{W}val', '0')
        if 'italic' in st:
            for i_tag in (f'{W}i', f'{W}iCs'):
                i_el = rPr.find(i_tag)
                if st['italic']:
                    if i_el is None:
                        ET.SubElement(rPr, i_tag)
                elif i_el is not None:
                    rPr.remove(i_el)
        if 'underline' in st:
            u_el = rPr.find(f'{W}u')
            if st['underline']:
                if u_el is None:
                    u_el = ET.SubElement(rPr, f'{W}u')
                u_el.set(f'{W}val', 'single')
            elif u_el is not None:
                rPr.remove(u_el)
        if st.get('size'):
            sz_val = str(int(round(float(st['size']) * 2)))
            for s_tag in (f'{W}sz', f'{W}szCs'):
                s_el = rPr.find(s_tag)
                if s_el is None:
                    s_el = ET.SubElement(rPr, s_tag)
                s_el.set(f'{W}val', sz_val)
        col_hex = str(st.get('color') or '').lstrip('#').upper()
        if len(col_hex) == 6:
            c_el = rPr.find(f'{W}color')
            if c_el is None:
                c_el = ET.SubElement(rPr, f'{W}color')
            c_el.set(f'{W}val', col_hex)
        font_name = str(st.get('font') or '').strip()
        if font_name:
            rf = rPr.find(f'{W}rFonts')
            if rf is None:
                rf = ET.SubElement(rPr, f'{W}rFonts')
            for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
                rf.set(f'{W}{a}', font_name)


def _set_tc_valign(tc, valign):
    """Set Word table cell vertical alignment: 'top' | 'center' | 'bottom'."""
    val_map = {'top': 'top', 'middle': 'center', 'center': 'center', 'bottom': 'bottom'}
    wval = val_map.get(str(valign or '').lower())
    if not wval:
        return
    tcPr = tc.find(f'{W}tcPr')
    if tcPr is None:
        tcPr = ET.SubElement(tc, f'{W}tcPr')
    for old in tcPr.findall(f'{W}vAlign'):
        tcPr.remove(old)
    va = ET.SubElement(tcPr, f'{W}vAlign')
    va.set(f'{W}val', wval)


TOP_VALIGN_KEYS = {'trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung'}


def _build_dynamic_data_row(proto_tr, columns, col_widths, cell_values, keep_stt_numpr=True, cell_styles=None):
    """Build a table data row matching arbitrary dynamic columns without breaking layout."""
    row_el = copy.deepcopy(proto_tr)
    orig_tcs = row_el.findall(f'{W}tc')
    proto_stt_tc = copy.deepcopy(orig_tcs[0])
    proto_data_tc = copy.deepcopy(orig_tcs[1] if len(orig_tcs) > 1 else orig_tcs[0])
    for old_tc in orig_tcs:
        row_el.remove(old_tc)

    cell_styles = cell_styles or {}
    for col, w, val in zip(columns, col_widths, cell_values):
        is_stt = bool(col.get('is_stt'))
        tc = copy.deepcopy(proto_stt_tc if (is_stt and keep_stt_numpr) else proto_data_tc)
        _set_tc_width(tc, w)
        if is_stt and keep_stt_numpr:
            _set_cell_text(tc, '', strip_numpr=False)
            _set_tc_valign(tc, 'center')
        else:
            k_col = col.get('key')
            disp_val = protect_vi_text_breaks(val) if k_col in PROTECT_BREAK_KEYS else val
            if k_col == 'so_ky_hieu' and disp_val:
                cell_sz = float((cell_styles.get(k_col) or {}).get('size') or 12.0)
                disp_val = _format_doc_code_for_word(disp_val, w, font_pt=cell_sz)
            elif k_col == 'tac_gia' and disp_val:
                cell_sz = float((cell_styles.get(k_col) or {}).get('size') or 12.0)
                disp_val = _format_author_for_word(disp_val, w, font_pt=cell_sz)
            elif k_col == 'so_trang' and disp_val and '/' in disp_val and '\n' not in disp_val:
                # Never split digits mid-number (140/15 / 0) -> break cleanly right after "/" (140/ \n 150) when >= 6 chars
                if len(disp_val) >= 6:
                    disp_val = re.sub(r'\s*/\s*', '/\n', disp_val)
                else:
                    disp_val = disp_val.replace('/', '/\u200B')
            _set_cell_text(tc, disp_val, strip_numpr=True)
            _set_tc_align(tc, col.get('align') or ('left' if k_col in TOP_VALIGN_KEYS else 'center'))
            default_va = 'top' if k_col in TOP_VALIGN_KEYS else 'middle'
            custom_va = (cell_styles.get(k_col) or {}).get('valign')
            _set_tc_valign(tc, custom_va or default_va)
            if k_col in cell_styles:
                _apply_cell_style_docx(tc, cell_styles[k_col])
            if k_col in ('tac_gia', 'so_ky_hieu') and disp_val:
                cell_sz = float((cell_styles.get(k_col) or {}).get('size') or 12.0)
                _fit_cell_lines_to_width(tc, w, font_pt=cell_sz)
        row_el.append(tc)
    return row_el


# ==============================================================================
# KHUÔN 1: MỤC LỤC TÀI LIỆU VĂN BẢN
# Exact A4 Portrait | Margins: Top 2cm, Bottom 2cm, Left 2cm, Right 1.4cm
# Dynamic columns supported (add/delete/rename) | Auto STT (<w:numPr>) + Footer
# ==============================================================================
DEFAULT_MLVB_COLS = [
    {'key': 'stt', 'label': 'STT', 'width_pct': 4.0, 'align': 'center', 'is_stt': True},
    {'key': 'so_ky_hieu', 'label': 'Số,\nký hiệu', 'width_pct': 11.5, 'align': 'center'},
    {'key': 'ngay_thang', 'label': 'Ngày\ntháng', 'width_pct': 9.5, 'align': 'center'},
    {'key': 'trich_yeu', 'label': 'Tên loại và trích yếu', 'width_pct': 35.5, 'align': 'left'},
    {'key': 'tac_gia', 'label': 'Tác giả', 'width_pct': 10.5, 'align': 'center'},
    {'key': 'ban_goc_chinh', 'label': 'Bản gốc/\nBản chính', 'width_pct': 7.2, 'align': 'center'},
    {'key': 'ban_sao', 'label': 'Bản\nsao', 'width_pct': 5.0, 'align': 'center'},
    {'key': 'do_mat', 'label': 'Độ\nmật', 'width_pct': 4.8, 'align': 'center'},
    {'key': 'so_trang', 'label': 'Trang\nsố', 'width_pct': 6.0, 'align': 'center'},
    {'key': 'ghi_chu', 'label': 'Ghi\nchú', 'width_pct': 6.0, 'align': 'center'},
]


def _resolve_margins_twips(data, default_left_cm=1.5, default_right_cm=1.5, default_top_cm=1.5, default_bottom_cm=1.5):
    """Read optional margins_cm={left,right,top,bottom} from payload and return (top, bottom, left, right) in twips."""
    m = data.get('margins_cm') or {}
    def _to_twips(val, fallback_cm):
        try:
            cm = float(val)
            cm = max(0.4, min(5.0, cm))
        except Exception:
            cm = fallback_cm
        return int(round(cm * 566.929))
    return (
        _to_twips(m.get('top'), default_top_cm),
        _to_twips(m.get('bottom'), default_bottom_cm),
        _to_twips(m.get('left'), default_left_cm),
        _to_twips(m.get('right'), default_right_cm),
    )


def _filter_kept_rows(rows, data_keys):
    """Keep rows with content, _merges, or covered by an earlier row's vertical rowspan."""
    kept = []
    remain = 0
    for r in rows:
        if not isinstance(r, dict):
            continue
        merges = r.get('_merges') if isinstance(r.get('_merges'), dict) else {}
        has_merge = False
        max_rs_here = 1
        for m in merges.values():
            if not isinstance(m, dict):
                continue
            try:
                cs = int(m.get('cs') or 1)
                rs = int(m.get('rs') or 1)
            except (TypeError, ValueError):
                continue
            if cs > 1 or rs > 1:
                has_merge = True
            if rs > max_rs_here:
                max_rs_here = rs
        is_group = bool(r.get('is_group'))
        has_content = is_group or any(str(r.get(k, '')).strip() for k in data_keys)
        if not has_content and not has_merge and remain <= 0:
            continue
        kept.append(r)
        if remain > 0:
            remain -= 1
        if has_merge and not is_group and (max_rs_here - 1) > remain:
            remain = max_rs_here - 1
    return kept


def _apply_table_merges_docx(tbl, kept_rows, columns, data_start_row_idx):
    """Apply 2D cell merges (_merges: {col_key: {cs, rs}}) onto rendered Word table rows."""
    if not kept_rows or not columns:
        return
    trs = tbl.findall(f'{W}tr')
    n_cols = len(columns)
    key_to_idx = {c['key']: i for i, c in enumerate(columns)}

    tblGrid = tbl.find(f'{W}tblGrid')
    col_widths = []
    if tblGrid is not None:
        for gc in tblGrid.findall(f'{W}gridCol'):
            try:
                col_widths.append(int(gc.attrib.get(f'{W}w', '0')))
            except ValueError:
                col_widths.append(0)
    if len(col_widths) != n_cols:
        col_widths = [0] * n_cols

    # Map each kept row index to its original list of <w:tc> elements (None for group rows)
    cell_grid = []
    for r_idx, r in enumerate(kept_rows):
        tr_idx = data_start_row_idx + r_idx
        if r.get('is_group') or tr_idx >= len(trs):
            cell_grid.append(None)
            continue
        tcs = trs[tr_idx].findall(f'{W}tc')
        cell_grid.append(tcs if len(tcs) == n_cols else None)

    covered = set()
    to_remove = {}  # tr_elem -> list of tc_elem

    for r_idx, r in enumerate(kept_rows):
        if r.get('is_group') or cell_grid[r_idx] is None:
            continue
        merges = r.get('_merges')
        if not isinstance(merges, dict) or not merges:
            continue
        for col_key, m in merges.items():
            if col_key not in key_to_idx or not isinstance(m, dict):
                continue
            c_idx = key_to_idx[col_key]
            if (r_idx, c_idx) in covered:
                continue
            try:
                raw_cs = int(m.get('cs') or 1)
                raw_rs = int(m.get('rs') or 1)
            except (TypeError, ValueError):
                continue
            cs = max(1, min(raw_cs, n_cols - c_idx))
            max_rs = 1
            while (
                r_idx + max_rs < len(kept_rows)
                and not kept_rows[r_idx + max_rs].get('is_group')
                and cell_grid[r_idx + max_rs] is not None
            ):
                max_rs += 1
            rs = max(1, min(raw_rs, max_rs))
            if cs == 1 and rs == 1:
                continue

            span_w = sum(col_widths[c_idx:c_idx + cs])
            for rr in range(r_idx, r_idx + rs):
                row_tcs = cell_grid[rr]
                anchor_tc = row_tcs[c_idx]
                tcPr = anchor_tc.find(f'{W}tcPr')
                if tcPr is None:
                    tcPr = ET.Element(f'{W}tcPr')
                    anchor_tc.insert(0, tcPr)
                if cs > 1:
                    gs = tcPr.find(f'{W}gridSpan')
                    if gs is None:
                        gs = ET.SubElement(tcPr, f'{W}gridSpan')
                    gs.set(f'{W}val', str(cs))
                    if span_w > 0:
                        _set_tc_width(anchor_tc, span_w)
                    tr_elem = trs[data_start_row_idx + rr]
                    rem_list = to_remove.setdefault(tr_elem, [])
                    for cc in range(c_idx + 1, c_idx + cs):
                        rem_list.append(row_tcs[cc])
                        covered.add((rr, cc))
                if rs > 1:
                    for old_vm in list(tcPr.findall(f'{W}vMerge')):
                        tcPr.remove(old_vm)
                    vm = ET.SubElement(tcPr, f'{W}vMerge')
                    if rr == r_idx:
                        vm.set(f'{W}val', 'restart')
                if rr > r_idx:
                    covered.add((rr, c_idx))

    for tr_elem, tcs_to_del in to_remove.items():
        for tc_el in tcs_to_del:
            if tc_el in list(tr_elem):
                tr_elem.remove(tc_el)


# Exact canonical map for common MLVB authors (key = normalized lowercase with stripped spaces around dashes)
_AUTHOR_EXACT_MAP = {
    # ĐUKDN & ĐUKKT
    'đukdn': 'ĐUKDN',
    'đukdn tỉnh': 'ĐUKDN Tỉnh',
    'đukdn tinh': 'ĐUKDN Tỉnh',
    'đnkdn tỉnh': 'ĐUKDN Tỉnh',
    'đnkdn tinh': 'ĐUKDN Tỉnh',
    'đukdn tỉnh đồng nai': 'ĐUKDN Tỉnh Đồng Nai',
    'đảng bộ tỉnh đồng nai-đukdn': 'ĐUKDN Tỉnh Đồng Nai',
    'đukdn-tu': 'ĐUKDN-TU',
    'đbkdn': 'ĐBKDN',
    'đukkt': 'ĐUKKT',
    'đbkkt': 'ĐBKKT',
    # Ban Tổ chức
    'btc': 'Ban Tổ chức',
    'ban tổ chức': 'Ban Tổ chức',
    'btc-đukdn': 'BTC-ĐUKDN',
    'btc/đukdn': 'BTC-ĐUKDN',
    'btc?đukdn': 'BTC-ĐUKDN',
    'đukdn-btc': 'BTC-ĐUKDN',
    'btcđukdn': 'BTC-ĐUKDN',
    'btc-đukdn tỉnh': 'BTC-ĐUKDN Tỉnh',
    'btc-đukdn tinh': 'BTC-ĐUKDN Tỉnh',
    'btcđukdn tỉnh': 'BTC-ĐUKDN Tỉnh',
    'đukdn tỉnh-btc': 'BTC-ĐUKDN Tỉnh',
    'btc-đukkt': 'BTC-ĐUKKT',
    'btcđukkt': 'BTC-ĐUKKT',
    'btc-tu': 'BTC-TU',
    'btctu': 'BTC-TU',
    'btc-bchtu': 'BTC-TU',
    'ban tổ chức-tỉnh ủy': 'Ban Tổ chức-Tỉnh Ủy',
    'ban tổ chức-tỉnh uỷ': 'Ban Tổ chức-Tỉnh Ủy',
    'btc-đcsvn': 'BTC-ĐCSVN',
    # Ban Tuyên giáo
    'btg': 'Ban Tuyên giáo',
    'ban tuyên giáo': 'Ban Tuyên giáo',
    'btg-đukdn': 'BTG-ĐUKDN',
    'btg-tu': 'BTG-TU',
    'btgtu': 'BTG-TU',
    'ban tuyên giáo-tỉnh ủy': 'Ban Tuyên giáo-Tỉnh Ủy',
    'ban tuyên giáo-tỉnh uỷ': 'Ban Tuyên giáo-Tỉnh Ủy',
    # UBKT
    'ubkt': 'UBKT',
    'ubkt-đukdn': 'UBKT-ĐUKDN',
    'ubkt-tu': 'UBKT-TU',
    'ubkttu': 'UBKT-TU',
    'tỉnh ủy đồng nai-ubkt': 'UBKT-TU',
    'tỉnh uỷ đồng nai-ubkt': 'UBKT-TU',
    # Văn phòng
    'vp': 'Văn phòng',
    'văn phòng': 'Văn phòng',
    'vp-đukdn': 'VP-ĐUKDN',
    'vpđukdn': 'VP-ĐUKDN',
    'vp-đukdn tỉnh': 'VP-ĐUKDN Tỉnh',
    'vp-đukdn tinh': 'VP-ĐUKDN Tỉnh',
    'vpđukdn tỉnh': 'VP-ĐUKDN Tỉnh',
    'vp-tu': 'VP-TU',
    'vptu': 'VP-TU',
    'vp-tỉnh ủy': 'Văn phòng-Tỉnh Ủy',
    'vp-tỉnh uỷ': 'Văn phòng-Tỉnh Ủy',
    'văn phòng-tỉnh ủy': 'Văn phòng-Tỉnh Ủy',
    'văn phòng-tỉnh uỷ': 'Văn phòng-Tỉnh Ủy',
    'cqvpđukkt': 'VP-ĐUKKT',
    # Liên ban
    'btc-btg-ubkt-đukdn': 'BTC-BTG-UBKT-ĐUKDN',
    'ban tc-ban tg-ubkt': 'BTC-BTG-UBKT-ĐUKDN',
    # Ban Chỉ đạo
    'bcđ 07': 'BCĐ-07',
    'bcđ07': 'BCĐ-07',
    'bcđ-07': 'BCĐ-07',
    'bcđ 35': 'BCĐ-35',
    'bcđ35': 'BCĐ-35',
    'bcđ-35': 'BCĐ-35',
    'bcđ36': 'BCĐ-35',
    'ban chỉ đạo thực hiện qcdc': 'BCĐ Thực hiện QCDC',
    'bcđ thực hiện qcdc': 'BCĐ Thực hiện QCDC',
    # Đại hội & Tiểu ban & BCH
    'đhđb-đbkdn': 'ĐHĐB-ĐBKDN',
    'đhđb-đbkdn tỉnh': 'ĐHĐB-ĐBKDN Tỉnh',
    'tbns-đukdn': 'TBNS-ĐUKDN',
    'tiểu ban nhân sự': 'TBNS-ĐUKDN',
    'tbds-đukdn': 'TBDS-ĐUKDN',
    'tbvk-đukdn': 'TBVK-ĐUKDN',
    'ttđ-đukdn': 'TTĐ-ĐUKDN',
    'bch-đukdn': 'BCH-ĐUKDN',
    'bch-tw': 'BCH-TW',
    # Chi bộ cơ quan & Cơ quan ĐUK
    'cbcq-đukdn': 'CBCQ-ĐUKDN',
    'cbcqđuk': 'CBCQ-ĐUKDN',
    'chi bộ cơ quan đảng ủy khối': 'CBCQ-ĐUKDN',
    'chi bộ cơ quan đảng uỷ khối': 'CBCQ-ĐUKDN',
    'chi bộ cơ quan': 'CBCQ-ĐUKDN',
    'cqđuk': 'CQ-ĐUKDN',
    'cqđukdn': 'CQ-ĐUKDN',
    # Tỉnh Ủy & Tổ giúp việc
    'tu': 'Tỉnh Ủy',
    'tỉnh ủy': 'Tỉnh Ủy',
    'tỉnh uỷ': 'Tỉnh Ủy',
    'tỉnh ủy đồng nai': 'Tỉnh Ủy Đồng Nai',
    'tỉnh uỷ đồng nai': 'Tỉnh Ủy Đồng Nai',
    'tỉnh ủy đn': 'Tỉnh Ủy Đồng Nai',
    'tổ giúp việc-tỉnh ủy': 'Tổ Giúp việc-Tỉnh Ủy',
    'tổ giúp việc-tỉnh uỷ': 'Tổ Giúp việc-Tỉnh Ủy',
}


_AUTHOR_KEEP_UPPER = {
    'BCH', 'BTV', 'BTC', 'BTG', 'UBKT', 'VP', 'TU', 'TW', 'ĐUKDN', 'ĐBKDN', 'ĐUKKT', 'ĐBKKT',
    'ĐUK', 'ĐU', 'ĐN', 'TNHH', 'MTV', 'CP', 'TMCP', 'KCN', 'BQL', 'IDICO', 'BIBICA', 'NET',
    'TTC', 'VN', 'UBND', 'NHNN', 'PTNT', 'ĐT', 'PTVN', 'DVTH', 'XSKT', 'KT', 'QCDC', 'CCB',
    'BCĐ', 'ĐCSVN', 'CB', 'CFT', 'VTĐB', 'CPĐTPT', 'NH', 'BP', 'CNTP', 'PTKCN', 'ĐLĐN',
    'CKCN', 'TTĐ', 'TBNS', 'TBDS', 'TBVK', 'CBCQ', 'CQ', 'ĐHĐB', 'TP', 'HĐND', 'MTTQ',
    'VPĐUKDN', 'ĐUTCTCNTP', 'ĐUTCT', 'ĐUCT', 'CBCĐ', 'CBBQL', 'CBCTDĐ', 'CNTPĐN', 'ĐUBQL',
    'TC', 'TG', 'TN', 'CT',
    'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X',
}
_AUTHOR_LOWER_MID = {'và', 'của', 'các', 'tại', 'về', 'số', 'từ', 'đến', 'cho', 'trong', 'theo', 'với'}
_AUTHOR_BRAND_CASE = {
    'SONADEZI': 'Sonadezi',
    'DONAFOODS': 'Donafoods',
    'AJINOMOTO': 'Ajinomoto',
    'VINACAFÉ': 'Vinacafé',
    'VINACAFE': 'Vinacafé',
    'BIBICA': 'Bibica',
    'NHNO': 'NHNo',
}


def _smart_title_case_org(text):
    """Convert ALL-CAPS Vietnamese organization author names to clean Title/Sentence case while preserving acronyms."""
    # Only convert if string has spaces and is predominantly uppercase (not already mixed case)
    letters = [c for c in text if c.isalpha()]
    if len(letters) < 5:
        return text
    upper_ratio = sum(1 for c in letters if c.isupper()) / float(len(letters))
    if upper_ratio < 0.85 or ' ' not in text:
        return text

    def _case_segment(seg, is_first_seg):
        words = seg.split(' ')
        out_w = []
        for idx, w in enumerate(words):
            if not w:
                continue
            # Split attached punctuation prefix/suffix (e.g. "TP.HỒ", "NHNN&PTNT", "CTY,")
            if '&' in w:
                parts = [_case_segment(p, idx == 0 and is_first_seg) for p in w.split('&')]
                out_w.append('&'.join(parts))
                continue
            m_p = re.match(r'^([^A-Za-zÀ-ỹ0-9]*)([A-Za-zÀ-ỹ0-9.]+)([^A-Za-zÀ-ỹ0-9]*)$', w)
            if not m_p:
                out_w.append(w)
                continue
            pre, core, suf = m_p.group(1), m_p.group(2), m_p.group(3)
            if '.' in core:
                dot_parts = core.split('.')
                cased_dots = []
                for dp in dot_parts:
                    du = dp.upper()
                    if du in _AUTHOR_KEEP_UPPER or (len(du) <= 2 and du.isalpha() and dp.isascii()):
                        cased_dots.append(du)
                    else:
                        cased_dots.append(dp[:1].upper() + dp[1:].lower() if dp else '')
                out_w.append(pre + '.'.join(cased_dots) + suf)
                continue
            cu = core.upper()
            cl = core.lower()
            if cu in _AUTHOR_BRAND_CASE:
                out_w.append(pre + _AUTHOR_BRAND_CASE[cu] + suf)
            elif cu in _AUTHOR_KEEP_UPPER or (any(ch.isdigit() for ch in cu) and any(ch.isalpha() for ch in cu)):
                out_w.append(pre + cu + suf)
            elif cl in _AUTHOR_LOWER_MID and not (idx == 0 and is_first_seg):
                out_w.append(pre + cl + suf)
            else:
                out_w.append(pre + core[:1].upper() + core[1:].lower() + suf)
        return ' '.join(out_w)

    segs = text.split('-')
    res = '-'.join(_case_segment(sg, i == 0) for i, sg in enumerate(segs))
    # Polish standard Vietnamese archival noun pairs (lowercase second syllable where standard)
    polish_pairs = [
        (r'\bĐảng [ỦU][yỷ]\b', 'Đảng ủy'),
        (r'\bĐảng Bộ\b', 'Đảng bộ'),
        (r'\bChi Bộ\b', 'Chi bộ'),
        (r'\bCơ Quan\b', 'Cơ quan'),
        (r'\bTP\.([A-ZÀ-Ỹ])', r'TP. \1'),
        (r'\bTỉnh Đoàn\b', 'Tỉnh đoàn'),
        (r'\bBan Tổ Chức\b', 'Ban Tổ chức'),
        (r'\bBan Tuyên Giáo\b', 'Ban Tuyên giáo'),
        (r'\bBan Chỉ Đạo\b', 'Ban Chỉ đạo'),
        (r'\bBan Quản Lý\b', 'Ban Quản lý'),
        (r'\bBan Thẩm Tra\b', 'Ban Thẩm tra'),
        (r'\bVăn Phòng\b', 'Văn phòng'),
        (r'\bTổ Giúp Việc\b', 'Tổ Giúp việc'),
        (r'\bTổ Kiểm Tra\b', 'Tổ Kiểm tra'),
        (r'\bTổ Thẩm Tra\b', 'Tổ Thẩm tra'),
        (r'\bTiểu Ban\b', 'Tiểu ban'),
        (r'\bCông Ty\b', 'Công ty'),
        (r'\bCty\b', 'Công ty'),
        (r'\bTổng Công Ty\b', 'Tổng Công ty'),
        (r'\bCổ Phần\b', 'Cổ phần'),
        (r'\bDoanh Nghiệp\b', 'Doanh nghiệp'),
        (r'\bCông Nghiệp\b', 'Công nghiệp'),
        (r'\bThực Phẩm\b', 'Thực phẩm'),
        (r'\bĐiện Lực\b', 'Điện lực'),
        (r'\bViễn Thông\b', 'Viễn thông'),
        (r'\bXăng Dầu\b', 'Xăng dầu'),
        (r'\bPhát Triển\b', 'Phát triển'),
        (r'\bĐô Thị\b', 'Đô thị'),
        (r'\bKhu Công Nghiệp\b', 'Khu Công nghiệp'),
        (r'\bCông Đoàn\b', 'Công đoàn'),
        (r'\bĐầu Tư\b', 'Đầu tư'),
        (r'\bXây Dựng\b', 'Xây dựng'),
        (r'\bVật Liệu\b', 'Vật liệu'),
        (r'\bChi Nhánh\b', 'Chi nhánh'),
        (r'\bBến Xe\b', 'Bến xe'),
        (r'\bDịch Vụ\b', 'Dịch vụ'),
        (r'\bVận Tải\b', 'Vận tải'),
        (r'\bBột Giặt\b', 'Bột giặt'),
        (r'\bĐiện Tử\b', 'Điện tử'),
        (r'\bÔ Tô\b', 'Ô tô'),
        (r'\bXổ Số\b', 'Xổ số'),
        (r'\bKiến Thiết\b', 'Kiến thiết'),
        (r'\bTổng Hợp\b', 'Tổng hợp'),
        (r'\bMột Thành Viên\b', 'Một Thành viên'),
        (r'\bTrung Ương\b', 'Trung ương'),
        (r'\bTrung Tâm\b', 'Trung tâm'),
        (r'\bTư Cách\b', 'Tư cách'),
        (r'\bĐại Biểu\b', 'Đại biểu'),
        (r'\bXác Minh\b', 'Xác minh'),
        (r'\bGiải Quyết\b', 'Giải quyết'),
        (r'\bKhiếu Nại\b', 'Khiếu nại'),
        (r'\bBưu Chính\b', 'Bưu chính'),
        (r'\bTập Đoàn\b', 'Tập đoàn'),
        (r'\bTỉnh Ủy\b', 'Tỉnh Ủy'),
    ]
    for pat, rep in polish_pairs:
        res = re.sub(pat, rep, res)
    return res


def _normalize_mlvb_author(raw_val):
    """Standardize MLVB Author names: compact dashes (no spaces around '-'), unified casing & abbreviations."""
    s = unicodedata.normalize('NFC', str(raw_val or '')).strip()
    if not s or s == '//':
        return s
    # Collapse whitespace & remove spaces around hyphens / underscores used as joiners
    s = re.sub(r'\s+', ' ', s)
    s = re.sub(r'\s*[\-–—_]\s*', '-', s)
    s = re.sub(r'\s*\?\s*', '-', s)
    key = s.lower()
    if key in _AUTHOR_EXACT_MAP:
        return _AUTHOR_EXACT_MAP[key]

    # Convert ALL-CAPS full organization names to clean Title/Sentence case matching user's standard
    out = _smart_title_case_org(s)
    # Standardize recurring organizational phrases to Title/Sentence style
    out = re.sub(r'(?i)\btỉnh\s+[uủ][yỷ]\b', 'Tỉnh Ủy', out)
    out = re.sub(r'(?i)\bban\s+tuyên\s+giáo\b', 'Ban Tuyên giáo', out)
    out = re.sub(r'(?i)\bban\s+tổ\s+chức\b', 'Ban Tổ chức', out)
    out = re.sub(r'(?i)\bvăn\s+phòng(?=-|\s+Tỉnh Ủy\b)', 'Văn phòng', out)
    out = re.sub(r'(?i)\btổ\s+giúp\s+việc\b', 'Tổ Giúp việc', out)
    out = re.sub(r'(?i)\bban\s+chỉ\s+đạo\b', 'Ban Chỉ đạo', out)
    out = re.sub(r'(?i)\btiểu\s+ban\s+nhân\s+sự\b', 'Tiểu ban Nhân sự', out)
    out = re.sub(r'(?i)\bTỉnh Ủy\s+ĐỒNG\s+NAI\b', 'Tỉnh Ủy Đồng Nai', out)
    out = re.sub(r'(?i)\b(ĐUKDN|ĐBKDN|ĐUKKT)\s+t[iỉ]nh\b', lambda m: f'{m.group(1).upper()} Tỉnh', out)
    # Remove any spaces introduced around '-'
    out = re.sub(r'\s*-\s*', '-', out).strip()
    return out


# ==============================================================================
# MLVB COLUMN 4 (Tên loại và trích yếu) & META CASING NORMALIZER
# Keeps leading archival document type UPPERCASE while converting ALL-CAPS body
# or over-long ALL-CAPS header prefixes into clean Vietnamese archival sentence case.
# ==============================================================================
_MLVB_DOC_TYPES = [
    'BẢNG PHỤ LỤC SỐ LIỆU',
    'BẢN TỰ KIỂM ĐIỂM',
    'PHIẾU LẤY Ý KIẾN',
    'PHIẾU BIỂU QUYẾT',
    'PHIẾU GIỚI THIỆU',
    'PHIẾU TÍN NHIỆM',
    'PHỤ LỤC SỐ LIỆU',
    'GỢI Ý THẢO LUẬN',
    'BẢNG TỰ CHẤM ĐIỂM',
    'DANH MỤC TÀI LIỆU',
    'SƠ YẾU LÝ LỊCH',
    'TRÍCH BIÊN BẢN',
    'BẢN KIỂM ĐIỂM',
    'BẢN KÊ KHAI',
    'BẢN CAM KẾT',
    'BẢN NHẬN XÉT',
    'BẢN ĐÁNH GIÁ',
    'BẢN TỔNG HỢP',
    'BẢN THỐNG KÊ',
    'BẢN GIẢI TRÌNH',
    'BẢN ĐĂNG KÝ',
    'BẢNG TỔNG HỢP',
    'BẢNG THỐNG KÊ',
    'BẢNG PHỤ LỤC',
    'BẢNG CHẤM ĐIỂM',
    'BẢNG ĐÁNH GIÁ',
    'BẢNG PHÂN CÔNG',
    'BẢNG KÊ KHAI',
    'PHIẾU BẦU CỬ',
    'PHIẾU ĐÁNH GIÁ',
    'PHIẾU NHẬN XÉT',
    'PHIẾU ĐĂNG KÝ',
    'PHIẾU BÁO CÁO',
    'GIẤY XÁC NHẬN',
    'GIẤY GIỚI THIỆU',
    'GIẤY CHỨNG NHẬN',
    'GIẤY TRIỆU TẬP',
    'GIẤY ĐỀ NGHỊ',
    'GIẤY ĐI ĐƯỜNG',
    'BÀI PHÁT BIỂU',
    'BÁO CÁO NHANH',
    'THƯ CHÚC MỪNG',
    'THƯ CẢM ƠN',
    'BIÊN BẢN BẦU CỬ',
    'ĐƠN ĐỀ NGHỊ',
    'NGHỊ QUYẾT',
    'QUYẾT ĐỊNH',
    'QUYẾT NGHỊ',
    'KẾT LUẬN',
    'THÔNG BÁO',
    'KẾ HOẠCH',
    'CHƯƠNG TRÌNH',
    'HƯỚNG DẪN',
    'QUY CHẾ',
    'QUI CHẾ',
    'QUY ĐỊNH',
    'CÔNG VĂN',
    'CHỈ THỊ',
    'BÁO CÁO',
    'TỜ TRÌNH',
    'BIÊN BẢN',
    'GIẤY MỜI',
    'GIẤY BÁO',
    'THƯ MỜI',
    'DANH SÁCH',
    'DANH MỤC',
    'THỐNG KÊ',
    'TÀI LIỆU',
    'PHỤ LỤC',
    'ĐỀ ÁN',
    'PHƯƠNG ÁN',
    'DIỄN VĂN',
    'THAM LUẬN',
    'NỘI QUY',
    'HỒ SƠ',
    'TÓM TẮT',
    'ĐỀ CƯƠNG',
    'NHẬN XÉT',
    'PHIẾU BẦU',
    'BẢN SAO',
    'ĐIỆN MẬT',
    'CÔNG ĐIỆN',
    'THÔNG TRI',
    'VĂN KIỆN',
    'HỘI NGHỊ',
    'LÝ LỊCH',
    'ĐƠN XIN',
    'PHÁT BIỂU',
    'SƠ ĐỒ',
]

_MLVB_LOWER_TO_UPPER_DOC_TYPES = [
    'BẢNG PHỤ LỤC SỐ LIỆU', 'BẢN TỰ KIỂM ĐIỂM', 'PHIẾU LẤY Ý KIẾN', 'PHIẾU BIỂU QUYẾT',
    'PHIẾU GIỚI THIỆU', 'PHỤ LỤC SỐ LIỆU', 'GỢI Ý THẢO LUẬN', 'TRÍCH BIÊN BẢN',
    'BẢN KIỂM ĐIỂM', 'BẢN KÊ KHAI', 'BẢNG TỔNG HỢP', 'BẢNG THỐNG KÊ', 'PHIẾU BẦU CỬ',
    'GIẤY XÁC NHẬN', 'GIẤY GIỚI THIỆU', 'GIẤY CHỨNG NHẬN', 'BÀI PHÁT BIỂU',
    'NGHỊ QUYẾT', 'QUYẾT ĐỊNH', 'KẾT LUẬN', 'THÔNG BÁO', 'KẾ HOẠCH', 'CHƯƠNG TRÌNH',
    'HƯỚNG DẪN', 'QUY CHẾ', 'QUY ĐỊNH', 'CHỈ THỊ', 'BÁO CÁO', 'TỜ TRÌNH', 'BIÊN BẢN',
    'GIẤY MỜI', 'THƯ MỜI', 'DANH SÁCH', 'THỐNG KÊ', 'ĐỀ ÁN', 'PHƯƠNG ÁN', 'DIỄN VĂN',
    'NỘI QUY', 'HỒ SƠ',
]

_MLVB_KEEP_UPPER_WORDS = {
    'BCH', 'BTV', 'BTT', 'BTC', 'BTG', 'BDV', 'BNC', 'BCĐ', 'BQL', 'BBT', 'BCT',
    'UBKT', 'UBND', 'HĐND', 'HĐTV', 'HĐQT', 'MTTQ', 'TNCS', 'CSĐ', 'TCCSĐ',
    'ĐUK', 'ĐUKDN', 'ĐBKDN', 'ĐUKKT', 'ĐBKKT', 'ĐB', 'ĐU', 'ĐN', 'ĐV', 'ĐBBP', 'ĐCSVN', 'ĐCS',
    'TW', 'TU', 'VP', 'VPTU', 'BTCTU', 'BTGTU', 'UBKTTU', 'BDVTU', 'BNCTU', 'BTCĐUK', 'UBKTĐUK',
    'UVBCH', 'UVBTV', 'TUV', 'KCN', 'KCX', 'KKT', 'QCDC', 'CCB', 'CĐ', 'CĐCS', 'ĐTN',
    'TNHH', 'MTV', 'CP', 'CTCP', 'TMCP', 'NHNN', 'PTNT', 'NHCT', 'NHĐT', 'NHNT', 'BIDV', 'VCB', 'ACB', 'MB', 'SHB', 'TPB',
    'VNPT', 'EVN', 'IDICO', 'D2D', 'SZC', 'SZL', 'SZB', 'VRG', 'GVR', 'BOT', 'CTI', 'TKG', 'THACO', 'BIBICA',
    'DONA', 'DONAFOODS', 'SONADEZI', 'AJINOMOTO', 'TAE', 'KWANG', 'VINA', 'LILAMA',
    'HCSN', 'TSCĐ', 'VRTMH', 'XDCB', 'SXKD', 'KTXH', 'QPAN', 'ANQP', 'ATTP', 'PCCC',
    'CNH', 'HĐH', 'CNTT', 'KHCN', 'GPMB', 'BHYT', 'BHXH', 'BHTN', 'TMDV', 'DDCN', 'VLXD', 'XLNT', 'MTĐT', 'GTVT',
    'TH', 'THCS', 'THPT', 'ĐH', 'TP', 'TX', 'TT', 'CN', 'NV', 'CB', 'CC', 'VC', 'NLĐ',
    'TWĐ', 'BCHTW', 'BCHĐB', 'BTVĐU', 'BTTĐU', 'TTĐU', 'TTĐUK',
    'CĐVN', 'LĐLĐ', 'HPN', 'HND', 'HCM', 'VN', 'XHCN', 'CHXHCN', 'CHXHCNVN',
}

_VI_ARCHIVAL_PROPER_PHRASES = [
    (r'\bđảng\s+cộng\s+sản\s+việt\s+nam\b', 'Đảng Cộng sản Việt Nam'),
    (r'\bban\s+chấp\s+hành\s+trung\s+ương\b', 'Ban Chấp hành Trung ương'),
    (r'\bban\s+chấp\s+hành\b', 'Ban Chấp hành'),
    (r'\bban\s+thường\s+vụ\b', 'Ban Thường vụ'),
    (r'\bban\s+thường\s+trực\b', 'Ban Thường trực'),
    (r'\bthường\s+vụ\s+đảng\s+[uủ][yỷ]\b', 'Thường vụ Đảng ủy'),
    (r'\bthường\s+trực\s+đảng\s+[uủ][yỷ]\b', 'Thường trực Đảng ủy'),
    (r'\bthường\s+trực\s+tỉnh\s+[uủ][yỷ]\b', 'Thường trực Tỉnh ủy'),
    (r'\bthường\s+trực\s+vụ\b', 'Thường trực vụ'),
    (r'\bthường\s+trực\b', 'Thường trực'),
    (r'\bban\s+tổ\s+chức\b', 'Ban Tổ chức'),
    (r'\bban\s+tuyên\s+giáo\b', 'Ban Tuyên giáo'),
    (r'\bban\s+dân\s+vận\b', 'Ban Dân vận'),
    (r'\bban\s+nội\s+chính\b', 'Ban Nội chính'),
    (r'\bban\s+chỉ\s+đạo\b', 'Ban Chỉ đạo'),
    (r'\bban\s+quản\s+lý\b', 'Ban Quản lý'),
    (r'\bban\s+bí\s+thư\b', 'Ban Bí thư'),
    (r'\bbộ\s+chính\s+trị\b', 'Bộ Chính trị'),
    (r'\b[uủ][yỷ]\s+ban\s+kiểm\s+tra\b', 'Ủy ban Kiểm tra'),
    (r'\b[uủ][yỷ]\s+ban\s+nhân\s+dân\b', 'Ủy ban nhân dân'),
    (r'\bhội\s+đồng\s+nhân\s+dân\b', 'Hội đồng nhân dân'),
    (r'\bhội\s+đồng\s+lương\b', 'Hội đồng lương'),
    (r'\bhội\s+đồng\s+thi\b', 'Hội đồng thi'),
    (r'\bhội\s+đồng\b', 'Hội đồng'),
    (r'\bmặt\s+trận\s+tổ\s+quốc\b', 'Mặt trận Tổ quốc'),
    (r'\bđảng\s+bộ\s+khối\s+doanh\s+nghiệp\b', 'Đảng bộ Khối Doanh nghiệp'),
    (r'\bđảng\s+[uủ][yỷ]\s+khối\s+doanh\s+nghiệp\b', 'Đảng ủy Khối Doanh nghiệp'),
    (r'\bđảng\s+bộ\s+khối\s+kinh\s+tế\b', 'Đảng bộ Khối Kinh tế'),
    (r'\bđảng\s+[uủ][yỷ]\s+khối\s+kinh\s+tế\b', 'Đảng ủy Khối Kinh tế'),
    (r'\bđảng\s+bộ\s+khối\b', 'Đảng bộ Khối'),
    (r'\bđảng\s+[uủ][yỷ]\s+khối\b', 'Đảng ủy Khối'),
    (r'\bđảng\s+bộ\s+tỉnh\b', 'Đảng bộ tỉnh'),
    (r'\bđảng\s+[uủ][yỷ]\b', 'Đảng ủy'),
    (r'\bđảng\s+bộ\b', 'Đảng bộ'),
    (r'\btỉnh\s+[uủ][yỷ]\b', 'Tỉnh ủy'),
    (r'\bthành\s+[uủ][yỷ]\b', 'Thành ủy'),
    (r'\bhuyện\s+[uủ][yỷ]\b', 'Huyện ủy'),
    (r'\bthị\s+[uủ][yỷ]\b', 'Thị ủy'),
    (r'\btrung\s+ương\b', 'Trung ương'),
    (r'\bvăn\s+phòng\b', 'Văn phòng'),
    (r'\bchính\s+phủ\b', 'Chính phủ'),
    (r'\bquốc\s+hội\b', 'Quốc hội'),
    (r'\bnhà\s+nước\b', 'Nhà nước'),
    (r'\bchi\s+bộ\b', 'Chi bộ'),
    (r'\bđoàn\s+kiểm\s+tra\b', 'Đoàn kiểm tra'),
    (r'\bđoàn\s+giám\s+sát\b', 'Đoàn giám sát'),
    (r'\bđoàn\s+chủ\s+tịch\b', 'Đoàn Chủ tịch'),
    (r'\bđoàn\s+thư\s+ký\b', 'Đoàn Thư ký'),
    (r'\bđoàn\s+khối\b', 'Đoàn Khối'),
    (r'\bđoàn\s+thanh\s+niên\b', 'Đoàn Thanh niên'),
    (r'\btỉnh\s+đoàn\b', 'Tỉnh đoàn'),
    (r'\bhội\s+cựu\s+chiến\s+binh\b', 'Hội Cựu chiến binh'),
    (r'\bcông\s+đoàn\b', 'Công đoàn'),
    (r'\bliên\s+đoàn\s+lao\s+động\b', 'Liên đoàn Lao động'),
    (r'\btổ\s+kiểm\s+phiếu\b', 'Tổ kiểm phiếu'),
    (r'\btổ\s+thẩm\s+tra\b', 'Tổ thẩm tra'),
    (r'\btổ\s+công\s+tác\b', 'Tổ công tác'),
    (r'\btiểu\s+ban\b', 'Tiểu ban'),
    (r'\bđại\s+hội\s+đại\s+biểu\b', 'Đại hội đại biểu'),
    (r'\bđại\s+hội\s+đảng\b', 'Đại hội Đảng'),
    (r'\bđại\s+hội\b', 'Đại hội'),
    (r'\bhội\s+nghị\s+cán\s+bộ\s+chủ\s+chốt\b', 'Hội nghị Cán bộ chủ chốt'),
    (r'\bhội\s+nghị\b', 'Hội nghị'),
    (r'\bnghị\s+quyết\b', 'Nghị quyết'),
    (r'\bchỉ\s+thị\b', 'Chỉ thị'),
    (r'\bđiều\s+lệ\s+đảng\b', 'Điều lệ Đảng'),
    (r'\btờ\s+trình\b', 'Tờ trình'),
    (r'\bphó\s+bí\s+thư\b', 'Phó Bí thư'),
    (r'\bbí\s+thư\b', 'Bí thư'),
    (r'\bphó\s+chủ\s+tịch\b', 'Phó Chủ tịch'),
    (r'\bchủ\s+tịch\b', 'Chủ tịch'),
    (r'\bphó\s+chủ\s+nhiệm\b', 'Phó Chủ nhiệm'),
    (r'\bchủ\s+nhiệm\b', 'Chủ nhiệm'),
    (r'\b[uủ][yỷ]\s+viên\b', 'Ủy viên'),
    (r'\bphó\s+trưởng\s+ban\b', 'Phó Trưởng ban'),
    (r'\btrưởng\s+ban\b', 'Trưởng ban'),
    (r'\bphó\s+chánh\s+văn\s+phòng\b', 'Phó Chánh Văn phòng'),
    (r'\bchánh\s+văn\s+phòng\b', 'Chánh Văn phòng'),
    (r'\bphó\s+tổng\s+giám\s+đốc\b', 'Phó Tổng Giám đốc'),
    (r'\btổng\s+giám\s+đốc\b', 'Tổng Giám đốc'),
    (r'\bphó\s+giám\s+đốc\b', 'Phó Giám đốc'),
    (r'\bgiám\s+đốc\b', 'Giám đốc'),
    (r'\bchiến\s+sĩ\s+thi\s+đua\b', 'Chiến sĩ thi đua'),
    (r'\bhuân\s+chương\s+lao\s+động\b', 'Huân chương Lao động'),
    (r'\bđồng\s+nai\b', 'Đồng Nai'),
    (r'\bbiên\s+h[òo][aà]\b', 'Biên Hòa'),
    (r'\blong\s+thành\b', 'Long Thành'),
    (r'\blong\s+khánh\b', 'Long Khánh'),
    (r'\bnhơn\s+trạch\b', 'Nhơn Trạch'),
    (r'\btrảng\s+bom\b', 'Trảng Bom'),
    (r'\bvĩnh\s+cửu\b', 'Vĩnh Cửu'),
    (r'\bthống\s+nhất\b', 'Thống Nhất'),
    (r'\bcẩm\s+mỹ\b', 'Cẩm Mỹ'),
    (r'\bxuân\s+lộc\b', 'Xuân Lộc'),
    (r'\bđịnh\s+quán\b', 'Định Quán'),
    (r'\btân\s+phú\b', 'Tân Phú'),
    (r'\bviệt\s+nam\b', 'Việt Nam'),
    (r'\bhồ\s+chí\s+minh\b', 'Hồ Chí Minh'),
    (r'\btổng\s+công\s+ty\b', 'Tổng Công ty'),
    (r'\bcông\s+ty\b', 'Công ty'),
    (r'\bngân\s+hàng\b', 'Ngân hàng'),
    (r'\bnhà\s+máy\b', 'Nhà máy'),
    (r'\bbưu\s+điện\b', 'Bưu điện'),
    (r'\bviễn\s+thông\b', 'Viễn thông'),
    (r'\bđiện\s+lực\b', 'Điện lực'),
    (r'\bxăng\s+dầu\b', 'Xăng dầu'),
    (r'\bcấp\s+nước\b', 'Cấp nước'),
    (r'\btín\s+nghĩa\b', 'Tín Nghĩa'),
    (r'\bđồng\s+tiến\b', 'Đồng Tiến'),
    (r'\btân\s+mai\b', 'Tân Mai'),
    (r'\bđinh\s+thuận\b', 'Đinh Thuận'),
    (r'\bcường\s+thuận\b', 'Cường Thuận'),
    (r'\btrường\s+hải\b', 'Trường Hải'),
    (r'\bphú\s+cường\b', 'Phú Cường'),
    (r'\bhóa\s+an\b', 'Hóa An'),
    (r'\bbảo\s+việt\b', 'Bảo Việt'),
    (r'\btiên\s+triết\b', 'Tiên Triết'),
    (r'\bviệt\s+thành\b', 'Việt Thành'),
    (r'\bcông\s+thương\b', 'Công thương'),
    (r'\bxây\s+dựng\s+đảng\b', 'xây dựng Đảng'),
    (r'\bkết\s+nạp\s+đảng(?!\s+viên\b)', 'kết nạp Đảng'),
    (r'\bchuyển\s+đảng\b', 'chuyển Đảng'),
    (r'\bcủa\s+đảng\b', 'của Đảng'),
    (r'\btổ\s+chức\s+đảng\b', 'tổ chức Đảng'),
    (r'\bchi,\s*Đảng\s+bộ\b', 'chi, đảng bộ'),
    (r'\btổ\s+chức\s+cơ\s+sở\s+đảng\b', 'tổ chức cơ sở đảng'),
    (r'\bcác\s+cấp\s+Ủy\s+viên\b', 'các cấp ủy viên'),
    (r'\bcấp\s+Ủy\s+viên\b', 'cấp ủy viên'),
    (r'\bĐảng\s+bộ\s+cơ\s+sở\b', 'đảng bộ cơ sở'),
]

_MLVB_ROMAN_CTX_RE = re.compile(
    r'(?i)\b(khóa|khoá|lần\s+thứ|quý|quí|phần|mục|chương|đợt|bước|hạng|kỳ|nhiệm\s+kỳ|tổ|đoàn|loại)\s+(i|ii|iii|iv|v|vi|vii|viii|ix|x|xi|xii|xiii|xiv|xv|xvi|xvii|xviii|xix|xx)\b'
)
_MLVB_EMBED_CODE_RE = re.compile(r'\b(\d+[a-z]?-)([a-zđ]{1,4})/([a-zđ0-9\-]{2,15})\b', re.IGNORECASE)
_MLVB_DOC_TYPES_SORTED = sorted(_MLVB_DOC_TYPES, key=len, reverse=True)
_MLVB_DOC_TYPE_UPPER_RE = re.compile(
    r'^(' + '|'.join(re.escape(dt) for dt in _MLVB_DOC_TYPES_SORTED) + r')(?=$|[\s:,;(\-–—/])'
)
_MLVB_LOWER_DOC_TYPES_SORTED = sorted(_MLVB_LOWER_TO_UPPER_DOC_TYPES, key=len, reverse=True)
_MLVB_DOC_TYPE_ANYCASE_RE = re.compile(
    r'^(' + '|'.join(re.escape(dt) for dt in _MLVB_LOWER_DOC_TYPES_SORTED) + r')(?=$|[\s:,;(])',
    re.IGNORECASE,
)
_VI_SURNAME_PREFIX_RE = re.compile(
    r'(?<![A-Za-zÀ-ỹ])(đồng\s+chí|quần\s+chúng|đ/c|ông|bà)(\s+)'
    r'((?:nguyễn|trần|lê|phạm|hoàng|huỳnh|phan|vũ|võ|đặng|bùi|đỗ|hồ|ngô|dương|lý|đinh|trương|đoàn|lâm|trịnh|mai|đào|vương|tăng|tô|châu|tạ|cao|lưu|thái|hà|hàn|phùng|quách|la|từ|bạch|diệp|giang|kiều|lục|mạc|ninh|thạch|thân|tiêu|tống|triệu|hứa|lương)'
    r'(?:\s+[a-zà-ỹ]{2,}){1,3})\b'
)
_VI_NAME_STOP_WORDS = {
    'và', 'của', 'tại', 'về', 'thuộc', 'năm', 'ngày', 'tháng', 'giữ', 'được', 'bị',
    'có', 'là', 'tham', 'đảng', 'chi', 'phó', 'bí', 'chủ', 'trưởng', 'giám', 'nhân', 'cán', 'công',
}


def _vi_letter_stats(s):
    ls = [c for c in s if c.isalpha()]
    if not ls:
        return 0, 0, 0.0
    ups = sum(1 for c in ls if c.isupper())
    return len(ls), ups, ups / len(ls)


def _decapitalize_vi_archival_segment(seg):
    """Convert an ALL-CAPS Vietnamese archival segment to clean sentence/archival case."""
    if not seg or not seg.strip():
        return seg
    m_pad = re.match(r'^(\s*)(.*?)(\s*)$', seg, re.S)
    lead_ws, core, trail_ws = m_pad.group(1), m_pad.group(2), m_pad.group(3)
    out = core.lower()
    for pat, rep in _VI_ARCHIVAL_PROPER_PHRASES:
        out = re.sub(pat, rep, out, flags=re.IGNORECASE)
    out = _MLVB_ROMAN_CTX_RE.sub(lambda m: f'{m.group(1)} {m.group(2).upper()}', out)
    out = _MLVB_EMBED_CODE_RE.sub(lambda m: f'{m.group(1).upper()}{m.group(2).upper()}/{m.group(3).upper()}', out)

    def _restore_acronym(m):
        tok = m.group(0)
        up = tok.upper()
        if up in _MLVB_KEEP_UPPER_WORDS:
            return up
        if '-' in tok or '/' in tok or '&' in tok:
            parts = re.split(r'([\-/&])', tok)
            if all((p in '-/&' or p.upper() in _MLVB_KEEP_UPPER_WORDS) for p in parts if p):
                return ''.join(p if p in '-/&' else p.upper() for p in parts)
        return tok

    out = re.sub(r'[A-Za-zÀ-ỹ0-9]+(?:[\-/&][A-Za-zÀ-ỹ0-9]+)*', _restore_acronym, out)

    def _cap_person_name(m):
        prefix, sp, name_str = m.group(1), m.group(2), m.group(3)
        words = name_str.split(' ')
        out_w = []
        stopped = False
        for idx_w, w in enumerate(words):
            if idx_w > 0 and (stopped or w.lower() in _VI_NAME_STOP_WORDS):
                stopped = True
                out_w.append(w)
            else:
                out_w.append(w[0].upper() + w[1:] if w else w)
        return prefix + sp + ' '.join(out_w)

    out = _VI_SURNAME_PREFIX_RE.sub(_cap_person_name, out)
    out = re.sub(r'(?i)\bcác\s+chi,\s*đảng\s+bộ\s+cơ\s+sở\b', 'các chi, đảng bộ cơ sở', out)
    out = re.sub(r'\bV/V\b', 'V/v', out)
    out = re.sub(r'\bv/v\b', 'v/v', out)
    out = re.sub(r'\bĐ/C\b', 'đ/c', out)
    return lead_ws + out + trail_ws


def _split_top_parens(text):
    res = []
    pos = 0
    for m in re.finditer(r'\([^()]*\)', text):
        if m.start() > pos:
            res.append((False, text[pos:m.start()]))
        res.append((True, m.group(0)))
        pos = m.end()
    if pos < len(text):
        res.append((False, text[pos:]))
    return res


def _normalize_mlvb_trich_yeu(raw_val, so_ky_hieu=''):
    """
    Normalize MLVB column 4 (Tên loại và trích yếu):
    - Keeps canonical leading document type UPPERCASE (BÁO CÁO, BIÊN BẢN, DANH SÁCH, PHIẾU BẦU CỬ, ...).
    - Converts ALL-CAPS bodies & over-long ALL-CAPS header prefixes (e.g. KẾT LUẬN CỦA BAN THƯỜNG VỤ ĐẢNG ỦY KHỐI ...)
      into clean Vietnamese archival sentence case while preserving acronyms, Roman numerals, and mixed-case tails/names.
    - Uppercases lowercase/Title-Case leading doc types (Giấy mời:, Chương trình...) ONLY when not a Công văn (-CV/).
    """
    s = unicodedata.normalize('NFC', str(raw_val or '')).strip()
    if not s:
        return s
    s = strip_vi_break_chars(s)
    is_cong_van = bool(re.search(r'(?i)-CV[/\-]', strip_vi_break_chars(str(so_ky_hieu or ''))))

    m_dt = _MLVB_DOC_TYPE_UPPER_RE.match(s)
    doc_type = ''
    rest = s
    if m_dt:
        doc_type = m_dt.group(1)
        rest = s[m_dt.end():]
    elif not is_cong_van:
        m_low = _MLVB_DOC_TYPE_ANYCASE_RE.match(s)
        if m_low:
            matched = m_low.group(1)
            if matched != matched.upper():
                doc_type = matched.upper()
                rest = s[m_low.end():]

    if doc_type:
        if not rest.strip():
            return doc_type
        chunks = _split_top_parens(rest)
        non_paren = ''.join(ch for is_p, ch in chunks if not is_p)
        np_n, _, np_ratio = _vi_letter_stats(non_paren)

        if np_n >= 4 and np_ratio >= 0.72:
            new_chunks = []
            for is_p, ch in chunks:
                if is_p:
                    pn, _, pr = _vi_letter_stats(ch)
                    if pn >= 3 and pr >= 0.85:
                        new_chunks.append('(' + _decapitalize_vi_archival_segment(ch[1:-1]) + ')')
                    else:
                        new_chunks.append(ch)
                else:
                    m_tail_mc = re.search(r'(\s*[-–]\s*)([A-ZÀ-Ỹ][a-zà-ỹ]+(?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]+)+)\s*$', ch)
                    if m_tail_mc:
                        head_part = ch[:m_tail_mc.start()]
                        tail_part = ch[m_tail_mc.start():]
                        new_chunks.append(_decapitalize_vi_archival_segment(head_part) + tail_part)
                    else:
                        new_chunks.append(_decapitalize_vi_archival_segment(ch))
            return doc_type + ''.join(new_chunks)

        m_lead_ws = re.match(r'^(\s*)', rest)
        lead_ws = m_lead_ws.group(1)
        body_after_ws = rest[len(lead_ws):]
        tokens = re.split(r'(\s+)', body_after_ws)
        up_tok_end = 0
        up_words = []
        non_acronym_up_words = 0
        for i, tok in enumerate(tokens):
            if not tok or tok.isspace():
                continue
            if tok.startswith('('):
                break
            core_w = re.sub(r'^[\(\[\{"\'.,;:/\-–—]+|[\)\]\}"\'.,;:/\-–—]+$', '', tok)
            wn, _, wr = _vi_letter_stats(core_w)
            if wn == 0:
                if up_words:
                    up_tok_end = i + 1
                    continue
                break
            if wr == 1.0:
                if not up_words and wn == 1:
                    break
                up_words.append(core_w)
                if core_w.upper() not in _MLVB_KEEP_UPPER_WORDS:
                    non_acronym_up_words += 1
                up_tok_end = i + 1
            else:
                break
        if len(up_words) >= 2 and non_acronym_up_words >= 1:
            up_prefix = ''.join(tokens[:up_tok_end])
            tail = ''.join(tokens[up_tok_end:])
            norm_prefix = _decapitalize_vi_archival_segment(up_prefix)
            tail = re.sub(r'^(\s+)(Năm|Ngày|Từ)\b', lambda m: m.group(1) + m.group(2).lower(), tail)
            tail = re.sub(r'^(\s+)Kiểm điểm\b', r'\1kiểm điểm', tail)
            return doc_type + lead_ws + norm_prefix + tail
        return doc_type + rest

    # Fallback: entire cell is ALL-CAPS without a recognized leading doc type
    chunks = _split_top_parens(s)
    non_paren = ''.join(ch for is_p, ch in chunks if not is_p)
    np_n, _, np_ratio = _vi_letter_stats(non_paren)
    if np_n >= 12 and np_ratio >= 0.85:
        new_chunks = []
        for is_p, ch in chunks:
            if is_p:
                pn, _, pr = _vi_letter_stats(ch)
                if pn >= 3 and pr >= 0.85:
                    new_chunks.append('(' + _decapitalize_vi_archival_segment(ch[1:-1]) + ')')
                else:
                    new_chunks.append(ch)
            else:
                new_chunks.append(_decapitalize_vi_archival_segment(ch))
        res = ''.join(new_chunks)
        return (res[0].upper() + res[1:]) if res else res

    return s


def _normalize_mlvb_meta_case(raw_val, col_key=''):
    """Normalize ALL-CAPS Độ mật (MẬT -> Mật) and ALL-CAPS Ghi chú (KHÔNG MỘC,CHỮ KÝ -> Không mộc, chữ ký)."""
    s = unicodedata.normalize('NFC', str(raw_val or '')).strip()
    if not s:
        return s
    if col_key == 'do_mat':
        low = s.lower()
        if low == 'mật':
            return 'Mật'
        if low == 'tối mật':
            return 'Tối mật'
        if low == 'tuyệt mật':
            return 'Tuyệt mật'
        return s
    if col_key == 'ghi_chu':
        n, _, r = _vi_letter_stats(s)
        if n >= 4 and r >= 0.85:
            low = re.sub(r'\s*,\s*', ', ', s.lower())
            return low[0].upper() + low[1:] if low else low
    return s


def _populate_mlvb_table(tbl, proto_hdr_tr, proto_row, data, default_columns, total_w):
    """Populate a cloned MLVB <w:tbl> with header, (1..N) index subheader, and normalized rows."""
    columns = data.get('columns') or default_columns
    col_widths = _compute_twip_widths(columns, total_w)

    for old_tr in list(tbl.findall(f'{W}tr')):
        tbl.remove(old_tr)

    _rebuild_tbl_grid(tbl, col_widths, tbl_ind=0, center_tbl=True)
    hdr_row = copy.deepcopy(proto_hdr_tr)
    _build_dynamic_header_row(hdr_row, columns, col_widths, force_sz_val='24')
    tbl.append(hdr_row)

    # Row 2 of repeating header: column index numbers (1, 2, 3, ..., N)
    custom_num_styles = data.get('num_styles') if isinstance(data.get('num_styles'), dict) else {}
    idx_styles = {}
    for i, c in enumerate(columns):
        st = {'align': 'center', 'italic': True, 'size': 12}
        ovr = custom_num_styles.get(c['key']) or custom_num_styles.get(str(i))
        if isinstance(ovr, dict):
            st.update(ovr)
        idx_styles[c['key']] = st

    idx_row = _build_dynamic_data_row(
        proto_row,
        columns,
        col_widths,
        [str(i + 1) for i in range(len(columns))],
        keep_stt_numpr=False,
        cell_styles=idx_styles,
    )
    idx_trPr = idx_row.find(f'{W}trPr')
    if idx_trPr is None:
        idx_trPr = ET.Element(f'{W}trPr')
        idx_row.insert(0, idx_trPr)
    if idx_trPr.find(f'{W}tblHeader') is None:
        ET.SubElement(idx_trPr, f'{W}tblHeader')
    tbl.append(idx_row)

    use_ditto = bool(data.get('use_ditto', False))
    rows = data.get('rows', [])
    prev_tg = None
    prev_ban = None
    data_keys = [c['key'] for c in columns if not c.get('is_stt')]

    kept_rows = _filter_kept_rows(rows, data_keys)
    stt_idx = 0
    for r in kept_rows:
        stt_idx += 1
        vals = []
        raw_skh = str(r.get('so_ky_hieu', '')).strip()
        for col in columns:
            k = col['key']
            if col.get('is_stt'):
                vals.append(f'{stt_idx:02d}')
                continue
            v = str(r.get(k, '')).strip()
            if k == 'so_ky_hieu' and len(v) >= 1 and v[0].isdigit() and (len(v) == 1 or v[1] in '-/ '):
                v = '0' + v
            elif k == 'trich_yeu':
                v = _normalize_mlvb_trich_yeu(v, raw_skh)
            elif k == 'so_trang' and v.isdigit() and int(v) > 0:
                v = f'{int(v):02d}'
            elif k == 'tac_gia':
                norm_tg = _normalize_mlvb_author(v)
                disp = '//' if (use_ditto and prev_tg and norm_tg and norm_tg == prev_tg) else norm_tg
                if norm_tg and norm_tg != '//':
                    prev_tg = norm_tg
                v = disp
            elif k in ('do_mat', 'ghi_chu'):
                v = _normalize_mlvb_meta_case(v, k)
            elif k == 'ban_chinh_sao':
                disp = '//' if (use_ditto and prev_ban and v and v == prev_ban) else v
                if v and v != '//':
                    prev_ban = v
                v = disp
            vals.append(v)
        tbl.append(_build_dynamic_data_row(proto_row, columns, col_widths, vals, keep_stt_numpr=False, cell_styles=r.get('_styles')))

    if len(tbl.findall(f'{W}tr')) == 2:
        tbl.append(_build_dynamic_data_row(proto_row, columns, col_widths, [''] * len(columns), keep_stt_numpr=False))
    else:
        _apply_table_merges_docx(tbl, kept_rows, columns, data_start_row_idx=2)


def _set_para_ppr_flag(p_el, tag_name):
    """Insert a schema-ordered <w:pPr> boolean flag (e.g. 'keepNext', 'pageBreakBefore')."""
    pPr = p_el.find(f'{W}pPr')
    if pPr is None:
        pPr = ET.Element(f'{W}pPr')
        p_el.insert(0, pPr)
    if pPr.find(f'{W}{tag_name}') is not None:
        return
    order = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore']
    target_rank = order.index(tag_name) if tag_name in order else len(order)
    insert_at = 0
    for idx_c, ch in enumerate(list(pPr)):
        local = ch.tag.split('}')[-1]
        if local in order and order.index(local) < target_rank:
            insert_at = idx_c + 1
    pPr.insert(insert_at, ET.Element(f'{W}{tag_name}'))


def _make_hidden_tiny_para(page_break_before=False):
    """Create a 1pt vanished trailing/separator paragraph so Word NEVER spills onto a blank page."""
    p = ET.Element(f'{W}p')
    pPr = ET.SubElement(p, f'{W}pPr')
    if page_break_before:
        ET.SubElement(pPr, f'{W}pageBreakBefore')
    sp = ET.SubElement(pPr, f'{W}spacing')
    sp.set(f'{W}before', '0')
    sp.set(f'{W}after', '0')
    sp.set(f'{W}line', '20')
    sp.set(f'{W}lineRule', 'exact')
    rPr = ET.SubElement(pPr, f'{W}rPr')
    ET.SubElement(rPr, f'{W}vanish')
    for s_tag in (f'{W}sz', f'{W}szCs'):
        s_el = ET.SubElement(rPr, s_tag)
        s_el.set(f'{W}val', '2')
    return p


def _collapse_trailing_empty_paras(body):
    """Replace empty trailing paragraphs after the last table with one hidden 1pt paragraph."""
    children = list(body)
    tbl_idxs = [i for i, ch in enumerate(children) if ch.tag == f'{W}tbl']
    if not tbl_idxs:
        return
    sectPr = body.find(f'{W}sectPr')
    for ch in children[tbl_idxs[-1] + 1:]:
        if ch is sectPr:
            continue
        if ch.tag == f'{W}p':
            txt = ''.join(t.text or '' for t in ch.findall(f'.//{W}t')).strip()
            has_media = (ch.find(f'.//{W}pict') is not None) or (ch.find(f'.//{W}drawing') is not None)
            if not txt and not has_media:
                body.remove(ch)
    last_non_sect = None
    for ch in reversed(list(body)):
        if ch is not sectPr:
            last_non_sect = ch
            break
    if last_non_sect is not None and last_non_sect.tag == f'{W}tbl':
        tail_p = _make_hidden_tiny_para(page_break_before=False)
        if sectPr is not None:
            body.insert(list(body).index(sectPr), tail_p)
        else:
            body.append(tail_p)


def render_mlvb(data):
    entries, root = _load_template('tpl_mlvb.docx')
    is_land = (data.get('orientation') == 'landscape')
    paper_size = data.get('paper_size', 'A4')
    m_top, m_bot, m_left, m_right = _resolve_margins_twips(data, 1.5, 1.5, 1.5, 1.5)
    _enforce_a4_margins(root, landscape=is_land, top=m_top, bottom=m_bot, left=m_left, right=m_right, paper_size=paper_size)
    _add_page_number_footer(entries, root)

    body = root.find(f'{W}body')
    if data.get('titles'):
        _apply_styled_titles(body, _normalize_mlvb_titles(data['titles'], is_landscape=is_land))
    else:
        raw_fallback = [
            {'text': data.get('title1', 'MỤC LỤC TÀI LIỆU VĂN BẢN'), 'bold': True, 'size': 14, 'align': 'center'},
            {'text': data.get('title2', ''), 'bold': True, 'size': 14, 'align': 'center'},
            {'text': data.get('title3', ''), 'bold': True, 'size': 14, 'align': 'center'},
        ]
        _apply_styled_titles(body, _normalize_mlvb_titles(raw_fallback, is_landscape=is_land))

    page_w, _ = _paper_dims_twips(paper_size, landscape=is_land)
    total_w = max(5000, page_w - m_left - m_right)

    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    proto_hdr_tr = copy.deepcopy(trs[0])
    proto_row = copy.deepcopy(trs[2])
    _populate_mlvb_table(tbl, proto_hdr_tr, proto_row, data, DEFAULT_MLVB_COLS, total_w)
    _collapse_trailing_empty_paras(body)

    return _save_cloned_docx(entries, root)


def render_mlvb_batch(data):
    """
    Merge multiple MLVB tabs into a single .docx with a SINGLE <w:sectPr>
    (no section breaks between tabs) so Word counts page numbers continuously
    and supports deterministic PrintOut page-range chunking.
    """
    tabs = data.get('tabs')
    if not isinstance(tabs, list) or len(tabs) == 0:
        raise ValueError('tabs must be a non-empty list')

    entries, root = _load_template('tpl_mlvb.docx')
    is_land = (data.get('orientation') == 'landscape')
    paper_size = data.get('paper_size', 'A4')
    m_top, m_bot, m_left, m_right = _resolve_margins_twips(data, 1.5, 1.5, 1.5, 1.5)
    _enforce_a4_margins(root, landscape=is_land, top=m_top, bottom=m_bot, left=m_left, right=m_right, paper_size=paper_size)

    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')

    # Capture template prototypes before clearing body
    proto_title_p = None
    proto_spacer_p = None
    orig_tbl = body.find(f'{W}tbl')
    for ch in list(body):
        if ch is orig_tbl:
            break
        if ch.tag == f'{W}p':
            txt = ''.join(x.text or '' for x in ch.findall(f'.//{W}t')).strip()
            if txt and proto_title_p is None:
                proto_title_p = copy.deepcopy(ch)
            elif not txt:
                proto_spacer_p = copy.deepcopy(ch)

    if proto_title_p is None:
        proto_title_p = ET.Element(f'{W}p')

    orig_trs = orig_tbl.findall(f'{W}tr')
    proto_hdr_tr = copy.deepcopy(orig_trs[0])
    proto_row = copy.deepcopy(orig_trs[2])
    proto_tbl_shell = copy.deepcopy(orig_tbl)
    for old_tr in list(proto_tbl_shell.findall(f'{W}tr')):
        proto_tbl_shell.remove(old_tr)

    # Clear body except the single sectPr
    for ch in list(body):
        if ch is not sectPr:
            body.remove(ch)

    def _append_before_sect(el):
        if sectPr is not None:
            body.insert(list(body).index(sectPr), el)
        else:
            body.append(el)

    page_w, _ = _paper_dims_twips(paper_size, landscape=is_land)
    total_w = max(5000, page_w - m_left - m_right)
    shared_default_cols = data.get('columns') or DEFAULT_MLVB_COLS

    for idx, tab in enumerate(tabs):
        if not isinstance(tab, dict):
            continue
        need_page_break = (idx > 0)

        titles_list = tab.get('titles')
        if not titles_list:
            fallback_titles = [
                tab.get('title1') or 'MỤC LỤC TÀI LIỆU VĂN BẢN',
                tab.get('title2') or tab.get('tab_name') or '',
                tab.get('title3') or '',
            ]
            titles_list = [
                {'text': t, 'bold': True, 'size': 14, 'align': 'center'}
                for t in fallback_titles if str(t).strip()
            ]
        titles_list = _normalize_mlvb_titles(titles_list, is_landscape=is_land)
        tab_title_added = False
        for item in titles_list:
            if not isinstance(item, dict):
                continue
            p_el = _build_styled_title_para(proto_title_p, item)
            if p_el is not None:
                if need_page_break and not tab_title_added:
                    # Use <w:pageBreakBefore/> on the next tab's first heading instead of an
                    # intermediate <w:br w:type="page"/> paragraph so a table ending at the bottom
                    # of a page NEVER produces a blank extra page in Word!
                    _set_para_ppr_flag(p_el, 'pageBreakBefore')
                    need_page_break = False
                _set_para_ppr_flag(p_el, 'keepNext')
                _append_before_sect(p_el)
                tab_title_added = True

        if need_page_break:
            _append_before_sect(_make_hidden_tiny_para(page_break_before=True))
            need_page_break = False

        if proto_spacer_p is not None and tab_title_added:
            sp_p = copy.deepcopy(proto_spacer_p)
            _set_para_ppr_flag(sp_p, 'keepNext')
            _append_before_sect(sp_p)

        tab_tbl = copy.deepcopy(proto_tbl_shell)
        _populate_mlvb_table(tab_tbl, proto_hdr_tr, proto_row, tab, shared_default_cols, total_w)
        _append_before_sect(tab_tbl)

    # Trailing hidden 1pt paragraph required by Word after a table at end of body
    _collapse_trailing_empty_paras(body)

    start_page = max(1, int(data.get('start_page') or 1))
    page_numbers = bool(data.get('page_numbers', True))
    if page_numbers:
        plain_page = (len(tabs) > 1) or (start_page > 1) or bool(data.get('force_plain_page'))
        _add_page_number_footer(entries, root, plain_page=plain_page, start_page=start_page)
    elif sectPr is not None:
        for old_ref in list(sectPr.findall(f'{W}footerReference')):
            sectPr.remove(old_ref)

    docx_bytes = _save_cloned_docx(entries, root)
    if data.get('_embedded_fonts'):
        docx_bytes = embed_custom_fonts_in_docx_bytes(docx_bytes, data.get('_embedded_fonts'))
    return docx_bytes



# ==============================================================================
# KHUÔN 8: MỤC LỤC HỒ SƠ (8 CỘT, HEADER NỀN XANH NHẠT #E9EFF7)
# ==============================================================================
DEFAULT_MLHS_COLS = [
    {'key': 'hop', 'label': 'Hộp/Cặp\nsố', 'width_pct': 8.5, 'align': 'center'},
    {'key': 'so_hoso', 'label': 'Số, ký\nhiệu hồ sơ', 'width_pct': 9.0, 'align': 'center'},
    {'key': 'tieu_de', 'label': 'Tên hồ sơ (đvbq)', 'width_pct': 31.0, 'align': 'left'},
    {'key': 'thoi_gian', 'label': 'Thời gian bắt\nđầu/kết thúc', 'width_pct': 15.5, 'align': 'center'},
    {'key': 'so_trang', 'label': 'Số trang', 'width_pct': 8.0, 'align': 'center'},
    {'key': 'so_tailieu', 'label': 'Số tài liệu', 'width_pct': 8.0, 'align': 'center'},
    {'key': 'thoi_han', 'label': 'Thời hạn bảo quản', 'width_pct': 12.0, 'align': 'center'},
    {'key': 'ghi_chu', 'label': 'Ghi\nchú', 'width_pct': 8.0, 'align': 'center'},
]


def render_mlhs(data):
    entries, root = _load_template('tpl_mlvb.docx')
    is_land = (data.get('orientation') == 'landscape')
    m_top, m_bot, m_left, m_right = _resolve_margins_twips(data, 1.5, 1.5, 1.5, 1.5)
    _enforce_a4_margins(root, landscape=is_land, top=m_top, bottom=m_bot, left=m_left, right=m_right)
    body = root.find(f'{W}body')

    if data.get('titles'):
        _apply_styled_titles(body, data['titles'])
    else:
        fallback_titles = [
            {'text': data.get('title1', 'MỤC LỤC HỒ SƠ, TÀI LIỆU NỘP LƯU'), 'bold': True, 'size': 14, 'align': 'center'},
            {'text': data.get('title2', 'NĂM ....'), 'bold': True, 'size': 14, 'align': 'center'},
        ]
        if str(data.get('title3') or '').strip():
            fallback_titles.append({'text': data.get('title3'), 'bold': False, 'size': 13, 'align': 'center'})
        _apply_styled_titles(body, fallback_titles)

    columns = data.get('columns') or DEFAULT_MLHS_COLS
    page_w = 16838 if is_land else 11906
    col_widths = _compute_twip_widths(columns, max(5000, page_w - m_left - m_right))

    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    _rebuild_tbl_grid(tbl, col_widths)
    _build_dynamic_header_row(trs[0], columns, col_widths)

    proto_row = copy.deepcopy(trs[2] if len(trs) > 2 else trs[1])
    for old_tr in trs[1:]:
        tbl.remove(old_tr)

    # Row 2 of repeating header: column index numbers (1, 2, 3, ..., N)
    custom_num_styles = data.get('num_styles') if isinstance(data.get('num_styles'), dict) else {}
    idx_styles = {}
    for i, c in enumerate(columns):
        st = {'align': 'center', 'italic': True, 'size': 12}
        ovr = custom_num_styles.get(c['key']) or custom_num_styles.get(str(i))
        if isinstance(ovr, dict):
            st.update(ovr)
        idx_styles[c['key']] = st

    idx_row = _build_dynamic_data_row(
        proto_row,
        columns,
        col_widths,
        [str(i + 1) for i in range(len(columns))],
        keep_stt_numpr=False,
        cell_styles=idx_styles,
    )
    idx_trPr = idx_row.find(f'{W}trPr')
    if idx_trPr is None:
        idx_trPr = ET.Element(f'{W}trPr')
        idx_row.insert(0, idx_trPr)
    if idx_trPr.find(f'{W}tblHeader') is None:
        ET.SubElement(idx_trPr, f'{W}tblHeader')
    tbl.append(idx_row)

    data_keys = [c['key'] for c in columns if not c.get('is_stt')]
    kept_rows = _filter_kept_rows(data.get('rows', []), data_keys)
    stt = 0
    for r in kept_rows:
        stt += 1
        vals = [str(stt) if c.get('is_stt') else str(r.get(c['key'], '')).strip() for c in columns]
        tbl.append(_build_dynamic_data_row(proto_row, columns, col_widths, vals, keep_stt_numpr=False, cell_styles=r.get('_styles')))

    _apply_table_merges_docx(tbl, kept_rows, columns, data_start_row_idx=2)
    _collapse_trailing_empty_paras(body)
    return _save_cloned_docx(entries, root)


# ==============================================================================
# KHUÔN 2: MỤC LỤC HỘP SỐ (HỘP SỐ xx.docx)
# ==============================================================================
DEFAULT_HOP_COLS = [
    {'key': 'stt', 'label': 'STT', 'width_pct': 12, 'align': 'center', 'is_stt': True},
    {'key': 'noi_dung', 'label': 'NỘI DUNG', 'width_pct': 68, 'align': 'left'},
    {'key': 'so_dvbq', 'label': 'HỒ SƠ\n(ĐVBQ)', 'width_pct': 20, 'align': 'center'},
]


def render_hop(data):
    entries, root = _load_template('tpl_hop.docx')
    is_land = (data.get('orientation') == 'landscape')
    m_top, m_bot, m_left, m_right = _resolve_margins_twips(data, 1.5, 1.5, 1.5, 1.5)
    _enforce_a4_margins(root, landscape=is_land, top=m_top, bottom=m_bot, left=m_left, right=m_right)
    body = root.find(f'{W}body')

    if data.get('titles'):
        _apply_styled_titles(body, data['titles'])
    else:
        title_paras = []
        for ch in body:
            if ch.tag == f'{W}tbl':
                break
            if ch.tag == f'{W}p':
                txt = ''.join(x.text or '' for x in ch.findall(f'.//{W}t')).strip()
                if txt:
                    title_paras.append(ch)
        for idx, key in enumerate(['title1', 'title2', 'title3', 'title4', 'title5']):
            if idx < len(title_paras) and key in data:
                _set_para_text(title_paras[idx], data.get(key, ''))

    columns = data.get('columns') or DEFAULT_HOP_COLS
    page_w = 16838 if is_land else 11906
    col_widths = _compute_twip_widths(columns, max(5000, page_w - m_left - m_right))

    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    _rebuild_tbl_grid(tbl, col_widths)
    _build_dynamic_header_row(trs[0], columns, col_widths)

    proto_row = copy.deepcopy(trs[1])
    for old_tr in trs[1:]:
        tbl.remove(old_tr)

    data_keys = [c['key'] for c in columns if not c.get('is_stt')]
    kept_rows = _filter_kept_rows(data.get('rows', []), data_keys)
    hop_stt = 0
    for r in kept_rows:
        hop_stt += 1
        vals = [str(hop_stt) if c.get('is_stt') else str(r.get(c['key'], '')).strip() for c in columns]
        tbl.append(_build_dynamic_data_row(proto_row, columns, col_widths, vals, keep_stt_numpr=False, cell_styles=r.get('_styles')))

    _apply_table_merges_docx(tbl, kept_rows, columns, data_start_row_idx=1)
    _collapse_trailing_empty_paras(body)
    return _save_cloned_docx(entries, root)



# ==============================================================================
# KHUÔN 3: BẢNG KÊ ĐƠN VỊ BẢO QUẢN (A4 Landscape, NO auto Số ĐVBQ)
# ==============================================================================
DEFAULT_BK_COLS = [
    {'key': 'so_hop', 'label': 'Hộp/Cặp\nsố', 'width_pct': 7, 'align': 'center'},
    {'key': 'so_dvbq', 'label': 'Số, ký\nhiệu hồ sơ', 'width_pct': 7, 'align': 'center'},
    {'key': 'ten_dvbq', 'label': 'Tên hồ sơ (đvbq)', 'width_pct': 36, 'align': 'left'},
    {'key': 'ngay', 'label': 'Thời gian bắt\nđầu/ kết thúc', 'width_pct': 16, 'align': 'center'},
    {'key': 'so_to', 'label': 'Số\ntrang', 'width_pct': 6, 'align': 'center'},
    {'key': 'so_tai_lieu', 'label': 'Số tài\nliệu', 'width_pct': 6, 'align': 'center'},
    {'key': 'thoi_han', 'label': 'Thời hạn\nbảo quản', 'width_pct': 11, 'align': 'center'},
    {'key': 'ghi_chu', 'label': 'Ghi\nchú', 'width_pct': 11, 'align': 'left'},
]


def render_bangke(data):
    entries, root = _load_template('tpl_bangke.docx')
    is_land = (data.get('orientation', 'landscape') == 'landscape')
    m_top, m_bot, m_left, m_right = _resolve_margins_twips(data, 1.5, 1.5, 1.5, 1.5)
    _enforce_a4_margins(root, landscape=is_land, top=m_top, bottom=m_bot, left=m_left, right=m_right)
    body = root.find(f'{W}body')

    if data.get('titles'):
        _apply_styled_titles(body, data['titles'])
    else:
        title_paras = []
        for ch in body:
            if ch.tag == f'{W}tbl':
                break
            if ch.tag == f'{W}p':
                txt = ''.join(x.text or '' for x in ch.findall(f'.//{W}t')).strip()
                if txt:
                    title_paras.append(ch)
        if len(title_paras) >= 1:
            _set_para_text(title_paras[0], data.get('title1', 'BẢNG KÊ ĐƠN VỊ BẢO QUẢN PHÔNG LƯU TRỮ'))
        if len(title_paras) >= 2:
            _set_para_text(title_paras[1], data.get('title2', ''))

    columns = data.get('columns') or DEFAULT_BK_COLS
    page_w = 16838 if is_land else 11906
    col_widths = _compute_twip_widths(columns, max(5000, page_w - m_left - m_right))

    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    _rebuild_tbl_grid(tbl, col_widths)
    _build_dynamic_header_row(trs[0], columns, col_widths)

    proto_group = copy.deepcopy(trs[1])
    proto_data = copy.deepcopy(trs[2])
    for old_tr in trs[1:]:
        tbl.remove(old_tr)

    num_vals = [str(i + 1) for i in range(len(columns))]
    num_styles = {str(i): {'italic': True, 'align': 'center'} for i in range(len(columns))}
    tbl.append(_build_dynamic_data_row(proto_data, columns, col_widths, num_vals, keep_stt_numpr=False, cell_styles=num_styles))

    data_keys = [c['key'] for c in columns]
    kept_rows = _filter_kept_rows(data.get('rows', []), data_keys)
    for r in kept_rows:
        if r.get('is_group'):
            grow = copy.deepcopy(proto_group)
            gtcs = grow.findall(f'{W}tc')
            c0 = copy.deepcopy(gtcs[0])
            c1 = copy.deepcopy(gtcs[1] if len(gtcs) > 1 else gtcs[0])
            for tc in gtcs:
                grow.remove(tc)
            _set_tc_width(c0, col_widths[0])
            _set_cell_text(c0, '', strip_numpr=True)
            grow.append(c0)
            if len(col_widths) > 1:
                _set_tc_width(c1, sum(col_widths[1:]))
                tcPr = c1.find(f'{W}tcPr')
                if tcPr is None:
                    tcPr = ET.Element(f'{W}tcPr')
                    c1.insert(0, tcPr)
                gs = tcPr.find(f'{W}gridSpan')
                if gs is None:
                    gs = ET.SubElement(tcPr, f'{W}gridSpan')
                gs.set(f'{W}val', str(len(col_widths) - 1))
                _set_cell_text(c1, r.get('ten_dvbq', ''), strip_numpr=True)
                grow.append(c1)
            tbl.append(grow)
        else:
            vals = [str(r.get(c['key'], '')).strip() for c in columns]
            tbl.append(_build_dynamic_data_row(proto_data, columns, col_widths, vals, keep_stt_numpr=False, cell_styles=r.get('_styles')))

    _apply_table_merges_docx(tbl, kept_rows, columns, data_start_row_idx=2)
    _collapse_trailing_empty_paras(body)
    return _save_cloned_docx(entries, root)



# ==============================================================================
# KHUÔN 4: BÌA MỤC LỤC HỒ SƠ
# ==============================================================================
def render_bia(data):
    entries, root = _load_template('tpl_bia.docx')
    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')

    # Lock TRUE A4 Landscape (297mm x 210mm = 16838 x 11906 twips) with balanced inner padding matching Web .bia-frame
    pg_w, pg_h = 16838, 11906
    mar_top, mar_bot, mar_lr = 1120, 1080, 1360
    if sectPr is not None:
        pgSz = sectPr.find(f'{W}pgSz')
        if pgSz is None:
            pgSz = ET.SubElement(sectPr, f'{W}pgSz')
        pgSz.set(f'{W}w', str(pg_w))
        pgSz.set(f'{W}h', str(pg_h))
        pgSz.set(f'{W}orient', 'landscape')
        pgMar = sectPr.find(f'{W}pgMar')
        if pgMar is None:
            pgMar = ET.SubElement(sectPr, f'{W}pgMar')
        pgMar.set(f'{W}top', str(mar_top))
        pgMar.set(f'{W}bottom', str(mar_bot))
        pgMar.set(f'{W}left', str(mar_lr))
        pgMar.set(f'{W}right', str(mar_lr))
        pgMar.set(f'{W}gutter', '0')
        docGrid = sectPr.find(f'{W}docGrid')
        if docGrid is not None:
            sectPr.remove(docGrid)
        cmp_map = {
            'thinThick': ('thinThickSmallGap', '24'),
            'thickThin': ('thickThinSmallGap', '24'),
            'double': ('double', '18'),
            'triple': ('triple', '18'),
            'cornerFrame': ('thinThickMediumGap', '24'),
            'single': ('single', '18'),
        }
        ctype = str(data.get('compound_type') or 'cornerFrame')
        pgBdr = sectPr.find(f'{W}pgBorders')
        if ctype == 'cornerFrame':
            # cornerFrame uses exact VML vector frame with 4 archival corner boxes (matching Web 1:1)
            if pgBdr is not None:
                sectPr.remove(pgBdr)
        else:
            bv, bsz = cmp_map.get(ctype, ('thinThickSmallGap', '24'))
            if pgBdr is None:
                pgBdr = ET.SubElement(sectPr, f'{W}pgBorders')
            pgBdr.set(f'{W}offsetFrom', 'page')
            for side in ('top', 'left', 'bottom', 'right'):
                el = pgBdr.find(f'{W}{side}')
                if el is None:
                    el = ET.SubElement(pgBdr, f'{W}{side}')
                el.set(f'{W}val', bv)
                el.set(f'{W}sz', bsz)
                el.set(f'{W}space', '24')
                el.set(f'{W}color', '000000')

    usable_w = pg_w - mar_lr * 2          # 14118 twips
    usable_h = pg_h - mar_top - mar_bot   # 9706 twips

    # Remove all body children except sectPr
    for ch in list(body):
        if ch is not sectPr:
            body.remove(ch)

    # Collect top & mid lines (supports both rich top_lines/mid_lines and legacy line1..line6)
    top_lines = [x for x in (data.get('top_lines') or []) if str(x.get('text', '')).strip()]
    mid_lines = [x for x in (data.get('mid_lines') or []) if str(x.get('text', '')).strip()]
    if not top_lines and not mid_lines:
        for k, sz, bld in [('line1', 18, False), ('line2', 18, True), ('line3', 18, True)]:
            t = str(data.get(k, '') or '').strip()
            if t:
                top_lines.append({'text': t, 'size': sz, 'bold': bld, 'align': 'center'})
        for k, sz, bld in [('line4', 36, True), ('line5', 24, False), ('line6', 24, False)]:
            t = str(data.get(k, '') or '').strip()
            if t:
                mid_lines.append({'text': t, 'size': sz, 'bold': bld, 'align': 'center'})

    def _build_bia_para(text, size_pt=18, bold=False, italic=False, underline=False, align='center', color='', font='Times New Roman', line_height=1.25, sp_after=80):
        p = ET.Element(f'{W}p')
        pPr = ET.SubElement(p, f'{W}pPr')
        jc = ET.SubElement(pPr, f'{W}jc')
        jc.set(f'{W}val', _norm_w_jc(align, 'center'))
        sp = ET.SubElement(pPr, f'{W}spacing')
        sp.set(f'{W}before', '0')
        sp.set(f'{W}after', str(sp_after))
        try:
            lh_f = float(line_height or 1.25)
            if not (0.8 <= lh_f <= 3.0):
                lh_f = 1.25
        except Exception:
            lh_f = 1.25
        sp.set(f'{W}line', str(int(round(lh_f * 240))))
        sp.set(f'{W}lineRule', 'auto')

        r = ET.SubElement(p, f'{W}r')
        rPr = ET.SubElement(r, f'{W}rPr')
        font_name = str(font or 'Times New Roman').strip() or 'Times New Roman'
        rFonts = ET.SubElement(rPr, f'{W}rFonts')
        for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            rFonts.set(f'{W}{a}', font_name)
        # Explicitly set w:val="1" or "0" so tpl_bia.docx docDefaults (<w:b/>) NEVER forces regular text to bold!
        b_el = ET.SubElement(rPr, f'{W}b')
        b_el.set(f'{W}val', '1' if bold else '0')
        bcs_el = ET.SubElement(rPr, f'{W}bCs')
        bcs_el.set(f'{W}val', '1' if bold else '0')
        i_el = ET.SubElement(rPr, f'{W}i')
        i_el.set(f'{W}val', '1' if italic else '0')
        ics_el = ET.SubElement(rPr, f'{W}iCs')
        ics_el.set(f'{W}val', '1' if italic else '0')
        if underline:
            u = ET.SubElement(rPr, f'{W}u')
            u.set(f'{W}val', 'single')
        sz_val = str(int(round(float(size_pt or 18) * 2)))
        for s_tag in (f'{W}sz', f'{W}szCs'):
            s_el = ET.SubElement(rPr, s_tag)
            s_el.set(f'{W}val', sz_val)
        col_hex = str(color or '').lstrip('#').upper()
        c_el = ET.SubElement(rPr, f'{W}color')
        c_el.set(f'{W}val', col_hex if len(col_hex) == 6 else '000000')

        lines = str(text or '').split('\n')
        for idx_l, part in enumerate(lines):
            if idx_l > 0:
                ET.SubElement(r, f'{W}br')
            t_el = ET.SubElement(r, f'{W}t')
            t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t_el.text = _clean_xml_text(part)
        return p

    # Build a full-page borderless 3-row layout table (Top | Center | Bottom) so Word ALWAYS matches Web 1:1 on 1 page!
    left_w = int(usable_w * 0.68)
    right_w = usable_w - left_w
    row1_h = int(usable_h * 0.22)   # Top org titles
    row2_h = int(usable_h * 0.52)   # Center main title (36pt + 24pt + 24pt)
    row3_h = usable_h - row1_h - row2_h - 240  # Bottom metadata (compact buffer so Word NEVER spills to page 2)

    tbl = ET.Element(f'{W}tbl')
    tblPr = ET.SubElement(tbl, f'{W}tblPr')
    tblW = ET.SubElement(tblPr, f'{W}tblW')
    tblW.set(f'{W}w', str(usable_w))
    tblW.set(f'{W}type', 'dxa')
    tblJc = ET.SubElement(tblPr, f'{W}jc')
    tblJc.set(f'{W}val', 'center')
    tblLayout = ET.SubElement(tblPr, f'{W}tblLayout')
    tblLayout.set(f'{W}type', 'fixed')
    tblBorders = ET.SubElement(tblPr, f'{W}tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        b = ET.SubElement(tblBorders, f'{W}{side}')
        b.set(f'{W}val', 'none')
        b.set(f'{W}sz', '0')
        b.set(f'{W}space', '0')
        b.set(f'{W}color', 'auto')

    tblGrid = ET.SubElement(tbl, f'{W}tblGrid')
    for cw in (left_w, right_w):
        gc = ET.SubElement(tblGrid, f'{W}gridCol')
        gc.set(f'{W}w', str(cw))

    def _add_full_row(height_twips, valign, items):
        tr = ET.SubElement(tbl, f'{W}tr')
        trPr = ET.SubElement(tr, f'{W}trPr')
        trH = ET.SubElement(trPr, f'{W}trHeight')
        trH.set(f'{W}val', str(height_twips))
        trH.set(f'{W}hRule', 'atLeast')
        tc = ET.SubElement(tr, f'{W}tc')
        tcPr = ET.SubElement(tc, f'{W}tcPr')
        tcW = ET.SubElement(tcPr, f'{W}tcW')
        tcW.set(f'{W}w', str(usable_w))
        tcW.set(f'{W}type', 'dxa')
        gs = ET.SubElement(tcPr, f'{W}gridSpan')
        gs.set(f'{W}val', '2')
        va = ET.SubElement(tcPr, f'{W}vAlign')
        va.set(f'{W}val', valign)
        if not items:
            tc.append(_build_bia_para('', size_pt=14))
        else:
            for idx_it, it in enumerate(items):
                tc.append(_build_bia_para(
                    it.get('text', ''),
                    size_pt=it.get('size', 18),
                    bold=bool(it.get('bold', False)),
                    italic=bool(it.get('italic', False)),
                    underline=bool(it.get('underline', False)),
                    align=it.get('align', 'center'),
                    color=it.get('color', ''),
                    font=it.get('font', 'Times New Roman'),
                    line_height=it.get('lineHeight', 1.25),
                    sp_after=100 if idx_it < len(items) - 1 else 0,
                ))

    _add_full_row(row1_h, 'top', top_lines)
    _add_full_row(row2_h, 'center', mid_lines)

    # Row 3: Bottom 2-column metadata (Left: Phông số / MLHS / Số trang; Right: Thời hạn bảo quản) — 15pt Bold!
    tr3 = ET.SubElement(tbl, f'{W}tr')
    tr3Pr = ET.SubElement(tr3, f'{W}trPr')
    tr3H = ET.SubElement(tr3Pr, f'{W}trHeight')
    tr3H.set(f'{W}val', str(row3_h))
    tr3H.set(f'{W}hRule', 'atLeast')

    tc_l = ET.SubElement(tr3, f'{W}tc')
    tc_l_pr = ET.SubElement(tc_l, f'{W}tcPr')
    tc_l_w = ET.SubElement(tc_l_pr, f'{W}tcW')
    tc_l_w.set(f'{W}w', str(left_w))
    tc_l_w.set(f'{W}type', 'dxa')
    tc_l_va = ET.SubElement(tc_l_pr, f'{W}vAlign')
    tc_l_va.set(f'{W}val', 'bottom')
    tc_l.append(_build_bia_para(f"Phông số: {data.get('phong_so', '')}", size_pt=15, bold=True, align='left', sp_after=80))
    tc_l.append(_build_bia_para(f"MLHS: {data.get('mlhs', '')}", size_pt=15, bold=True, align='left', sp_after=80))
    tc_l.append(_build_bia_para(f"Số trang: {data.get('so_trang', '')}", size_pt=15, bold=True, align='left', sp_after=0))

    tc_r = ET.SubElement(tr3, f'{W}tc')
    tc_r_pr = ET.SubElement(tc_r, f'{W}tcPr')
    tc_r_w = ET.SubElement(tc_r_pr, f'{W}tcW')
    tc_r_w.set(f'{W}w', str(right_w))
    tc_r_w.set(f'{W}type', 'dxa')
    tc_r_va = ET.SubElement(tc_r_pr, f'{W}vAlign')
    tc_r_va.set(f'{W}val', 'bottom')
    tc_r.append(_build_bia_para('Thời hạn bảo quản', size_pt=15, bold=True, align='center', sp_after=80))
    tc_r.append(_build_bia_para(str(data.get('thoi_han', '') or ''), size_pt=15, bold=True, align='center', sp_after=0))

    body.insert(0, tbl)
    # Word requires a trailing paragraph after a table at end of body; keep it 1pt tiny so it NEVER creates page 2!
    tail_p = ET.Element(f'{W}p')
    tail_pPr = ET.SubElement(tail_p, f'{W}pPr')
    tail_sp = ET.SubElement(tail_pPr, f'{W}spacing')
    tail_sp.set(f'{W}before', '0')
    tail_sp.set(f'{W}after', '0')
    tail_sp.set(f'{W}line', '20')
    tail_sp.set(f'{W}lineRule', 'exact')
    tail_rPr = ET.SubElement(tail_pPr, f'{W}rPr')
    for s_tag in (f'{W}sz', f'{W}szCs'):
        s_el = ET.SubElement(tail_rPr, s_tag)
        s_el.set(f'{W}val', '2')

    if str(data.get('compound_type') or 'cornerFrame') == 'cornerFrame':
        # Draw crisp vector archival corner-box frame (4 góc vuông + viền mảnh ngoài + viền dày trong)
        V_NS = NAMESPACES['v']
        V = f'{{{V_NS}}}'
        # A4 Landscape = 841.9pt x 595.3pt -> coordsize 8419 x 5953 (10 units = 1pt)
        x0, y0 = 280, 280
        fw, fh = 8419 - 560, 5953 - 560
        inset_in = 42       # 4.2pt gap between outer thin & inner thick lines
        box = 105           # 10.5pt corner square
        gap = 28            # 2.8pt white cutout separating corner square from outer thin line
        tick = 26           # 2.6pt inner corner cross-ticks

        pict_r = ET.SubElement(tail_p, f'{W}r')
        pict = ET.SubElement(pict_r, f'{W}pict')
        grp = ET.SubElement(pict, f'{V}group')
        grp.set('id', 'BiaCornerFrame')
        grp.set(
            'style',
            'position:absolute;left:0;top:0;margin-left:0pt;margin-top:0pt;'
            'width:841.9pt;height:595.3pt;z-index:-251658240;'
            'mso-position-horizontal:absolute;mso-position-horizontal-relative:page;'
            'mso-position-vertical:absolute;mso-position-vertical-relative:page'
        )
        grp.set('coordorigin', '0,0')
        grp.set('coordsize', '8419,5953')

        # 1. Outer thin border
        r_out = ET.SubElement(grp, f'{V}rect')
        r_out.set('style', f'position:absolute;left:{x0};top:{y0};width:{fw};height:{fh}')
        r_out.set('filled', 'f')
        r_out.set('strokecolor', '#000000')
        r_out.set('strokeweight', '1.2pt')

        # 2. Inner thick border
        r_in = ET.SubElement(grp, f'{V}rect')
        r_in.set('style', f'position:absolute;left:{x0 + inset_in};top:{y0 + inset_in};width:{fw - inset_in * 2};height:{fh - inset_in * 2}')
        r_in.set('filled', 'f')
        r_in.set('strokecolor', '#000000')
        r_in.set('strokeweight', '2.75pt')

        # 3. Four archival corner boxes (TL, TR, BL, BR)
        corners = [
            (x0, y0, 1, 1),
            (x0 + fw, y0, -1, 1),
            (x0, y0 + fh, 1, -1),
            (x0 + fw, y0 + fh, -1, -1),
        ]
        for cx, cy, sx, sy in corners:
            # 3a. Two small white masks breaking the outer thin line right next to the corner box
            mx1 = cx + box if sx > 0 else cx - box - gap
            my1 = cy - 14
            m_h = ET.SubElement(grp, f'{V}rect')
            m_h.set('style', f'position:absolute;left:{mx1};top:{my1};width:{gap};height:28')
            m_h.set('filled', 't')
            m_h.set('fillcolor', '#FFFFFF')
            m_h.set('stroked', 'f')

            mx2 = cx - 14
            my2 = cy + box if sy > 0 else cy - box - gap
            m_v = ET.SubElement(grp, f'{V}rect')
            m_v.set('style', f'position:absolute;left:{mx2};top:{my2};width:28;height:{gap}')
            m_v.set('filled', 't')
            m_v.set('fillcolor', '#FFFFFF')
            m_v.set('stroked', 'f')

            # 3b. Corner square (hollow so the inner thick corner sits right inside it)
            bx = cx if sx > 0 else cx - box
            by = cy if sy > 0 else cy - box
            c_box = ET.SubElement(grp, f'{V}rect')
            c_box.set('style', f'position:absolute;left:{bx};top:{by};width:{box};height:{box}')
            c_box.set('filled', 'f')
            c_box.set('strokecolor', '#000000')
            c_box.set('strokeweight', '1.2pt')

            # 3c. Two short inner ticks extending from the corner square's inner vertex
            ix, iy = cx + sx * box, cy + sy * box
            l_h = ET.SubElement(grp, f'{V}line')
            l_h.set('from', f'{ix},{iy}')
            l_h.set('to', f'{ix + sx * tick},{iy}')
            l_h.set('strokecolor', '#000000')
            l_h.set('strokeweight', '1.2pt')

            l_v = ET.SubElement(grp, f'{V}line')
            l_v.set('from', f'{ix},{iy}')
            l_v.set('to', f'{ix},{iy + sy * tick}')
            l_v.set('strokecolor', '#000000')
            l_v.set('strokeweight', '1.2pt')

    body.insert(1, tail_p)

    return _save_cloned_docx(entries, root)



# ==============================================================================
# KHUÔN 5: DÁN GÁY HỒ SƠ (2 cột x 4 hàng/trang)
# ==============================================================================
def render_dangay(data):
    entries, root = _load_template('tpl_dangay.docx')
    body = root.find(f'{W}body')
    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    proto_row = copy.deepcopy(trs[0])
    proto_tc = copy.deepcopy(proto_row.findall(f'{W}tc')[0])
    for old_tr in trs:
        tbl.remove(old_tr)

    labels = data.get('labels', [])
    if len(labels) % 2 == 1:
        labels = labels + [None]

    def fill_cell(tc, item):
        paras = [p for p in tc.findall(f'{W}p') if ''.join(x.text or '' for x in p.findall(f'.//{W}t')).strip()]
        if not item:
            for p in tc.findall(f'{W}p'):
                _set_para_text(p, '')
            return
        vals = [
            item.get('l1', 'TÀI LIỆU LƯU TRỮ'),
            item.get('l2', ''),
            item.get('l3', ''),
            item.get('l4', '-----'),
            item.get('l5', ''),
        ]
        for idx, p in enumerate(paras):
            if idx < len(vals):
                _set_para_text(p, vals[idx])

    for i in range(0, len(labels), 2):
        row = copy.deepcopy(proto_row)
        trPr = row.find(f'{W}trPr')
        if trPr is None:
            trPr = ET.Element(f'{W}trPr')
            row.insert(0, trPr)
        if trPr.find(f'{W}cantSplit') is None:
            ET.SubElement(trPr, f'{W}cantSplit')
        tcs = row.findall(f'{W}tc')
        row.remove(tcs[0])
        row.remove(tcs[1])
        c0 = copy.deepcopy(proto_tc)
        c1 = copy.deepcopy(proto_tc)
        fill_cell(c0, labels[i])
        fill_cell(c1, labels[i + 1])
        row.append(c0)
        row.append(c1)
        tbl.append(row)

    _enforce_a4_margins(root, landscape=False, top=680, bottom=680, left=680, right=680)
    _rebuild_tbl_grid(tbl, [5273, 5273], tbl_ind=0, center_tbl=True)
    _collapse_trailing_empty_paras(body)

    return _save_cloned_docx(entries, root)


# ==============================================================================
# KHUÔN 6: DÁN NHÃN HỘP (từ mẫu dán Nhãn Hộp.doc: Cơ quan / Phông số / ĐVBQ / Hộp số)
# ==============================================================================
def render_nhanhop(data):
    entries, root = _load_template('tpl_dangay.docx')
    body = root.find(f'{W}body')
    tbl = body.find(f'{W}tbl')
    trs = tbl.findall(f'{W}tr')
    proto_row = copy.deepcopy(trs[0])
    proto_tc = copy.deepcopy(proto_row.findall(f'{W}tc')[0])
    for old_tr in trs:
        tbl.remove(old_tr)

    labels = data.get('labels', [])
    if len(labels) % 2 == 1:
        labels = labels + [None]

    def fill_cell(tc, item):
        paras = [p for p in tc.findall(f'{W}p') if ''.join(x.text or '' for x in p.findall(f'.//{W}t')).strip()]
        if not item:
            for p in tc.findall(f'{W}p'):
                _set_para_text(p, '')
            return
        vals = [
            item.get('l1', ''),
            item.get('l2', ''),
            item.get('l3', ''),
            item.get('l4', ''),
            '',
        ]
        for idx, p in enumerate(paras):
            if idx < len(vals):
                _set_para_text(p, vals[idx])

    for i in range(0, len(labels), 2):
        row = copy.deepcopy(proto_row)
        trPr = row.find(f'{W}trPr')
        if trPr is None:
            trPr = ET.Element(f'{W}trPr')
            row.insert(0, trPr)
        if trPr.find(f'{W}cantSplit') is None:
            ET.SubElement(trPr, f'{W}cantSplit')
        tcs = row.findall(f'{W}tc')
        row.remove(tcs[0])
        row.remove(tcs[1])
        c0 = copy.deepcopy(proto_tc)
        c1 = copy.deepcopy(proto_tc)
        fill_cell(c0, labels[i])
        fill_cell(c1, labels[i + 1])
        row.append(c0)
        row.append(c1)
        tbl.append(row)

    _enforce_a4_margins(root, landscape=False, top=680, bottom=680, left=680, right=680)
    _rebuild_tbl_grid(tbl, [5273, 5273], tbl_ind=0, center_tbl=True)
    _collapse_trailing_empty_paras(body)

    return _save_cloned_docx(entries, root)


# ==============================================================================
# KHUÔN 7: BÌA HỒ SƠ 4 MẶT (1 TỆP DUY NHẤT)
# Trang 1: Bìa Hồ Sơ (khung viền kép) | Trang 2: Trống | Trang 3: Chứng từ kết thúc | Trang 4: Trống
# ==============================================================================
def _bhs_make_p(text='', size_pt=13.5, bold=False, italic=False, align='left', space_before=0, space_after=80, line_rule=None):
    p = ET.Element(f'{W}p')
    pPr = ET.SubElement(p, f'{W}pPr')
    jc = ET.SubElement(pPr, f'{W}jc')
    jc.set(f'{W}val', _norm_w_jc(align, 'left'))
    sp = ET.SubElement(pPr, f'{W}spacing')
    sp.set(f'{W}before', str(space_before))
    sp.set(f'{W}after', str(space_after))
    if line_rule:
        sp.set(f'{W}line', str(line_rule))
        sp.set(f'{W}lineRule', 'auto')
    if text:
        r = ET.SubElement(p, f'{W}r')
        rPr = ET.SubElement(r, f'{W}rPr')
        rFonts = ET.SubElement(rPr, f'{W}rFonts')
        for attr in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            rFonts.set(f'{W}{attr}', 'Times New Roman')
        if bold:
            ET.SubElement(rPr, f'{W}b')
        if italic:
            ET.SubElement(rPr, f'{W}i')
        sz_v = str(int(round(size_pt * 2)))
        sz = ET.SubElement(rPr, f'{W}sz')
        sz.set(f'{W}val', sz_v)
        szCs = ET.SubElement(rPr, f'{W}szCs')
        szCs.set(f'{W}val', sz_v)
        lines = str(text).split('\n')
        for idx, ln in enumerate(lines):
            if idx > 0:
                ET.SubElement(r, f'{W}br')
            t = ET.SubElement(r, f'{W}t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = ln
    return p


def _bhs_page_break():
    p = ET.Element(f'{W}p')
    r = ET.SubElement(p, f'{W}r')
    br = ET.SubElement(r, f'{W}br')
    br.set(f'{W}type', 'page')
    return p


def _bhs_kv_p(label, value, dots=22, size_pt=13):
    p = ET.Element(f'{W}p')
    pPr = ET.SubElement(p, f'{W}pPr')
    sp = ET.SubElement(pPr, f'{W}spacing')
    sp.set(f'{W}before', '40')
    sp.set(f'{W}after', '100')

    def _add_run(txt, bold=False, italic=False):
        r = ET.SubElement(p, f'{W}r')
        rPr = ET.SubElement(r, f'{W}rPr')
        rFonts = ET.SubElement(rPr, f'{W}rFonts')
        for attr in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            rFonts.set(f'{W}{attr}', 'Times New Roman')
        if bold:
            ET.SubElement(rPr, f'{W}b')
        if italic:
            ET.SubElement(rPr, f'{W}i')
        sz_v = str(int(round(size_pt * 2)))
        ET.SubElement(rPr, f'{W}sz').set(f'{W}val', sz_v)
        ET.SubElement(rPr, f'{W}szCs').set(f'{W}val', sz_v)
        t = ET.SubElement(r, f'{W}t')
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = txt

    _add_run(label + ' ', bold=True)
    v = str(value or '').strip()
    _add_run(v if v else ('.' * dots), bold=False)
    return p


def render_biahoso(data):
    entries, root = _load_template('tpl_mlvb.docx')
    # A4 Portrait, clean balanced margins (Top/Bot/Right 1.8cm, Left 2.2cm for folder spine)
    _enforce_a4_margins(root, landscape=False, top=1020, bottom=1020, left=1247, right=1020)

    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')
    # Strip any header/footer references so all 4 pages have ZERO page numbers
    if sectPr is not None:
        for tag in (f'{W}headerReference', f'{W}footerReference'):
            for ref in list(sectPr.findall(tag)):
                sectPr.remove(ref)
    for ch in list(body):
        if ch is not sectPr:
            body.remove(ch)

    def append_el(el):
        if sectPr is not None:
            body.insert(list(body).index(sectPr), el)
        else:
            body.append(el)

    # ======================== PAGE 1: BÌA HỒ SƠ (DOUBLE BORDER FRAME) ========================
    frame_tbl = ET.Element(f'{W}tbl')
    tblPr = ET.SubElement(frame_tbl, f'{W}tblPr')
    tblW = ET.SubElement(tblPr, f'{W}tblW')
    tblW.set(f'{W}w', '9638')
    tblW.set(f'{W}type', 'dxa')
    ET.SubElement(tblPr, f'{W}jc').set(f'{W}val', 'center')
    borders = ET.SubElement(tblPr, f'{W}tblBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        b = ET.SubElement(borders, f'{W}{side}')
        b.set(f'{W}val', 'double')
        b.set(f'{W}sz', '12')
        b.set(f'{W}space', '0')
        b.set(f'{W}color', '000000')
    cellMar = ET.SubElement(tblPr, f'{W}tblCellMar')
    for side, val in (('top', '560'), ('bottom', '420'), ('left', '620'), ('right', '620')):
        m = ET.SubElement(cellMar, f'{W}{side}')
        m.set(f'{W}w', val)
        m.set(f'{W}type', 'dxa')

    tr = ET.SubElement(frame_tbl, f'{W}tr')
    trPr = ET.SubElement(tr, f'{W}trPr')
    trH = ET.SubElement(trPr, f'{W}trHeight')
    trH.set(f'{W}val', '14200')
    trH.set(f'{W}hRule', 'atLeast')
    tc = ET.SubElement(tr, f'{W}tc')
    tcPr = ET.SubElement(tc, f'{W}tcPr')
    tcW = ET.SubElement(tcPr, f'{W}tcW')
    tcW.set(f'{W}w', '9638')
    tcW.set(f'{W}type', 'dxa')

    tc.append(_bhs_make_p('ĐẢNG CỘNG SẢN VIỆT NAM', size_pt=16, bold=True, align='center', space_before=120, space_after=360))
    tc.append(_bhs_make_p(data.get('phong_ten') or ('.' * 74), size_pt=13, bold=False, align='center', space_before=80, space_after=220))
    tc.append(_bhs_make_p(data.get('nhiem_ky') or ('.' * 74), size_pt=13, bold=False, align='center', space_before=60, space_after=480))
    tc.append(_bhs_make_p('HỒ SƠ', size_pt=42, bold=True, align='center', space_before=360, space_after=480))
    for td_key in ('td1', 'td2', 'td3', 'td4', 'td5'):
        tc.append(_bhs_make_p(data.get(td_key) or ('.' * 74), size_pt=13, bold=False, align='center', space_before=60, space_after=220))
    tc.append(_bhs_make_p('', size_pt=10, space_after=500))

    # Nested 2-column metadata table at bottom of Cover
    meta_tbl = ET.SubElement(tc, f'{W}tbl')
    mtPr = ET.SubElement(meta_tbl, f'{W}tblPr')
    mtW = ET.SubElement(mtPr, f'{W}tblW')
    mtW.set(f'{W}w', '8398')
    mtW.set(f'{W}type', 'dxa')
    mtBorders = ET.SubElement(mtPr, f'{W}tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        ET.SubElement(mtBorders, f'{W}{side}').set(f'{W}val', 'none')
    mtr = ET.SubElement(meta_tbl, f'{W}tr')
    mc1 = ET.SubElement(mtr, f'{W}tc')
    mc1Pr = ET.SubElement(mc1, f'{W}tcPr')
    ET.SubElement(mc1Pr, f'{W}tcW').attrib.update({f'{W}w': '4200', f'{W}type': 'dxa'})
    mc1.append(_bhs_kv_p('Phông số:', data.get('phong_so'), 18))
    mc1.append(_bhs_kv_p('Mục lục số:', data.get('muc_luc_so'), 16))
    mc1.append(_bhs_kv_p('Hồ sơ (đvbq):', data.get('ho_so_so'), 14))
    mc1.append(_bhs_kv_p('Số tài liệu:', data.get('so_tai_lieu'), 16))
    mc1.append(_bhs_kv_p('Số trang:', data.get('so_trang'), 18))

    mc2 = ET.SubElement(mtr, f'{W}tc')
    mc2Pr = ET.SubElement(mc2, f'{W}tcPr')
    ET.SubElement(mc2Pr, f'{W}tcW').attrib.update({f'{W}w': '4198', f'{W}type': 'dxa'})
    mc2.append(_bhs_kv_p('Bắt đầu:', data.get('bat_dau'), 18))
    mc2.append(_bhs_kv_p('Kết thúc:', data.get('ket_thuc'), 18))
    mc2.append(_bhs_kv_p('Thời hạn bảo quản:', data.get('thoi_han'), 12))
    tc.append(_bhs_make_p('', size_pt=10, space_after=0))
    append_el(frame_tbl)

    # ======================== PAGE 2: TRANG TRỐNG ========================
    append_el(_bhs_page_break())
    append_el(_bhs_make_p('', size_pt=12, space_after=0))

    # ======================== PAGE 3: CHỨNG TỪ KẾT THÚC ========================
    append_el(_bhs_page_break())
    append_el(_bhs_make_p('CHỨNG TỪ KẾT THÚC', size_pt=16, bold=True, align='center', space_before=900, space_after=120))
    append_el(_bhs_make_p('☙  ●  ❧', size_pt=14, bold=False, align='center', space_before=0, space_after=420))

    so_tr = str(data.get('ct_so_trang') or '').strip() or '....................'
    b_chu = str(data.get('ct_bang_chu') or '').strip() or '........................................'
    tu = str(data.get('ct_tu') or '').strip() or '................'
    den = str(data.get('ct_den') or '').strip() or '........................................'
    trung = str(data.get('ct_trung') or '').strip() or '................................................................'
    khuyet = str(data.get('ct_khuyet') or '').strip() or '................................................................'
    ml_tr = str(data.get('ct_ml_trang') or '').strip() or '................................................'
    tinh_trang = str(data.get('ct_tinh_trang') or '').strip() or '................................................'
    tinh_trang2 = str(data.get('ct_tinh_trang2') or '').strip() or ('.' * 82)
    tinh_trang3 = str(data.get('ct_tinh_trang3') or '').strip() or ('.' * 82)

    append_el(_bhs_make_p(f'Trong hồ sơ (đvbq) này có: {so_tr} (bằng chữ: {b_chu})', size_pt=13, space_after=220, line_rule=300))
    append_el(_bhs_make_p(f'trang tài liệu, được đánh số từ: {tu} đến: {den}', size_pt=13, space_after=220, line_rule=300))
    append_el(_bhs_make_p(f'Các trang trùng số: {trung}', size_pt=13, space_after=220, line_rule=300))
    append_el(_bhs_make_p(f'Các trang khuyết số: {khuyet}', size_pt=13, space_after=220, line_rule=300))
    append_el(_bhs_make_p(f'Mục lục văn bản, tài liệu có: {ml_tr} trang', size_pt=13, space_after=220, line_rule=300))
    append_el(_bhs_make_p(f'Đặc điểm và tình trạng vật lý của tài liệu: {tinh_trang}', size_pt=13, space_after=200, line_rule=300))
    append_el(_bhs_make_p(tinh_trang2, size_pt=13, space_after=200))
    append_el(_bhs_make_p(tinh_trang3, size_pt=13, space_after=520))

    dd = str(data.get('ct_diadanh') or '....................').strip() or '....................'
    ng = str(data.get('ct_ngay') or '......').strip() or '......'
    th = str(data.get('ct_thang') or '......').strip() or '......'
    nm = str(data.get('ct_nam') or '..........').strip() or '..........'
    nl = str(data.get('ct_nguoilap') or '').strip()

    # Right-aligned signature block using borderless 2-col table
    sig_tbl = ET.Element(f'{W}tbl')
    stPr = ET.SubElement(sig_tbl, f'{W}tblPr')
    ET.SubElement(stPr, f'{W}tblW').attrib.update({f'{W}w': '9638', f'{W}type': 'dxa'})
    stB = ET.SubElement(stPr, f'{W}tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        ET.SubElement(stB, f'{W}{side}').set(f'{W}val', 'none')
    str_row = ET.SubElement(sig_tbl, f'{W}tr')
    sc1 = ET.SubElement(str_row, f'{W}tc')
    ET.SubElement(ET.SubElement(sc1, f'{W}tcPr'), f'{W}tcW').attrib.update({f'{W}w': '3800', f'{W}type': 'dxa'})
    sc1.append(_bhs_make_p('', size_pt=12))
    sc2 = ET.SubElement(str_row, f'{W}tc')
    ET.SubElement(ET.SubElement(sc2, f'{W}tcPr'), f'{W}tcW').attrib.update({f'{W}w': '5838', f'{W}type': 'dxa'})
    sc2.append(_bhs_make_p(f'{dd}, ngày {ng} tháng {th} năm {nm}', size_pt=13.5, italic=True, align='center', space_after=120))
    sc2.append(_bhs_make_p('Người lập hồ sơ', size_pt=13.5, bold=True, align='center', space_after=1100))
    sc2.append(_bhs_make_p(nl, size_pt=13.5, bold=True, align='center', space_after=0))
    append_el(sig_tbl)

    # ======================== PAGE 4: TRANG TRỐNG ========================
    append_el(_bhs_page_break())
    append_el(_bhs_make_p('', size_pt=12, space_after=0))

    return _save_cloned_docx(entries, root)


# ==============================================================================
# KHUÔN 9: NHÃN CẶP HỘP (Viền kép 2 cột x 2 hàng / trang A4 dọc)
# ==============================================================================
def render_nhanhop2(data):
    entries, root = _load_template('tpl_dangay.docx')
    body = root.find(f'{W}body')
    sectPr = body.find(f'{W}sectPr')

    is_land = str(data.get('orientation') or 'portrait').lower() == 'landscape'
    try:
        w_cm = max(5.0, min(20.0, float(data.get('card_w_cm') or 9.0)))
    except Exception:
        w_cm = 9.0
    try:
        h_cm = max(6.0, min(26.0, float(data.get('card_h_cm') or 11.0)))
    except Exception:
        h_cm = 11.0
    avail_w_cm = 27.7 if is_land else 19.0
    max_fit_cols = max(1, int((avail_w_cm + 0.7) // (w_cm + 0.7)))
    cols_per_row = min(3 if is_land else 2, max_fit_cols)

    if sectPr is not None:
        pgSz = sectPr.find(f'{W}pgSz')
        if pgSz is None:
            pgSz = ET.SubElement(sectPr, f'{W}pgSz')
        if is_land:
            pgSz.set(f'{W}w', '16838')
            pgSz.set(f'{W}h', '11906')
            pgSz.set(f'{W}orient', 'landscape')
        else:
            pgSz.set(f'{W}w', '11906')
            pgSz.set(f'{W}h', '16838')
            if f'{W}orient' in pgSz.attrib:
                del pgSz.attrib[f'{W}orient']
        pgMar = sectPr.find(f'{W}pgMar')
        if pgMar is None:
            pgMar = ET.SubElement(sectPr, f'{W}pgMar')
        pgMar.set(f'{W}top', '740')
        pgMar.set(f'{W}bottom', '680')
        pgMar.set(f'{W}left', '567')
        pgMar.set(f'{W}right', '567')
        pgMar.set(f'{W}gutter', '0')
        docGrid = sectPr.find(f'{W}docGrid')
        if docGrid is not None:
            sectPr.remove(docGrid)
        pgBdr = sectPr.find(f'{W}pgBorders')
        if pgBdr is not None:
            sectPr.remove(pgBdr)

    for ch in list(body):
        if ch is not sectPr:
            body.remove(ch)

    raw_labels = list(data.get('labels') or [])
    if not raw_labels:
        raw_labels = [{}]

    def _p_runs(runs, align='center', sp_before=0, sp_after=40, line_mult=260):
        p = ET.Element(f'{W}p')
        pPr = ET.SubElement(p, f'{W}pPr')
        jc = ET.SubElement(pPr, f'{W}jc')
        jc.set(f'{W}val', _norm_w_jc(align, 'center'))
        sp = ET.SubElement(pPr, f'{W}spacing')
        sp.set(f'{W}before', str(sp_before))
        sp.set(f'{W}after', str(sp_after))
        eff_line = line_mult
        for _rs in runs:
            if len(_rs) > 3 and isinstance(_rs[3], dict) and _rs[3].get('lineHeight'):
                try:
                    # Clamp >= 1.05x (252) so Word NEVER clips Vietnamese diacritics (Ô, Ỗ, Ử, Ệ)!
                    lh_val = max(1.05, min(3.0, float(_rs[3]['lineHeight'])))
                    eff_line = int(round(lh_val * 240))
                except Exception:
                    pass
                break
        sp.set(f'{W}line', str(max(252, eff_line)))
        sp.set(f'{W}lineRule', 'auto')
        for run_spec in runs:
            txt, sz_pt, bold = run_spec[0], run_spec[1], run_spec[2]
            st_ovr = run_spec[3] if len(run_spec) > 3 and isinstance(run_spec[3], dict) else {}
            r = ET.SubElement(p, f'{W}r')
            rPr = ET.SubElement(r, f'{W}rPr')
            font_nm = str(st_ovr.get('font') or 'Times New Roman').strip() or 'Times New Roman'
            rFonts = ET.SubElement(rPr, f'{W}rFonts')
            for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
                rFonts.set(f'{W}{a}', font_nm)
            use_bold = bool(st_ovr['bold']) if 'bold' in st_ovr else bool(bold)
            b_el = ET.SubElement(rPr, f'{W}b')
            b_el.set(f'{W}val', '1' if use_bold else '0')
            bcs_el = ET.SubElement(rPr, f'{W}bCs')
            bcs_el.set(f'{W}val', '1' if use_bold else '0')
            use_italic = bool(st_ovr.get('italic'))
            i_el = ET.SubElement(rPr, f'{W}i')
            i_el.set(f'{W}val', '1' if use_italic else '0')
            ics_el = ET.SubElement(rPr, f'{W}iCs')
            ics_el.set(f'{W}val', '1' if use_italic else '0')
            if st_ovr.get('underline'):
                u_el = ET.SubElement(rPr, f'{W}u')
                u_el.set(f'{W}val', 'single')
            use_sz = float(st_ovr.get('size') or sz_pt)
            sz_val = str(int(round(use_sz * 2)))
            for s_tag in (f'{W}sz', f'{W}szCs'):
                s_el = ET.SubElement(rPr, s_tag)
                s_el.set(f'{W}val', sz_val)
            col_hex = str(st_ovr.get('color') or '').lstrip('#').upper()
            c_el = ET.SubElement(rPr, f'{W}color')
            c_el.set(f'{W}val', col_hex if len(col_hex) == 6 else '000000')
            parts = str(txt or '').split('\n')
            for idx_p, part in enumerate(parts):
                if idx_p > 0:
                    ET.SubElement(r, f'{W}br')
                t_el = ET.SubElement(r, f'{W}t')
                t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t_el.text = _clean_xml_text(part)
        return p

    # Exact cm -> twips (1 cm = 566.929 twips) matching Web .nh2-card & gap 7mm
    card_w = int(round(w_cm * 566.929))
    card_h = int(round(h_cm * 566.929))
    gap_w = 397   # 7mm horizontal gap matching CSS gap: 7mm 7mm
    gap_h = 397   # 7mm vertical gap matching CSS gap: 7mm 7mm
    grid_widths = []
    for c_idx in range(cols_per_row):
        if c_idx > 0:
            grid_widths.append(gap_w)
        grid_widths.append(card_w)

    compound_type = str(data.get('compound_type') or 'thinThick').strip()
    compound_map = {
        'thinThick': ('thinThickSmallGap', '24'),
        'thickThin': ('thickThinSmallGap', '24'),
        'double': ('double', '12'),
        'triple': ('triple', '18'),
        'cornerFrame': ('thinThickMediumGap', '24'),
        'single': ('single', '16'),
    }
    bdr_val, bdr_sz = compound_map.get(compound_type, ('thinThickSmallGap', '24'))

    pad_tb = 190
    pad_lr = 210
    inner_w = max(2000, card_w - pad_lr * 2)
    inner_h = max(2400, card_h - pad_tb * 2 - 40)
    h_top = int(inner_h * 0.25)
    h_mid = int(inner_h * 0.42)
    h_bot = max(1000, inner_h - h_top - h_mid)

    def _tiny_p():
        p = ET.Element(f'{W}p')
        pPr = ET.SubElement(p, f'{W}pPr')
        sp = ET.SubElement(pPr, f'{W}spacing')
        sp.set(f'{W}before', '0')
        sp.set(f'{W}after', '0')
        sp.set(f'{W}line', '20')
        sp.set(f'{W}lineRule', 'exact')
        rPr = ET.SubElement(pPr, f'{W}rPr')
        for s_tag in (f'{W}sz', f'{W}szCs'):
            s_el = ET.SubElement(rPr, s_tag)
            s_el.set(f'{W}val', '2')
        return p

    def _build_card_cell(item):
        tc = ET.Element(f'{W}tc')
        tcPr = ET.SubElement(tc, f'{W}tcPr')
        tcW = ET.SubElement(tcPr, f'{W}tcW')
        tcW.set(f'{W}w', str(card_w))
        tcW.set(f'{W}type', 'dxa')
        if not item:
            tc.append(_tiny_p())
            return tc
        tcBorders = ET.SubElement(tcPr, f'{W}tcBorders')
        for side in ('top', 'left', 'bottom', 'right'):
            b = ET.SubElement(tcBorders, f'{W}{side}')
            b.set(f'{W}val', bdr_val)
            b.set(f'{W}sz', bdr_sz)
            b.set(f'{W}space', '0')
            b.set(f'{W}color', '000000')
        tcMar = ET.SubElement(tcPr, f'{W}tcMar')
        for side, val in (('top', str(pad_tb)), ('bottom', str(pad_tb)), ('left', str(pad_lr)), ('right', str(pad_lr))):
            m = ET.SubElement(tcMar, f'{W}{side}')
            m.set(f'{W}w', val)
            m.set(f'{W}type', 'dxa')
        va = ET.SubElement(tcPr, f'{W}vAlign')
        va.set(f'{W}val', 'top')

        # 3-row borderless nested layout table (Top | Center | Bottom) matching CSS justify-content: space-between 1:1!
        in_tbl = ET.SubElement(tc, f'{W}tbl')
        in_tblPr = ET.SubElement(in_tbl, f'{W}tblPr')
        in_tblW = ET.SubElement(in_tblPr, f'{W}tblW')
        in_tblW.set(f'{W}w', str(inner_w))
        in_tblW.set(f'{W}type', 'dxa')
        in_layout = ET.SubElement(in_tblPr, f'{W}tblLayout')
        in_layout.set(f'{W}type', 'fixed')
        in_bdr = ET.SubElement(in_tblPr, f'{W}tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            sb = ET.SubElement(in_bdr, f'{W}{side}')
            sb.set(f'{W}val', 'none')
            sb.set(f'{W}sz', '0')
            sb.set(f'{W}space', '0')
            sb.set(f'{W}color', 'auto')
        in_mar = ET.SubElement(in_tblPr, f'{W}tblCellMar')
        for side in ('top', 'bottom', 'left', 'right'):
            sm = ET.SubElement(in_mar, f'{W}{side}')
            sm.set(f'{W}w', '0')
            sm.set(f'{W}type', 'dxa')
        in_grid = ET.SubElement(in_tbl, f'{W}tblGrid')
        in_gc = ET.SubElement(in_grid, f'{W}gridCol')
        in_gc.set(f'{W}w', str(inner_w))

        def _inner_zone(zone_h, valign_str):
            itr = ET.SubElement(in_tbl, f'{W}tr')
            itrPr = ET.SubElement(itr, f'{W}trPr')
            itrH = ET.SubElement(itrPr, f'{W}trHeight')
            itrH.set(f'{W}val', str(zone_h))
            itrH.set(f'{W}hRule', 'atLeast')
            itc = ET.SubElement(itr, f'{W}tc')
            itcPr = ET.SubElement(itc, f'{W}tcPr')
            itcW = ET.SubElement(itcPr, f'{W}tcW')
            itcW.set(f'{W}w', str(inner_w))
            itcW.set(f'{W}type', 'dxa')
            iva = ET.SubElement(itcPr, f'{W}vAlign')
            iva.set(f'{W}val', valign_str)
            return itc

        st_m = item.get('_styles') or {}
        dvbq_lbl = str(item.get('dvbq_lbl') if item.get('dvbq_lbl') is not None else 'Đơn vị bảo quản:').rstrip() + ' '
        cap_lbl = str(item.get('cap_so_lbl') if item.get('cap_so_lbl') is not None else 'Cặp (hộp) số:').rstrip() + ' '

        # Zone 1 (Top): 4 org header lines (14pt Bold, crisp Vietnamese diacritics!)
        z_top = _inner_zone(h_top, 'top')
        z_top.append(_p_runs([(item.get('phong', 'PHÔNG 24'), 14, True, st_m.get('phong'))], st_m.get('phong', {}).get('align', 'center'), sp_after=15, line_mult=252))
        z_top.append(_p_runs([(item.get('sub_phong', 'PHÔNG LƯU TRỮ'), 14, True, st_m.get('sub_phong'))], st_m.get('sub_phong', {}).get('align', 'center'), sp_after=20, line_mult=252))
        z_top.append(_p_runs([(item.get('co_quan', 'ĐẢNG ỦY KHỐI DOANH NGHIỆP'), 14, True, st_m.get('co_quan'))], st_m.get('co_quan', {}).get('align', 'center'), sp_after=15, line_mult=252))
        z_top.append(_p_runs([(item.get('khoa', 'Khóa III: từ năm 2010 đến năm 2015'), 14, True, st_m.get('khoa'))], st_m.get('khoa', {}).get('align', 'center'), sp_after=0, line_mult=252))

        # Zone 2 (Center): Nội dung (20pt Regular by default, spaciously centered)
        z_mid = _inner_zone(h_mid, 'center')
        z_mid.append(_p_runs([(item.get('noi_dung', ''), 20, False, st_m.get('noi_dung'))], st_m.get('noi_dung', {}).get('align', 'center'), sp_before=0, sp_after=0, line_mult=300))

        # Zone 3 (Bottom): Đơn vị bảo quản, Cặp (hộp) số, THBQ pinned cleanly at bottom
        z_bot = _inner_zone(h_bot, 'bottom')
        z_bot.append(_p_runs([(dvbq_lbl, 14, False, st_m.get('dvbq_lbl')), (item.get('dvbq', ''), 20, True, st_m.get('dvbq'))], 'left', sp_after=50, line_mult=264))
        z_bot.append(_p_runs([(cap_lbl, 14, False, st_m.get('cap_so_lbl')), (item.get('cap_so', ''), 36, True, st_m.get('cap_so'))], 'left', sp_after=90, line_mult=252))
        z_bot.append(_p_runs([(item.get('thbq', ''), 14, False, st_m.get('thbq'))], st_m.get('thbq', {}).get('align', 'center'), sp_after=0, line_mult=252))

        # OOXML requires a paragraph after a nested table inside <w:tc>
        tc.append(_tiny_p())
        return tc

    def _build_spacer_cell(w):
        tc = ET.Element(f'{W}tc')
        tcPr = ET.SubElement(tc, f'{W}tcPr')
        tcW = ET.SubElement(tcPr, f'{W}tcW')
        tcW.set(f'{W}w', str(w))
        tcW.set(f'{W}type', 'dxa')
        tc.append(_tiny_p())
        return tc

    def _new_page_table():
        tbl = ET.Element(f'{W}tbl')
        tblPr = ET.SubElement(tbl, f'{W}tblPr')
        tblW = ET.SubElement(tblPr, f'{W}tblW')
        tblW.set(f'{W}w', str(sum(grid_widths)))
        tblW.set(f'{W}type', 'dxa')
        tblJc = ET.SubElement(tblPr, f'{W}jc')
        tblJc.set(f'{W}val', 'center')
        tblLayout = ET.SubElement(tblPr, f'{W}tblLayout')
        tblLayout.set(f'{W}type', 'fixed')
        tblBorders = ET.SubElement(tblPr, f'{W}tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            b = ET.SubElement(tblBorders, f'{W}{side}')
            b.set(f'{W}val', 'none')
            b.set(f'{W}sz', '0')
            b.set(f'{W}space', '0')
            b.set(f'{W}color', 'auto')
        tblGrid = ET.SubElement(tbl, f'{W}tblGrid')
        for cw in grid_widths:
            gc = ET.SubElement(tblGrid, f'{W}gridCol')
            gc.set(f'{W}w', str(cw))
        return tbl

    def _append_before_sect(el):
        if sectPr is not None:
            body.insert(list(body).index(sectPr), el)
        else:
            body.append(el)

    rows_per_page = 1 if (is_land or h_cm > 13.0) else 2
    per_page = cols_per_row * rows_per_page

    for page_idx, p_start in enumerate(range(0, len(raw_labels), per_page)):
        if page_idx > 0:
            _append_before_sect(_make_hidden_tiny_para(page_break_before=True))

        page_items = raw_labels[p_start:p_start + per_page]
        while len(page_items) % cols_per_row != 0:
            page_items.append(None)

        tbl = _new_page_table()
        num_rows = len(page_items) // cols_per_row
        for r_idx in range(num_rows):
            if r_idx > 0:
                gap_tr = ET.SubElement(tbl, f'{W}tr')
                gap_trPr = ET.SubElement(gap_tr, f'{W}trPr')
                gap_h_el = ET.SubElement(gap_trPr, f'{W}trHeight')
                gap_h_el.set(f'{W}val', str(gap_h))
                gap_h_el.set(f'{W}hRule', 'exact')
                for cw in grid_widths:
                    gap_tr.append(_build_spacer_cell(cw))

            tr = ET.SubElement(tbl, f'{W}tr')
            trPr = ET.SubElement(tr, f'{W}trPr')
            ET.SubElement(trPr, f'{W}cantSplit')
            trH = ET.SubElement(trPr, f'{W}trHeight')
            trH.set(f'{W}val', str(card_h))
            trH.set(f'{W}hRule', 'atLeast')
            for c_idx in range(cols_per_row):
                if c_idx > 0:
                    tr.append(_build_spacer_cell(gap_w))
                tr.append(_build_card_cell(page_items[r_idx * cols_per_row + c_idx]))

        _append_before_sect(tbl)

    _collapse_trailing_empty_paras(body)
    return _save_cloned_docx(entries, root)


# ==============================================================================
# OOXML TRUETYPE / OPENTYPE FONT EMBEDDING (ECMA-376 §17.8.1) + SMART ALTNAME
# ==============================================================================
def _obfuscate_odttf(font_bytes, guid_hex):
    """ECMA-376 §17.8.1: XOR first 32 bytes of TTF/OTF with reversed 16-byte GUID key twice."""
    key = bytes.fromhex(guid_hex)[::-1]
    out = bytearray(font_bytes)
    n = min(32, len(out))
    for i in range(n):
        out[i] ^= key[i % 16]
    return bytes(out)


def embed_custom_fonts_in_docx_bytes(docx_bytes, embedded_fonts):
    """
    Embed ONLY the custom fonts actually used in the current document into the .docx archive.
    Adds word/fonts/emb_font_*.odttf, updates [Content_Types].xml, word/settings.xml,
    word/fontTable.xml (with <w:altName> fallback for Google Docs), and word/_rels/fontTable.xml.rels.
    """
    if not embedded_fonts or not isinstance(embedded_fonts, list):
        return docx_bytes

    import base64
    import uuid

    valid_fonts = []
    seen = set()
    for item in embedded_fonts:
        if not isinstance(item, dict):
            continue
        name = str(item.get('name') or '').strip()
        b64 = str(item.get('b64') or '').strip()
        if not name or not b64 or name.lower() in seen:
            continue
        if ',' in b64:
            b64 = b64.split(',', 1)[1]
        try:
            raw = base64.b64decode(b64)
        except Exception:
            continue
        if len(raw) < 64:
            continue
        seen.add(name.lower())
        alt_name = str(item.get('alt_name') or 'Times New Roman').strip() or 'Times New Roman'
        is_sans = bool(item.get('is_sans', False))
        valid_fonts.append({'name': name, 'raw': raw, 'alt_name': alt_name, 'is_sans': is_sans})
        if len(valid_fonts) >= 8:
            break

    if not valid_fonts:
        return docx_bytes

    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
    CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
    FONT_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'

    # 1. Ensure [Content_Types].xml declares odttf obfuscatedFont
    if '[Content_Types].xml' in entries:
        ET.register_namespace('', CT_NS)
        ct_root = ET.fromstring(entries['[Content_Types].xml'])
        has_odttf = any(
            el.attrib.get('Extension', '').lower() == 'odttf'
            for el in ct_root.findall(f'{{{CT_NS}}}Default')
        )
        if not has_odttf:
            d = ET.SubElement(ct_root, f'{{{CT_NS}}}Default')
            d.set('Extension', 'odttf')
            d.set('ContentType', 'application/vnd.openxmlformats-officedocument.obfuscatedFont')
            entries['[Content_Types].xml'] = ET.tostring(ct_root, encoding='utf-8', xml_declaration=True)

    # 2. Ensure word/settings.xml enables <w:embedTrueTypeFonts/>
    if 'word/settings.xml' in entries:
        for _p, _u in NAMESPACES.items():
            ET.register_namespace(_p, _u)
        set_root = ET.fromstring(entries['word/settings.xml'])
        if set_root.find(f'{W}embedTrueTypeFonts') is None:
            ET.SubElement(set_root, f'{W}embedTrueTypeFonts')
        entries['word/settings.xml'] = ET.tostring(set_root, encoding='utf-8', xml_declaration=True)

    # 3. Load or initialize word/fontTable.xml and word/_rels/fontTable.xml.rels
    for _p, _u in NAMESPACES.items():
        ET.register_namespace(_p, _u)
    if 'word/fontTable.xml' in entries:
        ft_root = ET.fromstring(entries['word/fontTable.xml'])
    else:
        ft_root = ET.Element(f'{W}fonts')

    ET.register_namespace('', PKG_REL_NS)
    rels_path = 'word/_rels/fontTable.xml.rels'
    if rels_path in entries:
        rels_root = ET.fromstring(entries[rels_path])
    else:
        rels_root = ET.Element(f'{{{PKG_REL_NS}}}Relationships')

    existing_rids = {el.attrib.get('Id', '') for el in rels_root.findall(f'{{{PKG_REL_NS}}}Relationship')}

    for idx, fobj in enumerate(valid_fonts, start=1):
        u = uuid.uuid4()
        guid_hex = u.hex.upper()
        guid_braced = '{' + str(u).upper() + '}'
        rid = f'rIdEmbFont{idx}'
        while rid in existing_rids:
            rid += 'x'
        existing_rids.add(rid)

        target_rel = f'fonts/emb_font_{idx}.odttf'
        entries[f'word/{target_rel}'] = _obfuscate_odttf(fobj['raw'], guid_hex)

        rel_el = ET.SubElement(rels_root, f'{{{PKG_REL_NS}}}Relationship')
        rel_el.set('Id', rid)
        rel_el.set('Type', FONT_REL_TYPE)
        rel_el.set('Target', target_rel)

        # Remove any existing <w:font w:name="..."> with same name to avoid duplicates
        for old_f in list(ft_root.findall(f'{W}font')):
            if (old_f.attrib.get(f'{W}name') or '').lower() == fobj['name'].lower():
                ft_root.remove(old_f)

        font_el = ET.SubElement(ft_root, f'{W}font')
        font_el.set(f'{W}name', fobj['name'])
        alt_el = ET.SubElement(font_el, f'{W}altName')
        alt_el.set(f'{W}val', fobj['alt_name'])
        cs_el = ET.SubElement(font_el, f'{W}charset')
        cs_el.set(f'{W}val', 'A3')
        fam_el = ET.SubElement(font_el, f'{W}family')
        fam_el.set(f'{W}val', 'swiss' if fobj['is_sans'] else 'roman')
        pitch_el = ET.SubElement(font_el, f'{W}pitch')
        pitch_el.set(f'{W}val', 'variable')
        for embed_tag in ('embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic'):
            em = ET.SubElement(font_el, f'{W}{embed_tag}')
            em.set(f'{{{R_NS}}}id', rid)
            em.set(f'{W}fontKey', guid_braced)

    for _p, _u in NAMESPACES.items():
        ET.register_namespace(_p, _u)
    entries['word/fontTable.xml'] = ET.tostring(ft_root, encoding='utf-8', xml_declaration=True)
    ET.register_namespace('', PKG_REL_NS)
    entries[rels_path] = ET.tostring(rels_root, encoding='utf-8', xml_declaration=True)

    # Ensure word/_rels/document.xml.rels references fontTable.xml
    doc_rels_path = 'word/_rels/document.xml.rels'
    if doc_rels_path in entries:
        drels = ET.fromstring(entries[doc_rels_path])
        has_ft_rel = any(
            'fontTable' in (el.attrib.get('Target') or '')
            for el in drels.findall(f'{{{PKG_REL_NS}}}Relationship')
        )
        if not has_ft_rel:
            r_el = ET.SubElement(drels, f'{{{PKG_REL_NS}}}Relationship')
            r_el.set('Id', 'rIdFontTableEmb')
            r_el.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable')
            r_el.set('Target', 'fontTable.xml')
            entries[doc_rels_path] = ET.tostring(drels, encoding='utf-8', xml_declaration=True)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for fname, fdata in entries.items():
            zout.writestr(fname, fdata)
    return buf.getvalue()


def apply_page_number_option_to_docx_bytes(docx_bytes, enable_page_numbers):
    """
    Enable or strip centered page numbers in any rendered .docx archive so all 9 molds
    respect the user's Page Setup 'Đánh số trang' toggle cleanly.
    """
    if enable_page_numbers is None:
        return docx_bytes

    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    if 'word/document.xml' not in entries:
        return docx_bytes

    for _p, _u in NAMESPACES.items():
        ET.register_namespace(_p, _u)
    root = ET.fromstring(entries['word/document.xml'])

    if enable_page_numbers:
        _add_page_number_footer(entries, root)
    else:
        body = root.find(f'{W}body')
        sectPr = body.find(f'{W}sectPr') if body is not None else None
        if sectPr is not None:
            for fref in list(sectPr.findall(f'{W}footerReference')):
                sectPr.remove(fref)

    return _save_cloned_docx(entries, root)
