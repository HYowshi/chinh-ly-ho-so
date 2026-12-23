"""
Pure-Python native Excel (.xlsx) Exporter for Archival Cataloging.
Zero external dependencies — outputs real OOXML .xlsx with Times New Roman,
merged title headers, full thin borders, wrap text, column widths, and A4 print setup.
"""
import io
import re
import zipfile
from xml.sax.saxutils import escape as _raw_escape

_XML_ILLEGAL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def _strip_break_chars(s):
    return str(s or '').replace('\u00A0', ' ').replace('\u2011', '-').replace('\u2060', '')


def escape(s):
    return _raw_escape(_XML_ILLEGAL_RE.sub('', _strip_break_chars(s)))

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

WB_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="DuLieu" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""

# Cell Styles (xf indices):
# 0: Default (TNR 12)
# 1: Title (TNR 14 Bold, center, wrap, no border)
# 2: Table Header (TNR 12 Bold, center, middle, wrap, thin border, light gray fill)
# 3: Data Center (TNR 12, center, top, wrap, thin border)
# 4: Data Left (TNR 12, left, top, wrap, thin border)
# 5: Group Header Row (TNR 12 Bold, left, middle, wrap, thin border, soft fill)
STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="12"/><name val="Times New Roman"/></font>
    <font><b/><sz val="14"/><name val="Times New Roman"/></font>
    <font><b/><sz val="12"/><name val="Times New Roman"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF000000"/></left>
      <right style="thin"><color rgb="FF000000"/></right>
      <top style="thin"><color rgb="FF000000"/></top>
      <bottom style="thin"><color rgb="FF000000"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""


def _col_letter(idx_1based):
    res = ''
    n = idx_1based
    while n > 0:
        n, r = divmod(n - 1, 26)
        res = chr(65 + r) + res
    return res


def _cell_xml(row_idx, col_idx, val, style_id=4):
    ref = f'{_col_letter(col_idx)}{row_idx}'
    txt = escape(str(val if val is not None else ''))
    return f'<c r="{ref}" t="inlineStr" s="{style_id}"><is><t xml:space="preserve">{txt}</t></is></c>'


def _collect_xlsx_kept_rows_and_merges(rows, cols, data_keys):
    """Filter kept rows (retaining blank rows covered by rowspan) and compute clamped (c_idx_0, cs, rs) merges per row."""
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

    n_cols = len(cols)
    key_to_idx = {c['key']: i for i, c in enumerate(cols)}
    merges_by_row = []
    for r_idx, r in enumerate(kept):
        row_merges = []
        if not r.get('is_group') and isinstance(r.get('_merges'), dict):
            for col_key, m in r['_merges'].items():
                if col_key not in key_to_idx or not isinstance(m, dict):
                    continue
                c_idx = key_to_idx[col_key]
                try:
                    raw_cs = int(m.get('cs') or 1)
                    raw_rs = int(m.get('rs') or 1)
                except (TypeError, ValueError):
                    continue
                cs = max(1, min(raw_cs, n_cols - c_idx))
                max_rs = 1
                while r_idx + max_rs < len(kept) and not kept[r_idx + max_rs].get('is_group'):
                    max_rs += 1
                rs = max(1, min(raw_rs, max_rs))
                if cs > 1 or rs > 1:
                    row_merges.append((c_idx, cs, rs))
        merges_by_row.append(row_merges)
    return kept, merges_by_row


def _build_xlsx(col_widths, title_lines, headers, data_rows, landscape=False, extra_freeze_rows=0):
    """
    Build a styled .xlsx binary.
    data_rows: list of dicts {'cells': [(val, style_id), ...], 'merge_from_col': optional_int, 'merges': optional [(c_idx_0, cs, rs), ...]}
    """
    num_cols = len(col_widths)
    last_col = _col_letter(num_cols)
    cols_xml = ''.join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(col_widths, start=1)
    )

    rows_xml = []
    merges = []
    r_idx = 1

    # Title rows (merged across all columns)
    for tline in title_lines:
        txt = str(tline or '').strip()
        if not txt:
            continue
        cells = [_cell_xml(r_idx, 1, txt, style_id=1)]
        rows_xml.append(f'<row r="{r_idx}" ht="24" customHeight="1">{"".join(cells)}</row>')
        if num_cols > 1:
            merges.append(f'A{r_idx}:{last_col}{r_idx}')
        r_idx += 1

    # Blank spacer row
    if title_lines:
        r_idx += 1

    # Header row
    hdr_row = None
    if headers:
        hdr_row = r_idx
        h_cells = [_cell_xml(r_idx, c_i, h, style_id=2) for c_i, h in enumerate(headers, start=1)]
        rows_xml.append(f'<row r="{r_idx}" ht="32" customHeight="1">{"".join(h_cells)}</row>')
        r_idx += 1

    # Data rows
    for dr in data_rows:
        cells_spec = dr['cells']
        c_xml = [_cell_xml(r_idx, c_i, v, style_id=sid) for c_i, (v, sid) in enumerate(cells_spec, start=1)]
        rows_xml.append(f'<row r="{r_idx}">{"".join(c_xml)}</row>')
        if dr.get('merge_from_col') and num_cols > dr['merge_from_col']:
            c_start = _col_letter(dr['merge_from_col'])
            merges.append(f'{c_start}{r_idx}:{last_col}{r_idx}')
        for c_idx_0, cs, rs in (dr.get('merges') or ()):
            c2_idx = min(num_cols, c_idx_0 + cs)
            r2 = r_idx + rs - 1
            if c2_idx > (c_idx_0 + 1) or rs > 1:
                merges.append(f'{_col_letter(c_idx_0 + 1)}{r_idx}:{_col_letter(c2_idx)}{r2}')
        r_idx += 1

    merge_xml = (
        f'<mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>'
        if merges else ''
    )
    freeze_split = (hdr_row + int(extra_freeze_rows or 0)) if hdr_row else 0
    freeze_xml = (
        '<sheetViews><sheetView workbookViewId="0">'
        f'<pane ySplit="{freeze_split}" topLeftCell="A{freeze_split + 1}" activePane="bottomLeft" state="frozen"/>'
        '</sheetView></sheetViews>'
        if freeze_split else ''
    )
    ori = 'landscape' if landscape else 'portrait'
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'{freeze_xml}'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        f'{merge_xml}'
        '<pageMargins left="0.79" right="0.55" top="0.79" bottom="0.79" header="0.5" footer="0.5"/>'
        f'<pageSetup paperSize="9" orientation="{ori}"/>'
        '</worksheet>'
    ).encode('utf-8')

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', CONTENT_TYPES)
        zf.writestr('_rels/.rels', RELS)
        zf.writestr('xl/_rels/workbook.xml.rels', WB_RELS)
        zf.writestr('xl/workbook.xml', WORKBOOK)
        zf.writestr('xl/styles.xml', STYLES)
        zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return buf.getvalue()


def _extract_titles(data, fallback_keys):
    if data.get('titles'):
        return [t.get('text', '') for t in data['titles'] if str(t.get('text', '')).strip()]
    return [data.get(k, '') for k in fallback_keys if str(data.get(k, '')).strip()]


def render_xlsx_mlvb(data):
    titles = _extract_titles(data, ['title1', 'title2', 'title3']) or ['MỤC LỤC TÀI LIỆU VĂN BẢN']
    cols = data.get('columns') or [
        {'key': 'stt', 'label': 'STT', 'width_pct': 5.0, 'is_stt': True},
        {'key': 'so_ky_hieu', 'label': 'Số, ký hiệu', 'width_pct': 11.5},
        {'key': 'ngay_thang', 'label': 'Ngày tháng', 'width_pct': 11.5},
        {'key': 'trich_yeu', 'label': 'Tên loại và trích yếu', 'width_pct': 28.5, 'align': 'left'},
        {'key': 'tac_gia', 'label': 'Tác giả', 'width_pct': 8.5},
        {'key': 'ban_goc_chinh', 'label': 'Bản gốc/Bản chính', 'width_pct': 7.5},
        {'key': 'ban_sao', 'label': 'Bản sao', 'width_pct': 6.5},
        {'key': 'do_mat', 'label': 'Độ mật', 'width_pct': 6.5},
        {'key': 'so_trang', 'label': 'Trang số', 'width_pct': 7.0},
        {'key': 'ghi_chu', 'label': 'Ghi chú', 'width_pct': 7.5},
    ]
    headers = [str(c.get('label', '')).replace('\n', ' ') for c in cols]
    widths = [max(8, round(float(c.get('width_pct') or 12) * 1.35)) for c in cols]
    use_ditto = bool(data.get('use_ditto', False))
    data_keys = [c['key'] for c in cols if not c.get('is_stt')]

    out_rows = [{'cells': [(str(i + 1), 3) for i in range(len(cols))]}]
    kept_rows, merges_by_row = _collect_xlsx_kept_rows_and_merges(data.get('rows', []), cols, data_keys)
    prev_tg = None
    prev_ban = None
    stt = 0
    for r, row_merges in zip(kept_rows, merges_by_row):
        stt += 1
        row_cells = []
        for c in cols:
            k = c['key']
            if c.get('is_stt'):
                row_cells.append((f'{stt:02d}', 3))
                continue
            v = str(r.get(k, '')).strip()
            if k == 'so_ky_hieu' and len(v) >= 1 and v[0].isdigit() and (len(v) == 1 or v[1] in '-/ '):
                v = '0' + v
            elif k == 'so_trang' and v.isdigit() and int(v) > 0:
                v = f'{int(v):02d}'
            elif k == 'tac_gia':
                disp = '//' if (use_ditto and prev_tg and v and v == prev_tg) else v
                if v and v != '//':
                    prev_tg = v
                v = disp
            elif k == 'ban_chinh_sao':
                disp = '//' if (use_ditto and prev_ban and v and v == prev_ban) else v
                if v and v != '//':
                    prev_ban = v
                v = disp
            sid = 4 if (c.get('align') == 'left' or k == 'trich_yeu') else 3
            row_cells.append((v, sid))
        dr = {'cells': row_cells}
        if row_merges:
            dr['merges'] = row_merges
        out_rows.append(dr)
    return _build_xlsx(widths, titles, headers, out_rows, landscape=False)


def render_xlsx_mlhs(data):
    titles = _extract_titles(data, ['title1', 'title2', 'title3']) or ['MỤC LỤC HỒ SƠ, TÀI LIỆU NỘP LƯU', 'NĂM ....']
    cols = data.get('columns') or [
        {'key': 'hop', 'label': 'Hộp/Cặp số', 'width_pct': 8.5},
        {'key': 'so_hoso', 'label': 'Số, ký hiệu hồ sơ', 'width_pct': 9.0},
        {'key': 'tieu_de', 'label': 'Tên hồ sơ (đvbq)', 'width_pct': 31.0, 'align': 'left'},
        {'key': 'thoi_gian', 'label': 'Thời gian bắt đầu/kết thúc', 'width_pct': 15.5},
        {'key': 'so_trang', 'label': 'Số trang', 'width_pct': 8.0},
        {'key': 'so_tailieu', 'label': 'Số tài liệu', 'width_pct': 8.0},
        {'key': 'thoi_han', 'label': 'Thời hạn bảo quản', 'width_pct': 12.0},
        {'key': 'ghi_chu', 'label': 'Ghi chú', 'width_pct': 8.0},
    ]
    headers = [str(c.get('label', '')).replace('\n', ' ') for c in cols]
    widths = [max(9, round(float(c.get('width_pct') or 12) * 1.15)) for c in cols]
    data_keys = [c['key'] for c in cols if not c.get('is_stt')]
    out_rows = [{'cells': [(str(i + 1), 3) for i in range(len(cols))]}]
    kept_rows, merges_by_row = _collect_xlsx_kept_rows_and_merges(data.get('rows', []), cols, data_keys)
    stt = 0
    for r, row_merges in zip(kept_rows, merges_by_row):
        stt += 1
        row_cells = []
        for c in cols:
            if c.get('is_stt'):
                row_cells.append((str(stt), 3))
            else:
                sid = 4 if (c.get('align') == 'left' or c['key'] == 'tieu_de') else 3
                row_cells.append((str(r.get(c['key'], '')).strip(), sid))
        dr = {'cells': row_cells}
        if row_merges:
            dr['merges'] = row_merges
        out_rows.append(dr)
    return _build_xlsx(widths, titles, headers, out_rows, landscape=(data.get('orientation') == 'landscape'), extra_freeze_rows=1)


def render_xlsx_hop(data):
    titles = _extract_titles(data, ['title1', 'title2', 'title3', 'title4', 'title5'])
    cols = data.get('columns') or [
        {'key': 'stt', 'label': 'STT', 'width_pct': 12, 'is_stt': True},
        {'key': 'noi_dung', 'label': 'NỘI DUNG', 'width_pct': 68, 'align': 'left'},
        {'key': 'so_dvbq', 'label': 'HỒ SƠ (ĐVBQ)', 'width_pct': 20},
    ]
    headers = [str(c.get('label', '')).replace('\n', ' ') for c in cols]
    widths = [max(10, round(float(c.get('width_pct') or 20) * 0.9)) for c in cols]
    data_keys = [c['key'] for c in cols if not c.get('is_stt')]
    out_rows = []
    kept_rows, merges_by_row = _collect_xlsx_kept_rows_and_merges(data.get('rows', []), cols, data_keys)
    stt = 0
    for r, row_merges in zip(kept_rows, merges_by_row):
        stt += 1
        row_cells = []
        for c in cols:
            if c.get('is_stt'):
                row_cells.append((str(stt), 3))
            else:
                sid = 4 if (c.get('align') == 'left' or c['key'] == 'noi_dung') else 3
                row_cells.append((str(r.get(c['key'], '')).strip(), sid))
        dr = {'cells': row_cells}
        if row_merges:
            dr['merges'] = row_merges
        out_rows.append(dr)
    return _build_xlsx(widths, titles, headers, out_rows, landscape=False)


def render_xlsx_bangke(data):
    titles = _extract_titles(data, ['title1', 'title2'])
    cols = data.get('columns') or [
        {'key': 'so_hop', 'label': 'Hộp/Cặp số', 'width_pct': 7},
        {'key': 'so_dvbq', 'label': 'Số, ký hiệu hồ sơ', 'width_pct': 7},
        {'key': 'ten_dvbq', 'label': 'Tên hồ sơ (đvbq)', 'width_pct': 36, 'align': 'left'},
        {'key': 'ngay', 'label': 'Thời gian bắt đầu/ kết thúc', 'width_pct': 16},
        {'key': 'so_to', 'label': 'Số trang', 'width_pct': 6},
        {'key': 'so_tai_lieu', 'label': 'Số tài liệu', 'width_pct': 6},
        {'key': 'thoi_han', 'label': 'Thời hạn bảo quản', 'width_pct': 11},
        {'key': 'ghi_chu', 'label': 'Ghi chú', 'width_pct': 11, 'align': 'left'},
    ]
    headers = [str(c.get('label', '')).replace('\n', ' ') for c in cols]
    widths = [max(10, round(float(c.get('width_pct') or 14) * 1.4)) for c in cols]
    data_keys = [c['key'] for c in cols]
    out_rows = []
    kept_rows, merges_by_row = _collect_xlsx_kept_rows_and_merges(data.get('rows', []), cols, data_keys)
    for r, row_merges in zip(kept_rows, merges_by_row):
        if r.get('is_group'):
            cells = [('', 5)] + [(r.get('ten_dvbq', ''), 5)] + [('', 5)] * max(0, len(cols) - 2)
            out_rows.append({'cells': cells[:len(cols)], 'merge_from_col': 2 if len(cols) > 1 else None})
        else:
            row_cells = []
            for c in cols:
                sid = 4 if (c.get('align') == 'left' or c['key'] in ('ten_dvbq', 'ghi_chu')) else 3
                row_cells.append((str(r.get(c['key'], '')).strip(), sid))
            dr = {'cells': row_cells}
            if row_merges:
                dr['merges'] = row_merges
            out_rows.append(dr)
    return _build_xlsx(widths, titles, headers, out_rows, landscape=True)


def render_xlsx_bia(data):
    titles = [data.get(k, '') for k in ('line1', 'line2', 'line3', 'line4', 'line5', 'line6') if str(data.get(k, '')).strip()]
    headers = ['Mục', 'Giá trị']
    widths = [24, 42]
    out_rows = [
        {'cells': [('Phông số', 4), (data.get('phong_so', ''), 4)]},
        {'cells': [('MLHS', 4), (data.get('mlhs', ''), 4)]},
        {'cells': [('Số trang', 4), (data.get('so_trang', ''), 4)]},
        {'cells': [('Thời hạn bảo quản', 4), (data.get('thoi_han', ''), 4)]},
    ]
    return _build_xlsx(widths, titles, headers, out_rows, landscape=True)


def render_xlsx_dangay(data):
    titles = ['DANH SÁCH NHÃN DÁN GÁY HỒ SƠ']
    headers = ['STT', 'Dòng 1', 'Cơ quan', 'Nhiệm kỳ', 'Số Hộp']
    widths = [8, 22, 36, 24, 18]
    out_rows = []
    for i, lb in enumerate(data.get('labels', []), start=1):
        out_rows.append({'cells': [
            (str(i), 3),
            (lb.get('l1', ''), 3),
            (lb.get('l2', ''), 4),
            (lb.get('l3', ''), 3),
            (lb.get('l5', ''), 3),
        ]})
    return _build_xlsx(widths, titles, headers, out_rows, landscape=False)


def render_xlsx_nhanhop(data):
    titles = ['DANH SÁCH DÁN NHÃN HỘP']
    headers = ['STT', 'Tên cơ quan', 'Phông số', 'ĐVBQ', 'Hộp số']
    widths = [8, 38, 18, 18, 18]
    out_rows = []
    for i, lb in enumerate(data.get('labels', []), start=1):
        out_rows.append({'cells': [
            (str(i), 3),
            (lb.get('l1', ''), 4),
            (lb.get('l2', ''), 3),
            (lb.get('l3', ''), 3),
            (lb.get('l4', ''), 3),
        ]})
    return _build_xlsx(widths, titles, headers, out_rows, landscape=False)


def render_xlsx_nhanhop2(data):
    titles = ['DANH SÁCH NHÃN CẶP HỘP']
    headers = ['STT', 'Phông', 'Phông lưu trữ', 'Cơ quan', 'Khóa / Nhiệm kỳ', 'Nội dung tài liệu', 'Đơn vị bảo quản', 'Cặp (hộp) số', 'THBQ']
    widths = [7, 14, 18, 28, 28, 42, 16, 14, 24]
    out_rows = []
    for i, lb in enumerate(data.get('labels', []), start=1):
        out_rows.append({'cells': [
            (str(i), 3),
            (lb.get('phong', ''), 3),
            (lb.get('sub_phong', ''), 3),
            (lb.get('co_quan', ''), 4),
            (lb.get('khoa', ''), 4),
            (lb.get('noi_dung', ''), 4),
            (lb.get('dvbq', ''), 3),
            (lb.get('cap_so', ''), 3),
            (lb.get('thbq', ''), 4),
        ]})
    return _build_xlsx(widths, titles, headers, out_rows, landscape=True)


def render_xlsx_merged_dup(data):
    """
    Build a 2-sheet styled .xlsx report for offline duplicate checking:
    - Sheet 1 (TONG_HOP_LOC_TRUNG): all merged rows with red-highlighted duplicates + AutoFilter
    - Sheet 2 (CHI_DONG_TRUNG): only duplicate rows grouped by code for instant side-by-side review
    """
    rows = data.get('rows') or []
    dup_rows = data.get('dup_rows') or [r for r in rows if r.get('is_dup')]
    title1 = str(data.get('title1') or 'TỔNG HỢP LỌC TRÙNG').strip()
    title2 = str(data.get('title2') or '').strip()

    headers = [
        'STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản',
        'Trích yếu nội dung văn bản', 'Tác giả', 'Số trang',
        'Bản chính / Bản sao', 'Số bản', 'Tổng số trang', 'Ghi chú', 'Nguồn (Tab)',
    ]
    col_widths = [7, 17, 14, 58, 17, 10, 14, 9, 13, 18, 28]
    left_cols = {4, 5, 10, 11}

    dup_styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="5">
    <font><sz val="11"/><name val="Times New Roman"/><color rgb="FF0F172A"/></font>
    <font><b/><sz val="13"/><name val="Times New Roman"/><color rgb="FF000000"/></font>
    <font><b/><sz val="11"/><name val="Times New Roman"/><color rgb="FF1E293B"/></font>
    <font><b/><sz val="11"/><name val="Times New Roman"/><color rgb="FFFFFFFF"/></font>
    <font><sz val="11"/><name val="Times New Roman"/><color rgb="FF991B1B"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2D5A42"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFECACA"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF475569"/></left>
      <right style="thin"><color rgb="FF475569"/></right>
      <top style="thin"><color rgb="FF475569"/></top>
      <bottom style="thin"><color rgb="FF475569"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF1E3A2F"/></left>
      <right style="thin"><color rgb="FF1E3A2F"/></right>
      <top style="thin"><color rgb="FF1E3A2F"/></top>
      <bottom style="thin"><color rgb="FF1E3A2F"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""

    def build_sheet_xml(sheet_title1, sheet_title2, item_rows):
        num_cols = len(col_widths)
        last_col = _col_letter(num_cols)
        cols_xml = ''.join(
            f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
            for i, w in enumerate(col_widths, start=1)
        )
        rows_xml = []
        merges = []
        r_idx = 1

        rows_xml.append(f'<row r="{r_idx}" ht="26" customHeight="1">{_cell_xml(r_idx, 1, sheet_title1, style_id=1)}</row>')
        merges.append(f'A{r_idx}:{last_col}{r_idx}')
        r_idx += 1

        if sheet_title2:
            rows_xml.append(f'<row r="{r_idx}" ht="22" customHeight="1">{_cell_xml(r_idx, 1, sheet_title2, style_id=2)}</row>')
            merges.append(f'A{r_idx}:{last_col}{r_idx}')
            r_idx += 1

        hdr_row = r_idx
        h_cells = [_cell_xml(r_idx, c_i, h, style_id=3) for c_i, h in enumerate(headers, start=1)]
        rows_xml.append(f'<row r="{r_idx}" ht="34" customHeight="1">{"".join(h_cells)}</row>')
        r_idx += 1

        for idx, r in enumerate(item_rows, start=1):
            is_dup = bool(r.get('is_dup'))
            is_zebra = (idx % 2 == 0)
            vals = [
                str(idx),
                r.get('so_ky_hieu', ''),
                r.get('ngay_thang', ''),
                r.get('trich_yeu', ''),
                r.get('tac_gia', ''),
                r.get('so_trang', ''),
                r.get('ban_chinh_sao', ''),
                r.get('so_ban', ''),
                r.get('tong_trang', ''),
                r.get('ghi_chu', ''),
                r.get('nguon_tab', ''),
            ]
            c_xml = []
            for c_i, v in enumerate(vals, start=1):
                is_left = c_i in left_cols
                if is_dup:
                    sid = 9 if is_left else 8
                elif is_zebra:
                    sid = 7 if is_left else 6
                else:
                    sid = 5 if is_left else 4
                c_xml.append(_cell_xml(r_idx, c_i, v, style_id=sid))
            rows_xml.append(f'<row r="{r_idx}">{"".join(c_xml)}</row>')
            r_idx += 1

        last_data_row = max(hdr_row, r_idx - 1)
        merge_xml = (
            f'<mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>'
        )
        freeze_xml = (
            '<sheetViews><sheetView workbookViewId="0">'
            f'<pane ySplit="{hdr_row}" topLeftCell="A{hdr_row + 1}" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews>'
        )
        autofilter_xml = f'<autoFilter ref="A{hdr_row}:{last_col}{last_data_row}"/>'
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'{freeze_xml}'
            f'<cols>{cols_xml}</cols>'
            f'<sheetData>{"".join(rows_xml)}</sheetData>'
            f'{autofilter_xml}'
            f'{merge_xml}'
            '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
            '<pageSetup paperSize="9" orientation="landscape"/>'
            '</worksheet>'
        ).encode('utf-8')

    sheet1_xml = build_sheet_xml(title1, title2, rows)
    dup_title1 = f'CHỈ CÁC DÒNG TRÙNG ({len(dup_rows)} DÒNG — ĐÃ XẾP CẠNH NHAU ĐỂ ĐỐI CHIẾU)'
    sheet2_xml = build_sheet_xml(dup_title1, title2, dup_rows)

    ct_2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    wb_rels_2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    wb_2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="TONG_HOP_LOC_TRUNG" sheetId="1" r:id="rId1"/>
    <sheet name="CHI_DONG_TRUNG" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', ct_2)
        zf.writestr('_rels/.rels', RELS)
        zf.writestr('xl/_rels/workbook.xml.rels', wb_rels_2)
        zf.writestr('xl/workbook.xml', wb_2)
        zf.writestr('xl/styles.xml', dup_styles)
        zf.writestr('xl/worksheets/sheet1.xml', sheet1_xml)
        zf.writestr('xl/worksheets/sheet2.xml', sheet2_xml)
    return buf.getvalue()
