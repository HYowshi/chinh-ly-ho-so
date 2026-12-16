"""
Pure-Python Excel (.xlsx) importer for ToolChinhLyHoSo (100% Python stdlib).
Parses sharedStrings, inlineStr, numeric cells, and Excel date serials (numFmtId)
into clean payloads for mlvb, hop, and bangke molds.
"""
import datetime
import io
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

BUILTIN_DATE_FMTS = set(range(14, 23)) | {27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58}


def _norm(s):
    s = unicodedata.normalize('NFD', str(s or '').lower())
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    s = s.replace('đ', 'd')
    return re.sub(r'\s+', ' ', s).strip()


def _col_letters_to_idx(ref):
    m = re.match(r'^([A-Za-z]+)', ref or '')
    if not m:
        return 0
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord('A') + 1)
    return idx - 1


def _excel_serial_to_date_str(val):
    try:
        num = float(val)
        if num < 1 or num > 100000:
            return None
        # Excel 1900 epoch (includes the 1900 leap-year bug offset -> 1899-12-30)
        base = datetime.date(1899, 12, 30)
        d = base + datetime.timedelta(days=int(round(num)))
        return f'{d.day:02d}/{d.month:02d}/{d.year:04d}'
    except Exception:
        return None


def _parse_date_style_indices(zf):
    """Return set of cellXf indices (s="...") that correspond to date number formats."""
    date_xfs = set()
    if 'xl/styles.xml' not in zf.namelist():
        return date_xfs
    try:
        root = ET.fromstring(zf.read('xl/styles.xml'))
        custom_date_fmts = set()
        numFmts = root.find(f'{{{NS_MAIN}}}numFmts')
        if numFmts is not None:
            for nf in numFmts.findall(f'{{{NS_MAIN}}}numFmt'):
                fid = int(nf.attrib.get('numFmtId', '-1'))
                code = (nf.attrib.get('formatCode') or '').lower()
                # Strip quoted strings & bracketed color/locale tokens
                clean = re.sub(r'"[^"]*"|\[[^\]]*\]', '', code)
                if any(tok in clean for tok in ('dd', 'mm', 'yy', 'yyyy')):
                    custom_date_fmts.add(fid)

        cellXfs = root.find(f'{{{NS_MAIN}}}cellXfs')
        if cellXfs is not None:
            for idx, xf in enumerate(cellXfs.findall(f'{{{NS_MAIN}}}xf')):
                fid = int(xf.attrib.get('numFmtId', '0'))
                if fid in BUILTIN_DATE_FMTS or fid in custom_date_fmts:
                    date_xfs.add(idx)
    except Exception:
        pass
    return date_xfs


def _parse_shared_strings(zf):
    strings = []
    if 'xl/sharedStrings.xml' not in zf.namelist():
        return strings
    try:
        root = ET.fromstring(zf.read('xl/sharedStrings.xml'))
        for si in root.findall(f'{{{NS_MAIN}}}si'):
            parts = []
            for t in si.findall(f'.//{{{NS_MAIN}}}t'):
                parts.append(t.text or '')
            strings.append(''.join(parts))
    except Exception:
        pass
    return strings


def _list_sheets(zf):
    """Return list of (sheet_name, zip_path) in workbook order."""
    sheets = []
    if 'xl/workbook.xml' not in zf.namelist():
        return sheets
    wb_root = ET.fromstring(zf.read('xl/workbook.xml'))
    rels = {}
    if 'xl/_rels/workbook.xml.rels' in zf.namelist():
        rel_root = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
        for r in rel_root.findall(f'{{{NS_PKG_REL}}}Relationship'):
            rels[r.attrib.get('Id', '')] = r.attrib.get('Target', '')

    sheets_el = wb_root.find(f'{{{NS_MAIN}}}sheets')
    if sheets_el is None:
        return sheets
    for idx, sh in enumerate(sheets_el.findall(f'{{{NS_MAIN}}}sheet')):
        name = sh.attrib.get('name') or f'Sheet{idx + 1}'
        rid = sh.attrib.get(f'{{{NS_REL}}}id', '')
        target = rels.get(rid, f'worksheets/sheet{idx + 1}.xml')
        if target.startswith('/'):
            target = target.lstrip('/')
        elif not target.startswith('xl/'):
            target = 'xl/' + target
        if target in zf.namelist():
            sheets.append((name, target))
    return sheets


def _read_sheet_matrix(zf, sheet_path, shared_strings, date_xfs):
    root = ET.fromstring(zf.read(sheet_path))
    sheet_data = root.find(f'{{{NS_MAIN}}}sheetData')
    if sheet_data is None:
        return []
    rows = []
    for row_el in sheet_data.findall(f'{{{NS_MAIN}}}row'):
        row_vals = []
        for c in row_el.findall(f'{{{NS_MAIN}}}c'):
            ref = c.attrib.get('r', '')
            col_idx = _col_letters_to_idx(ref) if ref else len(row_vals)
            while len(row_vals) <= col_idx:
                row_vals.append('')
            ctype = c.attrib.get('t', '')
            style_idx = int(c.attrib.get('s', '-1')) if c.attrib.get('s', '').isdigit() else -1

            val = ''
            if ctype == 's':
                v_el = c.find(f'{{{NS_MAIN}}}v')
                if v_el is not None and v_el.text and v_el.text.isdigit():
                    si = int(v_el.text)
                    val = shared_strings[si] if 0 <= si < len(shared_strings) else ''
            elif ctype == 'inlineStr':
                parts = [t.text or '' for t in c.findall(f'.//{{{NS_MAIN}}}t')]
                val = ''.join(parts)
            elif ctype == 'str':
                v_el = c.find(f'{{{NS_MAIN}}}v')
                val = v_el.text or '' if v_el is not None else ''
            else:
                v_el = c.find(f'{{{NS_MAIN}}}v')
                raw = (v_el.text or '').strip() if v_el is not None else ''
                if raw:
                    if style_idx in date_xfs:
                        ds = _excel_serial_to_date_str(raw)
                        val = ds if ds else raw
                    else:
                        # Avoid trailing .0 for integer numbers like 1.0 -> 1
                        if re.match(r'^\d+\.0+$', raw):
                            val = raw.split('.')[0]
                        else:
                            val = raw
            row_vals[col_idx] = str(val).strip()
        # Trim trailing empty cells
        while row_vals and row_vals[-1] == '':
            row_vals.pop()
        rows.append(row_vals)
    return rows


def _map_header_to_key(header_text, mold):
    h = _norm(header_text)
    if not h:
        return None
    if h in ('stt', 'so tt', 'tt', 'so thu tu'):
        return 'stt'

    if mold == 'mlvb':
        if 'ky hieu' in h or 'so hieu' in h or h in ('so', 'so vb', 'so van ban'):
            return 'so_ky_hieu'
        if 'ngay' in h or 'thang' in h:
            return 'ngay_thang'
        if 'trich yeu' in h or 'noi dung' in h or 'ten loai' in h:
            return 'trich_yeu'
        if 'tac gia' in h or 'co quan' in h or 'ban hanh' in h:
            return 'tac_gia'
        if 'tong so trang' in h or 'tong trang' in h:
            return 'tong_trang'
        if 'so trang' in h or 'trang so' in h or 'so to' in h or 'to so' in h or h == 'trang':
            return 'so_trang'
        if 'ban goc' in h or ('ban chinh' in h and 'ban sao' not in h):
            return 'ban_goc_chinh'
        if h == 'ban sao' or ('ban sao' in h and 'ban chinh' not in h):
            return 'ban_sao'
        if 'do mat' in h or h == 'mat':
            return 'do_mat'
        if 'ban chinh' in h or 'ban sao' in h or 'bc/bs' in h or 'bc' == h:
            return 'ban_chinh_sao'
        if 'ghi chu' in h:
            return 'ghi_chu'
        if 'so ban' in h or h == 'ban':
            return 'so_ban'

    elif mold == 'mlhs':
        if h in ('hop', 'so hop', 'hop so') or 'hop/cap' in h or 'hop cap' in h or 'cap so' in h:
            return 'hop'
        if 'so ho so' in h or 'ho so' == h or 'ma ho so' in h or 'ky hieu ho so' in h or 'ky hieu' in h:
            return 'so_hoso'
        if 'tieu de' in h or 'nhiem ky' in h or 'noi dung' in h or 'ten ho so' in h or 'dvbq' in h:
            return 'tieu_de'
        if 'thoi gian' in h or 'bat dau' in h or 'ket thuc' in h or 'ngay' in h:
            return 'thoi_gian'
        if 'so trang' in h or 'so to' in h or h == 'trang':
            return 'so_trang'
        if 'so tai lieu' in h or 'tai lieu' in h or 'so vb' in h:
            return 'so_tailieu'
        if 'thoi han' in h or h == 'thbq' or 'bao quan' in h:
            return 'thoi_han'
        if 'ghi chu' in h:
            return 'ghi_chu'

    elif mold == 'hop':
        if 'noi dung' in h or 'tieu de' in h or 'ten ho so' in h:
            return 'noi_dung'
        if 'ho so' in h or 'dvbq' in h or 'so ho so' in h:
            return 'so_dvbq'
        if 'thoi han' in h:
            return 'thoi_han'
        if 'ghi chu' in h:
            return 'ghi_chu'

    elif mold == 'bangke':
        if 'so dvbq' in h or 'so ho so' in h or h == 'dvbq':
            return 'so_dvbq'
        if 'ten don vi' in h or 'ten dvbq' in h or 'tieu de' in h or 'noi dung' in h:
            return 'ten_dvbq'
        if 'ngay' in h or 'thoi gian' in h or 'bat dau' in h:
            return 'ngay'
        if 'so to' in h or 'so trang' in h:
            return 'so_to'
        if 'thoi han' in h:
            return 'thoi_han'
        if 'so hop' in h or 'hop so' in h:
            return 'so_hop'
        if 'ghi chu' in h:
            return 'ghi_chu'

    return None


def _normalize_cell_for_key(key, val):
    v = str(val or '').strip()
    if not v:
        return ''
    if key == 'ban_chinh_sao':
        if v == '0':
            return 'BC'
        if v == '1':
            return 'BS'
        if v.lower() in ('bc', 'bs'):
            return v.upper()
    if key in ('so_trang', 'so_ban', 'tong_trang') and v.isdigit() and 1 <= int(v) <= 9:
        return f'0{int(v)}'
    if key == 'ngay_thang':
        # Handle raw Excel date serial if formatting wasn't set
        if re.match(r'^4\d{4}$', v):
            ds = _excel_serial_to_date_str(v)
            if ds:
                return ds
    return v


def _is_col_index_row(row):
    """Detect Vietnamese archival sub-header rows like (1) | (2) | (3) | (4)..."""
    non_empty = [str(c or '').strip() for c in row if str(c or '').strip()]
    if len(non_empty) < 3:
        return False
    return all(re.match(r'^\(?\d{1,2}\)?\.?$', c) for c in non_empty)


def _parse_matrix_to_mold(matrix, mold='mlvb', extra_titles=None):
    if mold not in ('mlvb', 'mlhs', 'hop', 'bangke'):
        mold = 'mlvb'

    # Detect header row within first 15 rows
    header_row_idx = -1
    best_hits = 0
    best_col_map = {}
    for r_idx in range(min(15, len(matrix))):
        row = matrix[r_idx]
        col_map = {}
        hits = 0
        for c_idx, cell in enumerate(row):
            k = _map_header_to_key(cell, mold)
            if k and k not in col_map.values():
                col_map[c_idx] = k
                if k != 'stt':
                    hits += 1
        if hits > best_hits:
            best_hits = hits
            header_row_idx = r_idx
            best_col_map = col_map

    # Extract title lines above header
    titles = []
    if extra_titles:
        for t in extra_titles:
            t_clean = str(t or '').strip()
            if t_clean and not t_clean.startswith('MOLD:'):
                titles.append({'text': t_clean, 'bold': True, 'size': 14, 'align': 'center'})
    if header_row_idx > 0:
        for r_idx in range(header_row_idx):
            joined = ' '.join(x for x in matrix[r_idx] if x).strip()
            if joined and not joined.startswith('MOLD:'):
                titles.append({'text': joined, 'bold': True, 'size': 14, 'align': 'center'})

    # If no recognizable header row found, fall back to default positional mapping
    if best_hits < 2:
        header_row_idx = -1
        default_keys = {
            'mlvb': ['stt', 'so_ky_hieu', 'ngay_thang', 'trich_yeu', 'tac_gia', 'so_trang', 'ban_chinh_sao', 'ghi_chu'],
            'mlhs': ['hop', 'so_hoso', 'tieu_de', 'thoi_gian', 'so_trang', 'so_tailieu', 'thoi_han', 'ghi_chu'],
            'hop': ['stt', 'noi_dung', 'so_dvbq'],
            'bangke': ['so_dvbq', 'ten_dvbq', 'ngay', 'so_to', 'thoi_han', 'so_hop', 'ghi_chu'],
        }[mold]
        first_non_empty = next((r for r in matrix if any(r)), [])
        if mold == 'mlvb' and first_non_empty and len(first_non_empty) == 7 and not re.match(r'^\d+\.?$', first_non_empty[0]):
            default_keys = default_keys[1:]
        elif mold == 'mlhs':
            max_cols = max((len(r) for r in matrix if any(r)), default=0)
            if max_cols <= 7:
                default_keys = ['hop', 'so_hoso', 'tieu_de', 'thoi_gian', 'so_trang', 'so_tailieu', 'ghi_chu']
        best_col_map = {i: k for i, k in enumerate(default_keys)}

    start_row = header_row_idx + 1
    parsed_rows = []
    for r_idx in range(start_row, len(matrix)):
        row = matrix[r_idx]
        if not any(str(x or '').strip() for x in row):
            continue
        if _is_col_index_row(row):
            continue
        if row and str(row[0] or '').startswith('MOLD:'):
            continue

        # Special case: merged single-cell group row in bangke (e.g. "I. TÀI LIỆU..." or "1. Tài liệu...")
        non_empty_cells = [str(x or '').strip() for x in row if str(x or '').strip()]
        if mold == 'bangke' and len(non_empty_cells) == 1:
            only_txt = non_empty_cells[0]
            if re.match(r'^[IVXLCDM]+\.\s*', only_txt) or re.match(r'^\d+\.\s+\S', only_txt) or only_txt.isupper():
                parsed_rows.append({'ten_dvbq': only_txt, 'is_group': True})
                continue

        obj = {}
        for c_idx, key in best_col_map.items():
            if key == 'stt':
                continue
            val = row[c_idx] if c_idx < len(row) else ''
            obj[key] = _normalize_cell_for_key(key, val)

        if not any(str(v).strip() for v in obj.values()):
            continue

        if mold == 'bangke':
            ten = obj.get('ten_dvbq', '')
            other_vals = [v for k, v in obj.items() if k != 'ten_dvbq' and str(v).strip()]
            is_grp = bool(ten and not other_vals and (re.match(r'^[IVXLCDM]+\.\s*', ten) or re.match(r'^\d+\.\s+\S', ten) or ten.isupper()))
            obj['is_group'] = is_grp

        parsed_rows.append(obj)

    payload = {'rows': parsed_rows}
    if titles:
        payload['titles'] = titles
    return payload, len(parsed_rows)


def parse_xlsx_bytes(xlsx_bytes, mold='mlvb', sheet_index=0):
    if mold not in ('mlvb', 'mlhs', 'hop', 'bangke'):
        mold = 'mlvb'

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r') as zf:
        sheets = _list_sheets(zf)
        if not sheets:
            return {'ok': False, 'error': 'File Excel không có trang tính (sheet) nào!'}
        sheet_names = [s[0] for s in sheets]
        s_idx = max(0, min(int(sheet_index or 0), len(sheets) - 1))
        shared_strings = _parse_shared_strings(zf)
        date_xfs = _parse_date_style_indices(zf)
        matrix = _read_sheet_matrix(zf, sheets[s_idx][1], shared_strings, date_xfs)

    if not matrix:
        return {'ok': False, 'error': f'Sheet "{sheet_names[s_idx]}" trống, không có dữ liệu!'}

    payload, row_count = _parse_matrix_to_mold(matrix, mold=mold)
    return {
        'ok': True,
        'file_type': 'xlsx',
        'mold': mold,
        'sheets': sheet_names,
        'sheet_index': s_idx,
        'sheet_name': sheet_names[s_idx],
        'row_count': row_count,
        'payload': payload,
    }


NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def _extract_docx_para_text(p_el):
    parts = []
    for node in p_el.iter():
        tag = node.tag
        if tag == f'{{{NS_W}}}t':
            parts.append(node.text or '')
        elif tag == f'{{{NS_W}}}br':
            parts.append('\n')
        elif tag == f'{{{NS_W}}}tab':
            parts.append(' ')
    return ''.join(parts).strip()


def _extract_docx_table_matrix(tbl_el):
    matrix = []
    for tr in tbl_el.findall(f'{{{NS_W}}}tr'):
        row_vals = []
        for tc in tr.findall(f'{{{NS_W}}}tc'):
            tcPr = tc.find(f'{{{NS_W}}}tcPr')
            span = 1
            is_vmerge_cont = False
            if tcPr is not None:
                gs = tcPr.find(f'{{{NS_W}}}gridSpan')
                if gs is not None:
                    try:
                        span = max(1, int(gs.attrib.get(f'{{{NS_W}}}val', '1')))
                    except Exception:
                        span = 1
                vm = tcPr.find(f'{{{NS_W}}}vMerge')
                if vm is not None and vm.attrib.get(f'{{{NS_W}}}val', '') != 'restart':
                    is_vmerge_cont = True

            if is_vmerge_cont:
                cell_text = ''
            else:
                para_texts = []
                for p in tc.findall(f'{{{NS_W}}}p'):
                    txt = _extract_docx_para_text(p)
                    if txt:
                        para_texts.append(txt)
                cell_text = '\n'.join(para_texts).strip()

            row_vals.append(cell_text)
            for _ in range(span - 1):
                row_vals.append('')

        while row_vals and row_vals[-1] == '':
            row_vals.pop()
        if any(row_vals):
            matrix.append(row_vals)
    return matrix


def parse_docx_bytes(docx_bytes, mold='mlvb', sheet_index=0):
    if mold not in ('mlvb', 'mlhs', 'hop', 'bangke'):
        mold = 'mlvb'

    with zipfile.ZipFile(io.BytesIO(docx_bytes), 'r') as zf:
        if 'word/document.xml' not in zf.namelist():
            return {'ok': False, 'error': 'File Word (.docx) không hợp lệ (thiếu word/document.xml)!'}
        root = ET.fromstring(zf.read('word/document.xml'))

    body = root.find(f'{{{NS_W}}}body')
    if body is None:
        return {'ok': False, 'error': 'File Word (.docx) không có nội dung!'}

    tables_info = []
    pending_titles = []
    for child in list(body):
        if child.tag == f'{{{NS_W}}}p':
            txt = _extract_docx_para_text(child)
            if txt:
                pending_titles.append(txt)
        elif child.tag == f'{{{NS_W}}}tbl':
            mat = _extract_docx_table_matrix(child)
            if mat:
                tables_info.append((mat, pending_titles[-6:]))
            pending_titles = []

    if not tables_info:
        return {'ok': False, 'error': 'Không tìm thấy bảng dữ liệu nào trong file Word (.docx)!'}

    table_names = [f'Bảng {i + 1} ({len(mat)} hàng)' for i, (mat, _) in enumerate(tables_info)]
    t_idx = max(0, min(int(sheet_index or 0), len(tables_info) - 1))
    matrix, titles_before = tables_info[t_idx]

    payload, row_count = _parse_matrix_to_mold(matrix, mold=mold, extra_titles=titles_before)
    return {
        'ok': True,
        'file_type': 'docx',
        'mold': mold,
        'sheets': table_names,
        'sheet_index': t_idx,
        'sheet_name': table_names[t_idx],
        'row_count': row_count,
        'payload': payload,
    }


def parse_file_bytes(raw_bytes, filename='', mold='mlvb', sheet_index=0):
    fname = str(filename or '').lower().strip()
    if fname.endswith('.doc') or fname.endswith('.xls'):
        return {
            'ok': False,
            'error': 'Định dạng .doc / .xls cũ chưa hỗ trợ trực tiếp. Hãy mở file bằng Word/Excel → Lưu dưới dạng (.docx hoặc .xlsx) rồi nhập lại!',
        }
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), 'r') as zf:
            names = set(zf.namelist())
    except zipfile.BadZipFile:
        return {
            'ok': False,
            'error': 'File không phải định dạng Word (.docx) hoặc Excel (.xlsx) hợp lệ!',
        }

    if 'word/document.xml' in names or fname.endswith('.docx'):
        return parse_docx_bytes(raw_bytes, mold=mold, sheet_index=sheet_index)
    if 'xl/workbook.xml' in names or fname.endswith('.xlsx'):
        return parse_xlsx_bytes(raw_bytes, mold=mold, sheet_index=sheet_index)
    return {'ok': False, 'error': 'Không nhận diện được định dạng file (chỉ hỗ trợ Word .docx và Excel .xlsx)!'}
