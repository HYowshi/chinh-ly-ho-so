"""
Simple Visual Template-Fill & Exact Word Exporter (Tool Chỉnh Lý Hồ Sơ).
100% Python Standard Library — zero pip dependencies.
"""
import base64
import hashlib
import json
import mimetypes
import os
import re
import sqlite3
import subprocess
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import docx_exporter as exp
import xlsx_exporter as xexp
import xlsx_importer as ximp

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / 'static'
DATA_DIR = BASE_DIR / 'data'
try:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass
DB_PATH = DATA_DIR / 'drafts.db'
CONFIG_PATH = DATA_DIR / 'config.json'
_PREVIEW_CACHE = {}  # sha256 -> {'pages': int, 'pdf_name': str}


def load_config():
    if CONFIG_PATH.is_file():
        try:
            return json.loads(CONFIG_PATH.read_text(encoding='utf-8'))
        except Exception:
            pass
    return {}


def save_config(cfg):
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding='utf-8')


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    conn.execute("""
    CREATE TABLE IF NOT EXISTS drafts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        mold TEXT NOT NULL,
        name TEXT NOT NULL,
        payload TEXT NOT NULL,
        updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)
    conn.commit()
    conn.close()


def cleanup_print_tmp(out_dir, keep=15):
    """Keep only the newest `keep` files in print_tmp so disk never accumulates stale PDFs/DOCX."""
    try:
        files = sorted((p for p in out_dir.iterdir() if p.is_file()), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in files[keep:]:
            try:
                old.unlink()
            except Exception:
                pass
    except Exception:
        pass


def safe_filename(name):
    s = re.sub(r'[\\/:*?"<>|]+', '_', str(name or 'document')).strip()
    return s[:90] or 'document'


_DOC_ID_RE = re.compile(r'^[a-zA-Z0-9_-]{1,64}$')
_PAGES_RANGE_RE = re.compile(r'^[0-9,\-\s]+$')


def validate_doc_id(doc_id):
    s = str(doc_id or '').strip()
    if not _DOC_ID_RE.match(s):
        raise ValueError('doc_id không hợp lệ')
    return s


def validate_pages_range(pages_range):
    s = str(pages_range or '').strip()
    if not s or not _PAGES_RANGE_RE.match(s) or not re.search(r'\d', s):
        raise ValueError('pages_range không hợp lệ')
    return s


def _classify_printer_port(port, name='', driver=''):
    p = (port or '').upper()
    n = (name or '').lower()
    d = (driver or '').lower()
    if any(k in n for k in ('onenote', 'xps', 'fax', 'print to pdf', 'adobe pdf', 'foxit', 'cutepdf')) or 'nul:' in p.lower() or 'portprompt' in p:
        return 'virtual', 3
    if any(k in p for k in ('USB', 'LPT', 'DOT4', 'COM')):
        return 'usb', 0
    if p.startswith('\\\\') or any(k in p for k in ('IP_', 'WSD', 'TCP', 'HTTP', 'LAN', 'CNBJNP', 'EP')) or '.' in p:
        return 'network', 1
    return 'local', 2


def list_windows_printers():
    """Return list of all installed Windows printers (USB, LPT, LAN, Shared, Wi-Fi) instantly via native winspool.drv."""
    details = []
    default_name = ''
    if os.name == 'nt':
        try:
            import ctypes
            from ctypes import wintypes

            winspool = ctypes.WinDLL('winspool.drv', use_last_error=True)

            size = wintypes.DWORD(0)
            winspool.GetDefaultPrinterW(None, ctypes.byref(size))
            if size.value:
                buf = ctypes.create_unicode_buffer(size.value)
                if winspool.GetDefaultPrinterW(buf, ctypes.byref(size)):
                    default_name = buf.value

            class PRINTER_INFO_2W(ctypes.Structure):
                _fields_ = [
                    ('pServerName', wintypes.LPWSTR),
                    ('pPrinterName', wintypes.LPWSTR),
                    ('pShareName', wintypes.LPWSTR),
                    ('pPortName', wintypes.LPWSTR),
                    ('pDriverName', wintypes.LPWSTR),
                    ('pComment', wintypes.LPWSTR),
                    ('pLocation', wintypes.LPWSTR),
                    ('pDevMode', ctypes.c_void_p),
                    ('pSepFile', wintypes.LPWSTR),
                    ('pPrintProcessor', wintypes.LPWSTR),
                    ('pDatatype', wintypes.LPWSTR),
                    ('pParameters', wintypes.LPWSTR),
                    ('pSecurityDescriptor', ctypes.c_void_p),
                    ('Attributes', wintypes.DWORD),
                    ('Priority', wintypes.DWORD),
                    ('DefaultPriority', wintypes.DWORD),
                    ('StartTime', wintypes.DWORD),
                    ('UntilTime', wintypes.DWORD),
                    ('Status', wintypes.DWORD),
                    ('cJobs', wintypes.DWORD),
                    ('AveragePPM', wintypes.DWORD),
                ]

            flags = 2 | 4  # PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS
            needed = wintypes.DWORD(0)
            returned = wintypes.DWORD(0)
            winspool.EnumPrintersW(flags, None, 2, None, 0, ctypes.byref(needed), ctypes.byref(returned))
            if needed.value:
                raw = ctypes.create_string_buffer(needed.value)
                if winspool.EnumPrintersW(flags, None, 2, raw, needed.value, ctypes.byref(needed), ctypes.byref(returned)):
                    arr = ctypes.cast(raw, ctypes.POINTER(PRINTER_INFO_2W))
                    seen = set()
                    for i in range(returned.value):
                        p = arr[i]
                        pname = (p.pPrinterName or '').strip()
                        if not pname or pname in seen:
                            continue
                        seen.add(pname)
                        port = (p.pPortName or '').strip()
                        driver = (p.pDriverName or '').strip()
                        kind, rank = _classify_printer_port(port, pname, driver)
                        is_def = (pname == default_name)
                        details.append({
                            'name': pname,
                            'port': port,
                            'driver': driver,
                            'kind': kind,
                            '_rank': rank,
                            'is_default': is_def,
                            'offline': bool(p.Attributes & 0x00000400),
                        })
        except Exception:
            details = []

    if not details:
        # Fallback to PowerShell WMI if winspool.drv failed
        ps = (
            '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; '
            '$plist = @(Get-CimInstance Win32_Printer); '
            '$def = ($plist | Where-Object {$_.Default} | Select-Object -First 1 -ExpandProperty Name); '
            '$details = @($plist | ForEach-Object { @{ name=$_.Name; port=$_.PortName; driver=$_.DriverName; is_default=[bool]$_.Default; offline=[bool]$_.WorkOffline } }); '
            '@{ default = $def; details = $details } | ConvertTo-Json -Compress -Depth 3'
        )
        try:
            r = subprocess.run(['powershell', '-NoProfile', '-Command', ps], capture_output=True, text=True, encoding='utf-8', timeout=10)
            if r.returncode == 0 and r.stdout.strip():
                obj = json.loads(r.stdout.strip())
                default_name = obj.get('default') or ''
                raw_d = obj.get('details') or []
                if isinstance(raw_d, dict):
                    raw_d = [raw_d]
                for d in raw_d:
                    kind, rank = _classify_printer_port(d.get('port', ''), d.get('name', ''), d.get('driver', ''))
                    d['kind'] = kind
                    d['_rank'] = rank
                    details.append(d)
        except Exception:
            pass

    # Sort: physical printers (USB -> LAN -> local) first, default printer prioritized within physical/overall
    details.sort(key=lambda d: (0 if d.get('_rank', 2) < 3 else 1, 0 if d.get('is_default') else 1, d.get('_rank', 2), d.get('name', '').lower()))
    for d in details:
        d.pop('_rank', None)
    printers = [d['name'] for d in details]
    if not default_name and printers:
        default_name = printers[0]
    return {'default': default_name, 'printers': printers, 'details': details, 'bridge': 'python'}


def word_print_docx(docx_path, mode='single_page', step='all', printer='', copies=1, reverse_even=False, pdf_out=None, page_num=1, pages_range='', duplex_mode=''):
    """
    Use Microsoft Word COM via PowerShell:
      - mode='count': return exact page count (+ export PDF preview if pdf_out provided)
      - mode='single_page': print ONLY 1 specific page (page_num)
      - mode='page_range': print pages_range (e.g. '1-20') with duplex_mode ('simplex'|'auto_duplex'|'manual_duplex_odd'|'manual_duplex_even')
      - mode='manual_duplex': step='odd' (1,3,5...) or step='even' (2,4,6...)
      - mode='auto_duplex': automatic 2-sided printing (for duplex printers only)
      - mode='open': open document in Word
    """
    p_escaped = str(docx_path).replace("'", "''")
    pr_escaped = str(printer or '').replace("'", "''")
    pdf_escaped = str(pdf_out or '').replace("'", "''")
    copies = max(1, int(copies or 1))
    page_num = max(1, int(page_num or 1))

    if mode == 'open':
        os.startfile(str(docx_path))
        return {'ok': True, 'opened': True}

    wd_range = 0     # 0 = wdPrintAllDocument, 4 = wdPrintRangeOfPages
    pages_arg = ''
    page_type = 0    # 0 = All, 1 = Odd, 2 = Even
    want_duplex = ''
    rev_flag = '$false'

    if mode == 'single_page':
        wd_range = 4
        pages_arg = str(page_num)
        want_duplex = 'OneSided'
    elif mode == 'page_range':
        wd_range = 4
        pages_arg = validate_pages_range(pages_range)
        dm = str(duplex_mode or 'simplex').strip().lower()
        if dm == 'auto_duplex':
            page_type = 0
            want_duplex = 'TwoSidedLongEdge'
        elif dm == 'manual_duplex_odd':
            page_type = 1
            want_duplex = 'OneSided'
            rev_flag = '$true' if reverse_even else '$false'
        elif dm == 'manual_duplex_even':
            page_type = 2
            want_duplex = 'OneSided'
            rev_flag = '$true' if reverse_even else '$false'
        else:
            page_type = 0
            want_duplex = 'OneSided'
    elif mode == 'manual_duplex':
        page_type = 1 if step == 'odd' else 2
        want_duplex = 'OneSided'
        rev_flag = '$true' if (step == 'even' and reverse_even) else '$false'
    elif mode == 'auto_duplex':
        want_duplex = 'TwoSidedLongEdge'

    duplex_save_cmd = ''
    duplex_set_cmd = ''
    duplex_restore_cmd = ''
    if printer and want_duplex:
        duplex_save_cmd = f"try {{ $oldDuplex = (Get-PrintConfiguration -PrinterName '{pr_escaped}' -ErrorAction SilentlyContinue).DuplexingMode }} catch {{}}"
        duplex_set_cmd = f"try {{ Set-PrintConfiguration -PrinterName '{pr_escaped}' -DuplexingMode {want_duplex} -ErrorAction SilentlyContinue }} catch {{}}"
        duplex_restore_cmd = f"if ($oldDuplex) {{ try {{ Set-PrintConfiguration -PrinterName '{pr_escaped}' -DuplexingMode $oldDuplex -ErrorAction SilentlyContinue }} catch {{}} }}"

    export_pdf_cmd = ''
    if pdf_escaped:
        export_pdf_cmd = f"$doc.ExportAsFixedFormat('{pdf_escaped}', 17)"

    check_page_num_cmd = ''
    if mode == 'single_page':
        check_page_num_cmd = f"""
        if ({page_num} -gt $pages) {{
            @{{ ok = $false; pages = $pages; error = 'Trang {page_num} vượt quá tổng số trang (' + $pages + ')!' }} | ConvertTo-Json -Compress
            exit 0
        }}"""

    ps = f"""
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$word = $null
$doc = $null
$oldDuplex = $null
$oldRev = $null
try {{
    {duplex_save_cmd}
    {duplex_set_cmd}
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    if ('{pr_escaped}' -ne '') {{
        try {{ $word.ActivePrinter = '{pr_escaped}' }} catch {{}}
    }}
    $doc = $word.Documents.Open('{p_escaped}', $false, $true)
    $doc.Fields.Update() | Out-Null
    foreach ($sec in $doc.Sections) {{
        foreach ($ftr in $sec.Footers) {{ $ftr.Range.Fields.Update() | Out-Null }}
    }}
    $doc.Repaginate()
    $pages = [int]$doc.ComputeStatistics(2)
    {export_pdf_cmd}
    if ('{mode}' -ne 'count') {{
        if ({page_type} -eq 2 -and $pages -lt 2) {{
            @{{ ok = $false; pages = $pages; error = 'Tài liệu chỉ có 1 trang, không có trang chẵn!' }} | ConvertTo-Json -Compress
            exit 0
        }}
        {check_page_num_cmd}
        $oldRev = $word.Options.PrintReverse
        $word.Options.PrintReverse = {rev_flag}
        $doc.PrintOut($false, $false, {wd_range}, '', '', '', 0, {copies}, '{pages_arg}', {page_type})
        $word.Options.PrintReverse = $oldRev
    }}
    @{{ ok = $true; pages = $pages }} | ConvertTo-Json -Compress
}} catch {{
    @{{ ok = $false; error = $_.Exception.Message }} | ConvertTo-Json -Compress
}} finally {{
    if ($word -ne $null -and $oldRev -ne $null) {{ try {{ $word.Options.PrintReverse = $oldRev }} catch {{}} }}
    if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
    if ($word -ne $null) {{ try {{ $word.Quit() }} catch {{}} }}
    {duplex_restore_cmd}
}}
"""
    r = subprocess.run(['powershell', '-NoProfile', '-Command', ps], capture_output=True, text=True, encoding='utf-8', timeout=120)
    out = (r.stdout or '').strip().splitlines()
    if out:
        try:
            return json.loads(out[-1])
        except Exception:
            pass
    return {'ok': False, 'error': (r.stderr or r.stdout or 'Lỗi không gọi được Microsoft Word').strip()}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_cors_headers(self):
        origin = self.headers.get('Origin') or '*'
        self.send_header('Access-Control-Allow-Origin', origin)
        self.send_header('Vary', 'Origin')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, DELETE, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        # Required by Chrome Private Network Access when https://chinh-ly-ho-so.vercel.app connects to http://127.0.0.1:8765
        self.send_header('Access-Control-Allow-Private-Network', 'true')

    def do_OPTIONS(self):
        self.send_response(204)
        self._send_cors_headers()
        self.end_headers()

    def _send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self._send_cors_headers()
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, data, content_type, filename=None):
        self.send_response(200)
        self._send_cors_headers()
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(data)))
        if filename:
            quoted = urllib.parse.quote(filename)
            self.send_header('Content-Disposition', f"attachment; filename*=UTF-8''{quoted}")
        self.end_headers()
        self.wfile.write(data)

    def _read_json(self):
        length = int(self.headers.get('Content-Length', '0'))
        raw = self.rfile.read(length) if length > 0 else b'{}'
        return json.loads(raw.decode('utf-8'))

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ('/', '/index.html'):
            return self._serve_static('index.html')
        if path.startswith('/static/'):
            return self._serve_static(path[len('/static/'):])

        if path == '/api/env':
            return self._send_json({'cloud': False, 'bridge': 'python'})

        if path == '/api/ping':
            return self._send_json({'ok': True, 'bridge': 'python'})

        if path == '/api/settings':
            cfg = load_config()
            key = cfg.get('gemini_api_key', '')
            return self._send_json({'has_key': bool(key), 'masked_key': (key[:6] + '...' + key[-4:]) if len(key) > 12 else ('***' if key else '')})

        if path == '/api/printers':
            return self._send_json(list_windows_printers())

        m_pdf = re.match(r'^/api/preview_pdf/([A-Za-z0-9_\-]+\.pdf)$', path)
        if m_pdf:
            pdf_file = (DATA_DIR / 'print_tmp' / m_pdf.group(1)).resolve()
            if not pdf_file.is_file():
                return self.send_error(404)
            return self._send_bytes(pdf_file.read_bytes(), 'application/pdf')

        if path == '/api/drafts':
            conn = get_db()
            rows = conn.execute('SELECT id, mold, name, updated_at FROM drafts ORDER BY updated_at DESC, id DESC').fetchall()
            conn.close()
            return self._send_json([dict(r) for r in rows])

        m = re.match(r'^/api/drafts/(\d+)$', path)
        if m:
            conn = get_db()
            row = conn.execute('SELECT * FROM drafts WHERE id=?', (int(m.group(1)),)).fetchone()
            conn.close()
            if not row:
                return self.send_error(404)
            d = dict(row)
            d['payload'] = json.loads(d['payload'])
            return self._send_json(d)

        self.send_error(404)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        data = self._read_json()

        # Render exact .docx directly from current sheet data
        renderers = {
            '/api/render/mlvb': (exp.render_mlvb, 'MUC_LUC_VAN_BAN'),
            '/api/render/mlhs': (exp.render_mlhs, 'MUC_LUC_HO_SO'),
            '/api/render/hop': (exp.render_hop, 'HOP_SO'),
            '/api/render/bangke': (exp.render_bangke, 'BANG_KE_DVBQ'),
            '/api/render/bia': (exp.render_bia, 'BIA_MUC_LUC'),
            '/api/render/biahoso': (exp.render_biahoso, 'BIA_HO_SO_4_MAT'),
            '/api/render/dangay': (exp.render_dangay, 'DAN_GAY_HO_SO'),
            '/api/render/nhanhop': (exp.render_nhanhop, 'DAN_NHAN_HOP'),
            '/api/render/nhanhop2': (exp.render_nhanhop2, 'NHAN_CAP_HOP'),
        }
        if path == '/api/render/mlvb_batch':
            tabs = data.get('tabs')
            if not isinstance(tabs, list) or len(tabs) == 0:
                return self._send_json({'ok': False, 'error': 'Danh sách tabs không được rỗng!'}, 400)
            try:
                docx_bytes = exp.render_mlvb_batch(data)
            except ValueError as exc:
                return self._send_json({'ok': False, 'error': str(exc)}, 400)
            raw_fname = str(data.get('filename') or 'MucLucVB_Batch').strip()
            if raw_fname.lower().endswith('.docx'):
                raw_fname = raw_fname[:-5]
            fname = safe_filename(raw_fname) + '.docx'
            return self._send_bytes(
                docx_bytes,
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                fname,
            )

        if path in renderers:
            fn, default_name = renderers[path]
            docx_bytes = fn(data)
            if 'page_numbers' in data:
                docx_bytes = exp.apply_page_number_option_to_docx_bytes(docx_bytes, bool(data.get('page_numbers')))
            if data.get('_embedded_fonts'):
                docx_bytes = exp.embed_custom_fonts_in_docx_bytes(docx_bytes, data.get('_embedded_fonts'))
            fname = safe_filename(data.get('filename') or default_name) + '.docx'
            return self._send_bytes(
                docx_bytes,
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                fname,
            )

        xlsx_renderers = {
            '/api/render_xlsx/mlvb': (xexp.render_xlsx_mlvb, 'MUC_LUC_VAN_BAN'),
            '/api/render_xlsx/mlhs': (xexp.render_xlsx_mlhs, 'MUC_LUC_HO_SO'),
            '/api/render_xlsx/hop': (xexp.render_xlsx_hop, 'HOP_SO'),
            '/api/render_xlsx/bangke': (xexp.render_xlsx_bangke, 'BANG_KE_DVBQ'),
            '/api/render_xlsx/bia': (xexp.render_xlsx_bia, 'BIA_MUC_LUC'),
            '/api/render_xlsx/dangay': (xexp.render_xlsx_dangay, 'DAN_GAY_HO_SO'),
            '/api/render_xlsx/nhanhop': (xexp.render_xlsx_nhanhop, 'DAN_NHAN_HOP'),
            '/api/render_xlsx/nhanhop2': (xexp.render_xlsx_nhanhop2, 'NHAN_CAP_HOP'),
            '/api/render_xlsx/merged_dup': (xexp.render_xlsx_merged_dup, 'TONG_HOP_LOC_TRUNG'),
        }
        if path in xlsx_renderers:
            fn, default_name = xlsx_renderers[path]
            xlsx_bytes = fn(data)
            fname = safe_filename(data.get('filename') or default_name) + '.xlsx'
            return self._send_bytes(
                xlsx_bytes,
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                fname,
            )

        # Unified Print Bridge endpoint (matches static/KET_NOI_MAY_IN_ONLINE.bat)
        if path == '/api/print_docx_raw':
            out_dir = DATA_DIR / 'print_tmp'
            out_dir.mkdir(parents=True, exist_ok=True)
            mode = str(data.get('mode') or data.get('print_mode') or 'single_page').strip()
            step = str(data.get('print_step') or 'all').strip()
            printer = str(data.get('printer') or '').strip()
            copies = data.get('copies', 1)
            page_num = data.get('page_num', 1)
            duplex_mode = str(data.get('duplex_mode') or 'simplex').strip().lower()
            default_rev = (duplex_mode == 'manual_duplex_even') if mode == 'page_range' else False
            reverse_even = bool(data.get('reverse_even', default_rev))

            b64 = data.get('docx_base64')
            if b64:
                try:
                    if ',' in b64:
                        b64 = b64.split(',', 1)[1]
                    raw_bytes = base64.b64decode(b64)
                except Exception:
                    return self._send_json({'ok': False, 'error': 'docx_base64 không hợp lệ!'}, 400)
                doc_id = f'batch_{hashlib.sha256(raw_bytes).hexdigest()[:12]}'
                out_path = out_dir / f'{doc_id}.docx'
                out_path.write_bytes(raw_bytes)
                cleanup_print_tmp(out_dir, keep=30)
            elif data.get('doc_id'):
                try:
                    doc_id = validate_doc_id(data.get('doc_id'))
                except ValueError as exc:
                    return self._send_json({'ok': False, 'error': str(exc)}, 400)
                out_path = out_dir / f'{doc_id}.docx'
                if not out_path.is_file():
                    return self._send_json({'ok': False, 'error': f'Không tìm thấy tài liệu đã lưu ({doc_id})!'}, 404)
            else:
                return self._send_json({'ok': False, 'error': 'Thiếu docx_base64 hoặc doc_id!'}, 400)

            if mode == 'count':
                generate_preview = bool(data.get('generate_preview', True))
                pdf_name = f'{doc_id}.pdf'
                pdf_path = (out_dir / pdf_name) if generate_preview else None
                res = word_print_docx(out_path, mode='count', pdf_out=pdf_path)
                if res.get('ok'):
                    pages = int(res.get('pages', 1))
                    preview_url = f'/api/preview_pdf/{pdf_name}' if (pdf_path and pdf_path.is_file()) else ''
                    return self._send_json({
                        'ok': True,
                        'doc_id': doc_id,
                        'pages': pages,
                        'total_pages': pages,
                        'preview_url': preview_url,
                        'pdf_url': preview_url,
                    })
                return self._send_json(res, status=500)

            if mode == 'page_range':
                try:
                    pages_range = validate_pages_range(data.get('pages_range', ''))
                except ValueError as exc:
                    return self._send_json({'ok': False, 'error': str(exc)}, 400)
                res = word_print_docx(
                    out_path,
                    mode='page_range',
                    printer=printer,
                    copies=copies,
                    reverse_even=reverse_even,
                    pages_range=pages_range,
                    duplex_mode=duplex_mode,
                )
                if res.get('ok'):
                    return self._send_json({
                        'ok': True,
                        'doc_id': doc_id,
                        'printed_range': pages_range,
                        'duplex_mode': duplex_mode,
                        'pages': res.get('pages'),
                    })
                return self._send_json(res, status=500)

            res = word_print_docx(
                out_path,
                mode=mode,
                step=step,
                printer=printer,
                copies=copies,
                reverse_even=reverse_even,
                page_num=page_num,
            )
            if isinstance(res, dict):
                res['doc_id'] = doc_id
            return self._send_json(res, status=200 if res.get('ok') else 500)

        # Print via Word COM with full support for 1-sided, manual 2-sided (Odd/Even), and auto-duplex
        m_print = re.match(r'^/api/print/(\w+)$', path)
        if m_print:
            mold = m_print.group(1)
            key = f'/api/render/{mold}'
            if key not in renderers:
                return self.send_error(404)
            fn, default_name = renderers[key]
            docx_bytes = fn(data)
            if 'page_numbers' in data:
                docx_bytes = exp.apply_page_number_option_to_docx_bytes(docx_bytes, bool(data.get('page_numbers')))
            if data.get('_embedded_fonts'):
                docx_bytes = exp.embed_custom_fonts_in_docx_bytes(docx_bytes, data.get('_embedded_fonts'))
            out_dir = DATA_DIR / 'print_tmp'
            out_dir.mkdir(parents=True, exist_ok=True)
            cleanup_print_tmp(out_dir, keep=15)
            fname = safe_filename(data.get('filename') or default_name) + '.docx'
            out_path = out_dir / fname
            out_path.write_bytes(docx_bytes)

            mode = data.get('print_mode', 'single')       # count | single | manual_duplex | auto_duplex | open
            step = data.get('print_step', 'all')          # all | odd | even
            printer = data.get('printer', '')
            copies = data.get('copies', 1)
            reverse_even = bool(data.get('reverse_even', False))

            if mode == 'count':
                digest = hashlib.sha256(docx_bytes).hexdigest()[:16]
                cached = _PREVIEW_CACHE.get(digest)
                if cached and (out_dir / cached['pdf_name']).is_file():
                    return self._send_json({
                        'ok': True,
                        'pages': cached['pages'],
                        'pdf_url': f"/api/preview_pdf/{cached['pdf_name']}",
                        'cached': True,
                    })
                pdf_name = f'preview_{mold}_{digest}.pdf'
                pdf_path = out_dir / pdf_name
                res = word_print_docx(out_path, mode='count', pdf_out=pdf_path)
                if res.get('ok') and pdf_path.is_file():
                    _PREVIEW_CACHE[digest] = {'pages': res.get('pages', 1), 'pdf_name': pdf_name}
                    res['pdf_url'] = f'/api/preview_pdf/{pdf_name}'
                return self._send_json(res, status=200 if res.get('ok') else 500)

            page_num = data.get('page_num', 1)
            res = word_print_docx(out_path, mode=mode, step=step, printer=printer, copies=copies, reverse_even=reverse_even, page_num=page_num)
            return self._send_json(res, status=200 if res.get('ok') else 500)

        if path == '/api/settings':
            cfg = load_config()
            if 'gemini_api_key' in data:
                cfg['gemini_api_key'] = str(data.get('gemini_api_key') or '').strip()
            save_config(cfg)
            return self._send_json({'ok': True, 'has_key': bool(cfg.get('gemini_api_key'))})

        if path == '/api/backup_xlsx_batch':
            mold_map = {
                'mlvb': xexp.render_xlsx_mlvb,
                'mlhs': xexp.render_xlsx_mlhs,
                'hop': xexp.render_xlsx_hop,
                'bangke': xexp.render_xlsx_bangke,
                'bia': xexp.render_xlsx_bia,
                'dangay': xexp.render_xlsx_dangay,
                'nhanhop': xexp.render_xlsx_nhanhop,
            }
            items = data.get('items') or []
            out_files = []
            for item in items:
                if not isinstance(item, dict):
                    continue
                tab_name = str(item.get('name') or 'Sheet').strip() or 'Sheet'
                mold = str(item.get('mold') or 'mlvb').strip().lower()
                payload = item.get('payload') if isinstance(item.get('payload'), dict) else {}
                fn = mold_map.get(mold, xexp.render_xlsx_mlvb)
                try:
                    xlsx_bytes = fn(payload)
                    out_files.append({
                        'index': item.get('index', 0),
                        'name': tab_name,
                        'b64': base64.b64encode(xlsx_bytes).decode('ascii'),
                    })
                except Exception as exc:
                    out_files.append({
                        'index': item.get('index', 0),
                        'name': tab_name,
                        'error': str(exc),
                    })
            return self._send_json({'ok': True, 'files': out_files})

        if path == '/api/gsheets_proxy':
            gs_url = str(data.get('url') or '').strip()
            body_obj = data.get('body') or {}
            if not gs_url.startswith('https://script.google.com/macros/'):
                return self._send_json({'ok': False, 'error': 'Link Apps Script phải bắt đầu bằng https://script.google.com/macros/...'}, 400)
            try:
                req = urllib.request.Request(
                    gs_url,
                    data=json.dumps(body_obj, ensure_ascii=False).encode('utf-8'),
                    headers={'Content-Type': 'text/plain; charset=utf-8'},
                    method='POST',
                )
                with urllib.request.urlopen(req, timeout=55) as resp:
                    raw = resp.read().decode('utf-8', errors='replace')
                try:
                    parsed = json.loads(raw)
                except Exception:
                    return self._send_json({'ok': False, 'error': 'Apps Script trả về trang HTML thay vì JSON. Hãy kiểm tra quyền truy cập đã chọn "Bất kỳ ai (Anyone)" chưa!'}, 400)
                return self._send_json(parsed, status=200)
            except urllib.error.HTTPError as e:
                if e.code in (401, 403):
                    return self._send_json({'ok': False, 'error': 'Lỗi 401: Apps Script chưa bật quyền "Bất kỳ ai (Anyone)"! Vào Apps Script → Triển khai → Quản lý → Bút ✏️ → đổi sang "Bất kỳ ai".'}, 400)
                if e.code == 404:
                    return self._send_json({'ok': False, 'error': 'Lỗi 404: Link Google Apps Script không tồn tại hoặc đã bị thay đổi/chưa triển khai lại! Hãy vào Apps Script → Triển khai → Quản lý/Triển khai mới (chọn "Bất kỳ ai"), copy lại link /exec mới và dán vào mục Liên kết Sheet.'}, 400)
                return self._send_json({'ok': False, 'error': f'Google Apps Script lỗi HTTP {e.code}'}, 400)
            except Exception as e:
                return self._send_json({'ok': False, 'error': f'Không kết nối được Apps Script: {e}'}, 400)

        if path in ('/api/import_xlsx', '/api/import_file'):
            try:
                b64 = data.get('file_base64', '')
                if ',' in b64:
                    b64 = b64.split(',', 1)[1]
                raw_bytes = base64.b64decode(b64)
                mold = data.get('mold', 'mlvb')
                sheet_idx = int(data.get('sheet_index', 0) or 0)
                filename = data.get('filename', '')
                res = ximp.parse_file_bytes(raw_bytes, filename=filename, mold=mold, sheet_index=sheet_idx)
                return self._send_json(res, status=200 if res.get('ok') else 400)
            except Exception as exc:
                return self._send_json({'ok': False, 'error': f'Không đọc được file Word/Excel: {exc}'}, 400)

        m_ren = re.match(r'^/api/drafts/(\d+)/rename$', path)
        if m_ren:
            did = int(m_ren.group(1))
            new_name = str(data.get('name') or '').strip()
            if not new_name:
                return self._send_json({'ok': False, 'error': 'Tên không được để trống'}, 400)
            conn = get_db()
            dup = conn.execute(
                'SELECT id FROM drafts WHERE lower(trim(name))=lower(trim(?)) AND id!=?',
                (new_name, did),
            ).fetchone()
            if dup:
                conn.close()
                return self._send_json({'ok': False, 'error': f'Tên "{new_name}" đã tồn tại!'}, 409)
            conn.execute(
                'UPDATE drafts SET name=?, updated_at=CURRENT_TIMESTAMP WHERE id=?',
                (new_name, did),
            )
            conn.commit()
            conn.close()
            return self._send_json({'ok': True, 'id': did, 'name': new_name})

        if path == '/api/drafts':
            conn = get_db()
            draft_id = data.get('id')
            mold = data.get('mold', 'mlvb')
            name = (data.get('name') or 'Chưa đặt tên').strip()
            payload = json.dumps(data.get('payload', {}), ensure_ascii=False)
            if draft_id:
                dup = conn.execute(
                    'SELECT id FROM drafts WHERE lower(trim(name))=lower(trim(?)) AND id!=?',
                    (name, int(draft_id)),
                ).fetchone()
                if dup:
                    conn.close()
                    return self._send_json({'ok': False, 'error': f'Tên "{name}" đã tồn tại!'}, 409)
                conn.execute(
                    'UPDATE drafts SET mold=?, name=?, payload=?, updated_at=CURRENT_TIMESTAMP WHERE id=?',
                    (mold, name, payload, int(draft_id)),
                )
                conn.commit()
                conn.close()
                return self._send_json({'id': int(draft_id)})
            dup = conn.execute(
                'SELECT id FROM drafts WHERE lower(trim(name))=lower(trim(?))',
                (name,),
            ).fetchone()
            if dup:
                conn.close()
                return self._send_json({'ok': False, 'error': f'Tên "{name}" đã tồn tại! Hãy đổi tên khác hoặc chọn Lưu đè.'}, 409)
            cur = conn.execute(
                'INSERT INTO drafts (mold, name, payload) VALUES (?,?,?)',
                (mold, name, payload),
            )
            conn.commit()
            new_id = cur.lastrowid
            conn.close()
            return self._send_json({'id': new_id}, 201)

        self.send_error(404)

    def do_DELETE(self):
        path = urllib.parse.urlparse(self.path).path
        m = re.match(r'^/api/drafts/(\d+)$', path)
        if m:
            conn = get_db()
            conn.execute('DELETE FROM drafts WHERE id=?', (int(m.group(1)),))
            conn.commit()
            conn.close()
            return self._send_json({'ok': True})
        self.send_error(404)

    def _serve_static(self, rel_path):
        full = (STATIC_DIR / rel_path).resolve()
        if not str(full).startswith(str(STATIC_DIR.resolve())) or not full.is_file():
            return self.send_error(404)
        ctype, _ = mimetypes.guess_type(str(full))
        self._send_bytes(full.read_bytes(), ctype or 'application/octet-stream')


def main():
    init_db()
    port = int(os.environ.get('PORT', '8765'))
    server = ThreadingHTTPServer(('127.0.0.1', port), Handler)
    url = f'http://127.0.0.1:{port}'
    print('========================================================')
    print(f'  KHUON NHAP LIEU HO SO dang chay tai: {url}')
    print('  Giu cua so nay mo khi lam viec. Bam Ctrl+C de tat.')
    print('========================================================')
    if os.environ.get('NO_BROWSER') != '1':
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\nDa tat tool.')


if __name__ == '__main__':
    main()
