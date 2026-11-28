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


def call_gemini_ocr(image_b64, mime_type, api_key, default_tac_gia=''):
    """Call Gemini Flash Vision REST API (pure stdlib urllib) to extract archival document metadata."""
    if not api_key:
        return {'ok': False, 'error': 'Chưa nhập Gemini API Key!'}

    prompt = (
        'Bạn là chuyên viên chỉnh lý hồ sơ lưu trữ cơ quan Đảng Việt Nam. '
        'Hãy đọc ảnh chụp văn bản hành chính Việt Nam này và trích xuất CHÍNH XÁC các trường sau dưới dạng JSON:\n'
        '{\n'
        '  "so_ky_hieu": "Số và ký hiệu văn bản, vd: 05-QĐ/ĐU hoặc 12-CV/ĐUK (nếu số từ 1-9 thêm số 0 phía trước thành 01..09)",\n'
        '  "ngay_thang": "Ngày tháng văn bản định dạng dd/mm/yyyy, vd: 04/03/2025",\n'
        '  "trich_yeu": "Trích yếu nội dung văn bản đầy đủ, ghép tên loại văn bản + nội dung (vd: Quyết định về việc thành lập...)",\n'
        '  "tac_gia": "Tên viết tắt cơ quan ban hành (nếu không rõ dùng: ' + (default_tac_gia or 'ĐUCCQ ĐẢNG') + ')",\n'
        '  "ban_chinh_sao": "BC nếu có dấu đỏ tươi bản chính, BS nếu là bản sao hoặc photo đen trắng",\n'
        '  "ghi_chu": "Để trống, trừ khi có dấu Mật/Tối mật thì ghi Mật"\n'
        '}\n'
        'Chỉ trả về JSON hợp lệ, không giải thích thêm.'
    )

    body = {
        'contents': [{
            'parts': [
                {'text': prompt},
                {'inline_data': {'mime_type': mime_type or 'image/jpeg', 'data': image_b64}},
            ]
        }],
        'generationConfig': {
            'temperature': 0.1,
            'responseMimeType': 'application/json',
        },
    }
    raw_body = json.dumps(body).encode('utf-8')
    last_err = 'Không gọi được Gemini API'

    for model in ('gemini-2.5-flash', 'gemini-2.0-flash'):
        url = f'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={urllib.parse.quote(api_key)}'
        req = urllib.request.Request(url, data=raw_body, headers={'Content-Type': 'application/json'}, method='POST')
        try:
            with urllib.request.urlopen(req, timeout=35) as resp:
                res_obj = json.loads(resp.read().decode('utf-8'))
            text = res_obj['candidates'][0]['content']['parts'][0]['text'].strip()
            # Strip markdown code fences if any
            text = re.sub(r'^```(?:json)?\s*|\s*```$', '', text, flags=re.S).strip()
            parsed = json.loads(text)
            return {'ok': True, 'data': parsed, 'model': model}
        except urllib.error.HTTPError as e:
            err_body = ''
            try:
                err_body = e.read().decode('utf-8', errors='ignore')
                err_json = json.loads(err_body)
                last_err = err_json.get('error', {}).get('message') or f'HTTP {e.code}'
            except Exception:
                last_err = f'HTTP {e.code}: {err_body[:150]}'
            if e.code in (400, 401, 403):
                break  # Invalid API key or bad request — don't retry another model
        except Exception as e:
            last_err = str(e)

    return {'ok': False, 'error': last_err}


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


def list_windows_printers():
    """Return list of all installed Windows printers (USB, LPT, LAN, Wi-Fi), driver/port details, and default printer."""
    ps = (
        '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; '
        '$plist = @(Get-CimInstance Win32_Printer | Sort-Object -Property @{Expression={$_.Default}; Descending=$true}, @{Expression={$_.PortName -match "USB|LPT"}; Descending=$true}, Name); '
        '$def = ($plist | Where-Object {$_.Default} | Select-Object -First 1 -ExpandProperty Name); '
        '$all = @($plist | Select-Object -ExpandProperty Name); '
        '$details = @($plist | ForEach-Object { @{ name=$_.Name; port=$_.PortName; driver=$_.DriverName; is_default=[bool]$_.Default; offline=[bool]$_.WorkOffline } }); '
        '@{ default = $def; printers = $all; details = $details } | ConvertTo-Json -Compress -Depth 3'
    )
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-Command', ps], capture_output=True, text=True, encoding='utf-8', timeout=10)
        if r.returncode == 0 and r.stdout.strip():
            obj = json.loads(r.stdout.strip())
            printers = obj.get('printers') or []
            if isinstance(printers, str):
                printers = [printers]
            details = obj.get('details') or []
            if isinstance(details, dict):
                details = [details]
            return {'default': obj.get('default') or '', 'printers': printers, 'details': details}
    except Exception:
        pass
    return {'default': '', 'printers': [], 'details': []}


def word_print_docx(docx_path, mode='single_page', step='all', printer='', copies=1, reverse_even=False, pdf_out=None, page_num=1):
    """
    Use Microsoft Word COM via PowerShell:
      - mode='count': return exact page count (+ export PDF preview if pdf_out provided)
      - mode='single_page': print ONLY 1 specific page (page_num)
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

    if mode == 'single_page':
        wd_range = 4
        pages_arg = str(page_num)
    elif mode == 'manual_duplex':
        page_type = 1 if step == 'odd' else 2

    rev_flag = '$true' if (mode == 'manual_duplex' and step == 'even' and reverse_even) else '$false'
    duplex_cmd = ''
    if printer and mode == 'auto_duplex':
        duplex_cmd = f"try {{ Set-PrintConfiguration -PrinterName '{pr_escaped}' -DuplexingMode TwoSidedLongEdge -ErrorAction SilentlyContinue }} catch {{}}"
    elif printer and mode in ('single_page', 'manual_duplex'):
        duplex_cmd = f"try {{ Set-PrintConfiguration -PrinterName '{pr_escaped}' -DuplexingMode OneSided -ErrorAction SilentlyContinue }} catch {{}}"

    export_pdf_cmd = ''
    if pdf_escaped:
        export_pdf_cmd = f"$doc.ExportAsFixedFormat('{pdf_escaped}', 17)"

    ps = f"""
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$word = $null
$doc = $null
try {{
    {duplex_cmd}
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
        if ({wd_range} -eq 4 -and {page_num} -gt $pages) {{
            @{{ ok = $false; pages = $pages; error = 'Trang {page_num} vượt quá tổng số trang (' + $pages + ')!' }} | ConvertTo-Json -Compress
            exit 0
        }}
        $oldRev = $word.Options.PrintReverse
        $word.Options.PrintReverse = {rev_flag}
        $doc.PrintOut($false, $false, {wd_range}, '', '', '', 0, {copies}, '{pages_arg}', {page_type})
        $word.Options.PrintReverse = $oldRev
    }}
    @{{ ok = $true; pages = $pages }} | ConvertTo-Json -Compress
}} catch {{
    @{{ ok = $false; error = $_.Exception.Message }} | ConvertTo-Json -Compress
}} finally {{
    if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
    if ($word -ne $null) {{ try {{ $word.Quit() }} catch {{}} }}
}}
"""
    r = subprocess.run(['powershell', '-NoProfile', '-Command', ps], capture_output=True, text=True, encoding='utf-8', timeout=45)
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
            return self._send_json({'cloud': False})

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
            '/api/render/hop': (exp.render_hop, 'HOP_SO'),
            '/api/render/bangke': (exp.render_bangke, 'BANG_KE_DVBQ'),
            '/api/render/bia': (exp.render_bia, 'BIA_MUC_LUC'),
            '/api/render/biahoso': (exp.render_biahoso, 'BIA_HO_SO_4_MAT'),
            '/api/render/dangay': (exp.render_dangay, 'DAN_GAY_HO_SO'),
            '/api/render/nhanhop': (exp.render_nhanhop, 'DAN_NHAN_HOP'),
        }
        if path in renderers:
            fn, default_name = renderers[path]
            docx_bytes = fn(data)
            fname = safe_filename(data.get('filename') or default_name) + '.docx'
            return self._send_bytes(
                docx_bytes,
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                fname,
            )

        xlsx_renderers = {
            '/api/render_xlsx/mlvb': (xexp.render_xlsx_mlvb, 'MUC_LUC_VAN_BAN'),
            '/api/render_xlsx/hop': (xexp.render_xlsx_hop, 'HOP_SO'),
            '/api/render_xlsx/bangke': (xexp.render_xlsx_bangke, 'BANG_KE_DVBQ'),
            '/api/render_xlsx/bia': (xexp.render_xlsx_bia, 'BIA_MUC_LUC'),
            '/api/render_xlsx/dangay': (xexp.render_xlsx_dangay, 'DAN_GAY_HO_SO'),
            '/api/render_xlsx/nhanhop': (xexp.render_xlsx_nhanhop, 'DAN_NHAN_HOP'),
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

        # Print via Word COM with full support for 1-sided, manual 2-sided (Odd/Even), and auto-duplex
        m_print = re.match(r'^/api/print/(\w+)$', path)
        if m_print:
            mold = m_print.group(1)
            key = f'/api/render/{mold}'
            if key not in renderers:
                return self.send_error(404)
            fn, default_name = renderers[key]
            docx_bytes = fn(data)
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
                with urllib.request.urlopen(req, timeout=25) as resp:
                    raw = resp.read().decode('utf-8', errors='replace')
                try:
                    parsed = json.loads(raw)
                except Exception:
                    return self._send_json({'ok': False, 'error': 'Apps Script trả về trang HTML thay vì JSON. Hãy kiểm tra quyền truy cập đã chọn "Bất kỳ ai (Anyone)" chưa!'}, 400)
                return self._send_json(parsed, status=200)
            except urllib.error.HTTPError as e:
                if e.code in (401, 403):
                    return self._send_json({'ok': False, 'error': 'Lỗi 401: Apps Script chưa bật quyền "Bất kỳ ai (Anyone)"! Vào Apps Script → Triển khai → Quản lý → Bút ✏️ → đổi sang "Bất kỳ ai".'}, 400)
                return self._send_json({'ok': False, 'error': f'Google Apps Script lỗi HTTP {e.code}'}, 400)
            except Exception as e:
                return self._send_json({'ok': False, 'error': f'Không kết nối được Apps Script: {e}'}, 400)

        if path == '/api/import_xlsx':
            try:
                b64 = data.get('file_base64', '')
                if ',' in b64:
                    b64 = b64.split(',', 1)[1]
                raw_bytes = base64.b64decode(b64)
                mold = data.get('mold', 'mlvb')
                sheet_idx = int(data.get('sheet_index', 0) or 0)
                res = ximp.parse_xlsx_bytes(raw_bytes, mold=mold, sheet_index=sheet_idx)
                return self._send_json(res, status=200 if res.get('ok') else 400)
            except Exception as exc:
                return self._send_json({'ok': False, 'error': f'Không đọc được file Excel (.xlsx): {exc}'}, 400)

        if path == '/api/ocr_image':
            cfg = load_config()
            api_key = str(data.get('api_key') or cfg.get('gemini_api_key') or '').strip()
            img_b64 = data.get('image_base64', '')
            if ',' in img_b64:
                img_b64 = img_b64.split(',', 1)[1]
            mime = data.get('mime_type', 'image/jpeg')
            def_tg = data.get('default_tac_gia', '')
            res = call_gemini_ocr(img_b64, mime, api_key, def_tg)
            return self._send_json(res, status=200 if res.get('ok') else 400)

        m_ren = re.match(r'^/api/drafts/(\d+)/rename$', path)
        if m_ren:
            new_name = str(data.get('name') or '').strip()
            if not new_name:
                return self._send_json({'ok': False, 'error': 'Tên không được để trống'}, 400)
            conn = get_db()
            conn.execute(
                'UPDATE drafts SET name=?, updated_at=CURRENT_TIMESTAMP WHERE id=?',
                (new_name, int(m_ren.group(1))),
            )
            conn.commit()
            conn.close()
            return self._send_json({'ok': True, 'id': int(m_ren.group(1)), 'name': new_name})

        if path == '/api/drafts':
            conn = get_db()
            draft_id = data.get('id')
            mold = data.get('mold', 'mlvb')
            name = (data.get('name') or 'Chưa đặt tên').strip()
            payload = json.dumps(data.get('payload', {}), ensure_ascii=False)
            if draft_id:
                conn.execute(
                    'UPDATE drafts SET mold=?, name=?, payload=?, updated_at=CURRENT_TIMESTAMP WHERE id=?',
                    (mold, name, payload, int(draft_id)),
                )
                conn.commit()
                conn.close()
                return self._send_json({'id': int(draft_id)})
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
