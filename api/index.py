"""
Vercel Serverless Function entrypoint for ToolChinhLyHoSo.
Serves /api/env, /api/render/* (Word .docx), /api/render_xlsx/* (Excel .xlsx), /api/import_xlsx, and /api/gsheets_proxy.
100% Python Standard Library — zero pip dependencies.
"""
import base64
import json
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from http.server import BaseHTTPRequestHandler
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import docx_exporter as exp
import xlsx_exporter as xexp
import xlsx_importer as ximp
from app import safe_filename


class handler(BaseHTTPRequestHandler):
    def _send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, data, content_type, filename=None):
        self.send_response(200)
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
        if path == '/api/env':
            return self._send_json({'cloud': True})
        if path == '/api/settings':
            return self._send_json({'has_key': False, 'masked_key': '', 'cloud': True})
        if path == '/api/printers':
            return self._send_json({'default': '', 'printers': [], 'cloud': True})
        if path == '/api/drafts':
            return self._send_json([])
        self.send_error(404)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        data = self._read_json()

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
                    headers={
                        'Content-Type': 'text/plain; charset=utf-8',
                        'User-Agent': 'ToolChinhLyHoSo-Proxy/1.0',
                    },
                    method='POST',
                )
                with urllib.request.urlopen(req, timeout=55) as resp:
                    raw = resp.read().decode('utf-8', errors='replace')
                try:
                    parsed = json.loads(raw)
                except Exception:
                    return self._send_json({'ok': False, 'error': 'Apps Script trả về trang HTML thay vì JSON. Hãy kiểm tra quyền truy cập đã chọn "Bất kỳ ai (Anyone)" chưa!'}, 502)
                return self._send_json(parsed, status=200)
            except urllib.error.HTTPError as e:
                if e.code in (401, 403):
                    return self._send_json({'ok': False, 'error': 'Lỗi 401: Apps Script chưa bật quyền "Bất kỳ ai (Anyone)"! Vào Apps Script → Triển khai → Quản lý → Bút ✏️ → đổi sang "Bất kỳ ai".'}, 400)
                if e.code == 404:
                    return self._send_json({'ok': False, 'error': 'Lỗi 404: Link Google Apps Script không tồn tại hoặc đã bị thay đổi/chưa triển khai lại! Hãy vào Apps Script → Triển khai → Quản lý/Triển khai mới (chọn "Bất kỳ ai"), copy lại link /exec mới và dán vào mục Liên kết Sheet.'}, 400)
                return self._send_json({'ok': False, 'error': f'Google Apps Script lỗi HTTP {e.code}'}, 502)
            except Exception as e:
                msg = str(e)
                is_timeout = ('timed out' in msg.lower()) or ('timeout' in msg.lower())
                if is_timeout:
                    return self._send_json({'ok': False, 'error': 'Google Sheets phản hồi chậm (quá 55 giây do file có nhiều Tab) — hệ thống đang tự thử lại!'}, 504)
                return self._send_json({'ok': False, 'error': f'Không kết nối được Apps Script: {msg}'}, 502)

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

        self.send_error(404)
