/**
 * ============================================================================
 * GOOGLE APPS SCRIPT BRIDGE v3.19 — TOOL CHỈNH LÝ HỒ SƠ (ZERO-SPREADSHEETAPP SIÊU TỐC 375+ TAB)
 * ============================================================================
 * CẢI TIẾN BẢN v3.19:
 * - Tách biệt hoàn toàn từng Nhiệm kỳ trên tab `TONG_KET_HOP` (chuẩn hóa Unicode NFC/dấu gạch ngang, tuyệt đối không ghi đè lẫn nhau khi thêm nhiệm kỳ mới như 2020-2025 + 2015-2020).
 * - Mỗi Nhiệm kỳ hiển thị thành 1 khối độc lập (màu nhận diện riêng, dòng tiêu đề cột riêng, tách Mục La Mã I/II/III + Tổng mục, dòng TỔNG CỘNG riêng, và 2 dòng trắng ngăn cách rõ ràng).
 * - Bổ sung dòng `★ TỔNG CỘNG MỌI THỨ` dùng công thức `=SUM(...)` sống ở cả bảng Tổng quan, 4 thẻ KPI đầu trang và dòng chốt cuối bảng chi tiết.
 * - Thêm action `delete_box_summary_term` để xóa sạch đúng 1 nhiệm kỳ mà không đụng chạm các nhiệm kỳ khác.
 * CẢI TIẾN BẢN v3.18:
 * - Nâng cấp toàn diện tab `TONG_KET_HOP` thành bảng điều khiển trực quan giống giao diện Web App:
 *   4 thẻ KPI (Tổng số hộp, Tổng hồ sơ, Tổng số trang nổi bật, Tổng tài liệu) + bảng Tổng quan theo Nhiệm kỳ & phân bổ Mục La Mã (I, II, III)
 *   + bảng chi tiết gom theo từng Nhiệm kỳ -> từng Mục La Mã (I, II, III) kèm dòng `Tổng mục I/II/III` và `TỔNG CỘNG` dùng công thức `=SUM(...)` sống.
 * - Tương thích ngược 100% khi đọc lại dữ liệu cũ hoặc mới trong `handleGetBoxSummary` / `handleUpsertBoxSummary`.
 * CẢI TIẾN BẢN v3.17:
 * - Giữ nguyên tên Tab gốc (không `.trim()` làm mất dấu cách thừa đầu/cuối khiến `batchGet` báo `Unable to parse range`).
 * - `fetchRangesBatchSafe`: khi 1 Tab lỗi `batchGet` (ví dụ tên có dấu phẩy `,`), tự thử lại bằng `Sheets.Spreadsheets.Values.get` (0 SpreadsheetApp).
 * - `handleGetTabsSummaryBatch`: nhận kèm `sheet_ids` và tự fallback sang `SpreadsheetApp` + `findSheetSmart(ss, name, sheet_id)` + `readSheetMatrixBounded`
 *   chỉ cho đúng các Tab bị Google Sheets API từ chối (tên có dấu phẩy/dấu cách ẩn/Unicode NFD/đổi tên/ít hơn 12 cột), đảm bảo 0 Tab rớt oan!
 * - Sửa lỗi gõ thường `Sheets.Spreadsheets.values.batchGet` trong `handleCloneAllToMaster` sang `fetchRangesBatchSafe`.
 * CẢI TIẾN BẢN v3.14–v3.16:
 * - Đường chạy nhanh KHÔNG GỌI `SpreadsheetApp` (0 RPC nặng) cho `list_sheets`, `ping`, `get_tab_summary`, `get_tabs_summary_batch` (tối đa 40 Tab/lượt)
 *   khi bật dịch vụ `Google Sheets API`: lưu sẵn `CACHED_SS_ID`/`CACHED_SS_TZ` trong `ScriptProperties`, dùng `ScriptCache.getAll/putAll` (1 RPC),
 *   và `fetchRangesBatchSafe` tự chia đôi nhị phân khi có 1 Tab bị đổi tên để không bao giờ rớt cả lô!
 * - Fallback không cần bật API cũng được bọc phạm vi an toàn (`<= 2000` dòng × `<= 15` cột) và chỉ gọi `SpreadsheetApp` đúng 1 lần/lô.
 * - Trả về `gas_version`, `sheets_api_enabled`, `used_sheets_api`, `spreadsheet_id` để web hiển thị trạng thái chính xác.
 * - Kế thừa trọn vẹn v3.13 (`readSheetData` 1 RPC + `mlhs` 8 cột), v3.12 (tự đọc tiêu đề Sheet), v3.11 (lọc trùng thông minh), v3.10 (gộp 200+ Tab siêu tốc), v3.9 (Backup ZIP), v3.8 (bảng đẹp + ẩn cột hệ thống).
 */

var GAS_VERSION = '3.19';

// Ngưỡng giống nhau của Trích yếu để báo trùng (0.9 = > 90%; có thể chỉnh thành 0.5 nếu muốn > 50%)
var DUP_SIMILARITY_THRESHOLD = 0.9;
var DUP_BG_COLOR = '#fecaca';
var DUP_FG_COLOR = '#991b1b';

var MOLD_SCHEMAS = {
  mlvb: {
    headers: ['STT', 'Số, ký hiệu', 'Ngày tháng', 'Tên loại và trích yếu', 'Tác giả', 'Bản gốc/Bản chính', 'Bản sao', 'Độ mật', 'Trang số', 'Ghi chú'],
    keys: ['_stt', 'so_ky_hieu', 'ngay_thang', 'trich_yeu', 'tac_gia', 'ban_goc_chinh', 'ban_sao', 'do_mat', 'so_trang', 'ghi_chu']
  },
  mlhs: {
    headers: ['Hộp', 'Số hồ sơ', 'Nhiệm kỳ và tiêu đề hồ sơ', 'Thời gian bắt đầu và kết thúc', 'Số trang', 'Số tài liệu', 'Thời hạn bảo quản', 'Ghi chú'],
    keys: ['hop', 'so_hoso', 'tieu_de', 'thoi_gian', 'so_trang', 'so_tailieu', 'thoi_han', 'ghi_chu']
  },
  hop: {
    headers: ['STT', 'Nội dung hồ sơ', 'Hồ sơ (ĐVBQ)'],
    keys: ['_stt', 'noi_dung', 'so_dvbq']
  },
  bangke: {
    headers: ['Loại dòng', 'Số ĐVBQ', 'Tên đơn vị bảo quản / Mục', 'Ngày bắt đầu và kết thúc', 'Số tờ', 'Thời hạn BQ', 'Số hộp', 'Ghi chú'],
    keys: ['_row_type', 'so_dvbq', 'ten_dvbq', 'ngay', 'so_to', 'thoi_han', 'so_hop', 'ghi_chu']
  },
  bia: {
    headers: ['Trường', 'Giá trị'],
    keys: ['field', 'value']
  },
  dangay: {
    headers: ['STT', 'Dòng 1', 'Dòng 2', 'Dòng 3', 'Dòng 4', 'Dòng 5'],
    keys: ['_stt', 'l1', 'l2', 'l3', 'l4', 'l5']
  },
  nhanhop: {
    headers: ['STT', 'Dòng 1', 'Dòng 2', 'Dòng 3', 'Dòng 4'],
    keys: ['_stt', 'l1', 'l2', 'l3', 'l4']
  }
};

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function nowStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
}

function genId() {
  return 'r_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
}

function parseLeadingInt(val) {
  var m = String(val || '').trim().match(/^\d+/);
  return m ? parseInt(m[0], 10) : 0;
}

function normVN(s) {
  return String(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function normCode(s) {
  return String(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, '')
    .trim();
}

function charBigramDice(na, nb) {
  if (na.length < 2 || nb.length < 2) return na === nb ? 1 : 0;
  var bgA = {};
  for (var i = 0; i < na.length - 1; i++) {
    var g = na.slice(i, i + 2);
    bgA[g] = (bgA[g] || 0) + 1;
  }
  var hits = 0;
  for (var j = 0; j < nb.length - 1; j++) {
    var g2 = nb.slice(j, j + 2);
    if (bgA[g2] > 0) { hits++; bgA[g2]--; }
  }
  return (2 * hits) / ((na.length - 1) + (nb.length - 1));
}

function extractDistinctMarkers(s) {
  var raw = String(s || '').trim();
  if (!raw) return null;
  var markers = {};
  // Phân biệt số thứ tự/phần ở cuối ngoặc đơn: "... (1)", "...(2)", "... (phần 1)", "... (tập 2)", "... (đợt 3)"
  var mParen = raw.match(/\(\s*(?:(?:phan|phần|tap|tập|dot|đợt|lan|lần|quyen|quyển|ban|bản|to|tờ|so|số|bo|bộ|muc|mục)\s*)?(\d+|[ivx]+)\s*\)\s*$/i);
  if (mParen) markers.paren = mParen[1].replace(/^0+(?=\d)/, '').toLowerCase();

  // Phân biệt phần/tập/đợt/lần/quyển/quý/tháng/năm khác số trong tiêu đề
  var nv = normVN(raw);
  var mParts = nv.match(/\b(phan|tap|dot|lan|quyen|quy|thang|nam)\s+(\d+|[ivx]+)\b/g);
  if (mParts) {
    markers.parts = mParts.map(function(x) { return x.replace(/\b0+(?=\d)/g, ''); }).join('|');
  }
  return (markers.paren || markers.parts) ? markers : null;
}

function hasConflictingPartTag(a, b) {
  var ma = extractDistinctMarkers(a);
  var mb = extractDistinctMarkers(b);
  if (!ma || !mb) return false;
  if (ma.paren && mb.paren && ma.paren !== mb.paren) return true;
  if (ma.parts && mb.parts && ma.parts !== mb.parts) return true;
  return false;
}

function titleSimilarity(a, b) {
  if (hasConflictingPartTag(a, b)) return 0;
  var na = normVN(a);
  var nb = normVN(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1;

  // Cắt nhanh nếu chênh lệch độ dài quá lớn (> 45%)
  var lenDiff = Math.abs(na.length - nb.length) / Math.max(na.length, nb.length);
  if (lenDiff > 0.45 && DUP_SIMILARITY_THRESHOLD >= 0.85) return 0;

  var wa = na.split(' ').filter(Boolean);
  var wb = nb.split(' ').filter(Boolean);
  if (!wa.length || !wb.length) return 0;

  var mapA = {};
  for (var i = 0; i < wa.length; i++) mapA[wa[i]] = (mapA[wa[i]] || 0) + 1;
  var overlap = 0;
  for (var j = 0; j < wb.length; j++) {
    if (mapA[wb[j]] > 0) {
      overlap++;
      mapA[wb[j]]--;
    }
  }
  var wordDice = (2 * overlap) / (wa.length + wb.length);
  var minLen = Math.min(wa.length, wb.length);
  var contain = minLen >= 3 ? (overlap / minLen) : 0;
  var bigram = charBigramDice(na, nb);
  return Math.max(wordDice, contain * 0.85, bigram);
}

function mapHeaderToKey(headerText, mold) {
  var h = normVN(headerText);
  if (!h) return null;
  if (h === 'row id' || h === '_row_id' || h === 'row_id') return '_row_id';
  if (h === 'updated by' || h === '_updated_by') return '_updated_by';
  if (h === 'updated at' || h === '_updated_at') return '_updated_at';
  if (h === 'stt' || h === 'so tt' || h === 'tt' || h.indexOf('thu tu') >= 0) return '_stt';

  if (mold === 'mlvb') {
    if (h.indexOf('ky hieu') >= 0 || h.indexOf('so hieu') >= 0 || h === 'so') return 'so_ky_hieu';
    if (h.indexOf('ngay') >= 0 || h.indexOf('thang') >= 0) return 'ngay_thang';
    if (h.indexOf('trich yeu') >= 0 || h.indexOf('noi dung') >= 0 || h.indexOf('ten loai') >= 0) return 'trich_yeu';
    if (h.indexOf('tac gia') >= 0 || h.indexOf('co quan') >= 0) return 'tac_gia';
    if (h.indexOf('tong so trang') >= 0 || h.indexOf('tong trang') >= 0) return 'tong_trang';
    if (h.indexOf('so trang') >= 0 || h.indexOf('trang so') >= 0 || h === 'trang') return 'so_trang';
    if (h.indexOf('ban goc') >= 0 || (h.indexOf('ban chinh') >= 0 && h.indexOf('ban sao') < 0)) return 'ban_goc_chinh';
    if (h === 'ban sao' || (h.indexOf('ban sao') >= 0 && h.indexOf('ban chinh') < 0)) return 'ban_sao';
    if (h.indexOf('do mat') >= 0 || h === 'mat') return 'do_mat';
    if (h.indexOf('ban chinh') >= 0 || h.indexOf('ban sao') >= 0 || h === 'bc bs') return 'ban_chinh_sao';
    if (h.indexOf('ghi chu') >= 0) return 'ghi_chu';
    if (h.indexOf('so ban') >= 0 || h === 'ban') return 'so_ban';
  } else if (mold === 'mlhs') {
    if (h === 'hop' || h === 'so hop' || h === 'hop so') return 'hop';
    if (h.indexOf('so ho so') >= 0 || h === 'ho so') return 'so_hoso';
    if (h.indexOf('tieu de') >= 0 || h.indexOf('nhiem ky') >= 0 || h.indexOf('noi dung') >= 0) return 'tieu_de';
    if (h.indexOf('thoi gian') >= 0 || h.indexOf('bat dau') >= 0 || h.indexOf('ngay') >= 0) return 'thoi_gian';
    if (h.indexOf('so trang') >= 0 || h === 'trang') return 'so_trang';
    if (h.indexOf('so tai lieu') >= 0 || h.indexOf('tai lieu') >= 0) return 'so_tailieu';
    if (h.indexOf('thoi han') >= 0 || h === 'thbq' || h.indexOf('bao quan') >= 0) return 'thoi_han';
    if (h.indexOf('ghi chu') >= 0) return 'ghi_chu';
  } else if (mold === 'hop') {
    if (h.indexOf('noi dung') >= 0) return 'noi_dung';
    if (h.indexOf('ho so') >= 0 || h.indexOf('dvbq') >= 0) return 'so_dvbq';
  } else if (mold === 'bangke') {
    if (h.indexOf('loai dong') >= 0) return '_row_type';
    if (h.indexOf('so dvbq') >= 0) return 'so_dvbq';
    if (h.indexOf('ten don vi') >= 0 || h.indexOf('ten dvbq') >= 0) return 'ten_dvbq';
    if (h.indexOf('ngay') >= 0 || h.indexOf('thoi gian') >= 0) return 'ngay';
    if (h.indexOf('so to') >= 0) return 'so_to';
    if (h.indexOf('thoi han') >= 0) return 'thoi_han';
    if (h.indexOf('so hop') >= 0) return 'so_hop';
    if (h.indexOf('ghi chu') >= 0) return 'ghi_chu';
  } else if (mold === 'bia') {
    if (h === 'truong' || h === 'field') return 'field';
    if (h === 'gia tri' || h === 'value') return 'value';
  } else if (mold === 'dangay' || mold === 'nhanhop') {
    if (h === 'dong 1' || h === 'l1') return 'l1';
    if (h === 'dong 2' || h === 'l2') return 'l2';
    if (h === 'dong 3' || h === 'l3') return 'l3';
    if (h === 'dong 4' || h === 'l4') return 'l4';
    if (mold === 'dangay' && (h === 'dong 5' || h === 'l5')) return 'l5';
  }
  return null;
}

function getSheetMetaStore() {
  return PropertiesService.getDocumentProperties();
}

function loadSheetMeta(sh) {
  try {
    var store = getSheetMetaStore();
    var raw = store.getProperty('META_ID_' + sh.getSheetId()) || store.getProperty('META_' + sh.getName());
    return raw ? JSON.parse(raw) : {};
  } catch (_) {
    return {};
  }
}

function saveSheetMeta(sh, metaObj) {
  try {
    getSheetMetaStore().setProperty('META_ID_' + sh.getSheetId(), JSON.stringify(metaObj || {}));
  } catch (err) {
    Logger.log('saveSheetMeta error: ' + err);
  }
}

/**
 * Đọc gộp tối đa 15 dòng đầu trong ĐÚNG 1 LẦN GỌI API để dò dòng header.
 * Chỉ tính điểm cho các cột nội dung (không tính _row_id/_updated_by/_updated_at/_stt).
 */
function detectHeaderRow(sh, mold) {
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow === 0 || lastCol === 0) {
    return { headerRow: 2, colMap: null };
  }

  var maxScan = Math.min(10, lastRow);
  var maxCol = Math.min(sh.getMaxColumns(), Math.max(lastCol, 1));
  var grid = sh.getRange(1, 1, maxScan, maxCol).getValues();

  var bestRow = 2;
  var bestHits = 0;
  var bestMap = {};

  for (var r = 0; r < grid.length; r++) {
    var vals = grid[r];
    var map = {};
    var contentHits = 0;
    for (var c = 0; c < vals.length; c++) {
      var k = mapHeaderToKey(vals[c], mold);
      if (k && map[k] === undefined) {
        map[k] = c;
        if (k.indexOf('_') !== 0) contentHits++;
      }
    }
    if (contentHits > bestHits) {
      bestHits = contentHits;
      bestRow = r + 1;
      bestMap = map;
    }
  }
  return { headerRow: bestHits >= 2 ? bestRow : 2, colMap: bestHits >= 2 ? bestMap : null };
}

function doGet(e) {
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    var action = p.action || 'ping';
    if (action === 'ping' || action === 'list_sheets') return jsonOut(handleListSheets({ refresh: p.refresh === '1', spreadsheet_id: p.spreadsheet_id }));
    if (action === 'load_sheet') return jsonOut(handleLoadSheet(p.sheet || '', p.with_dup === '1'));
    if (action === 'get_tab_summary') return jsonOut(handleGetTabSummary({ sheet_name: p.sheet || p.sheet_name || '', sheet_id: p.sheet_id, spreadsheet_id: p.spreadsheet_id, refresh: p.refresh === '1' }));
    if (action === 'get_box_summary') return jsonOut(handleGetBoxSummary(p));
    if (action === 'scan_duplicates') return jsonOut(handleScanAllDuplicates(p.sheet || '', false));
    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = body.action || 'ping';

    if (action === 'ping' || action === 'list_sheets') return jsonOut(handleListSheets({ refresh: Boolean(body.refresh), spreadsheet_id: body.spreadsheet_id }));
    if (action === 'create_sheet') return jsonOut(handleCreateSheet(body));
    if (action === 'load_sheet') return jsonOut(handleLoadSheet(body.sheet_name || '', Boolean(body.with_dup), body.sheet_id));
    if (action === 'load_sheets_batch') return jsonOut(handleLoadSheetsBatch(body));
    if (action === 'get_tab_summary') return jsonOut(handleGetTabSummary(body));
    if (action === 'get_tabs_summary_batch') return jsonOut(handleGetTabsSummaryBatch(body));
    if (action === 'sync_sheet') return jsonOut(handleSyncSheet(body));
    if (action === 'scan_duplicates') return jsonOut(handleScanAllDuplicates(body.sheet_name || '', Boolean(body.paint_sheet)));
    if (action === 'clone_all_to_master') return jsonOut(handleCloneAllToMaster(body));
    if (action === 'set_tab_color') return jsonOut(handleSetTabColor(body));
    if (action === 'rename_sheet') return jsonOut(handleRenameSheet(body));
    if (action === 'export_tabs_batch') return jsonOut(handleExportTabsBatch(body));
    if (action === 'reorg_write_batch') return jsonOut(handleReorgWriteBatch(body));
    if (action === 'reorder_sheets') return jsonOut(handleReorderSheets(body));
    if (action === 'get_box_summary') return jsonOut(handleGetBoxSummary(body));
    if (action === 'upsert_box_summary') return jsonOut(handleUpsertBoxSummary(body));
    if (action === 'delete_box_summary_term') return jsonOut(handleDeleteBoxSummaryTerm(body));
    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function handleReorderSheets(body) {
  var order = (body && Array.isArray(body.order)) ? body.order : [];
  if (!order.length) return { ok: false, error: 'Thiếu danh sách thứ tự Tab!' };

  var ssId = getCachedSpreadsheetId(body);
  var movedCount = 0;

  // Fast path: 1 single batchUpdate RPC via Google Sheets API
  if (hasSheetsAdvancedApi() && ssId) {
    try {
      var metaResp = Sheets.Spreadsheets.get(ssId, { fields: 'sheets.properties(sheetId,title,index)' });
      var apiSheets = (metaResp && Array.isArray(metaResp.sheets)) ? metaResp.sheets : [];
      var byId = {};
      var byName = {};
      for (var i = 0; i < apiSheets.length; i++) {
        var p = apiSheets[i].properties || {};
        byId[String(p.sheetId)] = p;
        byName[String(p.title || '').normalize('NFC').toLowerCase()] = p;
      }

      var orderedProps = [];
      var seenIds = {};
      for (var j = 0; j < order.length; j++) {
        var item = order[j] || {};
        var sidKey = (item.sheet_id !== undefined && item.sheet_id !== null && item.sheet_id !== '') ? String(item.sheet_id) : '';
        var nmKey = String(item.name || '').normalize('NFC').toLowerCase();
        var match = (sidKey && byId[sidKey]) ? byId[sidKey] : (nmKey ? byName[nmKey] : null);
        if (match && !seenIds[String(match.sheetId)]) {
          seenIds[String(match.sheetId)] = true;
          orderedProps.push(match);
        }
      }
      // Keep any remaining/system tabs at the end in their existing relative order
      for (var k = 0; k < apiSheets.length; k++) {
        var rp = apiSheets[k].properties || {};
        if (!seenIds[String(rp.sheetId)]) {
          seenIds[String(rp.sheetId)] = true;
          orderedProps.push(rp);
        }
      }

      var requests = [];
      for (var idx = 0; idx < orderedProps.length; idx++) {
        if (orderedProps[idx].index !== idx) {
          requests.push({
            updateSheetProperties: {
              properties: { sheetId: orderedProps[idx].sheetId, index: idx },
              fields: 'index'
            }
          });
        }
      }
      if (requests.length > 0) {
        Sheets.Spreadsheets.batchUpdate({ requests: requests }, ssId);
      }
      movedCount = requests.length;
      return { ok: true, moved_count: movedCount, total_sheets: orderedProps.length, used_sheets_api: true };
    } catch (_) {
      // Fallback to SpreadsheetApp below
    }
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pos = 1;
  var movedMap = {};
  for (var m = 0; m < order.length; m++) {
    var rec = order[m] || {};
    var sh = findSheetSmart(ss, rec.name, rec.sheet_id);
    if (!sh) continue;
    var shKey = String(sh.getSheetId());
    if (movedMap[shKey]) continue;
    movedMap[shKey] = true;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos);
    pos++;
    movedCount++;
  }
  return { ok: true, moved_count: movedCount, total_sheets: ss.getSheets().length, used_sheets_api: false };
}

function findSheetSmart(ss, rawName, sheetId) {
  var exact = (rawName !== undefined && rawName !== null) ? String(rawName) : '';
  if (exact) {
    var shExact = ss.getSheetByName(exact);
    if (shExact) return shExact;
  }
  var all = ss.getSheets();
  if (sheetId !== undefined && sheetId !== null && String(sheetId) !== '') {
    var targetId = Number(sheetId);
    if (!isNaN(targetId)) {
      for (var i = 0; i < all.length; i++) {
        if (all[i].getSheetId() === targetId) return all[i];
      }
    }
  }
  if (exact) {
    var normTarget = exact.replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase();
    for (var j = 0; j < all.length; j++) {
      var cand = all[j].getName().replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase();
      if (cand === normTarget) return all[j];
    }
  }
  return null;
}

function handleExportTabsBatch(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var offset = Math.max(0, parseInt((body && body.offset), 10) || 0);
  var limit = Math.min(35, Math.max(1, parseInt((body && body.limit), 10) || 20));
  var allSheets = ss.getSheets();
  var eligible = [];
  for (var i = 0; i < allSheets.length; i++) {
    var n = allSheets[i].getName();
    if (n.indexOf('_META') === 0 || n.indexOf('__') === 0) continue;
    eligible.push(allSheets[i]);
  }
  var end = Math.min(eligible.length, offset + limit);
  var items = [];
  for (var j = offset; j < end; j++) {
    var sh = eligible[j];
    try {
      var data = readSheetData(sh);
      if (data && data.ok) {
        items.push({
          index: j + 1,
          name: sh.getName(),
          mold: data.mold || 'mlvb',
          payload: data.payload || {}
        });
      }
    } catch (err) {
      items.push({
        index: j + 1,
        name: sh.getName(),
        mold: 'mlvb',
        payload: { title1: sh.getName(), rows: [] },
        warning: String(err)
      });
    }
  }
  return {
    ok: true,
    spreadsheet_name: ss.getName(),
    total: eligible.length,
    offset: offset,
    next_offset: end,
    has_more: end < eligible.length,
    items: items
  };
}

function handleRenameSheet(body) {
  var oldNameRaw = String((body && body.old_name) || '');
  var newName = String((body && body.new_name) || '').trim();
  var sheetId = body ? body.sheet_id : null;
  if (!oldNameRaw.trim() && !sheetId) return { ok: false, error: 'Thiếu tên Tab cần đổi' };
  if (!newName) return { ok: false, error: 'Tên Tab mới không được để trống' };
  if (newName.length > 100) return { ok: false, error: 'Tên Tab mới quá dài (tối đa 100 ký tự)' };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = findSheetSmart(ss, oldNameRaw, sheetId);
  if (!sh) return { ok: false, error: 'Không tìm thấy Tab: ' + oldNameRaw.trim() + ' (hãy bấm ↻ Làm mới danh sách Tab)' };

  var realOldName = sh.getName();
  if (realOldName === newName) return { ok: true, sheet_id: sh.getSheetId(), old_name: realOldName, new_name: newName };

  // Prevent duplicate sheet names (case-insensitive, matching Google Sheets rules)
  var targetLower = newName.toLowerCase();
  var curId = sh.getSheetId();
  var allSheets = ss.getSheets();
  for (var i = 0; i < allSheets.length; i++) {
    if (allSheets[i].getSheetId() !== curId && allSheets[i].getName().toLowerCase() === targetLower) {
      return { ok: false, error: 'Tên Tab "' + newName + '" đã tồn tại trong file!' };
    }
  }

  try {
    sh.setName(newName);
  } catch (err) {
    return { ok: false, error: 'Không thể đổi tên Tab (có thể Tab đang bị khóa bảo vệ hoặc chứa ký tự không hợp lệ): ' + String(err) };
  }

  // Migrate legacy META_<oldName> key to META_ID_<sheetId> so metadata is never lost after rename
  try {
    var store = getSheetMetaStore();
    var idKey = 'META_ID_' + curId;
    if (!store.getProperty(idKey)) {
      var legacyRaw = store.getProperty('META_' + realOldName);
      if (legacyRaw) store.setProperty(idKey, legacyRaw);
    }
  } catch (_) {}

  invalidateTabSummaryCache(realOldName, ss.getId());
  invalidateTabSummaryCache(newName, ss.getId());

  return {
    ok: true,
    sheet_id: curId,
    old_name: realOldName,
    new_name: newName
  };
}

function handleSetTabColor(body) {
  var sheetNameRaw = String((body && body.sheet_name) || '');
  var sheetId = body ? body.sheet_id : null;
  if (!sheetNameRaw.trim() && !sheetId) return { ok: false, error: 'Thiếu tên Tab' };
  var rawColor = String((body && body.color) || '').trim().toLowerCase();
  var hex = '';
  if (rawColor) {
    if (/^#[0-9a-f]{6}$/.test(rawColor)) hex = rawColor;
    else if (/^#[0-9a-f]{3}$/.test(rawColor)) hex = '#' + rawColor[1] + rawColor[1] + rawColor[2] + rawColor[2] + rawColor[3] + rawColor[3];
    else return { ok: false, error: 'Mã màu không hợp lệ: ' + rawColor };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = findSheetSmart(ss, sheetNameRaw, sheetId);
  if (!sh) return { ok: false, error: 'Không tìm thấy Tab: ' + sheetNameRaw.trim() + ' (hãy bấm ↻ Làm mới danh sách Tab)' };

  sh.setTabColor(hex || null);

  // Update cached color map in-place so 200+ tab list stays instant for the whole team
  try {
    var cache = CacheService.getDocumentCache();
    if (cache) {
      var sid = String(sh.getSheetId());
      var cachedRaw = cache.get('TAB_COLORS_V1');
      if (cachedRaw) {
        var colorMap = JSON.parse(cachedRaw);
        if (colorMap && typeof colorMap === 'object') {
          colorMap[sid] = hex;
          cache.put('TAB_COLORS_V1', JSON.stringify(colorMap), 180);
        }
      }
    }
  } catch (_) {}

  return {
    ok: true,
    sheet_id: sh.getSheetId(),
    sheet_name: sh.getName(),
    tab_color: hex
  };
}

function readSheetTabColorHex(sh) {
  try {
    var hex = sh.getTabColor();
    if (hex) return String(hex).toLowerCase();
    if (typeof sh.getTabColorObject === 'function') {
      var colObj = sh.getTabColorObject();
      if (colObj && colObj.getColorType && colObj.getColorType() === SpreadsheetApp.ColorType.RGB) {
        return String(colObj.asRgbColor().asHexString() || '').toLowerCase();
      }
    }
  } catch (_) {}
  return '';
}

function rgbColorToHex(rgb) {
  if (!rgb || typeof rgb !== 'object') return '';
  var toByte = function(v) {
    var n = Math.round(Math.max(0, Math.min(1, Number(v || 0))) * 255);
    return ('0' + n.toString(16)).slice(-2);
  };
  return ('#' + toByte(rgb.red) + toByte(rgb.green) + toByte(rgb.blue)).toLowerCase();
}

function extractApiTabColorHex(props) {
  if (!props || typeof props !== 'object') return '';
  if (props.tabColorStyle && props.tabColorStyle.rgbColor && typeof props.tabColorStyle.rgbColor === 'object') {
    return rgbColorToHex(props.tabColorStyle.rgbColor);
  }
  if (props.tabColor && typeof props.tabColor === 'object') {
    return rgbColorToHex(props.tabColor);
  }
  return '';
}

function getCachedSpreadsheetId(reqBody) {
  var reqId = (reqBody && reqBody.spreadsheet_id) ? String(reqBody.spreadsheet_id).trim() : '';
  var scriptProps = null;
  try { scriptProps = PropertiesService.getScriptProperties(); } catch (_) {}

  if (reqId && /^[a-zA-Z0-9_-]{20,}$/.test(reqId)) {
    try {
      if (scriptProps && scriptProps.getProperty('CACHED_SS_ID') !== reqId) {
        scriptProps.setProperty('CACHED_SS_ID', reqId);
      }
    } catch (_) {}
    return reqId;
  }

  try {
    var saved = scriptProps ? scriptProps.getProperty('CACHED_SS_ID') : '';
    if (saved && /^[a-zA-Z0-9_-]{20,}$/.test(saved)) return saved;
  } catch (_) {}

  var ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  try {
    if (scriptProps && ssId) scriptProps.setProperty('CACHED_SS_ID', ssId);
  } catch (_) {}
  return ssId;
}

function getCachedTimeZone() {
  try {
    var tz = PropertiesService.getScriptProperties().getProperty('CACHED_SS_TZ');
    if (tz) return tz;
  } catch (_) {}
  return 'Asia/Ho_Chi_Minh';
}

function getSummaryCache() {
  try {
    return CacheService.getScriptCache();
  } catch (_) {
    return null;
  }
}

function handleListSheets(arg) {
  var opts = (arg && typeof arg === 'object') ? arg : { refresh: Boolean(arg) };
  var forceRefreshColors = Boolean(opts.refresh);
  var apiEnabled = hasSheetsAdvancedApi();

  // v3.14 Fast Path: Zero SpreadsheetApp calls when Google Sheets API Advanced Service is enabled!
  if (apiEnabled) {
    try {
      var ssIdFast = getCachedSpreadsheetId(opts);
      var metaResp = Sheets.Spreadsheets.get(ssIdFast, {
        fields: 'properties(title,timeZone),sheets.properties(sheetId,title,tabColor,tabColorStyle,gridProperties(rowCount))'
      });
      var ssProps = (metaResp && metaResp.properties) ? metaResp.properties : {};
      if (ssProps.timeZone) {
        try {
          var spTz = PropertiesService.getScriptProperties();
          if (spTz && spTz.getProperty('CACHED_SS_TZ') !== ssProps.timeZone) {
            spTz.setProperty('CACHED_SS_TZ', ssProps.timeZone);
          }
        } catch (_) {}
      }

      var allPropsFast = {};
      try { allPropsFast = getSheetMetaStore().getProperties() || {}; } catch (_) {}

      var apiSheets = (metaResp && Array.isArray(metaResp.sheets)) ? metaResp.sheets : [];
      var fastSheets = [];
      for (var i = 0; i < apiSheets.length; i++) {
        var p = (apiSheets[i] && apiSheets[i].properties) ? apiSheets[i].properties : {};
        var name = String(p.title || '');
        if (!name || name.indexOf('_META') === 0 || name.indexOf('__') === 0) continue;
        var sidNum = Number(p.sheetId);
        var sid = String(p.sheetId);
        var rawMeta = allPropsFast['META_ID_' + sid] || allPropsFast['META_' + name];
        var meta = {};
        if (rawMeta) {
          try { meta = JSON.parse(rawMeta); } catch (_) {}
        }
        var mold = (meta.mold && MOLD_SCHEMAS[meta.mold]) ? meta.mold : 'mlvb';
        fastSheets.push({
          sheet_id: isNaN(sidNum) ? p.sheetId : sidNum,
          name: name,
          mold: mold,
          version: meta.version || 0,
          last_sync: meta.last_sync || '',
          row_count: (meta.row_count !== undefined) ? meta.row_count : -1,
          tab_color: extractApiTabColorHex(p)
        });
      }

      return {
        ok: true,
        gas_version: GAS_VERSION,
        sheets_api_enabled: true,
        used_sheets_api: true,
        spreadsheet_id: ssIdFast,
        spreadsheet_name: ssProps.title || '',
        spreadsheet_url: 'https://docs.google.com/spreadsheets/d/' + ssIdFast + '/edit',
        sheets: fastSheets
      };
    } catch (_) {
      // Fall through to SpreadsheetApp fallback if Sheets.Spreadsheets.get fails
    }
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ssId = ss.getId();
  try {
    var sp = PropertiesService.getScriptProperties();
    if (sp && ssId && sp.getProperty('CACHED_SS_ID') !== ssId) sp.setProperty('CACHED_SS_ID', ssId);
  } catch (_) {}

  // 1 single RPC call to fetch metadata for ALL 200+ tabs at once
  var allProps = {};
  try { allProps = getSheetMetaStore().getProperties() || {}; } catch (_) {}

  var rawSheets = ss.getSheets();

  // Read tab colors with 3-minute DocumentCache so 200+ tabs stay fast for the whole team
  var colorMap = null;
  var cache = null;
  try {
    cache = CacheService.getDocumentCache();
    if (!forceRefreshColors && cache) {
      var cachedRaw = cache.get('TAB_COLORS_V1');
      if (cachedRaw) colorMap = JSON.parse(cachedRaw);
    }
  } catch (_) {}

  var needSaveColors = false;
  if (!colorMap || typeof colorMap !== 'object') {
    colorMap = {};
    needSaveColors = true;
  }

  var sheets = [];
  for (var si = 0; si < rawSheets.length; si++) {
    var sh = rawSheets[si];
    var sName = sh.getName();
    if (sName.indexOf('_META') === 0 || sName.indexOf('__') === 0) continue;
    var sSid = String(sh.getSheetId());
    var sRawMeta = allProps['META_ID_' + sSid] || allProps['META_' + sName];
    var sMeta = {};
    if (sRawMeta) {
      try { sMeta = JSON.parse(sRawMeta); } catch (_) {}
    }
    var sMold = (sMeta.mold && MOLD_SCHEMAS[sMeta.mold]) ? sMeta.mold : 'mlvb';
    if (colorMap[sSid] === undefined) {
      colorMap[sSid] = readSheetTabColorHex(sh);
      needSaveColors = true;
    }
    sheets.push({
      sheet_id: sh.getSheetId(),
      name: sName,
      mold: sMold,
      version: sMeta.version || 0,
      last_sync: sMeta.last_sync || '',
      row_count: (sMeta.row_count !== undefined) ? sMeta.row_count : -1,
      tab_color: colorMap[sSid] || ''
    });
  }

  if (needSaveColors && cache) {
    try { cache.put('TAB_COLORS_V1', JSON.stringify(colorMap), 180); } catch (_) {}
  }

  return {
    ok: true,
    gas_version: GAS_VERSION,
    sheets_api_enabled: apiEnabled,
    used_sheets_api: false,
    spreadsheet_id: ssId,
    spreadsheet_name: ss.getName(),
    spreadsheet_url: ss.getUrl(),
    sheets: sheets
  };
}

function hideSystemColumns(sh, colMap) {
  if (!colMap) return;
  var sysKeys = ['_row_id', '_updated_by', '_updated_at'];
  for (var i = 0; i < sysKeys.length; i++) {
    var idx = colMap[sysKeys[i]];
    if (idx !== undefined && idx >= 0) {
      try { sh.hideColumns(idx + 1); } catch (_) {}
    }
  }
}

function applyPrettyColumnWidths(sh, mold, includeSourceCol) {
  var widthsByMold = {
    mlvb: [52, 120, 105, 470, 125, 74, 96, 68, 94, 135],
    mlhs: [60, 86, 410, 140, 76, 82, 112, 130],
    hop: [56, 480, 150],
    bangke: [78, 86, 410, 135, 74, 96, 78, 140]
  };
  var arr = (widthsByMold[mold] || widthsByMold.mlvb).slice();
  if (includeSourceCol) arr.push(220);
  for (var c = 0; c < arr.length; c++) {
    try { sh.setColumnWidth(c + 1, arr[c]); } catch (_) {}
  }
}

function initSheetStructure(sh, mold, payload, userName, isBrandNew) {
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var titleText = (payload && payload.title2) || (payload && payload.title1) || sh.getName().toUpperCase();
  if (!isBrandNew) {
    try {
      var oldFilter = sh.getFilter();
      if (oldFilter) oldFilter.remove();
    } catch (_) {}
    sh.clear();
  }

  if (sh.getMaxColumns() < schema.headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), schema.headers.length - sh.getMaxColumns());
  }

  var visibleCols = 0;
  for (var k = 0; k < schema.keys.length; k++) {
    if (schema.keys[k] !== '_row_id' && schema.keys[k] !== '_updated_by' && schema.keys[k] !== '_updated_at') {
      visibleCols++;
    }
  }
  if (visibleCols < 1) visibleCols = schema.headers.length;

  sh.getRange(1, 1, 1, visibleCols).merge();
  sh.getRange(1, 1).setValue(titleText)
    .setFontFamily('Times New Roman')
    .setFontWeight('bold')
    .setFontSize(13)
    .setFontColor('#000000')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sh.setRowHeight(1, 36);

  sh.getRange(2, 1, 1, schema.headers.length).setValues([schema.headers]);
  sh.getRange(2, 1, 1, visibleCols)
    .setBackground('#2d5a42')
    .setFontFamily('Times New Roman')
    .setFontColor('#ffffff')
    .setFontSize(10)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true, '#1e3a2f', SpreadsheetApp.BorderStyle.SOLID);
  sh.setFrozenRows(2);
  sh.setRowHeight(2, 38);

  applyPrettyColumnWidths(sh, mold, false);

  // Format Mới (MLVB): dòng số thứ tự cột (1..10) + khối nổi bật cột K (Số hộp) & cột L (Số ĐVBQ) 1 dòng duy nhất
  if (mold === 'mlvb') {
    var colNums = [];
    for (var cn = 1; cn <= visibleCols; cn++) colNums.push(String(cn));
    sh.getRange(3, 1, 1, visibleCols).setValues([colNums])
      .setFontFamily('Times New Roman')
      .setFontSize(10)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);

    if (sh.getMaxColumns() < 12) {
      sh.insertColumnsAfter(sh.getMaxColumns(), 12 - sh.getMaxColumns());
    }
    sh.setColumnWidth(11, 115);
    sh.setColumnWidth(12, 125);
    sh.getRange('K2').setValue('Số hộp')
      .setBackground('#D97706').setFontColor('#FFFFFF')
      .setFontFamily('Times New Roman').setFontSize(11).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.getRange('L2').setValue('Số ĐVBQ')
      .setBackground('#0369A1').setFontColor('#FFFFFF')
      .setFontFamily('Times New Roman').setFontSize(11).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.getRange('K3')
      .setBackground('#FEF3C7').setFontColor('#92400E')
      .setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true).setNumberFormat('@');
    sh.getRange('L3')
      .setBackground('#E0F2FE').setFontColor('#075985')
      .setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true).setNumberFormat('@');
    sh.getRange('K2:L3')
      .setBorder(true, true, true, true, true, true, '#1E293B', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }

  var meta = buildMetaJson(mold, payload || {});
  meta.mold = mold;
  meta.version = 1;
  meta.last_sync = (userName || 'Web') + ' · ' + nowStr();
  saveSheetMeta(sh, meta);
}

function buildMetaJson(mold, payload) {
  var meta = { mold: mold };
  if (payload.titles) meta.titles = payload.titles;
  if (payload.columns) meta.columns = payload.columns;
  if (payload.use_ditto !== undefined) meta.use_ditto = payload.use_ditto;
  if (payload.group_num_style) meta.group_num_style = payload.group_num_style;
  if (payload.group_sub_prefix) meta.group_sub_prefix = payload.group_sub_prefix;
  if (mold === 'bia') {
    meta.top_lines = payload.top_lines || [];
    meta.mid_lines = payload.mid_lines || [];
    meta.phong_so = payload.phong_so || '';
    meta.mlhs = payload.mlhs || '';
    meta.so_trang = payload.so_trang || '';
    meta.thoi_han = payload.thoi_han || '';
  }
  return meta;
}

function handleCreateSheet(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var name = String(body.sheet_name || '').trim() || ('HoSo_' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'ddMM_HHmm'));
    var mold = body.mold || 'mlvb';
    if (!MOLD_SCHEMAS[mold]) mold = 'mlvb';
    if (ss.getSheetByName(name)) {
      return { ok: false, error: 'Tab "' + name + '" đã tồn tại! Hãy chọn tên khác hoặc mở Tab đó.' };
    }
    var payload = body.payload || {};
    var userName = body.user_name || 'Web';
    var sh = ss.insertSheet(name);
    initSheetStructure(sh, mold, payload, userName, true);

    var rowCount = 0;
    var alreadySynced = false;
    var meta = buildMetaJson(mold, payload);
    var rows = Array.isArray(payload.rows) ? payload.rows : [];
    if (mold === 'bia' || rows.length > 0) {
      writeRowsToSheet(sh, mold, rows, meta, 1, userName);
      rowCount = (mold === 'bia') ? 4 : rows.length;
      alreadySynced = true;
    }

    return {
      ok: true,
      sheet_name: name,
      sheet_id: sh.getSheetId(),
      mold: mold,
      version: 1,
      row_count: rowCount,
      already_synced: alreadySynced,
      new_sheet: {
        sheet_id: sh.getSheetId(),
        name: name,
        mold: mold,
        version: 1,
        last_sync: userName + ' · ' + nowStr(),
        row_count: rowCount,
        tab_color: ''
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function isColIndexRow(arr) {
  if (!arr || !arr.length) return false;
  var nonEmpty = [];
  for (var i = 0; i < arr.length; i++) {
    var s = String(arr[i] || '').trim();
    if (s) nonEmpty.push(s);
  }
  if (nonEmpty.length < 3) return false;
  for (var j = 0; j < nonEmpty.length; j++) {
    if (!/^\(?\d{1,2}\)?\.?$/.test(nonEmpty[j])) return false;
  }
  return true;
}

function hasSheetsAdvancedApi() {
  try {
    return typeof Sheets !== 'undefined' && Boolean(Sheets && Sheets.Spreadsheets && Sheets.Spreadsheets.Values);
  } catch (_) {
    return false;
  }
}

function escapeSheetNameA1(name) {
  return String(name || '').replace(/'/g, "''");
}

function summaryCacheKey(ssId, sheetName) {
  var prefix = String(ssId || '').slice(0, 8);
  var s = String(sheetName || '').trim().normalize('NFC').toLowerCase();
  var h = 2166136261;
  for (var i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = (h + (h << 1) + (h << 4) + (h << 7) + (h << 8) + (h << 24)) >>> 0;
  }
  return 'S16_' + prefix + '_' + h.toString(36) + '_' + s.length;
}

function invalidateTabSummaryCache(sheetName, ssIdOpt) {
  if (!sheetName) return;
  try {
    var cache = getSummaryCache();
    if (!cache) return;
    var ssId = ssIdOpt || getCachedSpreadsheetId(null);
    if (ssId) cache.remove(summaryCacheKey(ssId, sheetName));
  } catch (_) {}
}

function readSheetMatrixBounded(sh) {
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow <= 0 || lastCol <= 0) return [];
  var rCap = Math.min(lastRow, 2000);
  var cCap = Math.min(lastCol, 15);
  return sh.getRange(1, 1, rCap, cCap).getValues();
}

function formatCellValueFast(v, tz) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    if (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.formatDate === 'function') {
      return Utilities.formatDate(v, tz || 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
    }
    var dd = ('0' + v.getDate()).slice(-2);
    var mm = ('0' + (v.getMonth() + 1)).slice(-2);
    return dd + '/' + mm + '/' + v.getFullYear();
  }
  return String(v).trim();
}

function extractDatesFromTextGAS(raw) {
  var s = String(raw || '').trim();
  if (!s) return [];
  var out = [];
  var seen = {};
  var addDate = function(day, mon, yr) {
    if (yr < 1900 || yr > 2100 || mon < 1 || mon > 12 || day < 1 || day > 31) return;
    var ts = Date.UTC(yr, mon - 1, day);
    var dt = new Date(ts);
    if (dt.getUTCFullYear() !== yr || (dt.getUTCMonth() + 1) !== mon || dt.getUTCDate() !== day) return;
    var label = ('0' + day).slice(-2) + '/' + ('0' + mon).slice(-2) + '/' + yr;
    var k = String(ts);
    if (!seen[k]) {
      seen[k] = true;
      out.push({ ts: ts, label: label });
    }
  };
  var reDMY = /\b(\d{1,2})[\/\-.](\d{1,2})[\/\-.]((?:19|20)\d{2})\b/g;
  var m;
  while ((m = reDMY.exec(s)) !== null) {
    addDate(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
  }
  var reYMD = /\b((?:19|20)\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})\b/g;
  while ((m = reYMD.exec(s)) !== null) {
    addDate(parseInt(m[3], 10), parseInt(m[2], 10), parseInt(m[1], 10));
  }
  return out;
}

function extractLastPageTokenGAS(val) {
  var s = String(val || '').trim();
  if (!s) return '';
  if (s.indexOf('/') >= 0) {
    var parts = s.split('/');
    for (var i = parts.length - 1; i >= 0; i--) {
      var mAfter = parts[i].match(/\d+/g);
      if (mAfter && mAfter.length) return mAfter[mAfter.length - 1];
    }
  }
  var nums = s.match(/\d+/g);
  return (nums && nums.length) ? nums[nums.length - 1] : '';
}

function extractTabSummaryFromMatrix(matrix, sheetName, tz) {
  var grid = Array.isArray(matrix) ? matrix : [];
  if (grid.length === 1 && Array.isArray(grid[0]) && grid[0].length === 1 && grid[0][0] === '') {
    grid = [];
  }
  var maxScan = Math.min(10, grid.length);
  var bestRowIdx = grid.length > 1 ? 1 : 0;
  var bestHits = 0;
  var bestMap = null;

  for (var hr = 0; hr < maxScan; hr++) {
    var hRow = grid[hr] || [];
    var hMap = {};
    var hits = 0;
    for (var hc = 0; hc < hRow.length; hc++) {
      var hk = mapHeaderToKey(formatCellValueFast(hRow[hc], tz), 'mlvb');
      if (hk && hMap[hk] === undefined) {
        hMap[hk] = hc;
        if (hk.indexOf('_') !== 0) hits++;
      }
    }
    if (hits > bestHits) {
      bestHits = hits;
      bestRowIdx = hr;
      bestMap = hMap;
    }
  }

  var headerIdx = (bestHits >= 2) ? bestRowIdx : (grid.length > 1 ? 1 : 0);
  var colMap = (bestHits >= 2) ? bestMap : null;
  if (!colMap) {
    var schema = MOLD_SCHEMAS.mlvb;
    colMap = {};
    for (var kIdx = 0; kIdx < schema.keys.length; kIdx++) colMap[schema.keys[kIdx]] = kIdx;
  }

  var sheetTitle = '';
  for (var trI = 0; trI < headerIdx && !sheetTitle; trI++) {
    var topRow = grid[trI] || [];
    var topCols = Math.min(12, topRow.length);
    for (var tcI = 0; tcI < topCols; tcI++) {
      var tv = formatCellValueFast(topRow[tcI], tz);
      if (tv && tv.indexOf('MOLD:') !== 0 && !/^Bảng_\d+$/i.test(tv)) {
        sheetTitle = tv;
        break;
      }
    }
  }

  // Detect Số hộp (cột K) và Số ĐVBQ (cột L) từ dòng tiêu đề + 1 dòng nhập ngay dưới (K3/L3, fallback K4/L4)
  var soHopVal = '';
  var soDvbqVal = '';
  var hopColIdx = -1;
  var dvbqColIdx = -1;
  var hdrArr = grid[headerIdx] || [];
  for (var hc = 0; hc < hdrArr.length; hc++) {
    var hn = normVN(formatCellValueFast(hdrArr[hc], tz));
    if (!hn) continue;
    if (hopColIdx < 0 && (hn === 'so hop' || hn === 'hop so' || hn === 'hop/cap so' || hn === 'hop cap so' || (hc >= 10 && hn.indexOf('hop') >= 0))) {
      hopColIdx = hc;
    } else if (dvbqColIdx < 0 && (hn === 'so dvbq' || hn === 'dvbq' || hn === 'so ky hieu ho so' || hn === 'so ky hieu dvbq' || (hc >= 10 && hn.indexOf('dvbq') >= 0))) {
      dvbqColIdx = hc;
    }
  }
  function cleanBoxOrDvbqVal(v) {
    var s = String(v || '').trim();
    if (!s) return '';
    if (/^(sr_|r_[a-z0-9]+_)/i.test(s)) return '';
    if (/^\d{1,2}\/\d{1,2}\/\d{4}\s+\d{1,2}:\d{2}/.test(s)) return '';
    return s;
  }
  var row3 = grid[headerIdx + 1];
  var row4 = grid[headerIdx + 2];
  var row3Hop = (row3 && hopColIdx >= 0 && hopColIdx < row3.length) ? cleanBoxOrDvbqVal(formatCellValueFast(row3[hopColIdx], tz)) : '';
  var row3Dvbq = (row3 && dvbqColIdx >= 0 && dvbqColIdx < row3.length) ? cleanBoxOrDvbqVal(formatCellValueFast(row3[dvbqColIdx], tz)) : '';
  var row4Hop = (row4 && hopColIdx >= 0 && hopColIdx < row4.length) ? cleanBoxOrDvbqVal(formatCellValueFast(row4[hopColIdx], tz)) : '';
  var row4Dvbq = (row4 && dvbqColIdx >= 0 && dvbqColIdx < row4.length) ? cleanBoxOrDvbqVal(formatCellValueFast(row4[dvbqColIdx], tz)) : '';
  var isRow3Placeholder = Boolean(
    hopColIdx >= 0 && dvbqColIdx >= 0 &&
    row3Hop === String(hopColIdx + 1) &&
    row3Dvbq === String(dvbqColIdx + 1) &&
    (row4Hop || row4Dvbq)
  );
  if (isRow3Placeholder) {
    soHopVal = row4Hop;
    soDvbqVal = row4Dvbq;
  } else {
    soHopVal = row3Hop || row4Hop;
    soDvbqVal = row3Dvbq || row4Dvbq;
  }

  var minTs = null;
  var maxTs = null;
  var minDate = '';
  var maxDate = '';
  var dateCount = 0;
  var lastPage = '';
  var lastStt = '';
  var docCount = 0;
  var matCount = 0;
  var checkedFirstRow = false;

  for (var r = headerIdx + 1; r < grid.length; r++) {
    var rawArr = grid[r];
    if (!rawArr || !rawArr.length) continue;
    var strArr = [];
    for (var c = 0; c < rawArr.length; c++) {
      strArr.push(formatCellValueFast(rawArr[c], tz));
    }
    if (!checkedFirstRow) {
      checkedFirstRow = true;
      if (isColIndexRow(strArr)) continue;
    }

    var hasContent = false;
    for (var key in colMap) {
      if (key.indexOf('_') === 0) continue;
      var ci = colMap[key];
      if (ci < strArr.length && strArr[ci] !== '') {
        hasContent = true;
        break;
      }
    }
    if (!hasContent) continue;

    docCount++;

    var dateCol = colMap.ngay_thang !== undefined ? colMap.ngay_thang : (colMap.thoi_gian !== undefined ? colMap.thoi_gian : colMap.ngay);
    if (dateCol !== undefined && dateCol < strArr.length && strArr[dateCol]) {
      var dates = extractDatesFromTextGAS(strArr[dateCol]);
      for (var d = 0; d < dates.length; d++) {
        dateCount++;
        if (minTs === null || dates[d].ts < minTs) {
          minTs = dates[d].ts;
          minDate = dates[d].label;
        }
        if (maxTs === null || dates[d].ts > maxTs) {
          maxTs = dates[d].ts;
          maxDate = dates[d].label;
        }
      }
    }

    if (colMap.so_trang !== undefined && colMap.so_trang < strArr.length && strArr[colMap.so_trang]) {
      var pgTok = extractLastPageTokenGAS(strArr[colMap.so_trang]);
      if (pgTok) lastPage = pgTok;
    }

    if (colMap._stt !== undefined && colMap._stt < strArr.length && strArr[colMap._stt]) {
      var sttRaw = strArr[colMap._stt].replace(/[.:\s]+$/g, '').trim();
      var sttMatch = sttRaw.match(/\d+/);
      if (sttMatch) lastStt = sttMatch[0];
    }

    var isRowMat = false;
    if (colMap.do_mat !== undefined && colMap.do_mat < strArr.length) {
      var dmVal = strArr[colMap.do_mat];
      var dmNorm = normVN(dmVal);
      if (dmVal && dmVal !== '-' && dmVal !== '—' && dmNorm !== 'khong' && dmNorm !== 'thuong' && dmNorm !== '0') {
        isRowMat = true;
      }
    }
    if (!isRowMat && colMap.ghi_chu !== undefined && colMap.ghi_chu < strArr.length && strArr[colMap.ghi_chu]) {
      var gcVal = strArr[colMap.ghi_chu];
      if (!/bí\s*mật/i.test(gcVal) && /(?:^|[\s(,;\[-])(?:tối\s+|tuyệt\s+)?mật(?=$|[\s),;\]\-.])/i.test(gcVal)) {
        isRowMat = true;
      }
    }
    if (isRowMat) matCount++;
  }

  if (!lastStt && docCount > 0) lastStt = String(docCount);

  return {
    ok: true,
    sheet_name: sheetName,
    sheet_title: sheetTitle,
    min_date: minDate,
    max_date: maxDate,
    min_ts: minTs,
    max_ts: maxTs,
    date_count: dateCount,
    last_page: lastPage,
    last_stt: lastStt,
    doc_count: docCount,
    has_mat: matCount > 0,
    mat_count: matCount,
    so_hop: soHopVal,
    so_dvbq: soDvbqVal
  };
}

function fetchRangesBatchSafe(ssId, names, colRange) {
  if (!names || !names.length) return [];
  var rngSuffix = colRange || 'A1:L';
  var ranges = names.map(function(n) { return "'" + escapeSheetNameA1(n) + "'!" + rngSuffix; });
  try {
    var batchResp = Sheets.Spreadsheets.Values.batchGet(ssId, {
      ranges: ranges,
      valueRenderOption: 'FORMATTED_VALUE'
    });
    var valueRanges = (batchResp && Array.isArray(batchResp.valueRanges)) ? batchResp.valueRanges : [];
    var out = [];
    for (var i = 0; i < names.length; i++) {
      var vr = valueRanges[i] || {};
      out.push({ name: names[i], ok: true, values: vr.values || [] });
    }
    return out;
  } catch (err) {
    if (names.length > 1) {
      var mid = Math.floor(names.length / 2);
      var left = fetchRangesBatchSafe(ssId, names.slice(0, mid), rngSuffix);
      var right = fetchRangesBatchSafe(ssId, names.slice(mid), rngSuffix);
      return left.concat(right);
    }
    // Single-tab retry via Values.get (passes range in URL path rather than repeated query param,
    // avoiding batchGet parser quirks on commas or special characters while still using 0 SpreadsheetApp calls)
    try {
      if (Sheets && Sheets.Spreadsheets && Sheets.Spreadsheets.Values && typeof Sheets.Spreadsheets.Values.get === 'function') {
        var singleResp = Sheets.Spreadsheets.Values.get(
          ssId,
          "'" + escapeSheetNameA1(names[0]) + "'!" + rngSuffix,
          { valueRenderOption: 'FORMATTED_VALUE' }
        );
        return [{ name: names[0], ok: true, values: (singleResp && singleResp.values) || [] }];
      }
    } catch (_) {
      // Fall through and let caller handle SpreadsheetApp / findSheetSmart fallback
    }
    var errMsg = (err && err.message) ? err.message : String(err);
    return [{ name: names[0], ok: false, error: 'Không đọc được tab "' + names[0] + '" (' + errMsg + ')' }];
  }
}

function handleGetTabSummary(body) {
  var sheetNameRaw = String((body && (body.sheet_name || body.sheet)) || '');
  var sheetId = body ? body.sheet_id : null;
  var forceRefresh = Boolean(body && body.refresh);
  var apiEnabled = hasSheetsAdvancedApi();
  if (!sheetNameRaw.trim() && (sheetId === undefined || sheetId === null || String(sheetId) === '')) {
    return { ok: false, gas_version: GAS_VERSION, sheets_api_enabled: apiEnabled, used_sheets_api: false, error: 'Thiếu tên Tab' };
  }

  var ssId = getCachedSpreadsheetId(body);
  var cache = getSummaryCache();
  var cKey = (ssId && sheetNameRaw.trim()) ? summaryCacheKey(ssId, sheetNameRaw) : '';
  try {
    if (!forceRefresh && cache && cKey) {
      var cachedStr = cache.get(cKey);
      if (cachedStr) {
        var cachedObj = JSON.parse(cachedStr);
        if (cachedObj && cachedObj.ok) {
          cachedObj.cached = true;
          cachedObj.requested_name = sheetNameRaw;
          cachedObj.gas_version = GAS_VERSION;
          cachedObj.sheets_api_enabled = apiEnabled;
          cachedObj.spreadsheet_id = ssId;
          return cachedObj;
        }
      }
    }
  } catch (_) {}

  var tz = getCachedTimeZone();
  var resolvedName = sheetNameRaw;

  // v3.14 Fast Path: Zero SpreadsheetApp calls! (Preserves exact leading/trailing spaces in resolvedName)
  if (apiEnabled && resolvedName.trim()) {
    try {
      var resp = Sheets.Spreadsheets.Values.get(
        ssId,
        "'" + escapeSheetNameA1(resolvedName) + "'!A1:L",
        { valueRenderOption: 'FORMATTED_VALUE' }
      );
      var sumApi = extractTabSummaryFromMatrix((resp && resp.values) || [], resolvedName, tz);
      sumApi.requested_name = sheetNameRaw;
      sumApi.gas_version = GAS_VERSION;
      sumApi.sheets_api_enabled = true;
      sumApi.used_sheets_api = true;
      sumApi.spreadsheet_id = ssId;
      sumApi.cached = false;
      try {
        if (cache && cKey) {
          var serializedApi = JSON.stringify(sumApi);
          if (serializedApi.length < 90000) cache.put(cKey, serializedApi, 300);
        }
      } catch (_) {}
      return sumApi;
    } catch (_) {
      // Fall through to SpreadsheetApp / findSheetSmart if tab name changed, has comma/NFD, or range failed
    }
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var realSsId = ss.getId();
  var sh = resolvedName ? ss.getSheetByName(resolvedName) : null;
  if (!sh) sh = findSheetSmart(ss, resolvedName, sheetId);
  if (!sh) {
    return {
      ok: false,
      requested_name: sheetNameRaw,
      sheet_name: sheetNameRaw,
      gas_version: GAS_VERSION,
      sheets_api_enabled: apiEnabled,
      used_sheets_api: false,
      spreadsheet_id: realSsId,
      error: 'Không tìm thấy Tab "' + resolvedName.trim() + '" (hãy bấm ↻ Làm mới danh sách Tab)'
    };
  }

  var matrix = readSheetMatrixBounded(sh);
  var sumFallback = extractTabSummaryFromMatrix(matrix, sh.getName(), tz);
  sumFallback.requested_name = sheetNameRaw;
  sumFallback.gas_version = GAS_VERSION;
  sumFallback.sheets_api_enabled = apiEnabled;
  sumFallback.used_sheets_api = false;
  sumFallback.spreadsheet_id = realSsId;
  sumFallback.cached = false;
  try {
    if (cache) {
      var serializedFb = JSON.stringify(sumFallback);
      if (serializedFb.length < 90000) {
        var realKey = summaryCacheKey(realSsId, sh.getName());
        cache.put(realKey, serializedFb, 300);
        if (cKey && cKey !== realKey) cache.put(cKey, serializedFb, 300);
      }
    }
  } catch (_) {}
  return sumFallback;
}

function handleGetTabsSummaryBatch(body) {
  var rawTabs = (body && Array.isArray(body.tabs)) ? body.tabs : null;
  var rawNames = (body && Array.isArray(body.sheet_names)) ? body.sheet_names : [];
  var rawIds = (body && Array.isArray(body.sheet_ids)) ? body.sheet_ids : [];
  var forceRefresh = Boolean(body && body.refresh);
  var apiEnabled = hasSheetsAdvancedApi();

  // v3.17: Preserve exact tab names (do NOT .trim() leading/trailing spaces) and keep sheet_id for fallback
  var entries = [];
  if (rawTabs && rawTabs.length) {
    for (var ti = 0; ti < rawTabs.length && entries.length < 40; ti++) {
      var tabRec = rawTabs[ti];
      if (typeof tabRec === 'string') {
        if (tabRec.trim()) entries.push({ name: tabRec, sheet_id: null });
      } else if (tabRec && typeof tabRec === 'object') {
        var tName = String(tabRec.name !== undefined ? tabRec.name : (tabRec.sheet_name || ''));
        var tId = (tabRec.sheet_id !== undefined && tabRec.sheet_id !== null && String(tabRec.sheet_id) !== '') ? tabRec.sheet_id : null;
        if (tName.trim() || tId !== null) entries.push({ name: tName, sheet_id: tId });
      }
    }
  } else {
    for (var i = 0; i < rawNames.length && entries.length < 40; i++) {
      var nm = String(rawNames[i] || '');
      var sid = (i < rawIds.length && rawIds[i] !== undefined && rawIds[i] !== null && String(rawIds[i]) !== '') ? rawIds[i] : null;
      if (nm.trim() || sid !== null) entries.push({ name: nm, sheet_id: sid });
    }
  }

  var ssId = getCachedSpreadsheetId(body);
  if (!entries.length) {
    return {
      ok: true,
      gas_version: GAS_VERSION,
      sheets_api_enabled: apiEnabled,
      used_sheets_api: apiEnabled,
      spreadsheet_id: ssId,
      items: []
    };
  }

  var cache = getSummaryCache();
  var keyByIdx = [];
  for (var ki = 0; ki < entries.length; ki++) {
    keyByIdx.push(summaryCacheKey(ssId, entries[ki].name || ('id_' + entries[ki].sheet_id)));
  }

  // 1 single cache.getAll RPC for all requested tabs
  var cachedMap = {};
  if (!forceRefresh && cache) {
    try {
      cachedMap = cache.getAll(keyByIdx) || {};
    } catch (_) {
      cachedMap = {};
    }
  }

  var resultsByIdx = {};
  var uncached = [];
  for (var idx = 0; idx < entries.length; idx++) {
    var raw = cachedMap[keyByIdx[idx]];
    var hit = null;
    if (raw) {
      try {
        var parsed = JSON.parse(raw);
        if (parsed && parsed.ok) {
          parsed.cached = true;
          parsed.requested_name = entries[idx].name;
          hit = parsed;
        }
      } catch (_) {}
    }
    if (hit) {
      resultsByIdx[idx] = hit;
    } else {
      uncached.push({ idx: idx, name: entries[idx].name, sheet_id: entries[idx].sheet_id, key: keyByIdx[idx] });
    }
  }

  var usedApi = apiEnabled;
  if (uncached.length > 0) {
    var tz = getCachedTimeZone();
    var toCacheMap = {};
    var cachePayloadBytes = 0;
    var stageForCache = function(cKey, obj) {
      try {
        var s = JSON.stringify(obj);
        if (s.length < 90000 && (cachePayloadBytes + s.length) < 800000) {
          toCacheMap[cKey] = s;
          cachePayloadBytes += s.length;
        }
      } catch (_) {}
    };

    var fallbackNeeded = [];
    if (apiEnabled) {
      var apiCandidates = [];
      for (var ac = 0; ac < uncached.length; ac++) {
        if (uncached[ac].name && uncached[ac].name.trim()) apiCandidates.push(uncached[ac]);
        else fallbackNeeded.push({ rec: uncached[ac], apiError: '' });
      }
      if (apiCandidates.length > 0) {
        var uncachedNames = apiCandidates.map(function(u) { return u.name; });
        var fetched = fetchRangesBatchSafe(ssId, uncachedNames);
        for (var bi = 0; bi < apiCandidates.length; bi++) {
          var uRec = apiCandidates[bi];
          var fRec = fetched[bi];
          if (fRec && fRec.ok) {
            var item = extractTabSummaryFromMatrix(fRec.values || [], uRec.name, tz);
            item.requested_name = uRec.name;
            item.used_sheets_api = true;
            item.cached = false;
            resultsByIdx[uRec.idx] = item;
            stageForCache(uRec.key, item);
          } else {
            fallbackNeeded.push({
              rec: uRec,
              apiError: (fRec && fRec.error) ? fRec.error : ('Không đọc được tab "' + uRec.name + '"')
            });
          }
        }
      }
      usedApi = true;
    } else {
      usedApi = false;
      for (var fi = 0; fi < uncached.length; fi++) {
        fallbackNeeded.push({ rec: uncached[fi], apiError: '' });
      }
    }

    // Fallback: call SpreadsheetApp.getActiveSpreadsheet() ONCE only for tabs that failed Sheets API
    // (handles commas, trailing/leading spaces, NFD/NFC mismatch, <12 cols, or renamed tabs via sheet_id)
    if (fallbackNeeded.length > 0) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var realSsId = ss.getId();
      for (var fbIdx = 0; fbIdx < fallbackNeeded.length; fbIdx++) {
        var uItem = fallbackNeeded[fbIdx].rec;
        var prevApiErr = fallbackNeeded[fbIdx].apiError;
        try {
          var sh = (uItem.name ? ss.getSheetByName(uItem.name) : null) || findSheetSmart(ss, uItem.name, uItem.sheet_id);
          if (!sh) {
            resultsByIdx[uItem.idx] = {
              ok: false,
              requested_name: uItem.name,
              sheet_name: uItem.name,
              error: prevApiErr || ('Không tìm thấy Tab "' + uItem.name + '" (hãy bấm ↻ Làm mới danh sách Tab)')
            };
            continue;
          }
          var mat = readSheetMatrixBounded(sh);
          var fbItem = extractTabSummaryFromMatrix(mat, sh.getName(), tz);
          fbItem.requested_name = uItem.name;
          fbItem.used_sheets_api = false;
          fbItem.cached = false;
          if (apiEnabled) fbItem.fallback_recovered = true;
          resultsByIdx[uItem.idx] = fbItem;
          stageForCache(uItem.key, fbItem);
          var realKey = summaryCacheKey(realSsId, sh.getName());
          if (realKey && realKey !== uItem.key) stageForCache(realKey, fbItem);
        } catch (err) {
          resultsByIdx[uItem.idx] = {
            ok: false,
            requested_name: uItem.name,
            sheet_name: uItem.name,
            error: String(err)
          };
        }
      }
    }

    // 1 single cache.putAll RPC for all newly computed summaries
    if (cache && Object.keys(toCacheMap).length > 0) {
      try { cache.putAll(toCacheMap, 300); } catch (_) {}
    }
  }

  var items = [];
  for (var outI = 0; outI < entries.length; outI++) {
    items.push(resultsByIdx[outI] || { ok: false, requested_name: entries[outI].name, sheet_name: entries[outI].name, error: 'Không đọc được Tab' });
  }
  return {
    ok: true,
    gas_version: GAS_VERSION,
    sheets_api_enabled: apiEnabled,
    used_sheets_api: usedApi,
    spreadsheet_id: ssId,
    items: items
  };
}

function readSheetData(sh) {
  var meta = loadSheetMeta(sh);
  var mold = (meta.mold && MOLD_SCHEMAS[meta.mold]) ? meta.mold : 'mlvb';
  var schema = MOLD_SCHEMAS[mold];
  var tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';

  // v3.13: Đọc toàn bộ Tab trong ĐÚNG 1 RPC getDataRange().getValues() (thay vì 4 RPC getDisplayValues)
  var grid = sh.getDataRange().getValues();
  var isEmptyGrid = !grid || grid.length === 0 || (grid.length === 1 && grid[0].length === 1 && grid[0][0] === '');
  var lastRow = isEmptyGrid ? 0 : grid.length;
  var lastCol = isEmptyGrid ? 0 : (grid[0] ? grid[0].length : 0);

  var maxScan = Math.min(10, lastRow);
  var bestRow = 2;
  var bestHits = 0;
  var bestMap = null;
  for (var hr = 0; hr < maxScan; hr++) {
    var hVals = grid[hr] || [];
    var hMap = {};
    var contentHits = 0;
    for (var hc = 0; hc < hVals.length; hc++) {
      var hk = mapHeaderToKey(formatCellValueFast(hVals[hc], tz), mold);
      if (hk && hMap[hk] === undefined) {
        hMap[hk] = hc;
        if (hk.indexOf('_') !== 0) contentHits++;
      }
    }
    if (contentHits > bestHits) {
      bestHits = contentHits;
      bestRow = hr + 1;
      bestMap = hMap;
    }
  }

  var headerRow = bestHits >= 2 ? bestRow : 2;
  var colMap = bestHits >= 2 ? bestMap : null;

  if (!colMap) {
    colMap = {};
    for (var i = 0; i < schema.keys.length; i++) colMap[schema.keys[i]] = i;
  }

  var rows = [];

  // Build exact visible column order from the actual Google Sheet header row!
  var sheetColumns = [];
  if (lastRow >= headerRow && lastCol > 0) {
    var hdrRowRaw = grid[headerRow - 1] || [];
    var colEntries = [];
    for (var ck in colMap) {
      if (ck === '_row_id' || ck === '_updated_by' || ck === '_updated_at' || ck === '_row_type') continue;
      colEntries.push({ key: ck, idx: colMap[ck] });
    }
    colEntries.sort(function(a, b) { return a.idx - b.idx; });
    for (var ce = 0; ce < colEntries.length; ce++) {
      var entry = colEntries[ce];
      var lbl = (entry.idx < hdrRowRaw.length) ? formatCellValueFast(hdrRowRaw[entry.idx], tz) : entry.key;
      var kOut = (entry.key === '_stt') ? 'stt' : entry.key;
      sheetColumns.push({
        key: kOut,
        label: (kOut === 'stt' && (!lbl || normVN(lbl).indexOf('thu tu') >= 0)) ? 'Số\nTT' : (lbl || kOut),
        align: (kOut === 'trich_yeu' || kOut === 'noi_dung' || kOut === 'ten_dvbq') ? 'left' : 'center',
        is_stt: kOut === 'stt'
      });
    }
  }

  if (lastRow > headerRow && lastCol > 0) {
    var shId = sh.getSheetId();
    for (var r = headerRow; r < lastRow; r++) {
      var rawArr = grid[r] || [];
      var arr = [];
      for (var ci = 0; ci < rawArr.length; ci++) arr.push(formatCellValueFast(rawArr[ci], tz));
      if (r === headerRow && isColIndexRow(arr)) continue;
      var obj = { _sheet_row: r + 1 };
      var hasContent = false;
      for (var key in colMap) {
        if (key === '_stt') continue;
        var colIdx = colMap[key];
        var val = (colIdx < arr.length) ? arr[colIdx] : '';
        if (key === '_row_type') {
          obj.is_group = (val.toUpperCase() === 'MỤC' || val.toUpperCase() === 'GROUP');
        } else {
          obj[key] = val;
          if (val && key.indexOf('_') !== 0) hasContent = true;
        }
      }
      if (!hasContent) continue;
      // Fallback: if Tổng số trang cell is blank (or formula hasn't evaluated), compute Số trang * Số bản
      if (!String(obj.tong_trang || '').trim()) {
        var stR = parseLeadingInt(obj.so_trang);
        var sbR = parseLeadingInt(obj.so_ban);
        if (stR > 0 && sbR > 0) obj.tong_trang = String(stR * sbR);
      }
      if (!obj._row_id) obj._row_id = 'sr_' + shId + '_' + (r + 1);
      rows.push(obj);
    }
  }

  var payload = {};
  for (var mk in meta) {
    if (mk !== 'mold' && mk !== 'version' && mk !== 'last_sync' && mk !== 'header_row' && mk !== 'row_count' && mk !== 'is_clone_master') {
      payload[mk] = meta[mk];
    }
  }

  // Đồng bộ giá trị sửa thủ công trên Sheet cho mẫu 'bia'
  if (mold === 'bia' && rows.length > 0) {
    for (var b = 0; b < rows.length; b++) {
      var fName = normVN(rows[b].field);
      var fVal = rows[b].value || '';
      if (fName.indexOf('phong so') >= 0) payload.phong_so = fVal;
      else if (fName.indexOf('muc luc') >= 0 || fName.indexOf('mlhs') >= 0) payload.mlhs = fVal;
      else if (fName.indexOf('so trang') >= 0) payload.so_trang = fVal;
      else if (fName.indexOf('thoi han') >= 0) payload.thoi_han = fVal;
    }
  }

  var detectedTitle = '';
  if (headerRow >= 2 && lastRow >= 1) {
    var topLimit = Math.min(headerRow - 1, lastRow);
    for (var trI = 0; trI < topLimit && !detectedTitle; trI++) {
      var topRow = grid[trI] || [];
      var topCols = Math.min(12, topRow.length);
      for (var tcI = 0; tcI < topCols; tcI++) {
        var tv = formatCellValueFast(topRow[tcI], tz);
        if (tv && tv.indexOf('MOLD:') !== 0 && !/^Bảng_\d+$/i.test(tv)) {
          detectedTitle = tv;
          break;
        }
      }
    }
  }
  if (detectedTitle) payload.sheet_title = detectedTitle;
  if (!payload.titles && detectedTitle) {
    payload.titles = [
      { text: 'MỤC LỤC TÀI LIỆU VĂN BẢN', bold: true, size: 14, align: 'center' },
      { text: detectedTitle, bold: true, size: 14, align: 'center' }
    ];
  }

  if (mold === 'dangay' || mold === 'nhanhop') payload.labels = rows;
  else if (mold !== 'bia') payload.rows = rows;

  return {
    ok: true,
    sheet_name: sh.getName(),
    mold: mold,
    version: meta.version || 0,
    last_sync: meta.last_sync || '',
    has_so_ban: colMap.so_ban !== undefined,
    sheet_columns: sheetColumns,
    payload: payload
  };
}

/**
 * QUÉT TRÙNG LIÊN TAB TOÀN BỘ FILE GOOGLE SHEETS:
 * Điều kiện: TRÙNG Số, ký hiệu văn bản VÀ Trích yếu giống > DUP_SIMILARITY_THRESHOLD.
 */
function handleScanAllDuplicates(focusSheetName, paintSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allSheets = ss.getSheets();
  var byCode = {};
  var sheetInfoMap = {};

  for (var s = 0; s < allSheets.length; s++) {
    var sh = allSheets[s];
    var sName = sh.getName();
    if (sName === 'TONG_HOP_LOC_TRUNG' || sName.indexOf('_META') === 0 || sName.indexOf('__') === 0) continue;
    var det = detectHeaderRow(sh, 'mlvb');
    if (!det.colMap || det.colMap.so_ky_hieu === undefined) continue;

    var lastRow = sh.getLastRow();
    var lastCol = Math.min(sh.getMaxColumns(), Math.max(sh.getLastColumn(), 1));
    var visibleCols = Math.min(10, lastCol);
    sheetInfoMap[sName] = { sh: sh, headerRow: det.headerRow, lastRow: lastRow, visibleCols: visibleCols, dupRows: {} };
    if (lastRow <= det.headerRow) continue;

    // Dùng getValues() nhanh hơn getDisplayValues() gấp ~4 lần khi quét 200+ Tab
    var vals = sh.getRange(det.headerRow + 1, 1, lastRow - det.headerRow, lastCol).getValues();
    var cCode = det.colMap.so_ky_hieu;
    var cTitle = det.colMap.trich_yeu;
    var cDate = det.colMap.ngay_thang;
    var cId = det.colMap._row_id;

    for (var r = 0; r < vals.length; r++) {
      var codeRaw = (cCode < vals[r].length) ? String(vals[r][cCode] || '').trim() : '';
      var code = normCode(codeRaw);
      if (!code || code === '//') continue;

      var titleRaw = (cTitle !== undefined && cTitle < vals[r].length) ? String(vals[r][cTitle] || '').trim() : '';
      var dateRaw = (cDate !== undefined && cDate < vals[r].length) ? String(vals[r][cDate] || '').trim() : '';
      var rowId = (cId !== undefined && cId < vals[r].length && String(vals[r][cId] || '').trim())
        ? String(vals[r][cId]).trim()
        : ('sr_' + sh.getSheetId() + '_' + (det.headerRow + 1 + r));

      if (!byCode[code]) byCode[code] = [];
      byCode[code].push({
        sheet: sName,
        sheet_row: det.headerRow + 1 + r,
        row_id: rowId,
        code: codeRaw,
        title: titleRaw,
        date: dateRaw
      });
    }
  }

  var conflicts = [];
  var pairCount = 0;

  for (var codeKey in byCode) {
    var arr = byCode[codeKey];
    if (arr.length < 2) continue;
    for (var i = 0; i < arr.length; i++) {
      for (var j = i + 1; j < arr.length; j++) {
        var a = arr[i];
        var b = arr[j];
        var sim = titleSimilarity(a.title, b.title);
        if (sim > DUP_SIMILARITY_THRESHOLD) {
          pairCount++;
          var pct = Math.round(sim * 100);
          if (sheetInfoMap[a.sheet]) sheetInfoMap[a.sheet].dupRows[a.sheet_row] = true;
          if (sheetInfoMap[b.sheet]) sheetInfoMap[b.sheet].dupRows[b.sheet_row] = true;

          if (!focusSheetName) {
            conflicts.push({
              row_id: a.row_id,
              sheet: a.sheet,
              sheet_row: a.sheet_row,
              code: a.code,
              title: a.title,
              match_sheet: b.sheet,
              match_row: b.sheet_row,
              match_title: b.title,
              similarity: pct,
              cross_sheet: a.sheet !== b.sheet
            });
          } else {
            if (a.sheet === focusSheetName) {
              conflicts.push({
                row_id: a.row_id,
                sheet_row: a.sheet_row,
                code: a.code,
                title: a.title,
                match_sheet: b.sheet,
                match_row: b.sheet_row,
                match_title: b.title,
                similarity: pct,
                cross_sheet: a.sheet !== b.sheet
              });
            }
            if (b.sheet === focusSheetName) {
              conflicts.push({
                row_id: b.row_id,
                sheet_row: b.sheet_row,
                code: b.code,
                title: b.title,
                match_sheet: a.sheet,
                match_row: a.sheet_row,
                match_title: a.title,
                similarity: pct,
                cross_sheet: a.sheet !== b.sheet
              });
            }
          }
        }
      }
    }
  }

  // Tô đỏ dòng trùng nhưng GIỮ NGUYÊN màu nền thủ công của nhóm ở các dòng không trùng
  if (paintSheet) {
    for (var sn in sheetInfoMap) {
      var info = sheetInfoMap[sn];
      if (info.lastRow <= info.headerRow || info.visibleCols <= 0) continue;
      var numRows = info.lastRow - info.headerRow;
      var rng = info.sh.getRange(info.headerRow + 1, 1, numRows, info.visibleCols);
      var curBgs = rng.getBackgrounds();
      var curFgs = rng.getFontColors();
      var changed = false;

      for (var rIdx = 0; rIdx < numRows; rIdx++) {
        var actualRow = info.headerRow + 1 + rIdx;
        var isDup = Boolean(info.dupRows[actualRow]);
        for (var cIdx = 0; cIdx < info.visibleCols; cIdx++) {
          var bg = String(curBgs[rIdx][cIdx] || '').toLowerCase();
          if (isDup) {
            if (bg !== DUP_BG_COLOR) {
              curBgs[rIdx][cIdx] = DUP_BG_COLOR;
              curFgs[rIdx][cIdx] = DUP_FG_COLOR;
              changed = true;
            }
          } else if (bg === DUP_BG_COLOR) {
            curBgs[rIdx][cIdx] = '#ffffff';
            curFgs[rIdx][cIdx] = '#000000';
            changed = true;
          }
        }
      }
      if (changed) {
        rng.setBackgrounds(curBgs);
        rng.setFontColors(curFgs);
      }
    }
  }

  return {
    ok: true,
    focus_sheet: focusSheetName || '',
    total_sheets_scanned: Object.keys(sheetInfoMap).length,
    conflict_count: focusSheetName ? conflicts.length : pairCount,
    conflicts: conflicts
  };
}

function handleLoadSheet(sheetName, withDup, sheetId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = (sheetName || sheetId) ? findSheetSmart(ss, sheetName, sheetId) : ss.getSheets()[0];
  if (!sh) return { ok: false, error: 'Không tìm thấy Tab "' + sheetName + '" (hãy bấm ↻ Làm mới danh sách Tab)' };
  var data = readSheetData(sh);
  if (withDup && data.mold === 'mlvb') {
    var scan = handleScanAllDuplicates(sh.getName(), false);
    data.cross_conflicts = scan.conflicts || [];
    data.total_sheets_scanned = scan.total_sheets_scanned || 1;
  } else {
    data.cross_conflicts = [];
  }
  return data;
}

/**
 * v3.16: Parse ma trận ô thô (từ Sheets.Spreadsheets.Values.batchGet FORMATTED_VALUE)
 * thành đúng cấu trúc trả về của readSheetData(sh) mà KHÔNG cần gọi SpreadsheetApp!
 */
function normalizeFormattedCellForBatch(v, tz) {
  var s = formatCellValueFast(v, tz);
  // Chuẩn hóa nhẹ ngày ISO yyyy-mm-dd -> dd/mm/yyyy nếu Sheet để định dạng ISO
  var mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (mIso) {
    var dd = ('0' + mIso[3]).slice(-2);
    var mm = ('0' + mIso[2]).slice(-2);
    return dd + '/' + mm + '/' + mIso[1];
  }
  return s;
}

function parseSheetMatrixData(grid, sheetName, sheetId, meta, tz) {
  meta = (meta && typeof meta === 'object') ? meta : {};
  var mold = (meta.mold && MOLD_SCHEMAS[meta.mold]) ? meta.mold : 'mlvb';
  var schema = MOLD_SCHEMAS[mold];
  var isEmptyGrid = !grid || grid.length === 0 || (grid.length === 1 && (!grid[0] || grid[0].length === 0 || (grid[0].length === 1 && grid[0][0] === '')));
  var lastRow = isEmptyGrid ? 0 : grid.length;
  var lastCol = 0;
  for (var lc = 0; lc < Math.min(lastRow, 15); lc++) {
    if (grid[lc] && grid[lc].length > lastCol) lastCol = grid[lc].length;
  }

  var maxScan = Math.min(10, lastRow);
  var bestRow = 2;
  var bestHits = 0;
  var bestMap = null;
  for (var hr = 0; hr < maxScan; hr++) {
    var hVals = grid[hr] || [];
    var hMap = {};
    var contentHits = 0;
    for (var hc = 0; hc < hVals.length; hc++) {
      var hk = mapHeaderToKey(normalizeFormattedCellForBatch(hVals[hc], tz), mold);
      if (hk && hMap[hk] === undefined) {
        hMap[hk] = hc;
        if (hk.indexOf('_') !== 0) contentHits++;
      }
    }
    if (contentHits > bestHits) {
      bestHits = contentHits;
      bestRow = hr + 1;
      bestMap = hMap;
    }
  }

  var headerRow = bestHits >= 2 ? bestRow : 2;
  var colMap = bestHits >= 2 ? bestMap : null;
  if (!colMap) {
    colMap = {};
    for (var i = 0; i < schema.keys.length; i++) colMap[schema.keys[i]] = i;
  }

  var sheetColumns = [];
  if (lastRow >= headerRow && lastCol > 0) {
    var hdrRowRaw = grid[headerRow - 1] || [];
    var colEntries = [];
    for (var ck in colMap) {
      if (ck === '_row_id' || ck === '_updated_by' || ck === '_updated_at' || ck === '_row_type') continue;
      colEntries.push({ key: ck, idx: colMap[ck] });
    }
    colEntries.sort(function(a, b) { return a.idx - b.idx; });
    for (var ce = 0; ce < colEntries.length; ce++) {
      var entry = colEntries[ce];
      var lbl = (entry.idx < hdrRowRaw.length) ? normalizeFormattedCellForBatch(hdrRowRaw[entry.idx], tz) : entry.key;
      var kOut = (entry.key === '_stt') ? 'stt' : entry.key;
      sheetColumns.push({
        key: kOut,
        label: (kOut === 'stt' && (!lbl || normVN(lbl).indexOf('thu tu') >= 0)) ? 'Số\nTT' : (lbl || kOut),
        align: (kOut === 'trich_yeu' || kOut === 'noi_dung' || kOut === 'ten_dvbq') ? 'left' : 'center',
        is_stt: kOut === 'stt'
      });
    }
  }

  var rows = [];
  var shIdStr = (sheetId !== undefined && sheetId !== null && String(sheetId) !== '') ? String(sheetId) : '0';
  if (lastRow > headerRow && lastCol > 0) {
    for (var r = headerRow; r < lastRow; r++) {
      var rawArr = grid[r] || [];
      var arr = [];
      for (var ci = 0; ci < rawArr.length; ci++) arr.push(normalizeFormattedCellForBatch(rawArr[ci], tz));
      if (r === headerRow && isColIndexRow(arr)) continue;
      var obj = { _sheet_row: r + 1 };
      var hasContent = false;
      for (var key in colMap) {
        if (key === '_stt') continue;
        var colIdx = colMap[key];
        var val = (colIdx < arr.length) ? arr[colIdx] : '';
        if (key === '_row_type') {
          obj.is_group = (val.toUpperCase() === 'MỤC' || val.toUpperCase() === 'GROUP');
        } else {
          obj[key] = val;
          if (val && key.indexOf('_') !== 0) hasContent = true;
        }
      }
      if (!hasContent) continue;
      if (!String(obj.tong_trang || '').trim()) {
        var stR = parseLeadingInt(obj.so_trang);
        var sbR = parseLeadingInt(obj.so_ban);
        if (stR > 0 && sbR > 0) obj.tong_trang = String(stR * sbR);
      }
      if (!obj._row_id) obj._row_id = 'sr_' + shIdStr + '_' + (r + 1);
      rows.push(obj);
    }
  }

  var payload = {};
  for (var mk in meta) {
    if (mk !== 'mold' && mk !== 'version' && mk !== 'last_sync' && mk !== 'header_row' && mk !== 'row_count' && mk !== 'is_clone_master') {
      payload[mk] = meta[mk];
    }
  }

  if (mold === 'bia' && rows.length > 0) {
    for (var b = 0; b < rows.length; b++) {
      var fName = normVN(rows[b].field);
      var fVal = rows[b].value || '';
      if (fName.indexOf('phong so') >= 0) payload.phong_so = fVal;
      else if (fName.indexOf('muc luc') >= 0 || fName.indexOf('mlhs') >= 0) payload.mlhs = fVal;
      else if (fName.indexOf('so trang') >= 0) payload.so_trang = fVal;
      else if (fName.indexOf('thoi han') >= 0) payload.thoi_han = fVal;
    }
  }

  var detectedTitle = '';
  if (headerRow >= 2 && lastRow >= 1) {
    var topLimit = Math.min(headerRow - 1, lastRow);
    for (var trI = 0; trI < topLimit && !detectedTitle; trI++) {
      var topRow = grid[trI] || [];
      var topCols = Math.min(12, topRow.length);
      for (var tcI = 0; tcI < topCols; tcI++) {
        var tv = normalizeFormattedCellForBatch(topRow[tcI], tz);
        if (tv && tv.indexOf('MOLD:') !== 0 && !/^Bảng_\d+$/i.test(tv)) {
          detectedTitle = tv;
          break;
        }
      }
    }
  }
  if (detectedTitle) payload.sheet_title = detectedTitle;
  if (!payload.titles && detectedTitle) {
    payload.titles = [
      { text: 'MỤC LỤC TÀI LIỆU VĂN BẢN', bold: true, size: 14, align: 'center' },
      { text: detectedTitle, bold: true, size: 14, align: 'center' }
    ];
  }

  if (mold === 'dangay' || mold === 'nhanhop') payload.labels = rows;
  else if (mold !== 'bia') payload.rows = rows;

  return {
    ok: true,
    sheet_name: sheetName,
    sheet_id: sheetId,
    mold: mold,
    version: meta.version || 0,
    last_sync: meta.last_sync || '',
    has_so_ban: colMap.so_ban !== undefined,
    sheet_columns: sheetColumns,
    payload: payload
  };
}

/**
 * v3.16: Đọc gộp tối đa 30 Tab đầy đủ trong 1 RPC Sheets.Spreadsheets.Values.batchGet (A1:P)
 * - 0 lần gọi SpreadsheetApp khi bật Google Sheets API (nhanh gấp 30-40 lần cho 286+ hồ sơ!)
 * - Tự chia đôi nhị phân khi có tab lỗi tên + tự fallback theo sheet_id cho đúng tab lỗi đó.
 */
function handleLoadSheetsBatch(body) {
  var rawTabs = (body && Array.isArray(body.tabs)) ? body.tabs : [];
  var apiEnabled = hasSheetsAdvancedApi();
  if (!rawTabs.length) {
    return { ok: true, gas_version: GAS_VERSION, sheets_api_enabled: apiEnabled, used_sheets_api: false, items: [] };
  }

  var tabs = [];
  var cap = Math.min(30, rawTabs.length);
  for (var i = 0; i < cap; i++) {
    var it = rawTabs[i];
    if (typeof it === 'string') tabs.push({ name: it, sheet_id: null });
    else if (it && typeof it === 'object') tabs.push({ name: String(it.name !== undefined ? it.name : (it.sheet_name || '')), sheet_id: it.sheet_id });
  }

  var ssId = getCachedSpreadsheetId(body);
  var tz = getCachedTimeZone();
  var allProps = {};
  try { allProps = getSheetMetaStore().getProperties() || {}; } catch (_) {}

  var getMetaForTab = function(name, sid) {
    var raw = '';
    if (sid !== undefined && sid !== null && String(sid) !== '') raw = allProps['META_ID_' + String(sid)] || '';
    if (!raw && name) raw = allProps['META_' + name] || '';
    if (!raw) return {};
    try { return JSON.parse(raw) || {}; } catch (_) { return {}; }
  };

  var items = [];
  var usedApi = false;
  var fallbackTabs = [];

  if (apiEnabled && ssId) {
    var names = [];
    var tabByPos = [];
    for (var k = 0; k < tabs.length; k++) {
      if (tabs[k].name && tabs[k].name.trim()) {
        names.push(tabs[k].name);
        tabByPos.push(tabs[k]);
      } else {
        fallbackTabs.push(tabs[k]);
      }
    }
    if (names.length) {
      var batchRes = fetchRangesBatchSafe(ssId, names, 'A1:P');
      usedApi = true;
      for (var b = 0; b < batchRes.length; b++) {
        var br = batchRes[b];
        var tInfo = tabByPos[b];
        if (br && br.ok) {
          var parsed = parseSheetMatrixData(br.values || [], tInfo.name, tInfo.sheet_id, getMetaForTab(tInfo.name, tInfo.sheet_id), tz);
          parsed.requested_name = tInfo.name;
          items.push(parsed);
        } else {
          fallbackTabs.push(tInfo);
        }
      }
    }
  } else {
    fallbackTabs = tabs;
  }

  // Fallback chỉ cho các tab lỗi tên (đổi tên trên Sheet) hoặc khi chưa bật Sheets API
  if (fallbackTabs.length) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    for (var f = 0; f < fallbackTabs.length; f++) {
      var ft = fallbackTabs[f];
      try {
        var sh = findSheetSmart(ss, ft.name, ft.sheet_id);
        if (!sh) {
          items.push({ ok: false, requested_name: ft.name, sheet_name: ft.name, error: 'Không tìm thấy Tab "' + ft.name + '"' });
          continue;
        }
        var d = readSheetData(sh);
        d.requested_name = ft.name;
        d.sheet_id = sh.getSheetId();
        items.push(d);
      } catch (err) {
        items.push({ ok: false, requested_name: ft.name, sheet_name: ft.name, error: String(err) });
      }
    }
  }

  return {
    ok: true,
    gas_version: GAS_VERSION,
    sheets_api_enabled: apiEnabled,
    used_sheets_api: usedApi,
    spreadsheet_id: ssId,
    items: items
  };
}

/**
 * Ghi dữ liệu vào Sheet AN TOÀN TUYỆT ĐỐI (Atomic Write):
 * - Ghi theo ĐÚNG vị trí cột thực tế (colMap), không động tiêu đề gốc.
 * - Ép kiểu Number cho các cột số (_stt, so_trang, so_ban, _tong_trang).
 * - Ghi setValues() TRƯỚC → CHỈ xóa dòng dư bên dưới SAU KHI ghi thành công!
 */
function colIdxToLetter(idx) {
  var s = '';
  var n = idx + 1;
  while (n > 0) {
    var rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function normalizeSheetDropdownValue(key, rawVal) {
  var s = String(rawVal !== undefined && rawVal !== null ? rawVal : '').normalize('NFC').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  var low = s.toLowerCase();
  if (key === 'ban_goc_chinh') {
    if (low === 'bản gốc' || low === 'ban goc' || low === 'bg' || low === 'gốc' || low === 'goc') return 'Bản gốc';
    if (low === 'bản chính' || low === 'ban chinh' || low === 'bc' || low === 'chính' || low === 'chinh') return 'Bản chính';
    return s;
  }
  if (key === 'ban_sao') {
    if (low === 'bản sao' || low === 'ban sao' || low === 'bs' || low === 'sao') return 'Bản sao';
    return s;
  }
  if (key === 'do_mat') {
    if (low === 'mật' || low === 'mat' || low === 'm') return 'Mật';
    if (low === 'tối mật' || low === 'toi mat' || low === 'tm') return 'Tối Mật';
    if (low === 'tuyệt mật' || low === 'tuyet mat') return 'Tuyệt Mật';
    return s;
  }
  if (key === 'ghi_chu') {
    if (low === 'chưa đóng dấu' || low === 'chua dong dau') return 'Chưa đóng dấu';
    if (low === 'chưa ký' || low === 'chua ky') return 'Chưa ký';
    if (low === 'khỏa' || low === 'khoa') return 'Khỏa';
    if (low === 'photo') return 'Photo';
    return s;
  }
  return s;
}

function writeRowsToSheet(sh, mold, rows, meta, newVersion, userName) {
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var ts = nowStr();
  var stamp = (userName || 'Web') + ' · ' + ts;

  var det = detectHeaderRow(sh, mold);
  var headerRow = det.headerRow;
  var colMap = det.colMap;

  if (!colMap) {
    if (sh.getLastRow() > 0) {
      throw new Error('Không nhận diện được dòng tiêu đề cột của Tab "' + sh.getName() + '" — đã dừng đồng bộ để bảo vệ dữ liệu gốc!');
    }
    initSheetStructure(sh, mold, meta, userName);
    headerRow = 2;
    colMap = {};
    for (var sIdx = 0; sIdx < schema.keys.length; sIdx++) colMap[schema.keys[sIdx]] = sIdx;
  }

  // Tuyệt đối KHÔNG tạo thêm cột kỹ thuật (_row_id, _updated_by, _updated_at) và KHÔNG ghi đè cột K (Số hộp) / L (Số ĐVBQ)!
  var cleanColMap = {};
  var totalCols = 0;
  for (var ck in colMap) {
    if (ck === '_row_id' || ck === '_updated_by' || ck === '_updated_at') continue;
    cleanColMap[ck] = colMap[ck];
    if (colMap[ck] + 1 > totalCols) totalCols = colMap[ck] + 1;
  }
  colMap = cleanColMap;
  if (totalCols < 1) totalCols = schema.keys.length;
  if (sh.getMaxColumns() < totalCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), totalCols - sh.getMaxColumns());
  }

  // Giữ nguyên dòng số thứ tự cột (1, 2, 3... 10) ngay dưới dòng tiêu đề nếu có
  var dataStartRow = headerRow + 1;
  if (mold !== 'bia' && sh.getLastRow() >= headerRow + 1) {
    var probeRow = sh.getRange(headerRow + 1, 1, 1, Math.min(totalCols, 10)).getValues()[0];
    var seqMatch = 0;
    for (var pi = 0; pi < probeRow.length; pi++) {
      if (String(probeRow[pi]).trim() === String(pi + 1)) seqMatch++;
    }
    if (seqMatch >= 5) dataStartRow = headerRow + 2;
  }

  var matrix = [];
  if (mold === 'bia') {
    var biaItems = [
      { field: 'Phông số', value: meta.phong_so || '' },
      { field: 'Mục lục HS số', value: meta.mlhs || '' },
      { field: 'Số trang', value: meta.so_trang || '' },
      { field: 'Thời hạn BQ', value: meta.thoi_han || '' }
    ];
    for (var bi = 0; bi < biaItems.length; bi++) {
      var bRow = new Array(totalCols).fill('');
      if (colMap.field !== undefined) bRow[colMap.field] = biaItems[bi].field;
      if (colMap.value !== undefined) bRow[colMap.value] = biaItems[bi].value;
      if (colMap._updated_by !== undefined) bRow[colMap._updated_by] = userName || 'Web';
      if (colMap._updated_at !== undefined) bRow[colMap._updated_at] = ts;
      matrix.push(bRow);
    }
  } else {
    var stt = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i] || {};
      var rowArr = new Array(totalCols).fill('');
      if (!r.is_group) stt++;

      for (var key in colMap) {
        var cIdx = colMap[key];
        if (key === '_stt') {
          rowArr[cIdx] = r.is_group ? '' : stt;
        } else if (key === '_row_type') {
          rowArr[cIdx] = r.is_group ? 'MỤC' : 'HS';
        } else if (key === 'so_trang' || key === 'so_ban') {
          var rawNum = String(r[key] !== undefined && r[key] !== null ? r[key] : '').trim();
          rowArr[cIdx] = /^\d+$/.test(rawNum) ? Number(rawNum) : rawNum;
        } else if (key === 'tong_trang') {
          var sheetRowNum = dataStartRow + i;
          if (colMap.so_trang !== undefined && colMap.so_ban !== undefined) {
            // Preserve live Google Sheets formula (e.g. =F5*H5) so manual edits on Sheet auto-recalculate!
            rowArr[cIdx] = '=' + colIdxToLetter(colMap.so_trang) + sheetRowNum + '*' + colIdxToLetter(colMap.so_ban) + sheetRowNum;
          } else {
            var st = parseLeadingInt(r.so_trang);
            var sb = parseLeadingInt(r.so_ban);
            var manualTot = parseLeadingInt(r.tong_trang);
            rowArr[cIdx] = (st > 0 && sb > 0) ? (st * sb) : (manualTot > 0 ? manualTot : '');
          }
        } else if (key === 'ban_goc_chinh' || key === 'ban_sao' || key === 'do_mat' || key === 'ghi_chu') {
          rowArr[cIdx] = normalizeSheetDropdownValue(key, r[key]);
        } else {
          rowArr[cIdx] = (r[key] !== undefined && r[key] !== null) ? String(r[key]) : '';
        }
      }
      matrix.push(rowArr);
    }
  }

  var prevLast = sh.getLastRow();

  // BƯỚC 1: GHI DỮ LIỆU MỚI TRƯỚC (chỉ ghi đúng vùng dữ liệu 1..totalCols, KHÔNG chạm cột K/L!)
  if (matrix.length > 0) {
    var rng = sh.getRange(dataStartRow, 1, matrix.length, totalCols);
    try {
      var textKeys = ['so_ky_hieu', 'ngay_thang', 'ngay', 'so_trang'];
      for (var tk = 0; tk < textKeys.length; tk++) {
        var tc = colMap[textKeys[tk]];
        if (tc !== undefined) {
          sh.getRange(dataStartRow, tc + 1, matrix.length, 1).setNumberFormat('@');
        }
      }
    } catch (_) {}
    rng.setValues(matrix);

    // Đóng đường viền, chuẩn font Times New Roman, căn lề & tự xuống dòng cho các cột hiển thị
    try {
      var visCols = totalCols;
      if (visCols > 0) {
        var visRng = sh.getRange(dataStartRow, 1, matrix.length, visCols);
        visRng.setFontFamily('Times New Roman')
          .setFontSize(10)
          .setVerticalAlignment('middle')
          .setWrap(true);
        if (matrix.length <= 4000) {
          visRng.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
        } else {
          visRng.setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
        }
        var centerKeys = {
          '_stt': 1, 'so_ky_hieu': 1, 'ngay_thang': 1, 'so_trang': 1,
          'ban_goc_chinh': 1, 'ban_sao': 1, 'ban_chinh_sao': 1, 'do_mat': 1,
          'so_ban': 1, 'tong_trang': 1, 'hop': 1, 'so_hoso': 1,
          'so_dvbq': 1, 'so_to': 1, 'so_hop': 1, 'so_tai_lieu': 1, 'thoi_han': 1, 'ngay': 1
        };
        for (var ak in colMap) {
          var aCol = colMap[ak] + 1;
          if (aCol > visCols) continue;
          sh.getRange(dataStartRow, aCol, matrix.length, 1).setHorizontalAlignment(centerKeys[ak] ? 'center' : 'left');
        }
      }
    } catch (_) {}
  }

  // BƯỚC 2: CHỈ XÓA CÁC DÒNG DƯ NẰM STRICTLY BÊN DƯỚI DỮ LIỆU VỪA GHI THÀNH CÔNG (chỉ trong vùng 1..totalCols)
  var newLast = dataStartRow + matrix.length - 1;
  if (prevLast > newLast) {
    sh.getRange(newLast + 1, 1, prevLast - newLast, totalCols).clearContent();
  }

  meta.mold = mold;
  meta.version = newVersion;
  meta.last_sync = stamp;
  meta.row_count = matrix.length;
  saveSheetMeta(sh, meta);
  invalidateTabSummaryCache(sh.getName(), sh.getParent ? sh.getParent().getId() : null);
  return { version: newVersion, last_sync: stamp };
}

function handleSyncSheet(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetNameRaw = String(body.sheet_name || '');
  var sheetId = body.sheet_id;
  var mold = body.mold || 'mlvb';
  if (!MOLD_SCHEMAS[mold]) mold = 'mlvb';
  var userName = String(body.user_name || 'Ẩn danh').trim();
  var payload = body.payload || {};
  var fullReplace = Boolean(body.full_replace);
  var dirtyIds = {};
  (body.dirty_ids || []).forEach(function(id) { dirtyIds[id] = true; });
  var deletedIds = {};
  (body.deleted_ids || []).forEach(function(id) { deletedIds[id] = true; });

  var resultObj = null;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = findSheetSmart(ss, sheetNameRaw, sheetId);
    if (!sh) {
      sh = ss.insertSheet(sheetNameRaw.trim() || ('HoSo_' + Date.now()));
      initSheetStructure(sh, mold, payload, userName);
    }

    var existingMeta = loadSheetMeta(sh);
    if (existingMeta && existingMeta.is_clone_master) {
      return {
        ok: false,
        error: 'Tab "' + sh.getName() + '" là bảng TỔNG HỢP LỌC TRÙNG (chỉ đọc) — hãy sửa trên các Tab gốc rồi bấm "Gộp lọc trùng" lại để tránh mất cột Nguồn (Tab).'
      };
    }

    var current = readSheetData(sh);
    var nextVersion = (current.version || 0) + 1;
    var ts = nowStr();
    var mergedMeta = buildMetaJson(mold, payload);

    if (mold === 'bia') {
      var infoBia = writeRowsToSheet(sh, mold, [], mergedMeta, nextVersion, userName);
      resultObj = {
        ok: true,
        sheet_name: sh.getName(),
        mold: mold,
        version: infoBia.version,
        last_sync: infoBia.last_sync,
        payload: mergedMeta
      };
    } else {
      var rawIncoming = (mold === 'dangay' || mold === 'nhanhop') ? (payload.labels || []) : (payload.rows || []);
      var incomingRows = rawIncoming.filter(function(r) {
        if (!r) return false;
        if (r.is_group) return Boolean(String(r.ten_dvbq || '').trim());
        for (var rk in r) {
          if (rk.indexOf('_') === 0 || rk === 'is_group') continue;
          if (String(r[rk] || '').trim() !== '') return true;
        }
        return false;
      });
      var serverRows = (mold === 'dangay' || mold === 'nhanhop') ? (current.payload.labels || []) : (current.payload.rows || []);

      // KHÓA CHỐNG XÓA TRẮNG KHI WEB GỬI BẢNG RỖNG
      if (incomingRows.length === 0 && serverRows.length > 0 && Object.keys(deletedIds).length === 0) {
        resultObj = {
          ok: true,
          sheet_name: sh.getName(),
          mold: mold,
          version: current.version || 0,
          last_sync: current.last_sync || '',
          payload: current.payload
        };
      } else {
        var finalRows = [];
        if (fullReplace || serverRows.length === 0) {
          for (var i = 0; i < incomingRows.length; i++) {
            var r = incomingRows[i];
            if (!r._row_id) r._row_id = genId();
            if (!r._updated_by || dirtyIds[r._row_id] || fullReplace) {
              r._updated_by = userName;
              r._updated_at = ts;
            }
            finalRows.push(r);
          }
        } else {
          var serverMap = {};
          for (var s = 0; s < serverRows.length; s++) {
            var sr = serverRows[s];
            if (sr._row_id && !deletedIds[sr._row_id]) serverMap[sr._row_id] = sr;
          }
          var seen = {};
          for (var j = 0; j < incomingRows.length; j++) {
            var ir = incomingRows[j];
            if (!ir._row_id) ir._row_id = genId();
            if (deletedIds[ir._row_id]) continue;
            seen[ir._row_id] = true;
            if (dirtyIds[ir._row_id] || !serverMap[ir._row_id]) {
              ir._updated_by = userName;
              ir._updated_at = ts;
              finalRows.push(ir);
            } else {
              finalRows.push(serverMap[ir._row_id]);
            }
          }
          for (var t = 0; t < serverRows.length; t++) {
            var tr = serverRows[t];
            if (tr._row_id && !seen[tr._row_id] && !deletedIds[tr._row_id]) {
              finalRows.push(tr);
            }
          }
        }

        // KHÓA CHỐNG XÓA TOÀN BỘ TAB ĐANG CÓ DỮ LIỆU
        if (serverRows.length > 1 && finalRows.length === 0) {
          resultObj = {
            ok: false,
            error: 'Đã chặn đồng bộ vì thao tác này sẽ xóa toàn bộ ' + serverRows.length + ' dòng đang có trên Tab "' + sh.getName() + '"! Hãy bấm "Tải từ Sheet" trước.'
          };
        } else {
          var info = writeRowsToSheet(sh, mold, finalRows, mergedMeta, nextVersion, userName);
          var outPayload = {};
          for (var k in mergedMeta) outPayload[k] = mergedMeta[k];
          if (mold === 'dangay' || mold === 'nhanhop') outPayload.labels = finalRows;
          else outPayload.rows = finalRows;

          resultObj = {
            ok: true,
            sheet_name: sh.getName(),
            mold: mold,
            version: info.version,
            last_sync: info.last_sync,
            payload: outPayload
          };
        }
      }
    }
  } finally {
    // Nhả Lock ngay sau khi ghi xong để không chặn 7 người còn lại khi chạy bước quét trùng!
    lock.releaseLock();
  }

  return resultObj;
}

/**
 * Gộp (clone) TOÀN BỘ các Tab trong file Google Sheets vào 1 Tab mới duy nhất
 * để xem tập trung và TÔ ĐỎ toàn bộ các dòng bị trùng (có cột Nguồn ghi rõ Tab gốc).
 */
function classifyCloneRowTerm(dateStr, skh, tabName) {
  var TERM_ORDER = {
    '1995-2000': 0, '2000-2005': 1, '2005-2010': 2,
    '2010-2015': 3, '2015-2020': 4, '2020-2025': 5, '2025-2030': 6
  };
  var dates = extractDatesFromTextGAS(dateStr || '');
  var minTs = dates.length ? dates[0].ts : Number.MAX_SAFE_INTEGER;
  for (var di = 1; di < dates.length; di++) {
    if (dates[di].ts < minTs) minTs = dates[di].ts;
  }

  var numM = String(skh || '').match(/^\s*(\d+)/);
  var docNum = numM ? parseInt(numM[1], 10) : null;
  var term = '';

  if (minTs < Number.MAX_SAFE_INTEGER) {
    var dt = new Date(minTs);
    var y = dt.getFullYear();
    var mo = dt.getMonth() + 1;
    var day = dt.getDate();
    if (y < 2000) term = '1995-2000';
    else if (y === 2000 || y === 2005 || y === 2010 || y === 2015 || y === 2020 || y === 2025) {
      var prevTerm = (y - 5) + '-' + y;
      var nextTerm = y + '-' + (y + 5);
      if (mo <= 7) term = prevTerm;
      else if (mo >= 10) term = nextTerm;
      else if (mo === 8) {
        if (docNum !== null) term = (docNum <= 35 && day >= 5) ? nextTerm : prevTerm;
        else term = (day >= 10) ? nextTerm : prevTerm;
      } else {
        term = (docNum !== null && docNum >= 50) ? prevTerm : nextTerm;
      }
    } else {
      var base = Math.floor(y / 5) * 5;
      term = base + '-' + (base + 5);
    }
  } else {
    var up = String(tabName || '').normalize('NFC').toUpperCase();
    if (/1995\s*[-–]\s*2000|95\s*[-–]\s*00|97\s*[-–]\s*2000|\b199[5-9]\b/.test(up)) term = '1995-2000';
    else if (/2000\s*[-–]\s*2005|00\s*[-–]\s*05|\b200[1-4]\b/.test(up)) term = '2000-2005';
    else if (/2005\s*[-–]\s*2010|05\s*[-–]\s*10|205\s*[-–]\s*210|\b200[6-9]\b/.test(up)) term = '2005-2010';
    else if (/2010\s*[-–]\s*2015|10\s*[-–]\s*15|\b201[1-4]\b/.test(up)) term = '2010-2015';
    else if (/2015\s*[-–]\s*2020|15\s*[-–]\s*20|16\s*[-–]\s*20|\b201[6-9]\b/.test(up)) term = '2015-2020';
    else if (/2020\s*[-–]\s*2025|20\s*[-–]\s*25|\b202[1-4]\b/.test(up)) term = '2020-2025';
    else if (/2025\s*[-–]\s*2030|25\s*[-–]\s*30|\b202[6-9]\b/.test(up)) term = '2025-2030';
    else term = 'KHÔNG RÕ';
  }

  return {
    term: term,
    termOrd: (TERM_ORDER[term] !== undefined) ? TERM_ORDER[term] : 98,
    minTs: minTs,
    docNum: (docNum !== null) ? docNum : 999999
  };
}

function handleCloneAllToMaster(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ssId = ss.getId();
  var targetName = String((body && body.target_name) || 'TONG_HOP_LOC_TRUNG').trim() || 'TONG_HOP_LOC_TRUNG';
  var userName = String((body && body.user_name) || 'Web').trim();
  var tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';

  // Đọc toàn bộ metadata 1 lần duy nhất
  var allProps = {};
  try { allProps = getSheetMetaStore().getProperties() || {}; } catch (_) {}

  var cellStr = function(v) {
    if (v === null || v === undefined || v === '') return '';
    if (v instanceof Date) return Utilities.formatDate(v, tz, 'dd/MM/yyyy');
    return String(v).trim();
  };

  // TỐI ƯU SIÊU TỐC: Dùng Google Sheets API batchGet (40 Tab/lượt) thay vì gọi sh.getDataRange() từng Tab!
  var tabGrids = []; // [{ name, mold, grid }]
  var useFastApi = false;
  if (hasSheetsAdvancedApi()) {
    try {
      var metaResp = Sheets.Spreadsheets.get(ssId, {
        fields: 'sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))'
      });
      var apiSheets = (metaResp && Array.isArray(metaResp.sheets)) ? metaResp.sheets : [];
      var candSheets = [];
      for (var ai = 0; ai < apiSheets.length; ai++) {
        var ap = apiSheets[ai].properties || {};
        var aName = String(ap.title || '');
        if (!aName || aName === targetName || aName.indexOf('_META') === 0 || aName.indexOf('__') === 0) continue;
        var aMetaRaw = allProps['META_ID_' + ap.sheetId] || allProps['META_' + aName];
        var aMeta = {};
        if (aMetaRaw) { try { aMeta = JSON.parse(aMetaRaw); } catch (_) {} }
        var aMold = (aMeta.mold && MOLD_SCHEMAS[aMeta.mold]) ? aMeta.mold : 'mlvb';
        if (aMold === 'bia' || aMold === 'dangay' || aMold === 'nhanhop' || aMold === 'nhanhop2') continue;
        candSheets.push({ name: aName, sheet_id: ap.sheetId, mold: aMold });
      }
      var BATCH_READ = 40;
      for (var bi = 0; bi < candSheets.length; bi += BATCH_READ) {
        var slice = candSheets.slice(bi, bi + BATCH_READ);
        var sliceNames = slice.map(function(x) { return x.name; });
        var batchRes = fetchRangesBatchSafe(ssId, sliceNames, 'A1:O');
        for (var vr = 0; vr < slice.length; vr++) {
          var br = batchRes[vr];
          var g = (br && br.ok && Array.isArray(br.values)) ? br.values : null;
          if (g === null) {
            var shFb = ss.getSheetByName(slice[vr].name) || findSheetSmart(ss, slice[vr].name, slice[vr].sheet_id);
            g = shFb ? shFb.getDataRange().getValues() : [];
          }
          if (g && g.length >= 2) {
            tabGrids.push({ name: slice[vr].name, mold: slice[vr].mold, grid: g });
          }
        }
      }
      useFastApi = true;
    } catch (_) {
      tabGrids = [];
      useFastApi = false;
    }
  }

  if (!useFastApi) {
    var sheets = ss.getSheets();
    for (var s = 0; s < sheets.length; s++) {
      var sh = sheets[s];
      var sName = sh.getName();
      if (sName === targetName || sName.indexOf('_META') === 0 || sName.indexOf('__') === 0) continue;
      var rawMeta = allProps['META_ID_' + sh.getSheetId()] || allProps['META_' + sName];
      var meta = {};
      if (rawMeta) { try { meta = JSON.parse(rawMeta); } catch (_) {} }
      var mold = (meta.mold && MOLD_SCHEMAS[meta.mold]) ? meta.mold : 'mlvb';
      if (mold === 'bia' || mold === 'dangay' || mold === 'nhanhop' || mold === 'nhanhop2') continue;
      var gridFb = sh.getDataRange().getValues();
      if (gridFb && gridFb.length >= 2) {
        tabGrids.push({ name: sName, mold: mold, grid: gridFb });
      }
    }
  }

  var mergedRows = [];
  var sourceTabsCount = 0;

  for (var tg = 0; tg < tabGrids.length; tg++) {
    var tInfo = tabGrids[tg];
    var sName2 = tInfo.name;
    var mold2 = tInfo.mold;
    var grid = tInfo.grid;
    if (!grid || grid.length < 2) continue;

    var maxScan = Math.min(10, grid.length);
    var bestRowIdx = 1;
    var bestHits = 0;
    var bestMap = null;
    for (var hr = 0; hr < maxScan; hr++) {
      var hVals = grid[hr] || [];
      var hMap = {};
      var hits = 0;
      for (var hc = 0; hc < hVals.length; hc++) {
        var hk = mapHeaderToKey(hVals[hc], mold2);
        if (hk && hMap[hk] === undefined) {
          hMap[hk] = hc;
          if (hk.indexOf('_') !== 0) hits++;
        }
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestRowIdx = hr;
        bestMap = hMap;
      }
    }

    var headerIdx = (bestHits >= 2) ? bestRowIdx : 1;
    var colMap = (bestHits >= 2) ? bestMap : null;
    if (!colMap) {
      var schema = MOLD_SCHEMAS[mold2] || MOLD_SCHEMAS.mlvb;
      colMap = {};
      for (var kIdx = 0; kIdx < schema.keys.length; kIdx++) colMap[schema.keys[kIdx]] = kIdx;
    }

    var getVal = function(rowArr, k1, k2, k3, k4) {
      var c = colMap[k1];
      if (c === undefined && k2) c = colMap[k2];
      if (c === undefined && k3) c = colMap[k3];
      if (c === undefined && k4) c = colMap[k4];
      return (c !== undefined && c < rowArr.length) ? cellStr(rowArr[c]) : '';
    };

    var addedFromTab = 0;
    for (var r = headerIdx + 1; r < grid.length; r++) {
      var rowArr = grid[r];
      if (!rowArr) continue;
      if (r === headerIdx + 1 && isColIndexRow(rowArr)) continue;
      if (colMap._row_type !== undefined) {
        var rType = cellStr(rowArr[colMap._row_type]).toUpperCase();
        if (rType === 'MỤC' || rType === 'MUC' || rType === 'GROUP') continue;
      }
      var skh = getVal(rowArr, 'so_ky_hieu', 'so_hoso', 'so_dvbq');
      var ty = getVal(rowArr, 'trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung');
      var nt = getVal(rowArr, 'ngay_thang', 'thoi_gian', 'ngay');
      if (!skh && !ty && !nt) continue;

      var termInfo = classifyCloneRowTerm(nt, skh, sName2);
      addedFromTab++;
      mergedRows.push({
        nhiem_ky: termInfo.term,
        _termOrd: termInfo.termOrd,
        _minTs: termInfo.minTs,
        _docNum: termInfo.docNum,
        so_ky_hieu: skh,
        ngay_thang: nt,
        trich_yeu: ty,
        tac_gia: getVal(rowArr, 'tac_gia'),
        so_trang: getVal(rowArr, 'so_trang', 'so_to'),
        ban_chinh_sao: getVal(rowArr, 'ban_chinh_sao', 'ban_goc_chinh', 'ban_sao'),
        so_ban: getVal(rowArr, 'so_ban'),
        tong_trang: getVal(rowArr, 'tong_trang'),
        ghi_chu: getVal(rowArr, 'ghi_chu'),
        nguon_tab: sName2 + ' (dòng ' + (r + 1) + ')'
      });
    }
    if (addedFromTab > 0) sourceTabsCount++;
  }

  // SẮP XẾP CHUẨN: Nhiệm kỳ (1995-2000 -> 2025-2030) -> Ngày tháng năm tăng dần -> Số ký hiệu tăng dần -> Nguồn
  mergedRows.sort(function(a, b) {
    if (a._termOrd !== b._termOrd) return a._termOrd - b._termOrd;
    if (a._minTs !== b._minTs) return a._minTs - b._minTs;
    if (a._docNum !== b._docNum) return a._docNum - b._docNum;
    return String(a.nguon_tab || '').localeCompare(String(b.nguon_tab || ''), 'vi');
  });

  // Phát hiện tất cả dòng trùng SAU KHI ĐÃ SẮP XẾP (Mã trùng + Trích yếu giống > DUP_SIMILARITY_THRESHOLD)
  var byCode = {};
  var dupIdxMap = {};
  for (var idx = 0; idx < mergedRows.length; idx++) {
    var code = normCode(mergedRows[idx].so_ky_hieu);
    if (!code) continue;
    if (!byCode[code]) byCode[code] = [];
    byCode[code].push(idx);
  }
  for (var ck in byCode) {
    var list = byCode[ck];
    if (list.length < 2) continue;
    for (var a = 0; a < list.length; a++) {
      for (var b = a + 1; b < list.length; b++) {
        var ia = list[a];
        var ib = list[b];
        if (titleSimilarity(mergedRows[ia].trich_yeu, mergedRows[ib].trich_yeu) > DUP_SIMILARITY_THRESHOLD) {
          dupIdxMap[ia] = true;
          dupIdxMap[ib] = true;
        }
      }
    }
  }
  var dupRowCount = Object.keys(dupIdxMap).length;

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var targetSh = ss.getSheetByName(targetName);
    if (!targetSh) {
      targetSh = ss.insertSheet(targetName);
    } else {
      var existingMeta = loadSheetMeta(targetSh);
      var isSafeMaster = Boolean(existingMeta && existingMeta.is_clone_master) || targetName === 'TONG_HOP_LOC_TRUNG';
      if (!isSafeMaster && targetSh.getLastRow() > 0) {
        return {
          ok: false,
          error: '⛔ Đã chặn để bảo vệ dữ liệu: Tab "' + targetName + '" đang chứa dữ liệu gốc! Hãy đặt tên Tab mới khác (vd: TONG_HOP_LOC_TRUNG).'
        };
      }
      try {
        var oldFilter = targetSh.getFilter();
        if (oldFilter) oldFilter.remove();
      } catch (_) {}
      targetSh.clear();
    }

    var headers = ['STT', 'Nhiệm kỳ', 'Số, ký hiệu\nvăn bản', 'Ngày tháng\nvăn bản', 'Trích yếu\nnội dung văn bản', 'Tác giả', 'Số trang', 'Bản chính\nBản sao', 'Số\nbản', 'Tổng số\ntrang', 'Ghi chú', 'Nguồn (Tab)'];
    var ts = nowStr();

    var sumTongTrang = 0;
    var sumSoBan = 0;
    for (var sIdx = 0; sIdx < mergedRows.length; sIdx++) {
      var sr = mergedRows[sIdx];
      var sSt = parseLeadingInt(sr.so_trang);
      var sSb = parseLeadingInt(sr.so_ban);
      var sTt = parseLeadingInt(sr.tong_trang);
      var rowTot = sTt > 0 ? sTt : (sSt > 0 && sSb > 0 ? sSt * sSb : sSt);
      sumTongTrang += rowTot;
      sumSoBan += (sSb > 0 ? sSb : 0);
    }
    var fmtNumVN = function(n) { return String(n || 0).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };

    if (targetSh.getMaxColumns() < headers.length) {
      targetSh.insertColumnsAfter(targetSh.getMaxColumns(), headers.length - targetSh.getMaxColumns());
    }

    targetSh.getRange(1, 1, 1, headers.length).merge();
    targetSh.getRange(1, 1)
      .setValue(
        'TỔNG HỢP LỌC TRÙNG (' + sourceTabsCount + ' TAB · ' + fmtNumVN(mergedRows.length) + ' DÒNG · ' + fmtNumVN(dupRowCount) + ' DÒNG TRÙNG)\n' +
        'Đã xếp: Nhiệm kỳ → Ngày tháng năm  ·  Tổng trang: ' + fmtNumVN(sumTongTrang) + '  ·  Cập nhật: ' + ts
      )
      .setFontFamily('Times New Roman')
      .setFontWeight('bold')
      .setFontSize(12)
      .setFontColor('#000000')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(true);
    targetSh.setRowHeight(1, 44);

    targetSh.getRange(2, 1, 1, headers.length)
      .setValues([headers])
      .setFontFamily('Times New Roman')
      .setFontSize(10)
      .setFontWeight('bold')
      .setBackground('#2d5a42')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, '#1e3a2f', SpreadsheetApp.BorderStyle.SOLID);
    targetSh.setRowHeight(2, 38);
    targetSh.setFrozenRows(2);

    var masterWidths = [52, 86, 120, 102, 430, 118, 70, 92, 64, 86, 125, 195];
    for (var wi = 0; wi < masterWidths.length; wi++) {
      try { targetSh.setColumnWidth(wi + 1, masterWidths[wi]); } catch (_) {}
    }

    if (mergedRows.length > 0) {
      var matrix = [];
      var bgs = [];
      var fgs = [];
      var aligns = [];
      for (var m = 0; m < mergedRows.length; m++) {
        var mr = mergedRows[m];
        var stNum = parseLeadingInt(mr.so_trang);
        var sbNum = parseLeadingInt(mr.so_ban);
        var ttNum = parseLeadingInt(mr.tong_trang);
        matrix.push([
          m + 1,
          mr.nhiem_ky,
          mr.so_ky_hieu,
          mr.ngay_thang,
          mr.trich_yeu,
          mr.tac_gia,
          stNum > 0 ? stNum : mr.so_trang,
          mr.ban_chinh_sao,
          sbNum > 0 ? sbNum : mr.so_ban,
          ttNum > 0 ? ttNum : (stNum > 0 && sbNum > 0 ? stNum * sbNum : mr.tong_trang),
          mr.ghi_chu,
          mr.nguon_tab
        ]);
        var isDup = Boolean(dupIdxMap[m]);
        var zebraBg = (m % 2 === 1) ? '#f8fafc' : '#ffffff';
        var rowBg = [];
        var rowFg = [];
        for (var c = 0; c < headers.length; c++) {
          rowBg.push(isDup ? DUP_BG_COLOR : zebraBg);
          rowFg.push(isDup ? DUP_FG_COLOR : '#0f172a');
        }
        bgs.push(rowBg);
        fgs.push(rowFg);
        aligns.push(['center', 'center', 'center', 'center', 'left', 'left', 'center', 'center', 'center', 'center', 'left', 'left']);
      }

      var dataRng = targetSh.getRange(3, 1, matrix.length, headers.length);
      try {
        targetSh.getRange(3, 3, matrix.length, 2).setNumberFormat('@');
      } catch (_) {}
      dataRng.setValues(matrix);
      dataRng.setFontFamily('Times New Roman');
      dataRng.setFontSize(10);
      dataRng.setBackgrounds(bgs);
      dataRng.setFontColors(fgs);
      dataRng.setHorizontalAlignments(aligns);
      dataRng.setVerticalAlignment('middle');
      dataRng.setWrap(true);
      // Tối ưu tốc độ: chỉ vẽ border nội bộ khi <= 4000 dòng (tránh treo API với bảng >50.000 ô)
      if (matrix.length <= 4000) {
        dataRng.setBorder(true, true, true, true, true, true, '#475569', SpreadsheetApp.BorderStyle.SOLID);
      } else {
        dataRng.setBorder(true, true, true, true, null, null, '#475569', SpreadsheetApp.BorderStyle.SOLID);
      }

      try {
        targetSh.getRange(2, 1, matrix.length + 1, headers.length).createFilter();
      } catch (_) {}
    }

    saveSheetMeta(targetSh, {
      mold: 'mlvb',
      is_clone_master: true,
      row_count: mergedRows.length,
      version: 1,
      last_sync: userName + ' · ' + ts,
      title1: 'TỔNG HỢP TẤT CẢ CÁC TAB — LỌC TRÙNG',
      title2: 'Gồm ' + sourceTabsCount + ' Tab (' + dupRowCount + ' dòng bị trùng) — Xếp theo Nhiệm kỳ & Ngày'
    });
  } finally {
    lock.releaseLock();
  }

  return {
    ok: true,
    sheet_name: targetName,
    source_tabs_count: sourceTabsCount,
    total_rows: mergedRows.length,
    total_pages: sumTongTrang,
    total_copies: sumSoBan,
    duplicate_count: dupRowCount,
    used_sheets_api: useFastApi,
    sheets: handleListSheets().sheets || []
  };
}

/**
 * Menu trực tiếp trên thanh công cụ Google Sheets để quét & tô đỏ trùng tất cả các Tab bất cứ lúc nào!
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔍 Chỉnh Lý Hồ Sơ')
    .addItem('Quét & Tô đỏ hàng trùng giữa tất cả các Tab', 'menuScanAllDuplicates')
    .addItem('📑 Gộp tất cả Tab vào Sheet mới & Tô đỏ trùng', 'menuCloneAllToMaster')
    .addToUi();
}

function menuCloneAllToMaster() {
  var res = handleCloneAllToMaster({ target_name: 'TONG_HOP_LOC_TRUNG', user_name: 'Google Sheets Menu' });
  SpreadsheetApp.getUi().alert(
    'Đã gộp xong ' + res.total_rows + ' dòng từ ' + res.source_tabs_count + ' Tab vào Sheet "' + res.sheet_name + '"!\n' +
    'Phát hiện ' + res.duplicate_count + ' dòng bị trùng và đã TÔ ĐỎ trực tiếp trên bảng.'
  );
}

function handleReorgWriteBatch(body) {
  if (body && body.init) {
    var src = SpreadsheetApp.getActiveSpreadsheet();
    var title = String(body.title || (src.getName() + ' - Đã tách ≤200 trang & phân Mật'));
    var newSs = SpreadsheetApp.create(title);
    return {
      ok: true,
      spreadsheet_id: newSs.getId(),
      spreadsheet_url: newSs.getUrl()
    };
  }
  var ssId = String((body && body.spreadsheet_id) || '').trim();
  if (!ssId) return { ok: false, error: 'Thiếu spreadsheet_id' };
  var targetSs = SpreadsheetApp.openById(ssId);
  var tabs = (body && Array.isArray(body.tabs)) ? body.tabs : [];
  var hdr = ['STT', 'Số, ký hiệu\nvăn bản', 'Ngày tháng\nvăn bản', 'Trích yếu\nnội dung văn bản', 'Tác giả', 'Số trang', 'Bản chính\nBản sao', 'Số\nbản', 'Tổng số\ntrang', 'Ghi chú'];

  for (var i = 0; i < tabs.length; i++) {
    var t = tabs[i];
    var tName = String(t.name || ('Tab_' + (i + 1))).slice(0, 100);
    var sh = targetSs.insertSheet(tName);
    var dataRows = Array.isArray(t.rows) ? t.rows : [];
    var allRows = [
      [tName, '', '', '', '', '', '', '', '', ''],
      ['', '', '', '', '', '', '', '', '', ''],
      hdr
    ];
    for (var r = 0; r < dataRows.length; r++) {
      var row = dataRows[r] || [];
      var padded = [];
      for (var c = 0; c < 10; c++) padded.push(row[c] !== undefined && row[c] !== null ? String(row[c]) : '');
      allRows.push(padded);
    }
    sh.getRange(1, 1, allRows.length, 10).setValues(allRows);
    sh.getRange(1, 1, 1, 1).setFontWeight('bold');
    sh.getRange(3, 1, 1, 10).setFontWeight('bold');
  }

  if (body && body.finalize) {
    var defSh = targetSs.getSheetByName('Sheet1') || targetSs.getSheetByName('Trang tính1');
    if (defSh && targetSs.getSheets().length > 1) {
      targetSs.deleteSheet(defSh);
    }
  }
  SpreadsheetApp.flush();
  return {
    ok: true,
    written: tabs.length,
    spreadsheet_url: targetSs.getUrl()
  };
}

function menuScanAllDuplicates() {
  var res = handleScanAllDuplicates('', true);
  SpreadsheetApp.getUi().alert(
    'Đã quét xong ' + res.total_sheets_scanned + ' Tab!\n' +
    'Phát hiện ' + res.conflict_count + ' cặp trùng (Mã trùng + Trích yếu giống > ' + Math.round(DUP_SIMILARITY_THRESHOLD * 100) + '%) và đã tô đỏ trực tiếp trên bảng.'
  );
}

var BOX_SUMMARY_SHEET_NAME = 'TONG_KET_HOP';
var BOX_SUMMARY_HEADERS = ['Nhiệm kỳ', 'Hộp/Cặp số', 'Số HS', 'Tổng trang', 'Tổng TL', 'Chi tiết trang từng hồ sơ', 'Mục / Nguồn', 'Cập nhật lúc'];

var BOX_TERM_THEMES_ = [
  { banner: '#1E3A8A', hdr: '#1E293B', secBg: '#DBEAFE', secFg: '#1E40AF', secBd: '#93C5FD', subBg: '#EFF6FF', subFg: '#1E3A8A', grandBg: '#1E3A8A', grandAcc: '#BFDBFE', ovFg: '#1E3A8A' },
  { banner: '#065F46', hdr: '#134E4A', secBg: '#D1FAE5', secFg: '#065F46', secBd: '#6EE7B7', subBg: '#ECFDF5', subFg: '#065F46', grandBg: '#065F46', grandAcc: '#A7F3D0', ovFg: '#065F46' },
  { banner: '#3730A3', hdr: '#312E81', secBg: '#E0E7FF', secFg: '#3730A3', secBd: '#A5B4FC', subBg: '#EEF2FF', subFg: '#3730A3', grandBg: '#3730A3', grandAcc: '#C7D2FE', ovFg: '#3730A3' },
  { banner: '#9A3412', hdr: '#7C2D12', secBg: '#FFEDD5', secFg: '#9A3412', secBd: '#FDBA74', subBg: '#FFF7ED', subFg: '#9A3412', grandBg: '#9A3412', grandAcc: '#FED7AA', ovFg: '#9A3412' },
  { banner: '#0F766E', hdr: '#115E59', secBg: '#CCFBF1', secFg: '#115E59', secBd: '#5EEAD4', subBg: '#F0FDFA', subFg: '#115E59', grandBg: '#0F766E', grandAcc: '#99F6E4', ovFg: '#0F766E' }
];

function normalizeTermDisplay_(val) {
  var s = String(val === undefined || val === null ? '' : val);
  try { if (typeof s.normalize === 'function') s = s.normalize('NFC'); } catch (_) {}
  s = s.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
  s = s.replace(/^\((.+)\)$/, '$1').trim();
  s = s.replace(/\((\d{4}\s*[–—-]\s*\d{4})\)/g, '$1');
  s = s.replace(/(\d{4})\s*[–—-]\s*(\d{4})/g, '$1-$2');
  s = s.replace(/[:;]+$/, '').trim();
  return s;
}

function normalizeBoxKey_(val) {
  var s = String(val === undefined || val === null ? '' : val).trim();
  if (!s) return '';
  var m = s.match(/\d+/);
  if (m) {
    var num = parseInt(m[0], 10);
    if (!isNaN(num)) return num < 10 ? ('0' + num) : String(num);
  }
  return s.toUpperCase();
}

function isPureBoxCode_(val) {
  var s = String(val === undefined || val === null ? '' : val).trim();
  return /^\d{1,3}[A-Za-z]?$/.test(s);
}

function formatBoxUpdatedAt_() {
  var tz = 'Asia/Ho_Chi_Minh';
  try { tz = Session.getScriptTimeZone() || tz; } catch (_) {}
  return Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
}

function boxSecRomanKey_(label) {
  var s = String(label || '').trim();
  if (!s) return { rank: 99, key: '', shortLbl: 'Chung' };
  var m = s.match(/^(?:Mục\s+)?(VIII|VII|III|VI|IV|IX|II|V|X|I)(?:$|\s|[\.\:\-–—])/i);
  if (m) {
    var r = m[1].toUpperCase();
    var order = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };
    return { rank: order[r] || 50, key: 'Mục ' + r, roman: r, shortLbl: 'Mục ' + r };
  }
  return { rank: 90, key: s, roman: '', shortLbl: s };
}

function boxTermSortScore_(term) {
  var s = normalizeTermDisplay_(term).toUpperCase();
  if (!s || /^NĂM\s*\.+/.test(s)) return 999999;
  var m = s.match(/(19|20)\d{2}/);
  return m ? parseInt(m[0], 10) : 500000;
}

function parseSheetNum_(rawCell, dispCell) {
  if (typeof rawCell === 'number' && !isNaN(rawCell)) return rawCell;
  var s = String(dispCell !== undefined && dispCell !== null ? dispCell : (rawCell || '0')).trim();
  if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
  else s = s.replace(/,/g, '');
  return Number(s.replace(/[^\d.-]/g, '')) || 0;
}

function readExistingBoxSummaryData_(sh) {
  var rowMap = {};
  var sectionTitles = {};
  if (!sh || sh.getLastRow() <= 1) return { rowMap: rowMap, sectionTitles: sectionTitles };

  var lastRow = sh.getLastRow();
  var rng = sh.getRange(1, 1, lastRow, BOX_SUMMARY_HEADERS.length);
  var rawVals = rng.getValues();
  var vals = rng.getDisplayValues();

  // Locate the START of the Detail area (stop at FIRST match so per-term repeated headers NEVER skip earlier terms!)
  var firstTermBannerIdx = -1;
  var firstDetailHdrIdx = -1;
  var ovHdrIdx = -1;
  var legacyHdrIdx = -1;

  for (var h = 0; h < vals.length; h++) {
    var rawC0 = String(vals[h][0] || '').trim();
    var c0 = normalizeTermDisplay_(rawC0).toLowerCase();
    var c1 = normalizeTermDisplay_(vals[h][1] || '').toLowerCase();
    if (firstTermBannerIdx === -1 && rawC0.indexOf('■') === 0) {
      firstTermBannerIdx = h;
    }
    if (c0 === 'nhiệm kỳ') {
      if (c1 === 'số hộp' && ovHdrIdx === -1) {
        ovHdrIdx = h;
      } else if ((c1.indexOf('cặp') !== -1 || c1.indexOf('/') !== -1) && firstDetailHdrIdx === -1) {
        firstDetailHdrIdx = h;
      } else if (c1.indexOf('hộp') !== -1 && legacyHdrIdx === -1) {
        legacyHdrIdx = h;
      }
    }
  }

  var detailStart = vals.length;
  if (firstTermBannerIdx !== -1 && (firstDetailHdrIdx === -1 || firstTermBannerIdx < firstDetailHdrIdx)) {
    detailStart = firstTermBannerIdx;
  } else if (firstDetailHdrIdx !== -1) {
    detailStart = firstDetailHdrIdx + 1;
  } else if (ovHdrIdx === -1 && legacyHdrIdx !== -1) {
    detailStart = legacyHdrIdx + 1;
  } else if (ovHdrIdx === -1) {
    detailStart = 1;
  }

  var activeTermNorm = '';
  for (var i = detailStart; i < vals.length; i++) {
    var er = vals[i];
    var rr = rawVals[i] || [];
    if (!er) continue;
    var eTermRaw = String(er[0] || '').trim();
    var eHop = String(er[1] || '').trim();
    if (!eTermRaw && !eHop) continue;

    // Term block banner ("■  NHIỆM KỲ 2015-2020   (56 hộp ...)")
    if (eTermRaw.indexOf('■') === 0) {
      var tm = normalizeTermDisplay_(eTermRaw.replace(/^■\s*/, '').replace(/\s+\(\d+\s*hộp[\s\S]*$/i, ''));
      if (tm) activeTermNorm = tm.toUpperCase();
      continue;
    }
    // Roman section banner ("▸  I. TÀI LIỆU ĐẠI HỘI...")
    if (eTermRaw.indexOf('▸') === 0) {
      var cleanSec = normalizeTermDisplay_(eTermRaw.replace(/^▸\s*/, ''));
      var secInfo = boxSecRomanKey_(cleanSec);
      if (activeTermNorm && secInfo.roman && cleanSec.length > 8) {
        sectionTitles[activeTermNorm + '||' + secInfo.key] = cleanSec;
      }
      continue;
    }
    // All-terms Grand Total banner ("★  TỔNG CỘNG MỌI THỨ...")
    if (eTermRaw.indexOf('★') === 0) continue;

    var eTerm = normalizeTermDisplay_(eTermRaw);
    // Skip per-term repeated headers, subtotals, term grand totals, empty notices
    if (/^(tổng\s+mục|tổng\s+cộng|tổng\s+chưa\s+phân\s+mục|bảng\s+tổng\s+kết|tổng\s+quan|nhiệm\s+kỳ$|chưa\s+có\s+dữ\s+liệu)/i.test(eTerm)) continue;
    if (!isPureBoxCode_(eHop)) continue;

    var normHop = normalizeBoxKey_(eHop);
    var eTermKey = eTerm.toUpperCase();
    activeTermNorm = eTermKey;
    var eKey = eTermKey + '||' + normHop;
    rowMap[eKey] = {
      term: eTerm,
      hop: normHop,
      so_hs: parseSheetNum_(rr[2], er[2]),
      tong_trang: parseSheetNum_(rr[3], er[3]),
      tong_tl: parseSheetNum_(rr[4], er[4]),
      chi_tiet: String(er[5] || '').trim().replace(/\s*\+\s*/g, '+'),
      ghi_chu: String(er[6] || '').trim(),
      updated_at: String(er[7] || '').trim()
    };
  }
  return { rowMap: rowMap, sectionTitles: sectionTitles };
}

function handleGetBoxSummary(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(BOX_SUMMARY_SHEET_NAME);
  if (!sh || sh.getLastRow() <= 1) {
    return { ok: true, sheet_name: BOX_SUMMARY_SHEET_NAME, rows: [] };
  }
  var parsed = readExistingBoxSummaryData_(sh);
  var rows = Object.keys(parsed.rowMap).map(function(k) { return parsed.rowMap[k]; });
  rows.sort(function(a, b) {
    var sa = boxTermSortScore_(a.term), sb = boxTermSortScore_(b.term);
    if (sa !== sb) return sa - sb;
    var tc = String(a.term).localeCompare(String(b.term));
    if (tc !== 0) return tc;
    var na = parseInt(a.hop, 10), nb = parseInt(b.hop, 10);
    if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
    return String(a.hop).localeCompare(String(b.hop));
  });
  return { ok: true, sheet_name: BOX_SUMMARY_SHEET_NAME, rows: rows };
}

function renderBoxSummaryDashboard_(sh, rowMap, sectionTitles) {
  var numCols = BOX_SUMMARY_HEADERS.length;
  var prevMaxR = Math.max(sh.getLastRow(), 20);
  var prevMaxC = Math.max(sh.getMaxColumns(), numCols);
  if (sh.getMaxColumns() < numCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), numCols - sh.getMaxColumns());
  }

  // Group rows by normalized Term -> Section
  var termsObj = {};
  Object.keys(rowMap).forEach(function(k) {
    var item = rowMap[k];
    if (!item || !item.term || !item.hop) return;
    var cleanT = normalizeTermDisplay_(item.term);
    var tKey = cleanT.toUpperCase();
    if (!termsObj[tKey]) termsObj[tKey] = { term: cleanT, termNorm: tKey, items: [] };
    termsObj[tKey].items.push(item);
  });

  var termList = Object.keys(termsObj).map(function(k) { return termsObj[k]; });
  termList.sort(function(a, b) {
    var sa = boxTermSortScore_(a.term), sb = boxTermSortScore_(b.term);
    if (sa !== sb) return sa - sb;
    return String(a.term).localeCompare(String(b.term));
  });

  var overallLatestUpdated = '';
  termList.forEach(function(t, tIdx) {
    t.theme = BOX_TERM_THEMES_[tIdx % BOX_TERM_THEMES_.length];
    t.items.sort(function(a, b) {
      var na = parseInt(a.hop, 10), nb = parseInt(b.hop, 10);
      if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
      return String(a.hop).localeCompare(String(b.hop));
    });
    var secMap = {};
    var romanCount = 0;
    t.items.forEach(function(it) {
      var si = boxSecRomanKey_(it.ghi_chu);
      if (si.roman) romanCount++;
      var sKey = si.roman ? si.key : '__ALL__';
      if (!secMap[sKey]) {
        secMap[sKey] = {
          key: sKey,
          rank: si.roman ? si.rank : 99,
          roman: si.roman || '',
          shortLbl: si.roman ? si.shortLbl : '',
          fullTitle: (si.roman && sectionTitles[t.termNorm + '||' + sKey]) || (si.roman ? si.shortLbl.toUpperCase() : ''),
          items: []
        };
      }
      secMap[sKey].items.push(it);
    });
    t.hasRomanSections = romanCount > 0;
    t.sections = Object.keys(secMap).map(function(k) { return secMap[k]; });
    t.sections.sort(function(a, b) { return a.rank - b.rank; });
    t.latestUpdated = t.items.reduce(function(acc, it) {
      return (it.updated_at && it.updated_at > acc) ? it.updated_at : acc;
    }, '');
    if (t.latestUpdated && t.latestUpdated > overallLatestUpdated) {
      overallLatestUpdated = t.latestUpdated;
    }
  });

  // Layout matrix (1-indexed row tracker)
  var grid = [];
  var styles = [];
  var addRow = function(arr, meta) {
    while (arr.length < numCols) arr.push('');
    grid.push(arr.slice(0, numCols));
    var r1 = grid.length;
    if (meta) { meta.row = r1; styles.push(meta); }
    return r1;
  };

  // Row 1: Main Executive Title Banner
  addRow(['BẢNG TỔNG KẾT SỐ TRANG THEO HỘP / CẶP SỐ'], { type: 'title' });
  // Row 2: Spacer
  addRow([], { type: 'spacer', height: 10 });
  // Row 3-4: 4 KPI Cards (TỔNG CỘNG MỌI THỨ)
  addRow(['TỔNG SỐ HỘP (TẤT CẢ)', '', 'TỔNG HỒ SƠ (TẤT CẢ)', '', 'TỔNG SỐ TRANG (TẤT CẢ)', '', 'TỔNG TÀI LIỆU (TẤT CẢ)', ''], { type: 'kpi_lbl' });
  var kpiValRow = addRow([0, '', 0, '', 0, '', 0, ''], { type: 'kpi_val' });
  // Row 5: Spacer
  addRow([], { type: 'spacer', height: 12 });
  // Row 6: Overview Section Title
  addRow(['TỔNG QUAN TỪNG NHIỆM KỲ & TỔNG CỘNG MỌI THỨ'], { type: 'ov_banner' });
  // Row 7: Overview Table Header
  addRow(['Nhiệm kỳ', 'Số hộp', 'Số HS', 'Tổng trang', 'Tổng TL', 'Phân bổ theo Mục La Mã (I · II · III)', 'Khoảng hộp', 'Cập nhật lúc'], { type: 'ov_hdr' });

  var firstDetailRow = 0;
  var lastTermGrandRow = 0;

  if (termList.length === 0) {
    addRow(['Chưa có dữ liệu nhiệm kỳ nào — hãy mở Mục lục HS và bấm "Đồng bộ lên Sheet".'], { type: 'empty_notice' });
  } else {
    var ovStartRow = grid.length + 1;
    termList.forEach(function(t) {
      t.ovRow = addRow([t.term, t.items.length, 0, 0, 0, '', '', t.latestUpdated], { type: 'ov_row', theme: t.theme });
    });
    var ovEndRow = grid.length;

    // Overview All-Terms Grand Total Row (★ TỔNG CỘNG MỌI THỨ)
    var termNamesJoined = termList.map(function(t) { return t.term; }).join('  +  ');
    var ovGrandRow = addRow([
      '★  TỔNG CỘNG MỌI THỨ (' + termList.length + ' NHIỆM KỲ)',
      '=SUM(B' + ovStartRow + ':B' + ovEndRow + ')',
      '=SUM(C' + ovStartRow + ':C' + ovEndRow + ')',
      '=SUM(D' + ovStartRow + ':D' + ovEndRow + ')',
      '=SUM(E' + ovStartRow + ':E' + ovEndRow + ')',
      'Gồm: ' + termNamesJoined,
      termList.length + ' nhiệm kỳ',
      overallLatestUpdated
    ], { type: 'ov_grand' });

    // Point 4 KPI cards directly to the Overview All-Terms Grand Total row
    grid[kpiValRow - 1][0] = '=B' + ovGrandRow;
    grid[kpiValRow - 1][2] = '=C' + ovGrandRow;
    grid[kpiValRow - 1][4] = '=D' + ovGrandRow;
    grid[kpiValRow - 1][6] = '=E' + ovGrandRow;

    // Breathing gap between Overview and Detail blocks
    addRow([], { type: 'spacer', height: 14 });
    addRow([], { type: 'spacer', height: 8 });

    // Detail blocks — each Nhiệm kỳ is a completely self-contained, color-coded block!
    var termGrandRows = [];
    termList.forEach(function(t) {
      var firstHop = t.items.length ? t.items[0].hop : '';
      var lastHop = t.items.length ? t.items[t.items.length - 1].hop : '';
      var termRangeLbl = firstHop ? (firstHop === lastHop ? ('Hộp ' + firstHop) : ('Hộp ' + firstHop + ' → ' + lastHop)) : '';
      var totalPgStatic = t.items.reduce(function(s, x) { return s + (Number(x.tong_trang) || 0); }, 0);
      var totalHsStatic = t.items.reduce(function(s, x) { return s + (Number(x.so_hs) || 0); }, 0);

      var bannerR = addRow([
        '■  ' + t.term + '   (' + t.items.length + ' hộp  ·  ' + totalHsStatic + ' HS  ·  ' + totalPgStatic.toLocaleString('en-US').replace(/,/g, '.') + ' trang)'
      ], { type: 'term_banner', theme: t.theme });
      if (!firstDetailRow) firstDetailRow = bannerR;

      // Repeated crisp column header inside EACH term block so every term stands on its own
      addRow(BOX_SUMMARY_HEADERS.slice(), { type: 'detail_hdr', theme: t.theme });

      var subRows = [];
      var dataRanges = [];
      var secOvParts = [];

      t.sections.forEach(function(sec) {
        if (t.hasRomanSections) {
          var secBannerText = sec.fullTitle && sec.fullTitle.toUpperCase() !== sec.shortLbl.toUpperCase()
            ? ('▸  ' + sec.fullTitle)
            : ('▸  ' + (sec.roman ? ('MỤC ' + sec.roman) : 'CHƯA PHÂN MỤC'));
          addRow([secBannerText], { type: 'sec_banner', theme: t.theme });
        }
        var rStart = grid.length + 1;
        sec.items.forEach(function(it, idxItem) {
          var prettyDetail = String(it.chi_tiet || '').replace(/\s*\+\s*/g, ' + ');
          addRow([
            t.term,
            it.hop,
            Number(it.so_hs) || 0,
            Number(it.tong_trang) || 0,
            Number(it.tong_tl) || 0,
            prettyDetail,
            it.ghi_chu || 'Mục lục HS',
            it.updated_at || ''
          ], { type: 'data', alt: (idxItem % 2 === 1), theme: t.theme });
        });
        var rEnd = grid.length;
        dataRanges.push({ start: rStart, end: rEnd });

        if (t.hasRomanSections) {
          var fH = sec.items[0].hop, lH = sec.items[sec.items.length - 1].hop;
          var sRange = (fH === lH) ? ('Hộp ' + fH) : ('Hộp ' + fH + ' → ' + lH);
          var subLbl = sec.roman ? ('Tổng mục ' + sec.roman) : 'Tổng chưa phân mục';
          var subR = addRow([
            subLbl,
            sec.items.length + ' hộp',
            '=SUM(C' + rStart + ':C' + rEnd + ')',
            '=SUM(D' + rStart + ':D' + rEnd + ')',
            '=SUM(E' + rStart + ':E' + rEnd + ')',
            sRange,
            sec.shortLbl || '',
            ''
          ], { type: 'sec_sub', theme: t.theme });
          subRows.push(subR);
          if (sec.roman) {
            secOvParts.push('"Mục ' + sec.roman + ': "&D' + subR + '&" tr"');
          }
        }
      });

      var grandC, grandD, grandE;
      if (subRows.length > 0) {
        grandC = '=' + subRows.map(function(r) { return 'C' + r; }).join('+');
        grandD = '=' + subRows.map(function(r) { return 'D' + r; }).join('+');
        grandE = '=' + subRows.map(function(r) { return 'E' + r; }).join('+');
      } else if (dataRanges.length > 0) {
        var dr0 = dataRanges[0];
        grandC = '=SUM(C' + dr0.start + ':C' + dr0.end + ')';
        grandD = '=SUM(D' + dr0.start + ':D' + dr0.end + ')';
        grandE = '=SUM(E' + dr0.start + ':E' + dr0.end + ')';
      } else {
        grandC = 0; grandD = 0; grandE = 0;
      }

      var grandNote = t.hasRomanSections
        ? (t.sections.length + ' mục La Mã  (' + termRangeLbl + ')')
        : termRangeLbl;
      var grandR = addRow([
        'TỔNG CỘNG — ' + t.term,
        t.items.length + ' hộp',
        grandC,
        grandD,
        grandE,
        grandNote,
        '',
        t.latestUpdated
      ], { type: 'term_grand', theme: t.theme });
      termGrandRows.push(grandR);
      lastTermGrandRow = grandR;

      // Wire live formulas back into this term's Overview row
      grid[t.ovRow - 1][1] = t.items.length;
      grid[t.ovRow - 1][2] = '=C' + grandR;
      grid[t.ovRow - 1][3] = '=D' + grandR;
      grid[t.ovRow - 1][4] = '=E' + grandR;
      grid[t.ovRow - 1][5] = secOvParts.length > 0 ? ('=' + secOvParts.join('&"  ·  "&')) : 'Toàn nhiệm kỳ (chưa tách mục La Mã)';
      grid[t.ovRow - 1][6] = termRangeLbl;

      // Clear 2-row breathing gap separating each Nhiệm kỳ block
      addRow([], { type: 'spacer', height: 14 });
      addRow([], { type: 'spacer', height: 14 });
    });

    // Final Bottom All-Terms Grand Total Banner (★ TỔNG CỘNG MỌI THỨ — TOÀN BỘ)
    addRow([
      '★  TỔNG CỘNG MỌI THỨ — TOÀN BỘ (' + termList.length + ' NHIỆM KỲ)',
      '=B' + ovGrandRow + '&" hộp"',
      '=' + termGrandRows.map(function(r) { return 'C' + r; }).join('+'),
      '=' + termGrandRows.map(function(r) { return 'D' + r; }).join('+'),
      '=' + termGrandRows.map(function(r) { return 'E' + r; }).join('+'),
      termList.map(function(t) { return t.term; }).join('  ·  '),
      termList.length + ' nhiệm kỳ',
      overallLatestUpdated
    ], { type: 'all_grand' });
  }

  // Ensure sheet has enough rows, then clear previous area cleanly before writing dashboard
  var clearRows = Math.max(prevMaxR, grid.length + 5);
  if (sh.getMaxRows() < clearRows) {
    sh.insertRowsAfter(sh.getMaxRows(), clearRows - sh.getMaxRows());
  }
  var fullClear = sh.getRange(1, 1, clearRows, Math.min(prevMaxC, 12));
  fullClear.breakApart();
  fullClear.clearContent();
  fullClear.clearFormat();

  if (grid.length === 0) return;

  var totalR = grid.length;
  var allRng = sh.getRange(1, 1, totalR, numCols);
  allRng.setFontFamily('Roboto').setFontSize(10).setVerticalAlignment('middle').setBackground('#FFFFFF').setFontColor('#0F172A');

  // Preserve leading zeros ('01', '02') on detail box rows ONLY (never on ovGrandRow or all_grand formulas!)
  if (firstDetailRow > 0 && lastTermGrandRow >= firstDetailRow) {
    sh.getRange(firstDetailRow, 2, lastTermGrandRow - firstDetailRow + 1, 1).setNumberFormat('@');
  }
  allRng.setValues(grid);

  // Column widths & clean gridless dashboard look
  var widths = [235, 108, 85, 118, 95, 325, 145, 140];
  for (var c = 0; c < widths.length; c++) {
    try { sh.setColumnWidth(c + 1, widths[c]); } catch (_) {}
  }
  try { sh.setHiddenGridlines(true); } catch (_) {}
  try { sh.setFrozenRows(0); } catch (_) {}

  // Apply crisp visual formatting per row role
  styles.forEach(function(st) {
    var r = st.row;
    var th = st.theme || BOX_TERM_THEMES_[0];
    var rowRng = sh.getRange(r, 1, 1, numCols);
    if (st.type === 'title') {
      rowRng.merge().setBackground('#0F172A').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center');
      sh.setRowHeight(r, 38);
    } else if (st.type === 'spacer') {
      sh.setRowHeight(r, st.height || 10);
    } else if (st.type === 'empty_notice') {
      rowRng.merge().setBackground('#F8FAFC').setFontColor('#64748B').setFontSize(10).setHorizontalAlignment('center')
        .setBorder(true, true, true, true, false, false, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
      sh.setRowHeight(r, 32);
    } else if (st.type === 'kpi_lbl') {
      sh.setRowHeight(r, 22);
      [[1, '#F8FAFC', '#64748B', '#CBD5E1'], [3, '#F8FAFC', '#64748B', '#CBD5E1'], [5, '#EFF6FF', '#1E40AF', '#93C5FD'], [7, '#F8FAFC', '#64748B', '#CBD5E1']].forEach(function(cfg) {
        sh.getRange(r, cfg[0], 1, 2).merge().setBackground(cfg[1]).setFontColor(cfg[2]).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('bottom')
          .setBorder(true, true, false, true, false, false, cfg[3], SpreadsheetApp.BorderStyle.SOLID);
      });
    } else if (st.type === 'kpi_val') {
      sh.setRowHeight(r, 36);
      [[1, '#F8FAFC', '#0F172A', '#CBD5E1'], [3, '#F8FAFC', '#0F172A', '#CBD5E1'], [5, '#EFF6FF', '#1D4ED8', '#93C5FD'], [7, '#F8FAFC', '#0F172A', '#CBD5E1']].forEach(function(cfg) {
        sh.getRange(r, cfg[0], 1, 2).merge().setBackground(cfg[1]).setFontColor(cfg[2]).setFontWeight('bold').setFontSize(17).setHorizontalAlignment('center').setVerticalAlignment('top').setNumberFormat('#,##0')
          .setBorder(false, true, true, true, false, false, cfg[3], SpreadsheetApp.BorderStyle.SOLID);
      });
    } else if (st.type === 'ov_banner') {
      rowRng.merge().setBackground('#EEF2FF').setFontColor('#1E3A8A').setFontWeight('bold').setFontSize(10.5).setHorizontalAlignment('left')
        .setBorder(true, true, true, true, false, false, '#C7D2FE', SpreadsheetApp.BorderStyle.SOLID);
      sh.setRowHeight(r, 28);
    } else if (st.type === 'ov_hdr') {
      rowRng.setBackground('#F1F5F9').setFontColor('#0F172A').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center')
        .setBorder(true, true, true, true, true, false, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
      sh.setRowHeight(r, 26);
    } else if (st.type === 'ov_row') {
      rowRng.setBackground('#FFFFFF').setBorder(true, true, true, true, true, false, '#E2E8F0', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setFontWeight('bold').setFontColor(th.ovFg).setHorizontalAlignment('left');
      sh.getRange(r, 2, 1, 4).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontWeight('bold').setFontColor('#1D4ED8').setFontSize(11);
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#334155').setFontWeight('bold').setFontSize(9.5);
      sh.getRange(r, 7).setHorizontalAlignment('center').setFontColor('#475569').setFontSize(9.5);
      sh.getRange(r, 8).setHorizontalAlignment('center').setFontColor('#64748B').setFontSize(9);
      sh.setRowHeight(r, 27);
    } else if (st.type === 'ov_grand') {
      rowRng.setBackground('#0F172A').setFontWeight('bold').setFontColor('#FFFFFF').setFontSize(10.5)
        .setBorder(true, true, true, true, true, false, '#0F172A', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setHorizontalAlignment('left');
      sh.getRange(r, 2, 1, 4).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontColor('#93C5FD').setFontSize(12);
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#CBD5E1').setFontSize(9.5);
      sh.getRange(r, 7).setHorizontalAlignment('center').setFontColor('#E2E8F0').setFontSize(9.5);
      sh.getRange(r, 8).setHorizontalAlignment('center').setFontColor('#94A3B8').setFontSize(9);
      sh.setRowHeight(r, 32);
    } else if (st.type === 'term_banner') {
      rowRng.merge().setBackground(th.banner).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('left');
      sh.setRowHeight(r, 32);
    } else if (st.type === 'detail_hdr') {
      rowRng.setBackground(th.hdr).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center')
        .setBorder(true, true, true, true, true, false, '#334155', SpreadsheetApp.BorderStyle.SOLID);
      sh.setRowHeight(r, 28);
    } else if (st.type === 'sec_banner') {
      rowRng.merge().setBackground(th.secBg).setFontColor(th.secFg).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('left')
        .setBorder(true, true, true, true, false, false, th.secBd, SpreadsheetApp.BorderStyle.SOLID);
      sh.setRowHeight(r, 26);
    } else if (st.type === 'data') {
      var bg = st.alt ? '#F8FAFC' : '#FFFFFF';
      rowRng.setBackground(bg).setBorder(true, true, true, true, true, false, '#E2E8F0', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setHorizontalAlignment('left').setFontColor('#475569').setFontSize(9.5);
      sh.getRange(r, 2).setHorizontalAlignment('center').setFontWeight('bold').setFontColor('#0F172A');
      sh.getRange(r, 3, 1, 3).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontWeight('bold').setFontColor('#0F172A');
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#334155').setFontSize(9.5).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      sh.getRange(r, 7).setHorizontalAlignment('center').setFontColor(th.secFg).setFontSize(9.5);
      sh.getRange(r, 8).setHorizontalAlignment('center').setFontColor('#64748B').setFontSize(9);
      sh.setRowHeight(r, 23);
    } else if (st.type === 'sec_sub') {
      rowRng.setBackground(th.subBg).setFontWeight('bold').setFontColor(th.subFg)
        .setBorder(true, true, true, true, true, false, th.secBd, SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setHorizontalAlignment('left');
      sh.getRange(r, 2).setHorizontalAlignment('center');
      sh.getRange(r, 3, 1, 3).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontColor(th.secFg).setFontSize(11);
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#475569').setFontSize(9.5);
      sh.getRange(r, 7).setHorizontalAlignment('center').setFontColor(th.secFg);
      sh.setRowHeight(r, 27);
    } else if (st.type === 'term_grand') {
      rowRng.setBackground(th.grandBg).setFontWeight('bold').setFontColor('#FFFFFF').setFontSize(10.5)
        .setBorder(true, true, true, true, true, false, th.grandBg, SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setHorizontalAlignment('left');
      sh.getRange(r, 2).setHorizontalAlignment('center');
      sh.getRange(r, 3, 1, 3).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontColor(th.grandAcc).setFontSize(11.5);
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#E2E8F0').setFontSize(9.5);
      sh.getRange(r, 8).setHorizontalAlignment('center').setFontColor('#CBD5E1').setFontSize(9);
      sh.setRowHeight(r, 30);
    } else if (st.type === 'all_grand') {
      rowRng.setBackground('#0F172A').setFontWeight('bold').setFontColor('#FFFFFF').setFontSize(11)
        .setBorder(true, true, true, true, true, false, '#0F172A', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(r, 1).setHorizontalAlignment('left');
      sh.getRange(r, 2).setHorizontalAlignment('center').setFontColor('#E2E8F0');
      sh.getRange(r, 3, 1, 3).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sh.getRange(r, 4).setFontColor('#93C5FD').setFontSize(12.5);
      sh.getRange(r, 6).setHorizontalAlignment('left').setFontColor('#CBD5E1').setFontSize(9.5);
      sh.getRange(r, 7).setHorizontalAlignment('center').setFontColor('#E2E8F0').setFontSize(9.5);
      sh.getRange(r, 8).setHorizontalAlignment('center').setFontColor('#94A3B8').setFontSize(9);
      sh.setRowHeight(r, 34);
    }
  });
}

function handleUpsertBoxSummary(body) {
  var b = body || {};
  var term = normalizeTermDisplay_(b.term || '');
  var termNorm = term.toUpperCase();
  var source = String(b.source || 'Mục lục HS').trim() || 'Mục lục HS';
  var replaceTerm = Boolean(b.replace_term);
  var boxes = Array.isArray(b.boxes) ? b.boxes : [];
  var sectionsMeta = Array.isArray(b.sections_meta) ? b.sections_meta : [];
  if (!term) return { ok: false, error: 'Thiếu trường term (Nhiệm kỳ)' };
  if (!boxes.length && !replaceTerm) {
    return { ok: false, error: 'Không có dữ liệu hộp/cặp số để đồng bộ' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(BOX_SUMMARY_SHEET_NAME);
    if (!sh) sh = ss.insertSheet(BOX_SUMMARY_SHEET_NAME);

    var parsed = readExistingBoxSummaryData_(sh);
    var rowMap = parsed.rowMap;
    var sectionTitles = parsed.sectionTitles;

    // Register incoming full Roman section titles ONLY under this termNorm
    for (var s = 0; s < sectionsMeta.length; s++) {
      var sm = sectionsMeta[s] || {};
      var rm = String(sm.roman || '').trim().toUpperCase();
      var fullT = normalizeTermDisplay_(sm.title || '');
      if (rm && fullT) sectionTitles[termNorm + '||Mục ' + rm] = fullT;
    }

    var incomingKeys = {};
    var updatedCount = 0;
    var insertedCount = 0;
    var deletedCount = 0;
    var nowText = formatBoxUpdatedAt_();

    for (var j = 0; j < boxes.length; j++) {
      var bx = boxes[j] || {};
      var hopNorm = normalizeBoxKey_(bx.hop);
      if (!hopNorm) continue;
      var k = termNorm + '||' + hopNorm;
      incomingKeys[k] = true;
      var ghiChu = String(bx.ghi_chu !== undefined && bx.ghi_chu !== null ? bx.ghi_chu : '').trim() || source;
      if (rowMap[k]) updatedCount++;
      else insertedCount++;
      rowMap[k] = {
        term: term,
        hop: hopNorm,
        so_hs: Number(bx.so_hs) || 0,
        tong_trang: Number(bx.tong_trang) || 0,
        tong_tl: Number(bx.tong_tl) || 0,
        chi_tiet: String(bx.chi_tiet || '').trim(),
        ghi_chu: ghiChu,
        updated_at: nowText
      };
    }

    // replaceTerm ONLY removes stale boxes of THIS termNorm — other terms are 100% untouched!
    if (replaceTerm) {
      var allKeys = Object.keys(rowMap);
      for (var d = 0; d < allKeys.length; d++) {
        var ek = allKeys[d];
        if (ek.indexOf(termNorm + '||') === 0 && !incomingKeys[ek]) {
          delete rowMap[ek];
          deletedCount++;
        }
      }
    }

    renderBoxSummaryDashboard_(sh, rowMap, sectionTitles);

    var distinctTerms = {};
    Object.keys(rowMap).forEach(function(rk) {
      var tPart = rk.split('||')[0];
      if (tPart) distinctTerms[tPart] = true;
    });

    return {
      ok: true,
      sheet_name: BOX_SUMMARY_SHEET_NAME,
      term: term,
      updated_count: updatedCount,
      inserted_count: insertedCount,
      deleted_count: deletedCount,
      total_rows: Object.keys(rowMap).length,
      terms_count: Object.keys(distinctTerms).length
    };
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteBoxSummaryTerm(body) {
  var b = body || {};
  var term = normalizeTermDisplay_(b.term || '');
  var termNorm = term.toUpperCase();
  if (!termNorm) return { ok: false, error: 'Thiếu tên Nhiệm kỳ cần xóa' };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(BOX_SUMMARY_SHEET_NAME);
    if (!sh || sh.getLastRow() <= 1) {
      return { ok: true, sheet_name: BOX_SUMMARY_SHEET_NAME, term: term, deleted_count: 0, total_rows: 0, terms_count: 0 };
    }

    var parsed = readExistingBoxSummaryData_(sh);
    var rowMap = parsed.rowMap;
    var sectionTitles = parsed.sectionTitles;
    var deletedCount = 0;

    Object.keys(rowMap).forEach(function(ek) {
      if (ek.indexOf(termNorm + '||') === 0) {
        delete rowMap[ek];
        deletedCount++;
      }
    });
    Object.keys(sectionTitles).forEach(function(sk) {
      if (sk.indexOf(termNorm + '||') === 0) {
        delete sectionTitles[sk];
      }
    });

    renderBoxSummaryDashboard_(sh, rowMap, sectionTitles);

    var distinctTerms = {};
    Object.keys(rowMap).forEach(function(rk) {
      var tPart = rk.split('||')[0];
      if (tPart) distinctTerms[tPart] = true;
    });

    return {
      ok: true,
      sheet_name: BOX_SUMMARY_SHEET_NAME,
      term: term,
      deleted_count: deletedCount,
      total_rows: Object.keys(rowMap).length,
      terms_count: Object.keys(distinctTerms).length
    };
  } finally {
    lock.releaseLock();
  }
}
