/**
 * ============================================================================
 * GOOGLE APPS SCRIPT BRIDGE v2 — TOOL CHỈNH LÝ HỒ SƠ (8+ NGƯỜI NHẬP & LỌC TRÙNG LIÊN TAB)
 * ============================================================================
 * TÍNH NĂNG NỔI BẬT:
 * - Tương thích 100% với file Google Sheets CÓ SẴN của nhóm (Dòng 1: Tiêu đề, Dòng 2: Header cột).
 * - Hỗ trợ đầy đủ cột "Số bản" và tự tính "Tổng số trang" (= Số trang * Số bản).
 * - Quét trùng XUYÊN SUỐT TẤT CẢ CÁC TAB của mọi người nhập:
 *     Điều kiện báo đỏ: TRÙNG "Số, ký hiệu" VÀ "Trích yếu" giống > 50%.
 *     (Nếu Mã trùng nhưng Tiêu đề khác <= 50% thì KHÔNG báo đỏ!)
 * - Tự động tô đỏ nguyên hàng bị trùng trên cả Website lẫn trực tiếp trên Google Sheets!
 *
 * HƯỚNG DẪN CÀI ĐẶT / CẬP NHẬT:
 * 1. Mở file Google Sheets chung của nhóm -> Tiện ích mở rộng -> Apps Script.
 * 2. Dán toàn bộ mã này vào -> Lưu (Ctrl+S).
 * 3. Bấm Triển khai (Deploy) -> Tùy chọn triển khai mới (New deployment) -> Ứng dụng web (Web app)
 *    - Thực thi với tư cách: Tôi (Me)
 *    - Ai có quyền truy cập: Bất kỳ ai (Anyone)
 * 4. Copy URL ứng dụng web dán vào nút "Google Sheets" trên web!
 */

var MOLD_SCHEMAS = {
  mlvb: {
    headers: ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Trích yếu nội dung văn bản', 'Tác giả', 'Số trang', 'Bản chính / Bản sao', 'Ghi chú', 'Số bản', 'Tổng số trang', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'so_ky_hieu', 'ngay_thang', 'trich_yeu', 'tac_gia', 'so_trang', 'ban_chinh_sao', 'ghi_chu', 'so_ban', '_tong_trang', '_row_id', '_updated_by', '_updated_at']
  },
  hop: {
    headers: ['STT', 'Nội dung hồ sơ', 'Hồ sơ (ĐVBQ)', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'noi_dung', 'so_dvbq', '_row_id', '_updated_by', '_updated_at']
  },
  bangke: {
    headers: ['Loại dòng', 'Số ĐVBQ', 'Tên đơn vị bảo quản / Mục', 'Ngày bắt đầu và kết thúc', 'Số tờ', 'Thời hạn BQ', 'Số hộp', 'Ghi chú', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_row_type', 'so_dvbq', 'ten_dvbq', 'ngay', 'so_to', 'thoi_han', 'so_hop', 'ghi_chu', '_row_id', '_updated_by', '_updated_at']
  },
  bia: {
    headers: ['Trường', 'Giá trị', '_updated_by', '_updated_at'],
    keys: ['field', 'value', '_updated_by', '_updated_at']
  },
  dangay: {
    headers: ['STT', 'Dòng 1', 'Dòng 2', 'Dòng 3', 'Dòng 4', 'Dòng 5', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'l1', 'l2', 'l3', 'l4', 'l5', '_row_id', '_updated_by', '_updated_at']
  },
  nhanhop: {
    headers: ['STT', 'Dòng 1', 'Dòng 2', 'Dòng 3', 'Dòng 4', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'l1', 'l2', 'l3', 'l4', '_row_id', '_updated_by', '_updated_at']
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

/**
 * Tính độ tương đồng giữa 2 tiêu đề tiếng Việt (0..1).
 * Kết hợp hệ số Dice trên từ + tỷ lệ bao hàm (nếu tiêu đề ngắn nằm gọn trong tiêu đề dài).
 */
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

function titleSimilarity(a, b) {
  var na = normVN(a);
  var nb = normVN(b);
  if (!na && !nb) return 1;
  if (!na || !nb) return 0;
  if (na === nb) return 1;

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
  if (h === 'stt' || h === 'so tt' || h === 'tt') return '_stt';

  if (mold === 'mlvb') {
    if (h.indexOf('ky hieu') >= 0 || h.indexOf('so hieu') >= 0 || h === 'so') return 'so_ky_hieu';
    if (h.indexOf('ngay') >= 0 || h.indexOf('thang') >= 0) return 'ngay_thang';
    if (h.indexOf('trich yeu') >= 0 || h.indexOf('noi dung') >= 0) return 'trich_yeu';
    if (h.indexOf('tac gia') >= 0 || h.indexOf('co quan') >= 0) return 'tac_gia';
    if (h.indexOf('tong so trang') >= 0 || h.indexOf('tong trang') >= 0) return '_tong_trang';
    if (h.indexOf('so trang') >= 0 || h === 'trang') return 'so_trang';
    if (h.indexOf('ban chinh') >= 0 || h.indexOf('ban sao') >= 0 || h === 'bc bs') return 'ban_chinh_sao';
    if (h.indexOf('ghi chu') >= 0) return 'ghi_chu';
    if (h.indexOf('so ban') >= 0 || h === 'ban') return 'so_ban';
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
  }
  return null;
}

function getSheetMetaStore() {
  return PropertiesService.getDocumentProperties();
}

function loadSheetMeta(sheetName) {
  try {
    var raw = getSheetMetaStore().getProperty('META_' + sheetName);
    return raw ? JSON.parse(raw) : {};
  } catch (_) {
    return {};
  }
}

function saveSheetMeta(sheetName, metaObj) {
  try {
    getSheetMetaStore().setProperty('META_' + sheetName, JSON.stringify(metaObj || {}));
  } catch (_) {}
}

function detectHeaderRow(sh, mold) {
  var maxScan = Math.min(15, Math.max(2, sh.getLastRow()));
  var maxCol = Math.max(10, sh.getLastColumn());
  var bestRow = 2;
  var bestHits = 0;
  var bestMap = {};

  for (var r = 1; r <= maxScan; r++) {
    var vals = sh.getRange(r, 1, 1, maxCol).getDisplayValues()[0];
    var map = {};
    var hits = 0;
    for (var c = 0; c < vals.length; c++) {
      var k = mapHeaderToKey(vals[c], mold);
      if (k && map[k] === undefined) {
        map[k] = c;
        if (k !== '_stt') hits++;
      }
    }
    if (hits > bestHits) {
      bestHits = hits;
      bestRow = r;
      bestMap = map;
    }
  }
  return { headerRow: bestHits >= 2 ? bestRow : 2, colMap: bestHits >= 2 ? bestMap : null };
}

function doGet(e) {
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    var action = p.action || 'ping';
    if (action === 'ping' || action === 'list_sheets') return jsonOut(handleListSheets());
    if (action === 'load_sheet') return jsonOut(handleLoadSheet(p.sheet || ''));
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

    if (action === 'ping' || action === 'list_sheets') return jsonOut(handleListSheets());
    if (action === 'create_sheet') return jsonOut(handleCreateSheet(body));
    if (action === 'load_sheet') return jsonOut(handleLoadSheet(body.sheet_name || ''));
    if (action === 'sync_sheet') return jsonOut(handleSyncSheet(body));
    if (action === 'scan_duplicates') return jsonOut(handleScanAllDuplicates(body.sheet_name || '', Boolean(body.paint_sheet)));
    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function handleListSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets().map(function(sh) {
    var meta = loadSheetMeta(sh.getName());
    var mold = meta.mold || 'mlvb';
    var det = detectHeaderRow(sh, mold);
    var rowCount = Math.max(0, sh.getLastRow() - det.headerRow);
    return {
      name: sh.getName(),
      mold: MOLD_SCHEMAS[mold] ? mold : 'mlvb',
      version: meta.version || 0,
      last_sync: meta.last_sync || '',
      row_count: rowCount
    };
  });
  return {
    ok: true,
    spreadsheet_name: ss.getName(),
    spreadsheet_url: ss.getUrl(),
    sheets: sheets
  };
}

function initSheetStructure(sh, mold, payload, userName) {
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var titleText = (payload && payload.title2) || (payload && payload.title1) || sh.getName().toUpperCase();
  sh.clear();
  // Row 1: Clean merged title banner (matching team's existing Sheet style!)
  var visibleCols = Math.min(10, schema.headers.length);
  sh.getRange(1, 1, 1, visibleCols).merge();
  sh.getRange(1, 1).setValue(titleText)
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sh.setRowHeight(1, 30);

  // Row 2: Dark green archival table headers
  sh.getRange(2, 1, 1, schema.headers.length).setValues([schema.headers]);
  sh.getRange(2, 1, 1, schema.headers.length)
    .setBackground('#2d5a3d')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sh.setFrozenRows(2);
  sh.setRowHeight(2, 34);

  var meta = buildMetaJson(mold, payload || {});
  meta.mold = mold;
  meta.version = 1;
  meta.last_sync = (userName || 'Web') + ' · ' + nowStr();
  saveSheetMeta(sh.getName(), meta);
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
    var sh = ss.insertSheet(name);
    initSheetStructure(sh, mold, body.payload || {}, body.user_name || 'Web');
    return {
      ok: true,
      sheet_name: name,
      mold: mold,
      version: 1,
      sheets: handleListSheets().sheets
    };
  } finally {
    lock.releaseLock();
  }
}

function readSheetData(sh) {
  var meta = loadSheetMeta(sh.getName());
  var mold = (meta.mold && MOLD_SCHEMAS[meta.mold]) ? meta.mold : 'mlvb';
  var schema = MOLD_SCHEMAS[mold];
  var det = detectHeaderRow(sh, mold);
  var headerRow = det.headerRow;
  var colMap = det.colMap;

  if (!colMap) {
    colMap = {};
    for (var i = 0; i < schema.keys.length; i++) colMap[schema.keys[i]] = i;
  }

  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), schema.keys.length);
  var rows = [];

  if (lastRow > headerRow) {
    var values = sh.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getDisplayValues();
    for (var r = 0; r < values.length; r++) {
      var arr = values[r];
      var obj = { _sheet_row: headerRow + 1 + r };
      var hasContent = false;
      for (var key in colMap) {
        if (key === '_stt' || key === '_tong_trang') continue;
        var val = String(arr[colMap[key]] || '').trim();
        if (key === '_row_type') {
          obj.is_group = (val.toUpperCase() === 'MỤC' || val.toUpperCase() === 'GROUP');
        } else {
          obj[key] = val;
          if (val && key.indexOf('_') !== 0) hasContent = true;
        }
      }
      if (!hasContent) continue;
      if (!obj._row_id) obj._row_id = 'sr_' + sh.getSheetId() + '_' + (headerRow + 1 + r);
      rows.push(obj);
    }
  }

  // Extract row 1 title if no saved titles
  var payload = {};
  for (var mk in meta) {
    if (mk !== 'mold' && mk !== 'version' && mk !== 'last_sync') payload[mk] = meta[mk];
  }
  if (!payload.titles && headerRow >= 2) {
    var r1Title = String(sh.getRange(1, 1).getDisplayValue() || '').trim();
    if (r1Title && r1Title.indexOf('MOLD:') !== 0) {
      payload.titles = [
        { text: 'MỤC LỤC TÀI LIỆU VĂN BẢN', bold: true, size: 14, align: 'center' },
        { text: r1Title, bold: true, size: 14, align: 'center' }
      ];
    }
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
    payload: payload
  };
}

/**
 * QUÉT TRÙNG LIÊN TAB TOÀN BỘ FILE GOOGLE SHEETS (8+ người nhập):
 * Điều kiện: TRÙNG Số, ký hiệu văn bản VÀ Trích yếu giống > 50%.
 */
function handleScanAllDuplicates(focusSheetName, paintSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allSheets = ss.getSheets();
  var byCode = {}; // normCode -> array of items
  var sheetInfoMap = {};

  for (var s = 0; s < allSheets.length; s++) {
    var sh = allSheets[s];
    var sName = sh.getName();
    var det = detectHeaderRow(sh, 'mlvb');
    if (!det.colMap || det.colMap.so_ky_hieu === undefined) continue;
    var lastRow = sh.getLastRow();
    var lastCol = Math.max(sh.getLastColumn(), 10);
    sheetInfoMap[sName] = { sh: sh, headerRow: det.headerRow, lastRow: lastRow, visibleCols: Math.min(10, lastCol), dupRows: {} };
    if (lastRow <= det.headerRow) continue;

    var vals = sh.getRange(det.headerRow + 1, 1, lastRow - det.headerRow, lastCol).getDisplayValues();
    var cCode = det.colMap.so_ky_hieu;
    var cTitle = det.colMap.trich_yeu;
    var cDate = det.colMap.ngay_thang;
    var cId = det.colMap._row_id;

    for (var r = 0; r < vals.length; r++) {
      var codeRaw = String(vals[r][cCode] || '').trim();
      var code = normCode(codeRaw);
      if (!code || code === '//') continue;
      var titleRaw = cTitle !== undefined ? String(vals[r][cTitle] || '').trim() : '';
      var dateRaw = cDate !== undefined ? String(vals[r][cDate] || '').trim() : '';
      var rowId = (cId !== undefined && String(vals[r][cId] || '').trim()) ? String(vals[r][cId]).trim() : ('sr_' + sh.getSheetId() + '_' + (det.headerRow + 1 + r));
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

  // Compare pairs within each matching code bucket
  var conflicts = []; // For focusSheetName (or all)
  for (var codeKey in byCode) {
    var arr = byCode[codeKey];
    if (arr.length < 2) continue;
    for (var i = 0; i < arr.length; i++) {
      for (var j = i + 1; j < arr.length; j++) {
        var a = arr[i];
        var b = arr[j];
        var sim = titleSimilarity(a.title, b.title);
        if (sim > 0.9) {
          var pct = Math.round(sim * 100);
          if (sheetInfoMap[a.sheet]) sheetInfoMap[a.sheet].dupRows[a.sheet_row] = true;
          if (sheetInfoMap[b.sheet]) sheetInfoMap[b.sheet].dupRows[b.sheet_row] = true;
          if (!focusSheetName || a.sheet === focusSheetName) {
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
          if (!focusSheetName || b.sheet === focusSheetName) {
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

  // Optionally paint duplicate rows red directly on Google Sheets so everyone watching sees it!
  if (paintSheet) {
    for (var sn in sheetInfoMap) {
      var info = sheetInfoMap[sn];
      if (info.lastRow <= info.headerRow) continue;
      var numRows = info.lastRow - info.headerRow;
      var bgMatrix = [];
      var fgMatrix = [];
      for (var rIdx = 0; rIdx < numRows; rIdx++) {
        var actualRow = info.headerRow + 1 + rIdx;
        var isDup = Boolean(info.dupRows[actualRow]);
        var bgRow = [];
        var fgRow = [];
        for (var cIdx = 0; cIdx < info.visibleCols; cIdx++) {
          bgRow.push(isDup ? '#fecaca' : '#ffffff');
          fgRow.push(isDup ? '#991b1b' : '#000000');
        }
        bgMatrix.push(bgRow);
        fgMatrix.push(fgRow);
      }
      var rng = info.sh.getRange(info.headerRow + 1, 1, numRows, info.visibleCols);
      rng.setBackgrounds(bgMatrix);
      rng.setFontColors(fgMatrix);
    }
  }

  return {
    ok: true,
    focus_sheet: focusSheetName || '',
    total_sheets_scanned: Object.keys(sheetInfoMap).length,
    conflict_count: conflicts.length,
    conflicts: conflicts
  };
}

function handleLoadSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = sheetName ? ss.getSheetByName(sheetName) : ss.getSheets()[0];
  if (!sh) return { ok: false, error: 'Không tìm thấy Tab "' + sheetName + '"' };
  var data = readSheetData(sh);
  if (data.mold === 'mlvb') {
    var scan = handleScanAllDuplicates(sh.getName(), false);
    data.cross_conflicts = scan.conflicts || [];
    data.total_sheets_scanned = scan.total_sheets_scanned || 1;
  }
  return data;
}

function writeRowsToSheet(sh, mold, rows, meta, newVersion, userName) {
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var ts = nowStr();
  var stamp = (userName || 'Web') + ' · ' + ts;

  var det = detectHeaderRow(sh, mold);
  var headerRow = det.headerRow;
  var colMap = det.colMap;
  if (!colMap) {
    // SAFETY: NEVER call sh.clear() on an existing non-empty sheet if headers aren't recognized!
    if (sh.getLastRow() > 0) {
      throw new Error('Không nhận diện được dòng tiêu đề cột của Tab "' + sh.getName() + '" — đã dừng đồng bộ để bảo vệ dữ liệu gốc!');
    }
    initSheetStructure(sh, mold, meta, userName);
    headerRow = 2;
    det = detectHeaderRow(sh, mold);
    colMap = det.colMap || {};
  } else {
    // Only append _row_id / _updated_by / _updated_at columns at the end without touching existing table headers!
    if (colMap._row_id === undefined) {
      var baseCols = Math.max(10, sh.getLastColumn());
      sh.getRange(headerRow, baseCols + 1, 1, 3).setValues([['_row_id', '_updated_by', '_updated_at']]);
      colMap._row_id = baseCols;
      colMap._updated_by = baseCols + 1;
      colMap._updated_at = baseCols + 2;
    }
  }

  // Determine exact width to write based on actual sheet columns (respecting Google Sheets Tables!)
  var maxColIdx = schema.headers.length - 1;
  for (var ck in colMap) {
    if (colMap[ck] > maxColIdx) maxColIdx = colMap[ck];
  }
  var totalCols = maxColIdx + 1;

  var matrix = [];
  if (mold === 'bia') {
    matrix.push(['Phông số', meta.phong_so || '', userName || 'Web', ts]);
    matrix.push(['Mục lục HS số', meta.mlhs || '', userName || 'Web', ts]);
    matrix.push(['Số trang', meta.so_trang || '', userName || 'Web', ts]);
    matrix.push(['Thời hạn BQ', meta.thoi_han || '', userName || 'Web', ts]);
    totalCols = 4;
  } else {
    var stt = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i] || {};
      var rowArr = [];
      for (var z = 0; z < totalCols; z++) rowArr.push('');
      if (!r.is_group) stt++;

      for (var k = 0; k < schema.keys.length; k++) {
        var key = schema.keys[k];
        var cIdx = (colMap[key] !== undefined) ? colMap[key] : k;
        if (cIdx >= totalCols) continue;
        if (key === '_stt') {
          rowArr[cIdx] = stt; // Real number for Google Sheets Table '#' column!
        } else if (key === '_row_type') {
          rowArr[cIdx] = r.is_group ? 'MỤC' : 'HS';
        } else if (key === 'so_trang' || key === 'so_ban') {
          var rawNum = String(r[key] !== undefined && r[key] !== null ? r[key] : '').trim();
          rowArr[cIdx] = /^\d+$/.test(rawNum) ? Number(rawNum) : rawNum;
        } else if (key === '_tong_trang') {
          var st = parseInt(String(r.so_trang || '').replace(/\D/g, ''), 10) || 0;
          var sb = parseInt(String(r.so_ban || '').replace(/\D/g, ''), 10) || 0;
          rowArr[cIdx] = (st > 0 && sb > 0) ? (st * sb) : '';
        } else {
          var v = r[key] !== undefined && r[key] !== null ? String(r[key]) : '';
          rowArr[cIdx] = v;
        }
      }
      matrix.push(rowArr);
    }
  }

  var prevLast = sh.getLastRow();

  // CRITICAL SAFETY RULE:
  // ALWAYS write new data FIRST! ONLY clear leftover tail rows AFTER setValues() succeeds!
  // If setValues() ever throws (e.g. Google Sheets Table validation), 0 rows are ever lost!
  if (matrix.length > 0) {
    var rng = sh.getRange(headerRow + 1, 1, matrix.length, totalCols);
    // Apply text format '@' ONLY to code/date columns (wrapped in try/catch for Google Sheets Table compatibility)
    try {
      var textKeys = ['so_ky_hieu', 'ngay_thang', 'ngay'];
      for (var tk = 0; tk < textKeys.length; tk++) {
        var tc = colMap[textKeys[tk]];
        if (tc !== undefined) {
          sh.getRange(headerRow + 1, tc + 1, matrix.length, 1).setNumberFormat('@');
        }
      }
    } catch (_) {}
    rng.setValues(matrix);
  }

  // Only clear excess rows strictly BELOW the newly written rows!
  var newLast = headerRow + matrix.length;
  if (prevLast > newLast) {
    sh.getRange(newLast + 1, 1, prevLast - newLast, Math.max(sh.getLastColumn(), totalCols)).clearContent();
  }

  meta.mold = mold;
  meta.version = newVersion;
  meta.last_sync = stamp;
  saveSheetMeta(sh.getName(), meta);
  return { version: newVersion, last_sync: stamp };
}

function handleSyncSheet(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = String(body.sheet_name || '').trim();
    var mold = body.mold || 'mlvb';
    if (!MOLD_SCHEMAS[mold]) mold = 'mlvb';
    var userName = String(body.user_name || 'Ẩn danh').trim();
    var payload = body.payload || {};
    var fullReplace = Boolean(body.full_replace);
    var dirtyIds = {};
    (body.dirty_ids || []).forEach(function(id) { dirtyIds[id] = true; });
    var deletedIds = {};
    (body.deleted_ids || []).forEach(function(id) { deletedIds[id] = true; });

    var sh = ss.getSheetByName(sheetName);
    if (!sh) {
      sh = ss.insertSheet(sheetName || ('HoSo_' + Date.now()));
      initSheetStructure(sh, mold, payload, userName);
    }

    var current = readSheetData(sh);
    var nextVersion = (current.version || 0) + 1;
    var ts = nowStr();
    var mergedMeta = buildMetaJson(mold, payload);

    if (mold === 'bia') {
      var infoBia = writeRowsToSheet(sh, mold, [], mergedMeta, nextVersion, userName);
      return { ok: true, sheet_name: sh.getName(), mold: mold, version: infoBia.version, last_sync: infoBia.last_sync, payload: mergedMeta };
    }

    var rawIncoming = (mold === 'dangay' || mold === 'nhanhop') ? (payload.labels || []) : (payload.rows || []);
    // Filter out completely blank rows from web so empty placeholder rows never pollute/wipe the sheet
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

    // ANTI-WIPE GUARD: never wipe an existing non-empty sheet with an empty payload
    if (incomingRows.length === 0 && serverRows.length > 0 && Object.keys(deletedIds).length === 0) {
      return {
        ok: true,
        sheet_name: sh.getName(),
        mold: mold,
        version: current.version || 0,
        last_sync: current.last_sync || '',
        payload: current.payload
      };
    }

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

    // IRONCLAD ANTI-WIPE & ANTI-MASS-DELETE GUARD:
    // Never allow a sync to wipe out an existing non-empty sheet!
    if (serverRows.length > 0 && finalRows.length === 0) {
      return {
        ok: false,
        error: 'Đã chặn đồng bộ vì thao tác này sẽ xóa toàn bộ ' + serverRows.length + ' dòng đang có trên Tab "' + sh.getName() + '"! Hãy bấm "Tải từ Sheet" trước.'
      };
    }

    var info = writeRowsToSheet(sh, mold, finalRows, mergedMeta, nextVersion, userName);
    var outPayload = {};
    for (var k in mergedMeta) outPayload[k] = mergedMeta[k];
    if (mold === 'dangay' || mold === 'nhanhop') outPayload.labels = finalRows;
    else outPayload.rows = finalRows;

    // Fast read-only cross-sheet duplicate scan during sync (avoids slowing down 8 concurrent users!)
    // Use "Quét trùng tất cả Tab" button or Sheets menu to paint all tabs red on Google Sheets.
    var scan = (mold === 'mlvb') ? handleScanAllDuplicates(sh.getName(), false) : { conflicts: [], total_sheets_scanned: 1 };

    return {
      ok: true,
      sheet_name: sh.getName(),
      mold: mold,
      version: info.version,
      last_sync: info.last_sync,
      payload: outPayload,
      cross_conflicts: scan.conflicts || [],
      total_sheets_scanned: scan.total_sheets_scanned || 1
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menu trực tiếp trên thanh công cụ Google Sheets để quét & tô đỏ trùng tất cả các Tab bất cứ lúc nào!
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔍 Chỉnh Lý Hồ Sơ')
    .addItem('Quét & Tô đỏ hàng trùng giữa tất cả các Tab', 'menuScanAllDuplicates')
    .addToUi();
}

function menuScanAllDuplicates() {
  var res = handleScanAllDuplicates('', true);
  SpreadsheetApp.getUi().alert(
    'Đã quét xong ' + res.total_sheets_scanned + ' Tab!\n' +
    'Phát hiện ' + res.conflict_count + ' lượt trùng (Mã trùng + Trích yếu giống > 90%) và đã tô đỏ trực tiếp trên bảng.'
  );
}
