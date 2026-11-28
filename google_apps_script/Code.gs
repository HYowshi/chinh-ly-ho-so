/**
 * ============================================================================
 * GOOGLE APPS SCRIPT BRIDGE — TOOL CHỈNH LÝ HỒ SƠ (ĐA NGƯỜI NHẬP 2 CHIỀU)
 * ============================================================================
 * HƯỚNG DẪN CÀI ĐẶT (2 PHÚT — MIỄN PHÍ 100%):
 * 1. Mở file Google Sheets của nhóm (hoặc tạo mới tại sheets.new).
 * 2. Chọn menu: Tiện ích mở rộng (Extensions) -> Apps Script.
 * 3. Xóa hết code mặc định, dán toàn bộ file này vào -> bấm Lưu (Ctrl+S).
 * 4. Bấm nút "Triển khai" (Deploy) -> "Tùy chọn triển khai mới" (New deployment).
 * 5. Chọn loại: "Ứng dụng web" (Web app):
 *      - Thực thi với tư cách (Execute as): Tôi (Me)
 *      - Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 6. Bấm "Triển khai" -> Cấp quyền -> Copy "URL ứng dụng web" (dạng https://script.google.com/macros/s/.../exec).
 * 7. Dán URL đó vào nút "Google Sheets" trên web chỉnh lý hồ sơ!
 */

var MOLD_SCHEMAS = {
  mlvb: {
    headers: ['STT', 'Số ký hiệu', 'Ngày tháng', 'Trích yếu nội dung', 'Tác giả', 'Số trang', 'BC/BS', 'Ghi chú', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'so_ky_hieu', 'ngay_thang', 'trich_yeu', 'tac_gia', 'so_trang', 'ban_chinh_sao', 'ghi_chu', '_row_id', '_updated_by', '_updated_at']
  },
  hop: {
    headers: ['STT', 'Nội dung hồ sơ', 'Thời hạn BQ', 'Ghi chú', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_stt', 'noi_dung', 'thoi_han', 'ghi_chu', '_row_id', '_updated_by', '_updated_at']
  },
  bangke: {
    headers: ['Loại dòng', 'Số ĐVBQ', 'Tên đơn vị bảo quản / Mục', 'Thời gian', 'Số tờ', 'Thời hạn BQ', 'Ghi chú', '_row_id', '_updated_by', '_updated_at'],
    keys: ['_row_type', 'so_dvbq', 'ten_dvbq', 'thoi_gian', 'so_to', 'thoi_han', 'ghi_chu', '_row_id', '_updated_by', '_updated_at']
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

function doGet(e) {
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    var action = p.action || 'ping';
    if (action === 'ping' || action === 'list_sheets') {
      return jsonOut(handleListSheets());
    }
    if (action === 'load_sheet') {
      return jsonOut(handleLoadSheet(p.sheet || ''));
    }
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

    if (action === 'ping' || action === 'list_sheets') {
      return jsonOut(handleListSheets());
    }
    if (action === 'create_sheet') {
      return jsonOut(handleCreateSheet(body));
    }
    if (action === 'load_sheet') {
      return jsonOut(handleLoadSheet(body.sheet_name || ''));
    }
    if (action === 'sync_sheet') {
      return jsonOut(handleSyncSheet(body));
    }
    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function detectMoldFromSheet(sh) {
  var a1 = String(sh.getRange(1, 1).getValue() || '').trim();
  if (a1.indexOf('MOLD:') === 0) {
    var m = a1.slice(5).trim();
    if (MOLD_SCHEMAS[m]) return m;
  }
  return 'mlvb';
}

function handleListSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets().map(function(sh) {
    var a1 = String(sh.getRange(1, 1).getValue() || '');
    var c1 = Number(sh.getRange(1, 3).getValue() || 0);
    var d1 = String(sh.getRange(1, 4).getValue() || '');
    var mold = (a1.indexOf('MOLD:') === 0) ? a1.slice(5).trim() : 'mlvb';
    var lastRow = Math.max(0, sh.getLastRow() - 2);
    return {
      name: sh.getName(),
      mold: MOLD_SCHEMAS[mold] ? mold : 'mlvb',
      version: c1,
      last_sync: d1,
      row_count: lastRow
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
  var meta = buildMetaJson(mold, payload || {});
  sh.clear();
  sh.getRange(1, 1, 1, 4).setValues([[
    'MOLD:' + mold,
    JSON.stringify(meta),
    1,
    (userName || 'Web') + ' · ' + nowStr()
  ]]);
  sh.getRange(1, 1, 1, 4).setBackground('#e2e8f0').setFontSize(8).setFontColor('#475569');
  sh.getRange(2, 1, 1, schema.headers.length).setValues([schema.headers]);
  sh.getRange(2, 1, 1, schema.headers.length)
    .setBackground('#1e3a8a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sh.setFrozenRows(2);
  // Hide metadata row 1 height small for clean view
  sh.setRowHeight(1, 18);
  sh.setRowHeight(2, 28);
}

function buildMetaJson(mold, payload) {
  var meta = {};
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
    var existing = ss.getSheetByName(name);
    if (existing) {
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
  var mold = detectMoldFromSheet(sh);
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var metaStr = String(sh.getRange(1, 2).getValue() || '{}');
  var version = Number(sh.getRange(1, 3).getValue() || 0);
  var lastSync = String(sh.getRange(1, 4).getValue() || '');
  var meta = {};
  try { meta = JSON.parse(metaStr); } catch (_) { meta = {}; }

  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), schema.keys.length);
  var rows = [];
  var needsIdBackfill = false;

  if (lastRow >= 3) {
    var values = sh.getRange(3, 1, lastRow - 2, lastCol).getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      var arr = values[i];
      // Check if completely empty row
      var hasContent = false;
      for (var c = 0; c < Math.min(arr.length, schema.keys.length - 3); c++) {
        if (String(arr[c] || '').trim() !== '') { hasContent = true; break; }
      }
      if (!hasContent) continue;

      var obj = {};
      for (var k = 0; k < schema.keys.length; k++) {
        var key = schema.keys[k];
        var val = String(arr[k] || '');
        if (key === '_stt') continue;
        if (key === '_row_type') {
          obj.is_group = (val.toUpperCase() === 'MỤC' || val.toUpperCase() === 'GROUP');
        } else {
          obj[key] = val;
        }
      }
      if (!obj._row_id) {
        obj._row_id = genId();
        needsIdBackfill = true;
      }
      rows.push(obj);
    }
  }

  // Backfill _row_id if someone typed rows directly in Google Sheets!
  if (needsIdBackfill && (mold === 'mlvb' || mold === 'hop' || mold === 'bangke' || mold === 'dangay' || mold === 'nhanhop')) {
    var idColIdx = schema.keys.indexOf('_row_id') + 1;
    if (idColIdx > 0 && lastRow >= 3) {
      var rawVals = sh.getRange(3, 1, lastRow - 2, lastCol).getDisplayValues();
      var rIdx = 0;
      for (var r = 0; r < rawVals.length; r++) {
        var nonEmpty = false;
        for (var cc = 0; cc < Math.min(rawVals[r].length, schema.keys.length - 3); cc++) {
          if (String(rawVals[r][cc] || '').trim() !== '') { nonEmpty = true; break; }
        }
        if (!nonEmpty) continue;
        if (!String(rawVals[r][idColIdx - 1] || '').trim() && rows[rIdx]) {
          sh.getRange(3 + r, idColIdx).setValue(rows[rIdx]._row_id);
        }
        rIdx++;
      }
    }
  }

  var payload = {};
  for (var mk in meta) payload[mk] = meta[mk];
  if (mold === 'dangay' || mold === 'nhanhop') {
    payload.labels = rows;
  } else if (mold !== 'bia') {
    payload.rows = rows;
  }

  return {
    ok: true,
    sheet_name: sh.getName(),
    mold: mold,
    version: version,
    last_sync: lastSync,
    payload: payload
  };
}

function handleLoadSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = sheetName ? ss.getSheetByName(sheetName) : ss.getSheets()[0];
  if (!sh) return { ok: false, error: 'Không tìm thấy Tab "' + sheetName + '"' };
  return readSheetData(sh);
}

function writeRowsToSheet(sh, mold, rows, meta, newVersion, userName) {
  var schema = MOLD_SCHEMAS[mold] || MOLD_SCHEMAS.mlvb;
  var ts = nowStr();
  var stamp = (userName || 'Web') + ' · ' + ts;

  // Ensure header rows exist
  var a1 = String(sh.getRange(1, 1).getValue() || '');
  if (a1.indexOf('MOLD:') !== 0) {
    initSheetStructure(sh, mold, meta, userName);
  }

  sh.getRange(1, 1, 1, 4).setValues([['MOLD:' + mold, JSON.stringify(meta), newVersion, stamp]]);
  sh.getRange(2, 1, 1, schema.headers.length).setValues([schema.headers]);

  var matrix = [];
  if (mold === 'bia') {
    matrix.push(['Phông số', meta.phong_so || '', userName || 'Web', ts]);
    matrix.push(['Mục lục HS số', meta.mlhs || '', userName || 'Web', ts]);
    matrix.push(['Số trang', meta.so_trang || '', userName || 'Web', ts]);
    matrix.push(['Thời hạn BQ', meta.thoi_han || '', userName || 'Web', ts]);
  } else {
    var stt = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i] || {};
      var rowArr = [];
      if (!r.is_group) stt++;
      for (var k = 0; k < schema.keys.length; k++) {
        var key = schema.keys[k];
        if (key === '_stt') {
          rowArr.push(stt);
        } else if (key === '_row_type') {
          rowArr.push(r.is_group ? 'MỤC' : 'HS');
        } else {
          // Prefix with single quote if starts with 0 (like '01) or date so Sheets doesn't strip leading zeros
          var v = r[key] !== undefined && r[key] !== null ? String(r[key]) : '';
          rowArr.push(v);
        }
      }
      matrix.push(rowArr);
    }
  }

  var prevLast = sh.getLastRow();
  if (prevLast >= 3) {
    sh.getRange(3, 1, prevLast - 2, Math.max(sh.getLastColumn(), schema.headers.length)).clearContent();
  }
  if (matrix.length > 0) {
    var rng = sh.getRange(3, 1, matrix.length, schema.headers.length);
    rng.setNumberFormat('@'); // Plain text so '01', '04/03/2025' never get mangled by Google Sheets!
    rng.setValues(matrix);
  }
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

    // Merge metadata
    var mergedMeta = buildMetaJson(mold, payload);

    if (mold === 'bia') {
      var infoBia = writeRowsToSheet(sh, mold, [], mergedMeta, nextVersion, userName);
      return {
        ok: true,
        sheet_name: sh.getName(),
        mold: mold,
        version: infoBia.version,
        last_sync: infoBia.last_sync,
        payload: mergedMeta
      };
    }

    var incomingRows = (mold === 'dangay' || mold === 'nhanhop') ? (payload.labels || []) : (payload.rows || []);
    var serverRows = (mold === 'dangay' || mold === 'nhanhop') ? (current.payload.labels || []) : (current.payload.rows || []);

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
      // MULTI-USER SAFE ROW-LEVEL MERGE:
      // 1. Index server rows by _row_id
      var serverMap = {};
      for (var s = 0; s < serverRows.length; s++) {
        var sr = serverRows[s];
        if (sr._row_id && !deletedIds[sr._row_id]) {
          serverMap[sr._row_id] = sr;
        }
      }
      var seen = {};
      // 2. Walk incoming rows: if dirty or new -> use incoming; else -> keep server version (teammate's edit wins!)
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
      // 3. Append any brand-new rows added by teammates on server that this client hasn't seen yet!
      for (var t = 0; t < serverRows.length; t++) {
        var tr = serverRows[t];
        if (tr._row_id && !seen[tr._row_id] && !deletedIds[tr._row_id]) {
          finalRows.push(tr);
        }
      }
    }

    var info = writeRowsToSheet(sh, mold, finalRows, mergedMeta, nextVersion, userName);
    var outPayload = {};
    for (var k in mergedMeta) outPayload[k] = mergedMeta[k];
    if (mold === 'dangay' || mold === 'nhanhop') outPayload.labels = finalRows;
    else outPayload.rows = finalRows;

    return {
      ok: true,
      sheet_name: sh.getName(),
      mold: mold,
      version: info.version,
      last_sync: info.last_sync,
      payload: outPayload
    };
  } finally {
    lock.releaseLock();
  }
}
