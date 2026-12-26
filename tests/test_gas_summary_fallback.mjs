import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const gasPath = path.join(rootDir, 'google_apps_script', 'Code.gs');
const staticGasPath = path.join(rootDir, 'static', 'google_apps_script.gs');
const appJsPath = path.join(rootDir, 'static', 'app.js');

const gasSrc = fs.readFileSync(gasPath, 'utf8');
const staticGasSrc = fs.readFileSync(staticGasPath, 'utf8');
const appJsSrc = fs.readFileSync(appJsPath, 'utf8');

function makeSampleMatrix(title, date1, date2, lastPage) {
  return [
    [title],
    ['STT', 'Số, ký hiệu', 'Ngày tháng', 'Tên loại và trích yếu', 'Tác giả', 'Bản gốc/Bản chính', 'Bản sao', 'Độ mật', 'Trang số', 'Ghi chú', 'Số hộp', 'Số ĐVBQ'],
    ['1', '01-CV/DU', date1, 'Văn bản thử nghiệm 1', 'Đảng ủy', 'x', '', '', '1', '', '05', '12'],
    ['2', '02-CV/DU', date2, 'Văn bản thử nghiệm 2', 'Đảng ủy', 'x', '', '', lastPage, '', '', ''],
  ];
}

function createGasSandbox({ sheetsData, failBatchGetPred, failValuesGetPred }) {
  const calls = {
    batchGet: [],
    valuesGet: [],
    openSpreadsheet: 0,
  };
  const cacheStore = new Map();
  const scriptProps = new Map([
    ['CACHED_SS_ID', '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789'],
    ['CACHED_SS_TZ', 'Asia/Ho_Chi_Minh'],
  ]);
  const docProps = new Map();

  const makeSheetObj = (entry) => ({
    getName: () => entry.name,
    getSheetId: () => entry.sheetId,
    getLastRow: () => entry.matrix.length,
    getLastColumn: () => Math.max(0, ...entry.matrix.map((r) => r.length)),
    getMaxColumns: () => Math.max(12, ...entry.matrix.map((r) => r.length)),
    getRange: (r, c, numR, numC) => ({
      getValues: () => entry.matrix.slice(r - 1, r - 1 + numR).map((row) => {
        const out = [];
        for (let i = 0; i < numC; i++) out.push(row[c - 1 + i] ?? '');
        return out;
      }),
    }),
    getDataRange: () => ({
      getValues: () => entry.matrix,
    }),
  });

  const sheetObjs = sheetsData.map(makeSheetObj);

  const parseA1SheetName = (rangeStr) => {
    const m = String(rangeStr).match(/^'((?:[^']|'')+)'!(.+)$/);
    if (!m) return null;
    return m[1].replace(/''/g, "'");
  };

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    parseInt,
    parseFloat,
    isNaN,
    Logger: { log: () => {} },
    Session: { getScriptTimeZone: () => 'Asia/Ho_Chi_Minh' },
    Utilities: {
      formatDate: (d) => {
        const dd = String(d.getDate()).padStart(2, '0');
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        return `${dd}/${mm}/${d.getFullYear()}`;
      },
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => scriptProps.get(k) || null,
        setProperty: (k, v) => scriptProps.set(k, String(v)),
      }),
      getDocumentProperties: () => ({
        getProperty: (k) => docProps.get(k) || null,
        setProperty: (k, v) => docProps.set(k, String(v)),
        getProperties: () => Object.fromEntries(docProps.entries()),
      }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => cacheStore.get(k) || null,
        put: (k, v) => cacheStore.set(k, v),
        getAll: (keys) => {
          const out = {};
          for (const k of keys) if (cacheStore.has(k)) out[k] = cacheStore.get(k);
          return out;
        },
        putAll: (obj) => {
          for (const [k, v] of Object.entries(obj)) cacheStore.set(k, v);
        },
        remove: (k) => cacheStore.delete(k),
      }),
    },
    Sheets: {
      Spreadsheets: {
        Values: {
          batchGet: (ssId, opts) => {
            calls.batchGet.push(opts.ranges.slice());
            const valueRanges = [];
            for (const rng of opts.ranges) {
              const nm = parseA1SheetName(rng);
              const found = sheetsData.find((s) => s.name === nm);
              if (!found || (failBatchGetPred && failBatchGetPred(nm, rng))) {
                throw new Error(`API call to sheets.spreadsheets.values.batchGet failed with error: Unable to parse range: ${rng}`);
              }
              valueRanges.push({ range: rng, values: found.matrix });
            }
            return { valueRanges };
          },
          get: (ssId, rng) => {
            calls.valuesGet.push(rng);
            const nm = parseA1SheetName(rng);
            const found = sheetsData.find((s) => s.name === nm);
            if (!found || (failValuesGetPred && failValuesGetPred(nm, rng))) {
              throw new Error(`API call to sheets.spreadsheets.values.get failed with error: Unable to parse range: ${rng}`);
            }
            return { range: rng, values: found.matrix };
          },
        },
      },
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => {
        calls.openSpreadsheet++;
        return {
          getId: () => '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789',
          getSheets: () => sheetObjs,
          getSheetByName: (name) => sheetObjs.find((s) => s.getName() === name) || null,
        };
      },
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(gasSrc, sandbox, { filename: 'Code.gs' });
  return { sandbox, calls };
}

// 1. Parity check: Code.gs and static/google_apps_script.gs must be byte-identical
assert.equal(gasSrc, staticGasSrc, 'Code.gs and static/google_apps_script.gs must be identical');

// 2. GAS v3.17 tests covering all 3 reported failing tab patterns + edge cases
{
  const TAB_TRAILING_SPACE = 'CV VỀ CHUYÊN ĐỀ, VẤN ĐỀ NK 2015-2020 TỪ T05/2017 ĐẾN T08/2017 (N.TIẾN) ';
  const TAB_COMMA_BATCH_ONLY = 'CV VỀ CHUYÊN ĐỀ, VẤN ĐỀ TỪ T09/2017 ĐẾN T12/2017 (N.TIẾN)';
  const TAB_NFD_COMMA_FULL_API_FAIL = 'HO\u0323P BAN TH\u01af\u01a0\u0300NG VU\u0323 THA\u0301NG 11 N\u0102M 2019, DI\u1ec4N RA NG\u00c0Y 28/11/2019(2) (AN)';
  const TAB_NORMAL = 'BÁO CÁO NĂM 2018 (AN)';
  const TAB_RENAMED_REAL = 'HỒ SƠ ĐÃ ĐỔI TÊN (AN)';

  const sheetsData = [
    { name: TAB_NORMAL, sheetId: 101, matrix: makeSampleMatrix('BÁO CÁO NĂM 2018', '10/01/2018', '20/12/2018', '15') },
    { name: TAB_TRAILING_SPACE, sheetId: 102, matrix: makeSampleMatrix('CV CHUYÊN ĐỀ T05-T08/2017', '05/05/2017', '28/08/2017', '42') },
    { name: TAB_COMMA_BATCH_ONLY, sheetId: 103, matrix: makeSampleMatrix('CV CHUYÊN ĐỀ T09-T12/2017', '03/09/2017', '25/12/2017', '38') },
    { name: TAB_NFD_COMMA_FULL_API_FAIL, sheetId: 104, matrix: makeSampleMatrix('HỌP BTV THÁNG 11/2019', '28/11/2019', '28/11/2019', '19') },
    { name: TAB_RENAMED_REAL, sheetId: 105, matrix: makeSampleMatrix('HỒ SƠ ĐÃ ĐỔI TÊN', '01/02/2020', '15/03/2020', '27') },
  ];

  // Test 2A: Trailing-space tab succeeds directly via batchGet with 0 SpreadsheetApp calls
  {
    const { sandbox, calls } = createGasSandbox({ sheetsData });
    assert.equal(sandbox.GAS_VERSION, '3.17');
    const res = sandbox.handleGetTabsSummaryBatch({
      sheet_names: [TAB_NORMAL, TAB_TRAILING_SPACE],
      sheet_ids: [101, 102],
      refresh: true,
    });
    assert.equal(res.ok, true);
    assert.equal(res.items.length, 2);
    assert.equal(res.items[1].ok, true);
    assert.equal(res.items[1].requested_name, TAB_TRAILING_SPACE);
    assert.equal(res.items[1].last_page, '42');
    assert.equal(res.items[1].min_date, '05/05/2017');
    assert.equal(res.items[1].max_date, '28/08/2017');
    assert.equal(calls.openSpreadsheet, 0, 'Trailing-space tab should succeed without touching SpreadsheetApp');
    assert.ok(calls.batchGet[0].includes(`'${TAB_TRAILING_SPACE}'!A1:L`), 'Must preserve exact trailing space in A1 range');
  }

  // Test 2B: Comma tab fails batchGet -> succeeds via Values.get retry with 0 SpreadsheetApp calls
  {
    const { sandbox, calls } = createGasSandbox({
      sheetsData,
      failBatchGetPred: (nm) => nm.includes(','),
    });
    const res = sandbox.handleGetTabsSummaryBatch({
      sheet_names: [TAB_NORMAL, TAB_COMMA_BATCH_ONLY],
      sheet_ids: [101, 103],
      refresh: true,
    });
    assert.equal(res.items.every((it) => it.ok), true);
    assert.equal(res.items[1].last_page, '38');
    assert.equal(res.items[1].used_sheets_api, true);
    assert.equal(calls.valuesGet.length, 1);
    assert.equal(calls.openSpreadsheet, 0, 'Values.get single-tab retry should avoid SpreadsheetApp');
  }

  // Test 2C: Full mixed batch where BOTH batchGet and Values.get fail on NFD+comma tab,
  // plus a renamed tab (matched via sheet_id), plus a genuinely deleted tab
  {
    const { sandbox, calls } = createGasSandbox({
      sheetsData,
      failBatchGetPred: (nm) => nm.includes(','),
      failValuesGetPred: (nm) => nm === TAB_NFD_COMMA_FULL_API_FAIL,
    });
    const res = sandbox.handleGetTabsSummaryBatch({
      sheet_names: [
        TAB_NORMAL,
        TAB_COMMA_BATCH_ONLY,
        TAB_NFD_COMMA_FULL_API_FAIL,
        'TÊN CŨ CHƯA REFRESH (AN)',
        'TAB ĐÃ XÓA HOÀN TOÀN',
      ],
      sheet_ids: [101, 103, 104, 105, 999],
      refresh: true,
    });
    assert.equal(res.ok, true);
    assert.equal(res.items.length, 5);
    assert.equal(res.items[0].ok, true);
    assert.equal(res.items[0].used_sheets_api, true);
    assert.equal(res.items[1].ok, true);
    assert.equal(res.items[1].used_sheets_api, true);
    assert.equal(res.items[2].ok, true, 'NFD+comma tab must recover via SpreadsheetApp fallback');
    assert.equal(res.items[2].fallback_recovered, true);
    assert.equal(res.items[2].last_page, '19');
    assert.equal(res.items[2].min_date, '28/11/2019');
    assert.equal(res.items[3].ok, true, 'Renamed tab must recover via sheet_id');
    assert.equal(res.items[3].requested_name, 'TÊN CŨ CHƯA REFRESH (AN)');
    assert.equal(res.items[3].sheet_name, TAB_RENAMED_REAL);
    assert.equal(res.items[3].last_page, '27');
    assert.equal(res.items[4].ok, false, 'Genuinely deleted tab must still report ok:false');
    assert.equal(calls.openSpreadsheet, 1, 'SpreadsheetApp.getActiveSpreadsheet() must be opened AT MOST ONCE per batch');
  }

  // Test 2D: handleLoadSheetsBatch preserves exact trailing spaces in A1 range
  {
    const { sandbox, calls } = createGasSandbox({ sheetsData });
    const res = sandbox.handleLoadSheetsBatch({
      tabs: [{ name: TAB_TRAILING_SPACE, sheet_id: 102 }],
    });
    assert.equal(res.ok, true);
    assert.equal(res.items.length, 1);
    assert.equal(res.items[0].ok, true);
    assert.equal(calls.openSpreadsheet, 0);
    assert.ok(calls.batchGet[0].includes(`'${TAB_TRAILING_SPACE}'!A1:P`));
  }
}

// 3. Frontend app.js test: extract real gsFetchTabsSummaryBatch + gsGetSheetId + gsSummaryCacheKey
// and verify zero-redeploy client auto-rescue against a simulated legacy GAS v3.16!
{
  const extractFn = (src, fnHeader) => {
    const start = src.indexOf(fnHeader);
    assert.notEqual(start, -1, `Could not find ${fnHeader} in app.js`);
    let pDepth = 0;
    let bodyStart = -1;
    for (let i = src.indexOf('(', start); i < src.length; i++) {
      if (src[i] === '(') pDepth++;
      else if (src[i] === ')') {
        pDepth--;
        if (pDepth === 0) {
          bodyStart = src.indexOf('{', i + 1);
          break;
        }
      }
    }
    assert.notEqual(bodyStart, -1, `Could not find body start for ${fnHeader}`);
    let depth = 0;
    for (let i = bodyStart; i < src.length; i++) {
      if (src[i] === '{') depth++;
      else if (src[i] === '}') {
        depth--;
        if (depth === 0) return src.slice(start, i + 1);
      }
    }
    throw new Error(`Unbalanced braces for ${fnHeader}`);
  };

  const fnCode = [
    extractFn(appJsSrc, 'function gsSummaryCacheKey('),
    extractFn(appJsSrc, 'function isGasUnknownActionError('),
    extractFn(appJsSrc, 'function isGsTimeoutOrNetworkError('),
    extractFn(appJsSrc, 'function gsGetSheetId('),
    extractFn(appJsSrc, 'async function gsFetchTabsSummaryBatch('),
  ].join('\n\n');

  const apiCalls = [];
  const TAB_A = 'BÁO CÁO 2018 (AN)';
  const TAB_B = 'CV VỀ CHUYÊN ĐỀ, VẤN ĐỀ NK 2015-2020 TỪ T05/2017 ĐẾN T08/2017 (N.TIẾN) ';
  const TAB_C = 'HO\u0323P BAN TH\u01af\u01a0\u0300NG VU\u0323 THA\u0301NG 11 N\u0102M 2019, DI\u1ec4N RA NG\u00c0Y 28/11/2019(2) (AN)';

  const feSandbox = {
    Map,
    Set,
    Promise,
    Array,
    String,
    Number,
    Boolean,
    Math,
    gsState: {
      url: 'https://script.google.com/macros/s/test/exec',
      spreadsheetId: '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789',
      sheets: [
        { name: TAB_A, sheet_id: 201 },
        { name: TAB_B, sheet_id: 202 },
        { name: TAB_C, sheet_id: 203 },
      ],
    },
    gsTabSummaryCache: new Map(),
    _gasSupportsSummaryApi: null,
    _gasLastUsedSheetsApi: null,
    gsHydrateSummaryCache: () => {},
    gsPersistSummaryCache: () => {},
    gsSyncCapabilitiesFromResponse: () => {},
    buildSummaryFromLoadSheetPayload: () => ({ ok: true }),
    gsCallApi: async (body) => {
      apiCalls.push(body);
      // Simulate legacy GAS v3.16: batchGet fails on tabs with comma, but get_tab_summary rescues via sheet_id!
      if (body.action === 'get_tabs_summary_batch') {
        assert.deepEqual(Array.from(body.sheet_names), [TAB_A, TAB_B, TAB_C], 'Frontend must preserve exact untrimmed tab names');
        assert.deepEqual(Array.from(body.sheet_ids), [201, 202, 203], 'Frontend must send parallel sheet_ids');
        return {
          ok: true,
          gas_version: '3.16',
          used_sheets_api: true,
          items: [
            { ok: true, sheet_name: TAB_A, min_date: '01/01/2018', max_date: '31/12/2018', last_page: '10', doc_count: 5 },
            { ok: false, sheet_name: TAB_B.trim(), error: `Không đọc được tab "${TAB_B.trim()}" (Unable to parse range)` },
            { ok: false, sheet_name: TAB_C, error: `Không đọc được tab "${TAB_C}" (Unable to parse range)` },
          ],
        };
      }
      if (body.action === 'get_tab_summary') {
        assert.ok(body.sheet_id === 202 || body.sheet_id === 203, 'Auto-rescue must pass exact sheet_id');
        return {
          ok: true,
          sheet_name: body.sheet_name,
          min_date: '05/05/2017',
          max_date: '28/08/2017',
          last_page: body.sheet_id === 202 ? '42' : '19',
          doc_count: 8,
          used_sheets_api: false,
        };
      }
      throw new Error('Unexpected action: ' + body.action);
    },
  };

  vm.createContext(feSandbox);
  vm.runInContext(fnCode, feSandbox, { filename: 'app_extracted.js' });

  // Verify gsGetSheetId matches both exact and trimmed names
  assert.equal(feSandbox.gsGetSheetId(TAB_B), 202);
  assert.equal(feSandbox.gsGetSheetId(TAB_B.trim()), 202);

  const chunks = [];
  const out = await feSandbox.gsFetchTabsSummaryBatch(
    feSandbox.gsState.sheets,
    { onChunkDone: (items) => chunks.push(...items) }
  );

  assert.equal(out.failed.length, 0, 'All 3 tabs should succeed via auto-rescue even on legacy GAS v3.16');
  assert.equal(chunks.length, 3);
  assert.equal(out.map.get(TAB_B).last_page, '42');
  assert.equal(out.map.get(TAB_C).last_page, '19');
  assert.equal(apiCalls.filter((c) => c.action === 'get_tab_summary').length, 2, 'Only the 2 failed tabs should trigger single-tab rescue');
}

console.log('ALL GAS v3.17 & FRONTEND AUTO-RESCUE TESTS PASSED!');
