let currentMold = 'mlvb';
let currentDraftId = null;
let activeTitleEl = null;
let activeCursorEl = null; // Tracks exact focused element inside active sheet (title, table cell, or dangay cell)

// ---- Undo / Redo History (Ctrl+Z / Ctrl+Y) ----
const historyByMold = {};
let isRestoringHistory = false;
let typingSnapTimer = null;

function getMoldHistory(mold = currentMold) {
  if (!historyByMold[mold]) historyByMold[mold] = { undo: [], redo: [], lastSnap: null };
  return historyByMold[mold];
}

function recordSnapshot(immediate = false) {
  if (isRestoringHistory) return;
  const doRecord = () => {
    const h = getMoldHistory(currentMold);
    const cur = JSON.stringify(collectPayload(currentMold));
    if (h.lastSnap === null) {
      h.lastSnap = cur;
      return;
    }
    if (cur === h.lastSnap) return;
    h.undo.push(h.lastSnap);
    if (h.undo.length > 60) h.undo.shift();
    h.lastSnap = cur;
    h.redo = [];
  };
  clearTimeout(typingSnapTimer);
  if (immediate) doRecord();
  else typingSnapTimer = setTimeout(doRecord, 950);
}

function performUndo() {
  clearTimeout(typingSnapTimer);
  const h = getMoldHistory(currentMold);
  // Flush any pending unsaved typing difference first
  const cur = JSON.stringify(collectPayload(currentMold));
  if (h.lastSnap !== null && cur !== h.lastSnap) {
    h.undo.push(h.lastSnap);
    h.lastSnap = cur;
  }
  if (!h.undo.length) return toast('Không còn thao tác nào để hoàn tác');
  const prev = h.undo.pop();
  h.redo.push(cur);
  h.lastSnap = prev;
  isRestoringHistory = true;
  applyPayload(currentMold, JSON.parse(prev));
  saveLocal();
  isRestoringHistory = false;
  toast('Đã hoàn tác (Ctrl+Z)');
}

function performRedo() {
  const h = getMoldHistory(currentMold);
  if (!h.redo.length) return toast('Không có thao tác để làm lại');
  const next = h.redo.pop();
  h.undo.push(h.lastSnap || JSON.stringify(collectPayload(currentMold)));
  h.lastSnap = next;
  isRestoringHistory = true;
  applyPayload(currentMold, JSON.parse(next));
  saveLocal();
  isRestoringHistory = false;
  toast('Đã làm lại (Ctrl+Y)');
}

// Track cursor placement strictly inside the active sheet
document.addEventListener('focusin', (e) => {
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (sheet && sheet.contains(e.target) && (e.target.tagName === 'TEXTAREA' || e.target.tagName === 'INPUT')) {
    activeCursorEl = e.target;
    syncRibbonFromEl(e.target);
  }
});

document.addEventListener('mousedown', (e) => {
  // Clicking empty desk outside the paper clears cursor so Add/Delete won't act blindly
  if (e.target.classList?.contains('desk')) {
    activeCursorEl = null;
    return;
  }
  // Clicking ANY empty space inside a table cell (top/bottom padding around a middle-aligned textarea)
  // immediately focuses that cell's input so users never have to aim at the narrow text strip!
  if (e.button === 0 && !e.shiftKey && !e.target.closest('textarea, input, button, .col-resizer, .col-drag-handle, .row-drag-handle')) {
    const cell = e.target.closest('.word-table td, .word-table th');
    if (cell) {
      const inp = cell.querySelector('textarea, input');
      if (inp) {
        e.preventDefault();
        inp.focus();
        try {
          const len = inp.value.length;
          inp.setSelectionRange(len, len);
        } catch (_) {}
      }
    }
  }
});

// ---- Word-Style Formatting Helpers (Works on BOTH Header lines AND Table cells!) ----
// ================= APP SETTINGS (SHORTHAND RULES, DEFAULTS, AUTO-FORMAT) =================
const APP_SETTINGS_KEY = 'clhs_app_settings_v2';
const DEFAULT_APP_SETTINGS = {
  shorthandRules: [
    { from: 'bg', to: 'Bản gốc', scope: 'ban_goc_chinh' },
    { from: 'bc', to: 'Bản chính', scope: 'ban_goc_chinh' },
    { from: 'bs', to: 'Bản sao', scope: 'ban_sao' },
    { from: 'm', to: 'Mật', scope: 'do_mat' },
    { from: 'tm', to: 'Tối Mật', scope: 'do_mat' },
    { from: 'cd', to: 'Chưa đóng dấu', scope: 'ghi_chu' },
    { from: 'ck', to: 'Chưa ký', scope: 'ghi_chu' },
    { from: 'p', to: 'Photo', scope: 'ghi_chu' },
  ],
  defaultPhong: '24',
  defaultThoiHan: 'Vĩnh viễn',
  defaultBanGocChinh: '',
  defaultDoMat: '',
  defaultTacGia: '',
  termYears: 5,
  autoZeroPad: true,
  autoFormatDate: true,
  autoNormalizeDropdown: true,
  autoUpperTitle: true,
};

function loadAppSettings() {
  try {
    const raw = JSON.parse(localStorage.getItem(APP_SETTINGS_KEY) || 'null');
    if (raw && typeof raw === 'object') {
      return {
        ...DEFAULT_APP_SETTINGS,
        ...raw,
        shorthandRules: Array.isArray(raw.shorthandRules)
          ? raw.shorthandRules.map(r => ({
              from: String(r?.from ?? '').trim(),
              to: String(r?.to ?? '').trim(),
              scope: String(r?.scope || 'ban_goc_chinh'),
            })).filter(r => r.from !== '' && r.to !== '')
          : DEFAULT_APP_SETTINGS.shorthandRules.map(r => ({ ...r })),
      };
    }
    // Migrate compatible preferences from v1 once (without importing obsolete BC/BS rules)
    const oldV1 = JSON.parse(localStorage.getItem('clhs_app_settings_v1') || 'null');
    if (oldV1 && typeof oldV1 === 'object') {
      return {
        ...DEFAULT_APP_SETTINGS,
        defaultPhong: oldV1.defaultPhong ?? DEFAULT_APP_SETTINGS.defaultPhong,
        defaultThoiHan: oldV1.defaultThoiHan ?? DEFAULT_APP_SETTINGS.defaultThoiHan,
        defaultTacGia: oldV1.defaultTacGia ?? DEFAULT_APP_SETTINGS.defaultTacGia,
        termYears: oldV1.termYears ?? DEFAULT_APP_SETTINGS.termYears,
        autoZeroPad: oldV1.autoZeroPad ?? DEFAULT_APP_SETTINGS.autoZeroPad,
        autoFormatDate: oldV1.autoFormatDate ?? DEFAULT_APP_SETTINGS.autoFormatDate,
        autoUpperTitle: oldV1.autoUpperTitle ?? DEFAULT_APP_SETTINGS.autoUpperTitle,
        shorthandRules: DEFAULT_APP_SETTINGS.shorthandRules.map(r => ({ ...r })),
      };
    }
  } catch (_) {}
  return {
    ...DEFAULT_APP_SETTINGS,
    shorthandRules: DEFAULT_APP_SETTINGS.shorthandRules.map(r => ({ ...r })),
  };
}

let appSettings = loadAppSettings();

function saveAppSettingsToStorage() {
  try { localStorage.setItem(APP_SETTINGS_KEY, JSON.stringify(appSettings)); } catch (_) {}
}

function applyShorthandRules(val, colKey, isBlur = false) {
  const raw = String(val ?? '');
  const trimmed = raw.trim();
  if (!trimmed) return raw;
  const low = trimmed.toLowerCase();
  for (const rule of (appSettings.shorthandRules || [])) {
    if (!rule.from) continue;
    const scopeMatch = rule.scope === 'all' || rule.scope === colKey;
    if (!scopeMatch) continue;
    // On live typing (not blur), only trigger numeric single-char shorthands on compact columns;
    // on blur, trigger all matching shorthands cleanly (case-insensitive)
    if (!isBlur) {
      if ((colKey === 'ban_goc_chinh' || colKey === 'ban_sao' || colKey === 'do_mat') && /^[0-9]$/.test(rule.from) && trimmed === rule.from) {
        return rule.to;
      }
    } else {
      if (low === rule.from.toLowerCase()) return rule.to;
    }
  }
  return raw;
}

// Global delegated shorthand expansion on blur for all table cells (tac_gia, ghi_chu, thoi_han, all)
document.addEventListener('focusout', (e) => {
  const el = e.target;
  if (!el || (el.tagName !== 'TEXTAREA' && el.tagName !== 'INPUT')) return;
  const k = el.dataset?.k;
  if (!k || k === 'ban_chinh_sao') return;
  const next = applyShorthandRules(el.value, k, true);
  if (next !== el.value) {
    el.value = next;
    if (el.tagName === 'TEXTAREA') autoResize(el);
    saveLocal();
  }
});

function isAutoUpperTitle(el) {
  if (!appSettings.autoUpperTitle) return false;
  return Boolean(el) && !el.classList.contains('no-upper') &&
    (Boolean(el.closest('.paper-titles')) || el.classList.contains('bia-input'));
}

// Auto-commit real UPPERCASE value on blur (safe for Vietnamese IME like Unikey/EVKey while typing)
document.addEventListener('focusout', (e) => {
  const el = e.target;
  if (el && (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') && isAutoUpperTitle(el)) {
    const up = (el.value || '').toLocaleUpperCase('vi-VN');
    if (el.value !== up) {
      el.value = up;
      if (el.tagName === 'TEXTAREA') autoResize(el);
    }
  }
});

const TOP_VALIGN_KEYS = new Set(['trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung']);

function rgbToHexColor(rgb) {
  const s = String(rgb || '').trim();
  if (s.startsWith('#')) return s;
  const m = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (!m) return '#000000';
  const h = (n) => Math.max(0, Math.min(255, parseInt(n, 10) || 0)).toString(16).padStart(2, '0');
  return `#${h(m[1])}${h(m[2])}${h(m[3])}`;
}

function getElStyle(el) {
  const cs = (el && window.getComputedStyle) ? window.getComputedStyle(el) : null;
  const isTitle = el.classList.contains('title-input');
  const isBia = el.classList.contains('bia-input');

  // Read REAL computed CSS as fallback so Ribbon ALWAYS matches every element's true default style across all 9 molds!
  const computedBold = cs ? (parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold') : false;
  const defaultBold = computedBold || isTitle || el.classList.contains('bold') || el.closest('.group-row') !== null;

  const computedItalic = cs ? (cs.fontStyle === 'italic' || cs.fontStyle === 'oblique') : false;
  const computedUnderline = cs ? String(cs.textDecorationLine || cs.textDecoration || '').includes('underline') : false;

  let defaultSize = 12.5;
  if (isTitle) defaultSize = el.classList.contains('title-lg') ? 16 : 14;
  else if (isBia) defaultSize = el.classList.contains('bia-26') ? 36 : (el.classList.contains('bia-20') ? 24 : 18);
  else if (el.classList.contains('nh2-phong') || el.classList.contains('nh2-subphong') || el.classList.contains('nh2-coquan') || el.classList.contains('nh2-khoa')) defaultSize = 14;
  else if (el.classList.contains('nh2-noidung') || el.classList.contains('nh2-dvbq')) defaultSize = 20;
  else if (el.classList.contains('nh2-capso')) defaultSize = 36;
  else if (el.classList.contains('nh2-kv-lbl-inp') || el.classList.contains('nh2-thbq')) defaultSize = 14;
  else if (cs && parseFloat(cs.fontSize) > 0) {
    defaultSize = Math.round((parseFloat(cs.fontSize) * 72 / 96) * 2) / 2;
  }

  let defaultAlign = (isTitle || isBia) ? 'center' : (el.classList.contains('center') ? 'center' : 'left');
  if (cs && cs.textAlign) {
    const ta = cs.textAlign.toLowerCase();
    if (ta === 'center') defaultAlign = 'center';
    else if (ta === 'right' || ta === 'end') defaultAlign = 'right';
    else if (ta === 'justify') defaultAlign = 'justify';
    else if (ta === 'left' || ta === 'start') defaultAlign = 'left';
  }

  let defaultFont = 'Times New Roman';
  if (cs && cs.fontFamily) {
    const firstFam = cs.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
    if (firstFam && firstFam.toLowerCase() !== 'serif' && firstFam.toLowerCase() !== 'sans-serif') {
      defaultFont = firstFam;
    }
  }

  let defaultLineHeight = 1.25;
  if (cs && cs.lineHeight && cs.lineHeight !== 'normal' && parseFloat(cs.fontSize) > 0) {
    const lhRatio = parseFloat(cs.lineHeight) / parseFloat(cs.fontSize);
    if (lhRatio >= 0.5 && lhRatio <= 4) defaultLineHeight = Math.round(lhRatio * 100) / 100;
  }

  const defaultColor = cs && cs.color ? rgbToHexColor(cs.color) : '#000000';
  const defaultValign = (el.dataset?.k && TOP_VALIGN_KEYS.has(el.dataset.k)) ? 'top' : 'middle';
  const textVal = isAutoUpperTitle(el) ? (el.value || '').toLocaleUpperCase('vi-VN') : el.value;
  return {
    text: textVal,
    bold: el.dataset.bold !== undefined ? el.dataset.bold === '1' : defaultBold,
    italic: el.dataset.italic !== undefined ? el.dataset.italic === '1' : computedItalic,
    underline: el.dataset.underline !== undefined ? el.dataset.underline === '1' : computedUnderline,
    size: parseFloat(el.dataset.size || String(defaultSize)),
    font: el.dataset.font || defaultFont,
    lineHeight: parseFloat(el.dataset.lineHeight || String(defaultLineHeight)),
    align: el.dataset.align || defaultAlign,
    valign: el.dataset.valign || defaultValign,
    color: el.dataset.color || defaultColor,
  };
}
const getTitleStyle = getElStyle;

function formatFontFamilyCss(fontName) {
  const f = String(fontName || '').trim();
  if (!f) return `'Times New Roman', Times, serif`;
  const safe = f.replace(/['"]/g, '');
  const sansSet = new Set(['arial', 'arial narrow', 'calibri', 'candara', 'corbel', 'segoe ui', 'tahoma', 'trebuchet ms', 'verdana', 'aptos', 'comic sans ms']);
  const monoSet = new Set(['consolas', 'courier new']);
  const fb = monoSet.has(safe.toLowerCase()) ? 'monospace' : (sansSet.has(safe.toLowerCase()) ? 'sans-serif' : `'Times New Roman', serif`);
  return `'${safe}', ${fb}`;
}

function applyElStyle(el, st) {
  el.dataset.bold = st.bold ? '1' : '0';
  el.dataset.italic = st.italic ? '1' : '0';
  el.dataset.underline = st.underline ? '1' : '0';
  if (st.size) el.dataset.size = String(st.size);
  if (st.font) el.dataset.font = st.font;
  if (st.lineHeight) el.dataset.lineHeight = String(st.lineHeight);
  if (st.align) el.dataset.align = st.align;
  if (st.valign) el.dataset.valign = st.valign;
  if (st.color) el.dataset.color = st.color;

  el.style.fontWeight = st.bold ? '700' : '400';
  el.style.fontStyle = st.italic ? 'italic' : 'normal';
  el.style.textDecoration = st.underline ? 'underline' : 'none';
  if (st.size) el.style.fontSize = st.size + 'pt';
  if (st.font) el.style.fontFamily = formatFontFamilyCss(st.font);
  if (st.lineHeight) el.style.lineHeight = String(st.lineHeight);
  if (st.color) el.style.color = st.color;
  if (st.align) {
    el.classList.remove('center');
    el.style.textAlign = st.align;
    el.style.textAlignLast = (st.align === 'justify') ? 'left' : '';
    el.style.textJustify = (st.align === 'justify') ? 'inter-word' : '';
  }
  if (st.valign) {
    const td = el.closest('td, th');
    if (td) td.style.verticalAlign = st.valign;
  }
  if (el.tagName === 'TEXTAREA') autoResize(el);
}
const applyTitleStyleToEl = applyElStyle;

function syncRibbonFromEl(el) {
  if (!el) return;
  if (el.classList.contains('title-input')) activeTitleEl = el;
  const st = getElStyle(el);
  document.getElementById('rbBold').classList.toggle('active', st.bold);
  document.getElementById('rbItalic').classList.toggle('active', st.italic);
  document.getElementById('rbUnderline').classList.toggle('active', st.underline);
  const cbar = document.getElementById('rbColorBar');
  if (cbar) cbar.style.background = st.color || '#000000';
  const cInp = document.getElementById('rbColorCustom');
  if (cInp) cInp.value = st.color || '#000000';
  const szVal = Math.round((Number(st.size) || 14) * 10) / 10;
  const szStr = String(szVal);
  const sizeInp = document.getElementById('rbSize');
  if (sizeInp && document.activeElement !== sizeInp) sizeInp.value = szStr;
  document.querySelectorAll('#rbSizeMenu button').forEach(b => {
    b.classList.toggle('active', b.dataset.sz === szStr);
  });
  const fontInp = document.getElementById('rbFont');
  if (fontInp && document.activeElement !== fontInp) fontInp.value = st.font || 'Times New Roman';
  document.querySelectorAll('#headerRibbon [data-align]').forEach(b => {
    b.classList.toggle('active', b.dataset.align === st.align);
  });
  document.querySelectorAll('#headerRibbon [data-valign]').forEach(b => {
    b.classList.toggle('active', b.dataset.valign === st.valign);
  });
  const lhVal = Math.round((Number(st.lineHeight) || 1.25) * 100) / 100;
  const lhInp = document.getElementById('inpRbLineHeight');
  if (lhInp && document.activeElement !== lhInp) lhInp.value = String(lhVal);
  document.querySelectorAll('#rbLineHeightMenu .rb-lh-item').forEach(b => {
    b.classList.toggle('active', Math.abs(parseFloat(b.dataset.lh) - lhVal) < 0.03);
  });
  const mergeBtn = document.getElementById('btnMergeCells');
  if (mergeBtn) {
    const td = el.closest?.('td');
    mergeBtn.classList.toggle('active', Boolean(td && (td.colSpan > 1 || td.rowSpan > 1)));
  }
}
const syncRibbonFromTitle = syncRibbonFromEl;

function bindTitleElement(el) {
  if (el._boundTitle) return;
  el._boundTitle = true;
  if (el.tagName === 'TEXTAREA') autoResize(el);
  el.addEventListener('focus', () => syncRibbonFromEl(el));
  el.addEventListener('input', () => {
    if (el.tagName === 'TEXTAREA') autoResize(el);
    saveLocal();
  });
  el.addEventListener('keydown', (e) => {
    if (e.ctrlKey && e.key.toLowerCase() === 'b') { e.preventDefault(); document.getElementById('rbBold').click(); return; }
    if (e.ctrlKey && e.key.toLowerCase() === 'i') { e.preventDefault(); document.getElementById('rbItalic').click(); return; }
    if (e.ctrlKey && e.key.toLowerCase() === 'u') { e.preventDefault(); document.getElementById('rbUnderline').click(); return; }
    if (e.ctrlKey && !e.shiftKey && !e.altKey && !e.metaKey && e.key.toLowerCase() === 'j') { e.preventDefault(); e.stopPropagation(); document.querySelector('#headerRibbon [data-align="justify"]')?.click(); return; }
    // Enter works like Word (inserts line break); ArrowUp/ArrowDown moves between header lines when at edge
    if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
    const val = el.value || '';
    const start = el.selectionStart ?? 0;
    const end = el.selectionEnd ?? 0;
    const container = el.closest('.paper-titles, .bia-frame');
    if (!container) return;
    const fields = [...container.querySelectorAll('textarea, input')];
    const idx = fields.indexOf(el);
    if (e.key === 'ArrowUp' && !val.slice(0, start).includes('\n') && idx > 0) {
      e.preventDefault();
      fields[idx - 1].focus();
    } else if (e.key === 'ArrowDown' && !val.slice(end).includes('\n')) {
      e.preventDefault();
      if (idx + 1 < fields.length) {
        fields[idx + 1].focus();
      } else {
        el.closest('.paper')?.querySelector('tbody .cell-area')?.focus();
      }
    }
  });
}

function getFormatTargets() {
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (!sheet) return [];
  // 1. If multi-cell selection is active -> apply to all selected cells!
  if (typeof isMultiSelected === 'function' && isMultiSelected()) {
    const grid = getSelectedCells();
    const list = [];
    grid.forEach(row => row.forEach(cell => list.push(cell.area)));
    if (list.length) return list;
  }
  // 2. If cursor is inside active sheet (table cell OR header line) -> apply to it!
  if (activeCursorEl && sheet.contains(activeCursorEl)) return [activeCursorEl];
  return [];
}

// Prevent ribbon buttons from stealing focus out of the table cell!
document.querySelectorAll('#headerRibbon button').forEach(btn => {
  btn.addEventListener('mousedown', (e) => e.preventDefault());
});

function applyFormatChange(mutator) {
  const targets = getFormatTargets();
  if (!targets.length) return toast('Hãy bấm vào 1 ô trong bảng hoặc dòng tiêu đề trước!');
  recordSnapshot(true);
  const baseSt = getElStyle(targets[0]);
  const updatedBase = mutator({ ...baseSt });
  targets.forEach(el => {
    const cur = getElStyle(el);
    applyElStyle(el, { ...cur, ...updatedBase });
  });
  syncRibbonFromEl(targets[0]);
  saveLocal();
  recordSnapshot(true);
  if (targets.length >= 2) {
    toast(`Đã định dạng ${targets.length} ô`);
  }
}

document.getElementById('rbBold').onclick = () => applyFormatChange(st => ({ bold: !st.bold }));
document.getElementById('rbItalic').onclick = () => applyFormatChange(st => ({ italic: !st.italic }));
document.getElementById('rbUnderline').onclick = () => applyFormatChange(st => ({ underline: !st.underline }));
document.getElementById('rbColorBtn').onclick = (e) => {
  e.stopPropagation();
  document.getElementById('colorPopup').classList.toggle('hidden');
};
document.querySelectorAll('#colorSwatches .swatch').forEach(sw => {
  sw.addEventListener('mousedown', (e) => e.preventDefault());
  sw.onclick = () => {
    applyFormatChange(() => ({ color: sw.dataset.color }));
    document.getElementById('colorPopup').classList.add('hidden');
  };
});
document.getElementById('rbColorCustom').oninput = (e) => {
  applyFormatChange(() => ({ color: e.target.value }));
};
document.addEventListener('click', (e) => {
  if (!e.target.closest('#colorPickerWrap')) {
    document.getElementById('colorPopup')?.classList.add('hidden');
  }
});
function commitFontSizeInput(rawVal, refocusCell = true) {
  const cleaned = String(rawVal || '').replace(',', '.').replace(/[^\d.]/g, '');
  let sz = parseFloat(cleaned);
  if (isNaN(sz) || sz <= 0) return;
  sz = Math.max(6, Math.min(72, Math.round(sz * 10) / 10));
  const sizeInp = document.getElementById('rbSize');
  if (sizeInp) sizeInp.value = String(sz);
  document.getElementById('rbSizeMenu')?.classList.add('hidden');
  applyFormatChange(() => ({ size: sz }));
  if (refocusCell && activeCursorEl) activeCursorEl.focus();
}

const _rbSizeInp = document.getElementById('rbSize');
if (_rbSizeInp) {
  _rbSizeInp.addEventListener('focus', () => _rbSizeInp.select());
  _rbSizeInp.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      commitFontSizeInput(_rbSizeInp.value, true);
    } else if (e.key === 'Escape') {
      document.getElementById('rbSizeMenu')?.classList.add('hidden');
      if (activeCursorEl) activeCursorEl.focus();
    } else if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault();
      const cur = parseFloat(String(_rbSizeInp.value || '14').replace(',', '.')) || 14;
      const next = Math.max(6, Math.min(72, Math.round((cur + (e.key === 'ArrowUp' ? 1 : -1)) * 10) / 10));
      commitFontSizeInput(next, false);
    }
  });
  _rbSizeInp.addEventListener('change', () => commitFontSizeInput(_rbSizeInp.value, false));
}
document.getElementById('rbSizeToggle')?.addEventListener('mousedown', (e) => e.preventDefault());
document.getElementById('rbSizeToggle')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const menu = document.getElementById('rbSizeMenu');
  if (!menu) return;
  menu.classList.toggle('hidden');
  const cur = String(_rbSizeInp?.value || '');
  menu.querySelectorAll('button').forEach(b => b.classList.toggle('active', b.dataset.sz === cur));
});
document.getElementById('rbSizeMenu')?.addEventListener('mousedown', (e) => e.preventDefault());
document.getElementById('rbSizeMenu')?.addEventListener('click', (e) => {
  const btn = e.target.closest('button[data-sz]');
  if (!btn) return;
  commitFontSizeInput(btn.dataset.sz, true);
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#rbSizeCombo')) {
    document.getElementById('rbSizeMenu')?.classList.add('hidden');
  }
  if (!e.target.closest('#rbFontCombo')) {
    document.getElementById('rbFontMenu')?.classList.add('hidden');
  }
});

// ================= WORD-STYLE THEME FONTS & FONT PICKER =================
const WORD_THEME_FONTS = [
  { name: 'Times New Roman', tag: 'Chuẩn VN' },
  { name: 'Calibri', tag: 'Body' },
  { name: 'Cambria', tag: 'Headings' },
  { name: 'Aptos', tag: 'Office mới' },
];
const WORD_ALL_FONTS = [
  'Arial',
  'Arial Narrow',
  'Book Antiqua',
  'Calibri',
  'Cambria',
  'Candara',
  'Comic Sans MS',
  'Consolas',
  'Constantia',
  'Corbel',
  'Courier New',
  'Garamond',
  'Georgia',
  'Palatino Linotype',
  'Segoe UI',
  'Tahoma',
  'Times New Roman',
  'Trebuchet MS',
  'Verdana',
];
const RECENT_FONTS_KEY = 'clhs_recent_fonts_v1';
let _rbFontKbIdx = -1;

// Curated Google Docs compatible fonts (Vietnamese-ready Google Fonts + Google Docs built-ins)
const GOOGLE_DOCS_COMPAT_FONTS = new Set([
  'arial', 'arimo', 'be vietnam', 'be vietnam pro', 'calibri', 'cambria', 'comic sans ms',
  'consolas', 'courier new', 'cousine', 'eb garamond', 'garamond', 'georgia',
  'ibm plex sans', 'ibm plex serif', 'inter', 'lato', 'lexend', 'libre baskerville',
  'lora', 'merriweather', 'montserrat', 'noto sans', 'noto serif', 'nunito',
  'open sans', 'oswald', 'playfair display', 'plus jakarta sans', 'pt sans', 'pt serif',
  'quicksand', 'raleway', 'roboto', 'roboto condensed', 'roboto mono', 'roboto slab',
  'source sans 3', 'source sans pro', 'source serif 4', 'source serif pro',
  'tahoma', 'times new roman', 'tinos', 'trebuchet ms', 'ubuntu', 'verdana',
]);

function isGoogleDocsFont(name) {
  return GOOGLE_DOCS_COMPAT_FONTS.has(String(name || '').trim().toLowerCase());
}

function guessAltFontInfo(name) {
  const low = String(name || '').toLowerCase();
  const isSans = /(sans|arial|avo|calibri|gothic|helvet|inter|lato|lexend|montser|nunito|quicksand|roboto|segoe|tahoma|ubuntu|verdana|vietnam)/.test(low);
  return {
    is_sans: isSans,
    alt_name: isSans ? 'Arial' : 'Times New Roman',
  };
}

// ---- IndexedDB Custom Font Manager (.ttf / .otf) ----
const CUSTOM_FONTS_DB = 'clhs_custom_fonts_db';
const CUSTOM_FONTS_STORE = 'fonts';
const customFontsMap = new Map(); // lowerName -> { name, fileName, b64, sizeBytes, isGoogleFont, alt_name, is_sans }

function openCustomFontsDb() {
  return new Promise((resolve, reject) => {
    if (!window.indexedDB) return resolve(null);
    const req = indexedDB.open(CUSTOM_FONTS_DB, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(CUSTOM_FONTS_STORE)) {
        db.createObjectStore(CUSTOM_FONTS_STORE, { keyPath: 'key' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveCustomFontToDb(rec) {
  const db = await openCustomFontsDb();
  if (!db) return;
  return new Promise((resolve, reject) => {
    const tx = db.transaction(CUSTOM_FONTS_STORE, 'readwrite');
    tx.objectStore(CUSTOM_FONTS_STORE).put(rec);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function deleteCustomFontFromDb(key) {
  const db = await openCustomFontsDb();
  if (!db) return;
  return new Promise((resolve, reject) => {
    const tx = db.transaction(CUSTOM_FONTS_STORE, 'readwrite');
    tx.objectStore(CUSTOM_FONTS_STORE).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function registerCustomFontFace(name, arrayBuffer) {
  try {
    const ff = new FontFace(name, arrayBuffer);
    await ff.load();
    document.fonts.add(ff);
    return true;
  } catch (_) {
    return false;
  }
}

function base64ToArrayBuffer(b64) {
  const bin = atob(b64);
  const len = bin.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
  return bytes.buffer;
}

function readTtfFamilyName(arrayBuffer, fallbackFileName = '') {
  try {
    const dv = new DataView(arrayBuffer);
    if (dv.byteLength < 12) throw new Error('short');
    const numTables = dv.getUint16(4, false);
    let nameOffset = 0;
    for (let i = 0; i < numTables; i++) {
      const off = 12 + i * 16;
      if (off + 16 > dv.byteLength) break;
      const tag = String.fromCharCode(dv.getUint8(off), dv.getUint8(off + 1), dv.getUint8(off + 2), dv.getUint8(off + 3));
      if (tag === 'name') {
        nameOffset = dv.getUint32(off + 8, false);
        break;
      }
    }
    if (nameOffset && nameOffset + 6 <= dv.byteLength) {
      const count = dv.getUint16(nameOffset + 2, false);
      const stringOffset = nameOffset + dv.getUint16(nameOffset + 4, false);
      let winName = '';
      let macName = '';
      for (let i = 0; i < count; i++) {
        const recOff = nameOffset + 6 + i * 12;
        if (recOff + 12 > dv.byteLength) break;
        const platformId = dv.getUint16(recOff, false);
        const nameId = dv.getUint16(recOff + 6, false);
        const length = dv.getUint16(recOff + 8, false);
        const strOff = stringOffset + dv.getUint16(recOff + 10, false);
        if (nameId !== 1 && nameId !== 16) continue;
        if (strOff + length > dv.byteLength) continue;
        if (platformId === 3) {
          let s = '';
          for (let j = 0; j + 1 < length; j += 2) {
            s += String.fromCharCode(dv.getUint16(strOff + j, false));
          }
          if (s.trim()) {
            if (nameId === 16 || !winName) winName = s.trim();
          }
        } else if (platformId === 1 && !macName) {
          let s = '';
          for (let j = 0; j < length; j++) s += String.fromCharCode(dv.getUint8(strOff + j));
          if (s.trim()) macName = s.trim();
        }
      }
      if (winName) return winName;
      if (macName) return macName;
    }
  } catch (_) {}
  return String(fallbackFileName || 'Custom Font')
    .replace(/\.(ttf|otf)$/i, '')
    .replace(/[-_]+(regular|normal|book|roman|medium|bold|italic)$/i, '')
    .replace(/[-_]+/g, ' ')
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .trim() || 'Custom Font';
}

async function initCustomFonts() {
  try {
    const db = await openCustomFontsDb();
    if (!db) return;
    const all = await new Promise((resolve, reject) => {
      const tx = db.transaction(CUSTOM_FONTS_STORE, 'readonly');
      const req = tx.objectStore(CUSTOM_FONTS_STORE).getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
    for (const rec of all) {
      if (!rec || !rec.name || !rec.b64) continue;
      customFontsMap.set(rec.key || rec.name.toLowerCase(), rec);
      await registerCustomFontFace(rec.name, base64ToArrayBuffer(rec.b64));
    }
  } catch (_) {}
}
initCustomFonts();

function collectUsedEmbeddedFonts(payload, mold = currentMold) {
  if (!customFontsMap.size) return [];
  const usedLower = new Set();
  const addFont = (f) => {
    const low = String(f || '').trim().toLowerCase();
    if (low && customFontsMap.has(low)) usedLower.add(low);
  };
  const scanStyleObj = (obj) => {
    if (!obj || typeof obj !== 'object') return;
    if (obj.font) addFont(obj.font);
  };
  if (payload && typeof payload === 'object') {
    (payload.titles || []).forEach(scanStyleObj);
    (payload.top_lines || []).forEach(scanStyleObj);
    (payload.mid_lines || []).forEach(scanStyleObj);
    (payload.rows || []).forEach(r => {
      if (r && r._styles) Object.values(r._styles).forEach(scanStyleObj);
    });
    (payload.labels || []).forEach(l => {
      if (l && l._styles) Object.values(l._styles).forEach(scanStyleObj);
    });
  }
  const sheet = document.getElementById(`sheet-${mold}`);
  if (sheet) {
    sheet.querySelectorAll('[data-font]').forEach(el => addFont(el.dataset.font));
  }
  return [...usedLower].map(low => {
    const rec = customFontsMap.get(low);
    return {
      name: rec.name,
      b64: rec.b64,
      alt_name: rec.alt_name || 'Times New Roman',
      is_sans: !!rec.is_sans,
    };
  });
}

function getRecentFonts() {
  try {
    const arr = JSON.parse(localStorage.getItem(RECENT_FONTS_KEY) || '[]');
    return Array.isArray(arr) ? arr.filter(x => typeof x === 'string' && x.trim()).slice(0, 5) : [];
  } catch { return []; }
}
function pushRecentFont(fontName) {
  const f = String(fontName || '').trim();
  if (!f) return;
  const list = [f, ...getRecentFonts().filter(x => x.toLowerCase() !== f.toLowerCase())].slice(0, 5);
  try { localStorage.setItem(RECENT_FONTS_KEY, JSON.stringify(list)); } catch {}
}

function renderWordFontMenu(filterText = '') {
  const listEl = document.getElementById('rbFontList');
  const fontInp = document.getElementById('rbFont');
  if (!listEl) return;
  const curFont = (fontInp?.value || 'Times New Roman').trim().toLowerCase();
  const q = String(filterText || '').trim().toLowerCase();
  _rbFontKbIdx = -1;

  const customList = [...customFontsMap.values()].sort((a, b) => a.name.localeCompare(b.name));

  const makeItemHtml = (name, tag = '', opts = {}) => {
    const isAct = name.toLowerCase() === curFont;
    const fam = formatFontFamilyCss(name).replace(/"/g, '&quot;');
    let badgeHtml = tag ? `<span class="rb-font-tag">${esc(tag)}</span>` : '';
    if (opts.isCustom) {
      badgeHtml = isGoogleDocsFont(name)
        ? `<span class="rb-font-badge-docs" title="Tương thích cả Word (nhúng font) và Google Docs">Word + Docs</span>`
        : `<span class="rb-font-badge-word" title="Tự nhúng vào file Word (.docx); Google Docs dùng phông thay thế ${esc(opts.altName || 'Times New Roman')}">Chỉ Word</span>`;
    }
    const delHtml = opts.isCustom
      ? `<span class="rb-font-del" data-del-font="${esc(name.toLowerCase())}" title="Xóa phông đã nhập">×</span>`
      : '';
    return `<button type="button" class="rb-font-item${isAct ? ' active' : ''}" data-font="${esc(name)}" role="option" aria-selected="${isAct}">
      <span class="rb-font-name" style="font-family:${fam}">${esc(name)}</span>
      <span class="rb-font-meta">${badgeHtml}${isAct ? '<span class="rb-font-chk">✓</span>' : ''}${delHtml}</span>
    </button>`;
  };

  let html = '';
  if (q) {
    const seen = new Set();
    const matched = [];
    [...customList.map(x => x.name), ...WORD_THEME_FONTS.map(x => x.name), ...getRecentFonts(), ...WORD_ALL_FONTS].forEach(name => {
      const low = name.toLowerCase();
      if (!seen.has(low) && low.includes(q)) {
        seen.add(low);
        const tf = WORD_THEME_FONTS.find(t => t.name.toLowerCase() === low);
        const cf = customFontsMap.get(low);
        matched.push({ name, tag: tf ? tf.tag : '', isCustom: !!cf, altName: cf?.alt_name });
      }
    });
    if (matched.length) {
      html += `<div class="rb-font-sec-hdr">Kết quả tìm kiếm</div>`;
      html += matched.map(m => makeItemHtml(m.name, m.tag, { isCustom: m.isCustom, altName: m.altName })).join('');
    } else {
      html += `<div class="rb-font-empty">Nhấn <b>Enter</b> để dùng phông "<b>${esc(filterText.trim())}</b>"</div>`;
    }
  } else {
    if (customList.length) {
      html += `<div class="rb-font-sec-hdr">Phông đã nhập · Tự nhúng Word (${customList.length})</div>`;
      html += customList.map(f => makeItemHtml(f.name, '', { isCustom: true, altName: f.alt_name })).join('');
    }
    html += `<div class="rb-font-sec-hdr">Theme Fonts</div>`;
    html += WORD_THEME_FONTS.map(f => makeItemHtml(f.name, f.tag)).join('');
    const recents = getRecentFonts();
    if (recents.length) {
      html += `<div class="rb-font-sec-hdr">Recently Used Fonts</div>`;
      html += recents.map(name => {
        const cf = customFontsMap.get(name.toLowerCase());
        return makeItemHtml(name, '', { isCustom: !!cf, altName: cf?.alt_name });
      }).join('');
    }
    html += `<div class="rb-font-sec-hdr">All Fonts</div>`;
    html += WORD_ALL_FONTS.map(name => makeItemHtml(name)).join('');
  }
  listEl.innerHTML = html;
}

function commitFontFamilyInput(rawFont, refocusCell = true) {
  const f = String(rawFont || '').trim();
  if (!f) return;
  const customRec = customFontsMap.get(f.toLowerCase());
  const canonical = customRec?.name
    || WORD_ALL_FONTS.find(x => x.toLowerCase() === f.toLowerCase())
    || WORD_THEME_FONTS.find(x => x.name.toLowerCase() === f.toLowerCase())?.name
    || f;
  const fontInp = document.getElementById('rbFont');
  if (fontInp) fontInp.value = canonical;
  document.getElementById('rbFontMenu')?.classList.add('hidden');
  pushRecentFont(canonical);
  applyFormatChange(() => ({ font: canonical }));
  if (refocusCell && activeCursorEl) activeCursorEl.focus();
}

document.getElementById('btnImportFont')?.addEventListener('click', (e) => {
  e.stopPropagation();
  document.getElementById('inpImportFontFile')?.click();
});
document.getElementById('inpImportFontFile')?.addEventListener('change', async (e) => {
  const files = [...(e.target.files || [])];
  e.target.value = '';
  if (!files.length) return;
  let importedCount = 0;
  let lastImportedName = '';
  for (const file of files) {
    if (!/\.(ttf|otf)$/i.test(file.name)) {
      toast(`Bỏ qua "${file.name}" — chỉ hỗ trợ file .ttf hoặc .otf!`);
      continue;
    }
    if (file.size > 8 * 1024 * 1024) {
      toast(`File "${file.name}" quá lớn (>8MB)!`);
      continue;
    }
    try {
      const ab = await file.arrayBuffer();
      const familyName = readTtfFamilyName(ab, file.name);
      const b64 = arrayBufferToBase64(ab);
      const altInfo = guessAltFontInfo(familyName);
      const rec = {
        key: familyName.toLowerCase(),
        name: familyName,
        fileName: file.name,
        b64,
        sizeBytes: file.size,
        isGoogleFont: isGoogleDocsFont(familyName),
        alt_name: altInfo.alt_name,
        is_sans: altInfo.is_sans,
        addedAt: Date.now(),
      };
      await registerCustomFontFace(familyName, ab);
      await saveCustomFontToDb(rec);
      customFontsMap.set(rec.key, rec);
      importedCount++;
      lastImportedName = familyName;
    } catch (err) {
      toast(`Lỗi nhập phông "${file.name}": ${err.message}`);
    }
  }
  if (importedCount > 0) {
    renderWordFontMenu('');
    const compatMsg = isGoogleDocsFont(lastImportedName)
      ? ' (Tương thích Word + Google Docs)'
      : ' (Tự nhúng vào Word khi sử dụng)';
    toast(
      importedCount === 1
        ? `✓ Đã nhập phông "${lastImportedName}"${compatMsg}!`
        : `✓ Đã nhập ${importedCount} phông mới (chỉ nhúng những phông bạn áp dụng khi xuất Word)!`
    );
  }
});

const _rbFontInp = document.getElementById('rbFont');
if (_rbFontInp) {
  let _prevFontVal = 'Times New Roman';
  _rbFontInp.addEventListener('focus', () => {
    _prevFontVal = _rbFontInp.value || 'Times New Roman';
    _rbFontInp.select();
  });
  _rbFontInp.addEventListener('input', () => {
    const menu = document.getElementById('rbFontMenu');
    if (menu) {
      menu.classList.remove('hidden');
      renderWordFontMenu(_rbFontInp.value);
    }
  });
  _rbFontInp.addEventListener('keydown', (e) => {
    const menu = document.getElementById('rbFontMenu');
    const items = [...document.querySelectorAll('#rbFontList .rb-font-item')];
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      if (menu?.classList.contains('hidden')) {
        menu.classList.remove('hidden');
        renderWordFontMenu('');
        return;
      }
      if (!items.length) return;
      _rbFontKbIdx = e.key === 'ArrowDown'
        ? (_rbFontKbIdx + 1) % items.length
        : (_rbFontKbIdx - 1 + items.length) % items.length;
      items.forEach((it, idx) => it.classList.toggle('kb-focus', idx === _rbFontKbIdx));
      items[_rbFontKbIdx].scrollIntoView({ block: 'nearest' });
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (_rbFontKbIdx >= 0 && items[_rbFontKbIdx]) {
        commitFontFamilyInput(items[_rbFontKbIdx].dataset.font, true);
      } else {
        commitFontFamilyInput(_rbFontInp.value, true);
      }
    } else if (e.key === 'Escape') {
      _rbFontInp.value = _prevFontVal;
      menu?.classList.add('hidden');
      if (activeCursorEl) activeCursorEl.focus();
    }
  });
}
document.getElementById('rbFontToggle')?.addEventListener('mousedown', (e) => e.preventDefault());
document.getElementById('rbFontToggle')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const menu = document.getElementById('rbFontMenu');
  if (!menu) return;
  const opening = menu.classList.contains('hidden');
  document.getElementById('rbSizeMenu')?.classList.add('hidden');
  if (opening) {
    renderWordFontMenu('');
    menu.classList.remove('hidden');
    menu.querySelector('.rb-font-item.active')?.scrollIntoView({ block: 'nearest' });
  } else {
    menu.classList.add('hidden');
  }
});
document.getElementById('rbFontMenu')?.addEventListener('mousedown', (e) => e.preventDefault());
document.getElementById('rbFontList')?.addEventListener('click', async (e) => {
  const delBtn = e.target.closest('.rb-font-del[data-del-font]');
  if (delBtn) {
    e.stopPropagation();
    const key = delBtn.dataset.delFont;
    const rec = customFontsMap.get(key);
    customFontsMap.delete(key);
    await deleteCustomFontFromDb(key);
    renderWordFontMenu(document.getElementById('rbFont')?.value === rec?.name ? '' : '');
    toast(`Đã xóa phông "${rec?.name || key}" khỏi danh sách đã nhập`);
    return;
  }
  const btn = e.target.closest('.rb-font-item[data-font]');
  if (!btn) return;
  commitFontFamilyInput(btn.dataset.font, true);
});
document.getElementById('btnApplyFontSheet')?.addEventListener('click', () => {
  const fontName = String(_rbFontInp?.value || 'Times New Roman').trim() || 'Times New Roman';
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (!sheet) return;
  const allEls = [...sheet.querySelectorAll('.title-input, .bia-input, .th-area, .cell-area, .grp-input, .nh2-inp, .nh2-inline, .nh2-title-ta')];
  if (!allEls.length) return;
  recordSnapshot(true);
  allEls.forEach(el => {
    const cur = getElStyle(el);
    applyElStyle(el, { ...cur, font: fontName });
  });
  pushRecentFont(fontName);
  document.getElementById('rbFontMenu')?.classList.add('hidden');
  saveLocal();
  recordSnapshot(true);
  toast(`✨ Đã áp dụng phông "${fontName}" cho toàn bộ tờ hiện tại (${allEls.length} vùng chữ)!`);
});
const AUTO_JUSTIFY_PROSE_KEY = 'clhs_auto_justify_prose';
const AUTO_JUSTIFY_PROSE_KEYS = new Set(['trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung']);

function isAutoJustifyProseEnabled() {
  try { return localStorage.getItem(AUTO_JUSTIFY_PROSE_KEY) === '1'; } catch (_) { return false; }
}

function setAutoJustifyProseEnabled(enabled) {
  const on = Boolean(enabled);
  try { localStorage.setItem(AUTO_JUSTIFY_PROSE_KEY, on ? '1' : '0'); } catch (_) {}
  document.body.classList.toggle('auto-justify-prose', on);
  const chk = document.getElementById('chkAutoJustifyProse');
  if (chk) chk.checked = on;
  if (activeCursorEl) syncRibbonFromEl(activeCursorEl);
}

function applyAutoJustifyToExportPayload(payload) {
  if (!isAutoJustifyProseEnabled() || !payload || !Array.isArray(payload.rows)) return payload;
  const rows = payload.rows.map(row => {
    if (!row || typeof row !== 'object' || row.is_group) return row;
    let styles = row._styles ? { ...row._styles } : null;
    let changed = false;
    for (const k of AUTO_JUSTIFY_PROSE_KEYS) {
      if (!(k in row)) continue;
      const curSt = styles && styles[k];
      if (curSt && curSt.align) continue;
      if (!styles) styles = {};
      styles[k] = { ...(curSt || {}), align: 'justify' };
      changed = true;
    }
    return changed ? { ...row, _styles: styles } : row;
  });
  return { ...payload, rows };
}

// Initialize auto-justify prose preference on load
setAutoJustifyProseEnabled(isAutoJustifyProseEnabled());

document.getElementById('btnJustifyMenu')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const menu = document.getElementById('rbJustifyMenu');
  if (!menu) return;
  const willOpen = menu.classList.contains('hidden');
  menu.classList.toggle('hidden', !willOpen);
  e.currentTarget.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
});
document.getElementById('btnJustifySelected')?.addEventListener('click', () => {
  document.getElementById('rbJustifyMenu')?.classList.add('hidden');
  applyFormatChange(() => ({ align: 'justify' }));
});
document.getElementById('btnJustifyColumn')?.addEventListener('click', () => {
  document.getElementById('rbJustifyMenu')?.classList.add('hidden');
  justifyEntireCurrentColumn();
});
document.getElementById('btnCleanTrichYeuNewlines')?.addEventListener('click', () => {
  document.getElementById('rbJustifyMenu')?.classList.add('hidden');
  cleanHardNewlinesInProseColumn();
});
function cleanHardNewlinesInProseColumn() {
  if (currentMold === 'mlhs') {
    return toast('Mục lục Hồ sơ giữ nguyên ngắt dòng Tiêu đề (2–3 dòng chuẩn lưu trữ).');
  }
  const tbody = getTbodyForMold(currentMold);
  if (!tbody) return toast('Chức năng này dùng cho bảng Mục lục văn bản / Hộp số / Bảng kê.');
  let colKey = 'trich_yeu';
  if (currentMold === 'hop') {
    colKey = activeCursorEl?.dataset?.k || 'noi_dung';
  } else if (currentMold === 'bangke') {
    colKey = activeCursorEl?.dataset?.k || 'ten_dvbq';
  }
  const areas = [...tbody.querySelectorAll(`tr:not(.group-row) .cell-area[data-k="${colKey}"]`)];
  if (!areas.length) return toast('Không tìm thấy dòng nào để xử lý.');
  let fixedCount = 0;
  recordSnapshot(true);
  areas.forEach(ta => {
    const orig = ta.value || '';
    const stripped = stripBreakProtectChars(orig);
    if (!/[\r\n]/.test(stripped) && !/ {2,}/.test(stripped)) return;
    const collapsed = stripped.replace(/[\r\n]+/g, ' ').replace(/ {2,}/g, ' ').trim();
    const next = PROTECT_BREAK_KEYS.has(colKey) ? protectVietnameseTextBreaks(collapsed) : collapsed;
    if (next !== orig) {
      ta.value = next;
      autoResize(ta);
      fixedCount++;
    }
  });
  if (fixedCount > 0) {
    saveLocal(true);
    recordSnapshot(true);
    toast(`Đã gọt xuống dòng thừa ở ${fixedCount} dòng`);
  } else {
    toast('Không có dòng nào bị xuống dòng thừa');
  }
}
document.getElementById('chkAutoJustifyProse')?.addEventListener('change', (e) => {
  const on = Boolean(e.target.checked);
  setAutoJustifyProseEnabled(on);
  toast(on ? 'Đã bật tự động căn đều cột Trích yếu / Tiêu đề (áp dụng cả In & Word)' : 'Đã tắt tự động căn đều cột Trích yếu / Tiêu đề');
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#rbJustifyWrap')) {
    document.getElementById('rbJustifyMenu')?.classList.add('hidden');
    document.getElementById('btnJustifyMenu')?.setAttribute('aria-expanded', 'false');
  }
});

document.querySelectorAll('#headerRibbon [data-align]').forEach(btn => {
  btn.onclick = () => applyFormatChange(() => ({ align: btn.dataset.align }));
});
document.querySelectorAll('#headerRibbon [data-valign]').forEach(btn => {
  btn.onclick = () => applyFormatChange(() => ({ valign: btn.dataset.valign }));
});

// ---- Word-Style Line Spacing Controller ----
function commitLineHeight(rawVal, refocusCell = true) {
  let lh = parseFloat(String(rawVal || '').replace(',', '.'));
  if (isNaN(lh) || lh <= 0) return;
  lh = Math.max(0.8, Math.min(4.0, Math.round(lh * 100) / 100));
  const inp = document.getElementById('inpRbLineHeight');
  if (inp) inp.value = String(lh);
  document.getElementById('rbLineHeightMenu')?.classList.add('hidden');
  applyFormatChange(() => ({ lineHeight: lh }));
  if (refocusCell && activeCursorEl) activeCursorEl.focus();
}

document.getElementById('rbLineHeightBtn')?.addEventListener('mousedown', (e) => e.preventDefault());
document.getElementById('rbLineHeightBtn')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const menu = document.getElementById('rbLineHeightMenu');
  if (!menu) return;
  document.getElementById('rbFontMenu')?.classList.add('hidden');
  document.getElementById('rbSizeMenu')?.classList.add('hidden');
  menu.classList.toggle('hidden');
});
document.getElementById('rbLineHeightMenu')?.addEventListener('mousedown', (e) => {
  if (e.target.tagName !== 'INPUT') e.preventDefault();
});
document.getElementById('rbLineHeightMenu')?.addEventListener('click', (e) => {
  const btn = e.target.closest('.rb-lh-item[data-lh]');
  if (!btn) return;
  commitLineHeight(btn.dataset.lh, true);
});
document.getElementById('inpRbLineHeight')?.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    commitLineHeight(e.target.value, true);
  } else if (e.key === 'Escape') {
    document.getElementById('rbLineHeightMenu')?.classList.add('hidden');
    if (activeCursorEl) activeCursorEl.focus();
  }
});
document.getElementById('inpRbLineHeight')?.addEventListener('change', (e) => {
  commitLineHeight(e.target.value, false);
});
document.getElementById('btnApplyLhSheet')?.addEventListener('click', () => {
  const raw = document.getElementById('inpRbLineHeight')?.value || '1.25';
  let lh = parseFloat(String(raw).replace(',', '.')) || 1.25;
  lh = Math.max(0.8, Math.min(4.0, Math.round(lh * 100) / 100));
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (!sheet) return;
  const allEls = [...sheet.querySelectorAll('.title-input, .bia-input, .th-area, .cell-area, .grp-input, .nh2-inp, .nh2-inline, .nh2-title-ta')];
  if (!allEls.length) return;
  recordSnapshot(true);
  allEls.forEach(el => {
    const cur = getElStyle(el);
    applyElStyle(el, { ...cur, lineHeight: lh });
  });
  document.getElementById('rbLineHeightMenu')?.classList.add('hidden');
  saveLocal();
  recordSnapshot(true);
  toast(`✨ Đã áp dụng giãn dòng ${lh} cho toàn bộ tờ hiện tại!`);
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#rbLineHeightWrap')) {
    document.getElementById('rbLineHeightMenu')?.classList.add('hidden');
  }
});
document.getElementById('rbUpper').onclick = () => {
  const targets = getFormatTargets();
  if (!targets.length) return toast('Hãy bấm vào 1 ô trong bảng hoặc dòng tiêu đề trước!');
  recordSnapshot(true);
  targets.forEach(el => {
    const cur = el.value || '';
    const isTitleLike = Boolean(el.closest('.paper-titles')) || el.classList.contains('bia-input');
    const currentlyUpper = (cur === cur.toLocaleUpperCase('vi-VN')) && (!isTitleLike || !el.classList.contains('no-upper'));
    if (currentlyUpper) {
      if (isTitleLike) el.classList.add('no-upper');
      el.value = cur.toLocaleLowerCase('vi-VN');
    } else {
      el.classList.remove('no-upper');
      el.value = cur.toLocaleUpperCase('vi-VN');
    }
    if (el.tagName === 'TEXTAREA') autoResize(el);
  });
  saveLocal();
  recordSnapshot(true);
};

// ---- Utilities ----
function toast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(window._t);
  window._t = setTimeout(() => el.classList.add('hidden'), 2400);
}
function openModal(id) { document.getElementById(id).classList.remove('hidden'); }
function closeModal(id) { document.getElementById(id).classList.add('hidden'); }

function formatViAdminMonth(m) {
  const n = parseInt(m, 10);
  if (isNaN(n) || n < 1 || n > 12) return String(m ?? '').trim();
  return n <= 2 ? String(n).padStart(2, '0') : String(n);
}

function formatViAdminDateStr(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const mFull = s.match(/^(\d{1,2})\s*[/.\-\\]\s*(\d{1,2})\s*[/.\-\\]\s*(\d{2,4})$/);
  if (mFull) {
    const d = parseInt(mFull[1], 10);
    const mo = parseInt(mFull[2], 10);
    let y = parseInt(mFull[3], 10);
    if (y < 100) y += (y >= 50 ? 1900 : 2000);
    if (d < 1 || d > 31 || mo < 1 || mo > 12 || y < 1900 || y > 2100) return s;
    return `${String(d).padStart(2, '0')}/${formatViAdminMonth(mo)}/${y}`;
  }
  const mMy = s.match(/^(\d{1,2})\s*[/.\-\\]\s*(\d{4})$/);
  if (mMy) {
    const mo = parseInt(mMy[1], 10);
    const y = parseInt(mMy[2], 10);
    if (mo < 1 || mo > 12 || y < 1900 || y > 2100) return s;
    return `${formatViAdminMonth(mo)}/${y}`;
  }
  return s;
}

function normalizeDate(raw) {
  let s = String(raw || '').trim();
  if (!s) return '';
  if (typeof appSettings !== 'undefined' && !appSettings.autoFormatDate) return s;
  // Strip accidental leading/trailing slashes, dots, dashes, commas
  const trimmed = s.replace(/^[/.\-\\,\s]+|[/.\-\\,\s]+$/g, '');
  if (!trimmed) return '';
  // 8-digit compact date: 04032025 -> 04/3/2025, 05022024 -> 05/02/2024
  if (/^\d{8}$/.test(trimmed)) {
    const d = parseInt(trimmed.slice(0, 2), 10);
    const m = parseInt(trimmed.slice(2, 4), 10);
    const y = parseInt(trimmed.slice(4, 8), 10);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12 && y >= 1900 && y <= 2100) {
      return `${String(d).padStart(2, '0')}/${formatViAdminMonth(m)}/${y}`;
    }
    return `${trimmed.slice(0, 2)}/${trimmed.slice(2, 4)}/${trimmed.slice(4, 8)}`;
  }
  // Handle repeated/mixed separators & spaces: 23//5//2016 -> 23/5/2016, 5/2/2024 -> 05/02/2024
  const mFull = trimmed.match(/^(\d{1,2})\s*[/.\-\\]+\s*(\d{1,2})\s*[/.\-\\]+\s*(\d{2,4})$/);
  if (mFull) {
    const d = parseInt(mFull[1], 10);
    const m = parseInt(mFull[2], 10);
    const yy = mFull[3].length === 2 ? '20' + mFull[3] : mFull[3];
    const mmStr = (m >= 1 && m <= 12) ? formatViAdminMonth(m) : mFull[2].padStart(2, '0');
    return `${String(d).padStart(2, '0')}/${mmStr}/${yy}`;
  }
  // Month/Year only: 5//2016 -> 5/2016, 2//2024 -> 02/2024
  const mMy = trimmed.match(/^(\d{1,2})\s*[/.\-\\]+\s*(\d{4})$/);
  if (mMy) {
    const m = parseInt(mMy[1], 10);
    const mmStr = (m >= 1 && m <= 12) ? formatViAdminMonth(m) : mMy[1].padStart(2, '0');
    return `${mmStr}/${mMy[2]}`;
  }
  // Collapse any double slashes even in range/partial text (e.g. 04//09/2023 - 18//09/2023)
  return trimmed.replace(/\s*\/{2,}\s*/g, '/').replace(/\s*\\+\s*/g, '/');
}

function isValidArchivalDate(raw) {
  const s = String(raw || '').trim();
  if (!s) return true; // blank is OK
  // Valid full date dd/m/yyyy or dd/mm/yyyy
  const mFull = s.match(/^(\d{2})\/(\d{1,2})\/(\d{4})$/);
  if (mFull) {
    const d = parseInt(mFull[1], 10);
    const m = parseInt(mFull[2], 10);
    const y = parseInt(mFull[3], 10);
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
    const dt = new Date(y, m - 1, d);
    return dt.getFullYear() === y && dt.getMonth() === m - 1 && dt.getDate() === d;
  }
  // Valid m/yyyy, mm/yyyy, or yyyy (common in archival records when exact day is unknown)
  const mMy = s.match(/^(\d{1,2})\/(\d{4})$/);
  if (mMy) {
    const m = parseInt(mMy[1], 10);
    const y = parseInt(mMy[2], 10);
    return y >= 1900 && y <= 2100 && m >= 1 && m <= 12;
  }
  if (/^(19\d{2}|20\d{2})$/.test(s)) return true;
  return false;
}

function validateDateCell(el) {
  if (!el) return;
  const ok = isValidArchivalDate(el.value);
  el.classList.toggle('cell-date-err', !ok);
  if (!ok) el.title = 'Ngày tháng chưa đúng định dạng (chuẩn: dd/mm/yyyy, vd: 23/05/2016)';
  else if (el.title && el.title.startsWith('Ngày tháng')) el.removeAttribute('title');
}

function normalizeDocNumber(skh) {
  const s = String(skh || '').trim();
  const m = s.match(/^(\d+)([\-\/\s].*|$)/);
  if (!m) return s;
  const num = m[1].length === 1 ? '0' + m[1] : m[1];
  return num + m[2];
}

const SUPPORTS_FIELD_SIZING = typeof CSS !== 'undefined' && typeof CSS.supports === 'function' && CSS.supports('field-sizing', 'content');

function autoResize(el) {
  if (!el) return;
  if (SUPPORTS_FIELD_SIZING) {
    if (el.style.height) el.style.height = '';
    return;
  }
  el.style.height = 'auto';
  el.style.height = Math.max(24, el.scrollHeight + 2) + 'px';
}

function esc(s) {
  return String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// ---- Tab Switching ----
function switchMold(mold) {
  currentMold = mold;
  const dm = (typeof draftByMold !== 'undefined' && draftByMold[mold]) ? draftByMold[mold] : null;
  currentDraftId = dm ? dm.id : null;
  currentDraftName = dm ? dm.name : '';
  activeCursorEl = null;
  document.querySelectorAll('.mold-tab').forEach(b => b.classList.toggle('active', b.dataset.mold === mold));
  document.querySelectorAll('.paper').forEach(p => p.classList.toggle('active', p.id === `sheet-${mold}`));
  const isTableMold = (mold === 'mlvb' || mold === 'mlhs' || mold === 'hop' || mold === 'bangke');
  document.getElementById('btnImportExcel').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnSortDate').style.display = (mold === 'mlvb' || mold === 'mlhs' || mold === 'bangke') ? 'inline-flex' : 'none';
  const btnSortNum = document.getElementById('btnSortDocNum');
  if (btnSortNum) {
    btnSortNum.style.display = (mold === 'mlvb' || mold === 'mlhs') ? 'inline-flex' : 'none';
    const lbl = document.getElementById('lblSortDocNum');
    if (lbl) lbl.textContent = mold === 'mlhs' ? 'Xếp số HS' : 'Xếp số KH';
  }
  if (typeof syncSortButtonsUI === 'function') syncSortButtonsUI(mold);
  document.getElementById('dupPickerWrap').style.display = isTableMold ? 'inline-flex' : 'none';
  if (isTableMold && typeof renderDupColMenu === 'function') {
    renderDupColMenu(mold);
    checkDuplicates(mold);
  }
  if (typeof updateSheetStats === 'function') updateSheetStats(mold);
  document.getElementById('groupNumWrap').style.display = (mold === 'bangke' || mold === 'mlhs') ? 'inline-flex' : 'none';
  const showBkGroupBtns = (mold === 'bangke');
  const majorSplit = document.getElementById('majorGroupSplit');
  const subSplit = document.getElementById('subGroupSplit');
  const btnPDS = document.getElementById('btnPickDateFromSheet');
  const btnFormatMlhs = document.getElementById('btnFormatMlhsTitles');
  const btnSortMlhsTree = document.getElementById('btnSortMlhsTree');
  const btnOpenBoxSummaryToolbar = document.getElementById('btnOpenBoxSummaryToolbar');
  const btnBulkSheet = document.getElementById('btnBulkImportFromSheet');
  const btnSortBkCat = document.getElementById('btnSortBkCategory');
  const btnBatchPrint = document.getElementById('btnBatchPrintMlvb');
  const nh2CmpWrap = document.getElementById('nh2CompoundWrap');
  const nh2SizeCtrl = nh2CmpWrap?.querySelector('.nh2-size-ctrl');
  const isFramedMold = ['bia', 'dangay', 'nhanhop', 'nhanhop2'].includes(mold);
  if (majorSplit) majorSplit.style.display = showBkGroupBtns ? 'inline-flex' : 'none';
  if (subSplit) subSplit.style.display = showBkGroupBtns ? 'inline-flex' : 'none';
  if (btnPDS) btnPDS.style.display = (mold === 'bangke' || mold === 'mlhs') ? 'inline-flex' : 'none';
  if (btnFormatMlhs) btnFormatMlhs.style.display = (mold === 'mlhs') ? 'inline-flex' : 'none';
  if (btnSortMlhsTree) btnSortMlhsTree.style.display = (mold === 'mlhs') ? 'inline-flex' : 'none';
  if (btnOpenBoxSummaryToolbar) btnOpenBoxSummaryToolbar.style.display = (mold === 'mlhs') ? 'inline-flex' : 'none';
  if (btnBulkSheet) btnBulkSheet.style.display = (mold === 'bangke') ? 'inline-flex' : 'none';
  if (btnSortBkCat) btnSortBkCat.style.display = (mold === 'bangke') ? 'inline-flex' : 'none';
  if (btnBatchPrint) {
    btnBatchPrint.style.display = (mold === 'mlhs') ? 'inline-flex' : 'none';
    const sp = btnBatchPrint.querySelector('span');
    if (sp) sp.textContent = 'In Mục lục VB';
  }
  if (nh2CmpWrap) nh2CmpWrap.style.display = isFramedMold ? 'inline-flex' : 'none';
  if (nh2SizeCtrl) nh2SizeCtrl.style.display = (mold === 'nhanhop2') ? 'inline-flex' : 'none';
  if (isFramedMold && typeof syncCompoundRibbonUI === 'function') syncCompoundRibbonUI(mold);
  document.getElementById('btnAddRow').style.display = 'inline-flex';
  document.getElementById('btnDelRow').style.display = 'inline-flex';
  document.getElementById('btnDupRow').style.display = (isTableMold || mold === 'dangay' || mold === 'nhanhop' || mold === 'nhanhop2') ? 'inline-flex' : 'none';
  const dupIncWrap = document.getElementById('dupAutoIncWrap');
  if (dupIncWrap) dupIncWrap.style.display = (mold === 'mlvb') ? 'inline-flex' : 'none';
  const colGrp = document.getElementById('colCtrlGroup');
  if (colGrp) colGrp.style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnAddCol').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnDelCol').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnMoveColLeft').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnMoveColRight').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnAutoFitCols').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnMoveRowUp').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('btnMoveRowDown').style.display = isTableMold ? 'inline-flex' : 'none';
  document.getElementById('headerRibbon').style.display = 'inline-flex';
  const fmtSep = document.getElementById('fmtSep');
  if (fmtSep) fmtSep.style.display = 'block';
  if (typeof applyOrientationUI === 'function') applyOrientationUI(mold);
  // Recalculate textarea heights now that the active sheet is visible
  requestAnimationFrame(() => {
    document.querySelectorAll(`#sheet-${mold} textarea`).forEach(autoResize);
  });
  flushSaveLocal();
}

document.querySelectorAll('.mold-tab').forEach(b => {
  b.onclick = () => switchMold(b.dataset.mold);
});

// ---- Smart Dynamic Column Engine (mlvb, hop, bangke) ----
const DEFAULT_COLUMNS = {
  mlvb: [
    { key: 'stt', label: 'STT', width_pct: 4.0, align: 'center', is_stt: true },
    { key: 'so_ky_hieu', label: 'Số,\nký hiệu', width_pct: 11.5, align: 'center' },
    { key: 'ngay_thang', label: 'Ngày\ntháng', width_pct: 9.5, align: 'center' },
    { key: 'trich_yeu', label: 'Tên loại và trích yếu', width_pct: 35.5, align: 'left' },
    { key: 'tac_gia', label: 'Tác giả', width_pct: 10.5, align: 'center' },
    { key: 'ban_goc_chinh', label: 'Bản gốc/\nBản chính', width_pct: 7.2, align: 'center' },
    { key: 'ban_sao', label: 'Bản\nsao', width_pct: 5.0, align: 'center' },
    { key: 'do_mat', label: 'Độ\nmật', width_pct: 4.8, align: 'center' },
    { key: 'so_trang', label: 'Trang\nsố', width_pct: 6.0, align: 'center' },
    { key: 'ghi_chu', label: 'Ghi\nchú', width_pct: 6.0, align: 'center' },
  ],
  mlhs: [
    { key: 'hop', label: 'Hộp/Cặp\nsố', width_pct: 8.5, align: 'center' },
    { key: 'so_hoso', label: 'Số, ký\nhiệu hồ sơ', width_pct: 9.0, align: 'center' },
    { key: 'tieu_de', label: 'Tên hồ sơ (đvbq)', width_pct: 31.0, align: 'left' },
    { key: 'thoi_gian', label: 'Thời gian bắt\nđầu/kết thúc', width_pct: 15.5, align: 'center' },
    { key: 'so_trang', label: 'Số trang', width_pct: 8.0, align: 'center' },
    { key: 'so_tailieu', label: 'Số tài liệu', width_pct: 8.0, align: 'center' },
    { key: 'thoi_han', label: 'Thời hạn bảo quản', width_pct: 12.0, align: 'center' },
    { key: 'ghi_chu', label: 'Ghi\nchú', width_pct: 8.0, align: 'center' },
  ],
  hop: [
    { key: 'stt', label: 'STT', width_pct: 12, align: 'center', is_stt: true },
    { key: 'noi_dung', label: 'NỘI DUNG', width_pct: 68, align: 'left' },
    { key: 'so_dvbq', label: 'HỒ SƠ\n(ĐVBQ)', width_pct: 20, align: 'center' },
  ],
  bangke: [
    { key: 'so_hop', label: 'Hộp/\nCặp số', width_pct: 7, align: 'center' },
    { key: 'so_dvbq', label: 'Số, ký\nhiệu hồ sơ', width_pct: 7, align: 'center' },
    { key: 'ten_dvbq', label: 'Tên hồ sơ (đvbq)', width_pct: 36, align: 'left' },
    { key: 'ngay', label: 'Thời gian bắt\nđầu/ kết thúc', width_pct: 16, align: 'center' },
    { key: 'so_to', label: 'Số\ntrang', width_pct: 6, align: 'center' },
    { key: 'so_tai_lieu', label: 'Số tài\nliệu', width_pct: 6, align: 'center' },
    { key: 'thoi_han', label: 'Thời hạn\nbảo quản', width_pct: 11, align: 'center' },
    { key: 'ghi_chu', label: 'Ghi\nchú', width_pct: 11, align: 'left' },
  ],
};

const tableColumns = {
  mlvb: JSON.parse(JSON.stringify(DEFAULT_COLUMNS.mlvb)),
  mlhs: JSON.parse(JSON.stringify(DEFAULT_COLUMNS.mlhs)),
  hop: JSON.parse(JSON.stringify(DEFAULT_COLUMNS.hop)),
  bangke: JSON.parse(JSON.stringify(DEFAULT_COLUMNS.bangke)),
};

function rebalanceColumnWidths(cols) {
  const MIN_W = 4.5;
  cols.forEach(c => {
    const w = parseFloat(c.width_pct);
    c.width_pct = Number.isFinite(w) && w >= MIN_W ? w : 10;
  });
  const sum = cols.reduce((s, c) => s + c.width_pct, 0) || 100;
  let running = 0;
  cols.forEach((c, idx) => {
    if (idx === cols.length - 1) {
      c.width_pct = Math.max(MIN_W, Math.round((100 - running) * 10) / 10);
    } else {
      c.width_pct = Math.max(MIN_W, Math.round((c.width_pct * 100 / sum) * 10) / 10);
      running += c.width_pct;
    }
  });
}

/**
 * Smart Pixel-Accurate Auto-Fit Column Widths:
 * Measures real Times New Roman pixel widths via Canvas 2D against the actual A4 table width,
 * splits multi-line cells per line, shrinks blank optional columns (e.g. Ghi chú),
 * and gives maximum clean breathing room to the main narrative column (Trích yếu / Tiêu đề HS / Tên ĐVBQ / Nội dung)
 * while locking total strictly to 100.0% for crisp A4 printing & Word export!
 */
let _measureCtx = null;
function measureTextPx(text, fontStr) {
  if (!_measureCtx) {
    const c = document.createElement('canvas');
    _measureCtx = c.getContext('2d');
  }
  if (!_measureCtx) return String(text || '').length * 8;
  _measureCtx.font = fontStr;
  return _measureCtx.measureText(String(text || '')).width;
}

function autoFitColumnWidths(mold = currentMold, silent = false) {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(mold)) return;
  const cols = tableColumns[mold];
  if (!cols || !cols.length) return;

  const isLand = (typeof getMoldOrientation === 'function') && getMoldOrientation(mold) === 'landscape';
  const tbody = getTbodyForMold(mold);
  const tableEl = tbody ? tbody.closest('table') : null;
  // Exact inner A4 table width in CSS px (~660px portrait, ~960px landscape)
  const rawTableW = tableEl ? (tableEl.getBoundingClientRect().width - 40) : 0;
  const tablePx = rawTableW > 320 ? rawTableW : (isLand ? 950 : 660);
  const dense = cols.length >= 9;
  const hdrFont = `700 ${dense ? 11 : 12}pt "Times New Roman", Times, serif`;
  const bodyFont = `400 ${dense ? 11.5 : 12.5}pt "Times New Roman", Times, serif`;
  const padPx = dense ? 10 : 14; // cell padding + border safety buffer

  const FLEX_KEYS = new Set(['trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung']);
  const COMPACT_NUM_KEYS = new Set(['stt', 'hop', 'so_hoso', 'so_trang', 'so_ban', 'tong_trang', 'so_tailieu', 'so_to', 'so_hop', 'so_dvbq', 'ban_goc_chinh', 'ban_sao', 'do_mat']);
  const DATE_KEYS = new Set(['ngay_thang', 'thoi_gian', 'ngay']);

  const rows = tbody ? [...tbody.querySelectorAll('tr:not(.group-row)')] : [];
  const pxToPct = (px) => (px / tablePx) * 100;

  const desired = cols.map(c => {
    const isFlex = FLEX_KEYS.has(c.key);
    const isCompact = c.is_stt || COMPACT_NUM_KEYS.has(c.key);
    const isDate = DATE_KEYS.has(c.key);

    // 1. Exact pixel width of the longest single word in the header (prevents awkward mid-word header breaks!)
    const headerLines = String(c.label || '').split('\n');
    let maxHdrWordPx = 0;
    headerLines.forEach(line => {
      line.split(/[\s/]+/).filter(Boolean).forEach(w => {
        const wPx = measureTextPx(w, hdrFont);
        if (wPx > maxHdrWordPx) maxHdrWordPx = wPx;
      });
    });
    const headerMinPct = Math.max(4.6, pxToPct(maxHdrWordPx + padPx + 4));

    // 2. Measure actual cell content pixel widths (PER LINE so 2-line dates don't inflate width!)
    const lineWidthsPx = [];
    let nonEmptyCount = 0;
    if (c.is_stt) {
      const maxSttStr = String(Math.max(99, rows.length));
      lineWidthsPx.push(measureTextPx(maxSttStr, bodyFont));
      nonEmptyCount = rows.length;
    } else if (rows.length) {
      rows.forEach(tr => {
        const inp = tr.querySelector(`[data-k="${CSS.escape(c.key)}"]`);
        const raw = inp ? inp.value.trim() : '';
        if (!raw) return;
        nonEmptyCount++;
        raw.split('\n').forEach(ln => {
          const clean = ln.trim();
          if (!clean) return;
          lineWidthsPx.push(measureTextPx(clean, bodyFont));
        });
      });
    }

    // 3. Compute optimal width % per column role
    let wPct = headerMinPct;
    const isEmptyCol = !c.is_stt && nonEmptyCount === 0;

    if (isFlex) {
      wPct = isLand ? 38 : 32;
    } else if (isEmptyCol) {
      // Empty optional columns (like blank Ghi chú) stay ultra-tidy & donate width to Trích yếu / Tiêu đề!
      wPct = Math.max(headerMinPct, isCompact ? 5.2 : 6.4);
    } else {
      lineWidthsPx.sort((a, b) => a - b);
      // P92 fits >90% of real values on 1 crisp line without letting 1 outlier distort the table
      const p92Px = lineWidthsPx[Math.min(lineWidthsPx.length - 1, Math.floor(lineWidthsPx.length * 0.92))] || 0;
      const contentPct = pxToPct(p92Px + padPx + 4);
      if (isCompact) {
        wPct = Math.max(headerMinPct, Math.min(11.5, contentPct));
      } else if (isDate) {
        // Fit dd/mm/yyyy cleanly on 1 line
        const dateSamplePct = pxToPct(measureTextPx('29/12/2025', bodyFont) + padPx + 4);
        wPct = Math.max(headerMinPct, dateSamplePct, Math.min(15.5, contentPct));
      } else if (c.key === 'so_ky_hieu') {
        wPct = Math.max(headerMinPct, Math.min(18.5, contentPct));
      } else if (c.key === 'tac_gia' || c.key === 'thoi_han' || c.key === 'ban_chinh_sao') {
        wPct = Math.max(headerMinPct, Math.min(16.0, contentPct));
      } else {
        wPct = Math.max(headerMinPct, Math.min(18.0, contentPct));
      }
    }

    return { col: c, isFlex, minPct: headerMinPct, w: wPct };
  });

  // 4. Smart redistribution: lock total strictly to 100.0%, giving all spare room to Flex narrative column(s)!
  const flexItems = desired.filter(d => d.isFlex);
  const fixedItems = desired.filter(d => !d.isFlex);
  const fixedSum = fixedItems.reduce((s, d) => s + d.w, 0);

  if (flexItems.length) {
    const minFlexTotal = (isLand ? 34 : 28) * flexItems.length;
    if (fixedSum <= 100 - minFlexTotal) {
      const rem = 100 - fixedSum;
      const flexRawSum = flexItems.reduce((s, d) => s + d.w, 0) || 1;
      flexItems.forEach(d => { d.w = rem * (d.w / flexRawSum); });
    } else {
      // Gently compress only fixed columns that are above their header minimum
      const targetFixed = 100 - minFlexTotal;
      const minFixedSum = fixedItems.reduce((s, d) => s + d.minPct, 0);
      if (minFixedSum < targetFixed) {
        const excessAvail = fixedSum - minFixedSum;
        const excessAllowed = targetFixed - minFixedSum;
        const ratio = excessAvail > 0 ? (excessAllowed / excessAvail) : 0;
        fixedItems.forEach(d => { d.w = d.minPct + (d.w - d.minPct) * ratio; });
      } else {
        fixedItems.forEach(d => { d.w = Math.max(4.5, d.w * (targetFixed / fixedSum)); });
      }
      const actualFixed = fixedItems.reduce((s, d) => s + d.w, 0);
      const rem = Math.max(22, 100 - actualFixed);
      flexItems.forEach(d => { d.w = rem / flexItems.length; });
    }
  } else {
    const total = desired.reduce((s, d) => s + d.w, 0) || 100;
    desired.forEach(d => { d.w = (d.w / total) * 100; });
  }

  recordSnapshot(true);
  desired.forEach(d => { d.col.width_pct = Math.round(d.w * 10) / 10; });
  rebalanceColumnWidths(cols);
  renderTableHead(mold);
  if (tbody) batchAutoResize(tbody);
  saveLocal(true);
  recordSnapshot(true);
  if (!silent) {
    const mainFlex = flexItems[0];
    const extra = mainFlex ? ` (cột chính ${mainFlex.col.width_pct}%)` : '';
    toast(`Đã tự động căn chỉnh cột chuẩn đẹp cho khổ A4${extra}!`);
  }
}

document.getElementById('btnAutoFitCols').onclick = () => autoFitColumnWidths(currentMold, false);

let _dragColState = null;

function moveColumn(mold, fromIdx, toIdx) {
  const cols = tableColumns[mold];
  if (!cols || fromIdx < 0 || toIdx < 0 || fromIdx >= cols.length || toIdx >= cols.length || fromIdx === toIdx) return;

  // Remember cursor position so focus stays on the moved column
  let focusRowIdx = -1;
  let focusWasHeader = false;
  const movedKey = cols[fromIdx].key;
  if (activeCursorEl) {
    if (activeCursorEl.classList.contains('th-area')) {
      focusWasHeader = true;
    } else {
      const tr = activeCursorEl.closest('tbody tr');
      if (tr && tr.parentElement) {
        focusRowIdx = [...tr.parentElement.children].indexOf(tr);
      }
    }
  }

  recordSnapshot(true);
  const saved = collectPayload(mold);
  const [moved] = saved.columns.splice(fromIdx, 1);
  saved.columns.splice(toIdx, 0, moved);
  applyPayload(mold, saved);
  saveLocal(true);
  recordSnapshot(true);

  // Restore focus to the moved column
  const sheet = document.getElementById(`sheet-${mold}`);
  if (sheet) {
    let targetEl = null;
    if (focusWasHeader) {
      targetEl = sheet.querySelector(`thead th[data-col-idx="${toIdx}"] .th-area`);
    } else if (focusRowIdx >= 0) {
      const tbody = sheet.querySelector('tbody');
      const tr = tbody?.children[focusRowIdx];
      targetEl = tr?.querySelector(`[data-k="${CSS.escape(movedKey)}"]`);
    }
    if (targetEl) {
      targetEl.focus();
      activeCursorEl = targetEl;
    }
  }
  const colLabel = (moved.label || 'Cột').replace(/\n/g, ' ');
  toast(`Đã di chuyển cột "${colLabel}" sang vị trí #${toIdx + 1}`);
}

function renderTableHead(mold) {
  const headMap = { mlvb: 'mlvbHead', mlhs: 'mlhsHead', hop: 'hopHead', bangke: 'bkHead' };
  const headId = headMap[mold] || 'bkHead';
  const thead = document.getElementById(headId);
  if (!thead) return;
  const cols = tableColumns[mold];
  rebalanceColumnWidths(cols);
  const tblEl = thead.closest('table');
  if (tblEl) tblEl.classList.toggle('dense-cols', cols.length >= 9);
  const colNumRowHtml = (mold === 'mlvb' || mold === 'mlhs' || mold === 'bangke')
    ? `<tr class="col-num-row">${cols.map((c, idx) => `<th class="col-num-cell" data-col-idx="${idx}"${c.is_stt ? '' : ` data-col-key="${esc(c.key)}" title="Bấm để chọn toàn bộ cột này"`}>${idx + 1}</th>`).join('')}<th class="col-act no-print"></th></tr>`
    : '';
  thead.innerHTML = `<tr>${cols.map((c, idx) => `
    <th style="width:${c.width_pct}%" data-col-idx="${idx}" data-col-key="${esc(c.key)}">
      <div class="col-drag-handle no-print" draggable="true" data-col-idx="${idx}" title="Kéo thả để di chuyển nguyên cột này">⋮⋮</div>
      <textarea rows="1" class="th-area" data-col-idx="${idx}">${esc(c.label)}</textarea>
      ${idx < cols.length - 1 ? `<div class="col-resizer no-print" data-col-idx="${idx}" title="Kéo sang trái/phải để chỉnh độ rộng cột (tổng luôn khớp 100% khổ A4)"></div>` : ''}
    </th>`).join('')}<th class="col-act no-print" style="width:40px"></th></tr>${colNumRowHtml}`;

  // Interactive print-safe column border resizer (trades width only between adjacent cols -> sum stays 100%!)
  thead.querySelectorAll('.col-resizer').forEach(resizer => {
    resizer.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const idx = Number(resizer.dataset.colIdx);
      const nextIdx = idx + 1;
      if (!cols[idx] || !cols[nextIdx]) return;
      const thCur = thead.querySelector(`th[data-col-idx="${idx}"]`);
      const thNext = thead.querySelector(`th[data-col-idx="${nextIdx}"]`);
      const table = thead.closest('table');
      if (!thCur || !thNext || !table) return;

      const startX = e.clientX;
      const tableW = table.getBoundingClientRect().width - 40; // exclude .col-act
      if (tableW <= 0) return;
      const origW1 = cols[idx].width_pct;
      const origW2 = cols[nextIdx].width_pct;
      const pairSum = origW1 + origW2;
      const MIN_PCT = 4.5;

      recordSnapshot(true);
      resizer.classList.add('resizing');
      document.body.classList.add('col-resizing');

      const onMove = (ev) => {
        const dx = ev.clientX - startX;
        const deltaPct = (dx / tableW) * 100;
        let nw1 = Math.max(MIN_PCT, Math.min(pairSum - MIN_PCT, origW1 + deltaPct));
        let nw2 = pairSum - nw1;
        nw1 = Math.round(nw1 * 10) / 10;
        nw2 = Math.round(nw2 * 10) / 10;
        cols[idx].width_pct = nw1;
        cols[nextIdx].width_pct = nw2;
        thCur.style.width = nw1 + '%';
        thNext.style.width = nw2 + '%';
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        resizer.classList.remove('resizing');
        document.body.classList.remove('col-resizing');
        rebalanceColumnWidths(cols);
        const tbody = getTbodyForMold(mold);
        if (tbody) batchAutoResize(tbody);
        thead.querySelectorAll('.th-area').forEach(autoResize);
        saveLocal(true);
        recordSnapshot(true);
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });
  });

  thead.querySelectorAll('.th-area').forEach(ta => {
    autoResize(ta);
    ta.addEventListener('input', () => {
      const idx = Number(ta.dataset.colIdx);
      if (tableColumns[mold][idx]) tableColumns[mold][idx].label = ta.value;
      autoResize(ta);
      saveLocal();
    });
  });

  thead.querySelectorAll('.col-num-cell[data-col-key]').forEach(th => {
    th.addEventListener('mousedown', (e) => e.preventDefault());
    th.addEventListener('click', () => {
      const colKey = th.dataset.colKey;
      if (colKey) selectEntireTableColumn(mold, colKey);
    });
  });

  // Drag & Drop column reorder handlers
  thead.querySelectorAll('.col-drag-handle').forEach(handle => {
    handle.addEventListener('dragstart', (e) => {
      const fromIdx = Number(handle.dataset.colIdx);
      _dragColState = { mold, fromIdx };
      const th = handle.closest('th');
      if (th) th.classList.add('th-dragging');
      e.dataTransfer.effectAllowed = 'move';
      try { e.dataTransfer.setData('text/plain', String(fromIdx)); } catch (_) {}
    });
    handle.addEventListener('dragend', () => {
      thead.querySelectorAll('th').forEach(t => t.classList.remove('th-dragging', 'th-drop-left', 'th-drop-right'));
      _dragColState = null;
    });
  });

  thead.querySelectorAll('th[data-col-idx]').forEach(th => {
    th.addEventListener('dragover', (e) => {
      if (!_dragColState || _dragColState.mold !== mold) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      const targetIdx = Number(th.dataset.colIdx);
      thead.querySelectorAll('th').forEach(t => t.classList.remove('th-drop-left', 'th-drop-right'));
      if (targetIdx === _dragColState.fromIdx) return;
      const rect = th.getBoundingClientRect();
      const isRight = (e.clientX - rect.left) > (rect.width / 2);
      th.classList.add(isRight ? 'th-drop-right' : 'th-drop-left');
    });
    th.addEventListener('dragleave', () => {
      th.classList.remove('th-drop-left', 'th-drop-right');
    });
    th.addEventListener('drop', (e) => {
      if (!_dragColState || _dragColState.mold !== mold) return;
      e.preventDefault();
      const fromIdx = _dragColState.fromIdx;
      const targetIdx = Number(th.dataset.colIdx);
      const rect = th.getBoundingClientRect();
      const isRight = (e.clientX - rect.left) > (rect.width / 2);
      thead.querySelectorAll('th').forEach(t => t.classList.remove('th-dragging', 'th-drop-left', 'th-drop-right'));
      _dragColState = null;
      if (fromIdx === targetIdx) return;
      let toIdx = isRight ? targetIdx + 1 : targetIdx;
      if (fromIdx < toIdx) toIdx--;
      moveColumn(mold, fromIdx, toIdx);
    });
  });
}

function getCursorColumnIndex(mold) {
  const sheet = document.getElementById(`sheet-${mold}`);
  if (!activeCursorEl || !sheet || !sheet.contains(activeCursorEl)) return -1;
  // 1. Inside <th> header
  const th = activeCursorEl.closest('th[data-col-idx]');
  if (th) return Number(th.dataset.colIdx);
  // 2. Inside <td> data cell
  const td = activeCursorEl.closest('td');
  const tr = td?.closest('tr');
  if (td && tr && !tr.dataset.group) {
    const k = activeCursorEl.dataset.k;
    if (k) return tableColumns[mold].findIndex(c => c.key === k);
  }
  return -1;
}

// Keep cursor alive when clicking + Cột / − Cột / Di chuyển cột
['btnAddCol', 'btnDelCol', 'btnMoveColLeft', 'btnMoveColRight'].forEach(id => {
  const b = document.getElementById(id);
  if (b) b.addEventListener('mousedown', (e) => e.preventDefault());
});

document.getElementById('btnMoveColLeft').onclick = () => {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
  const colIdx = getCursorColumnIndex(currentMold);
  if (colIdx < 0) return toast('Hãy bấm vào 1 ô hoặc tiêu đề cột muốn di chuyển!');
  if (colIdx === 0) return toast('Cột này đã ở ngoài cùng bên trái!');
  moveColumn(currentMold, colIdx, colIdx - 1);
};

document.getElementById('btnMoveColRight').onclick = () => {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
  const colIdx = getCursorColumnIndex(currentMold);
  if (colIdx < 0) return toast('Hãy bấm vào 1 ô hoặc tiêu đề cột muốn di chuyển!');
  if (colIdx >= tableColumns[currentMold].length - 1) return toast('Cột này đã ở ngoài cùng bên phải!');
  moveColumn(currentMold, colIdx, colIdx + 1);
};

// Keyboard shortcut: Alt + Shift + Left / Right to move entire column
document.addEventListener('keydown', (e) => {
  if (e.altKey && e.shiftKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
    if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
    const colIdx = getCursorColumnIndex(currentMold);
    if (colIdx < 0) return;
    e.preventDefault();
    const nextIdx = e.key === 'ArrowLeft' ? colIdx - 1 : colIdx + 1;
    if (nextIdx >= 0 && nextIdx < tableColumns[currentMold].length) {
      moveColumn(currentMold, colIdx, nextIdx);
    }
  }
});

document.getElementById('btnAddCol').onclick = () => {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
  const colIdx = getCursorColumnIndex(currentMold);
  if (colIdx < 0) return toast('Hãy đặt trỏ chuột vào 1 cột trong bảng trước khi thêm cột!');

  recordSnapshot(true);
  const saved = collectPayload(currentMold);
  const cols = tableColumns[currentMold];
  const newKey = 'col_' + Date.now().toString(36);
  const insertAt = colIdx + 1;
  cols.splice(insertAt, 0, { key: newKey, label: 'Cột mới', width_pct: 12, align: 'center' });
  rebalanceColumnWidths(cols);
  saved.columns = JSON.parse(JSON.stringify(cols));
  applyPayload(currentMold, saved);
  saveLocal();
  recordSnapshot(true);
  // Focus new column header so user can name it immediately!
  const headMap = { mlvb: 'mlvbHead', mlhs: 'mlhsHead', hop: 'hopHead', bangke: 'bkHead' };
  const headId = headMap[currentMold] || 'bkHead';
  const newTh = document.querySelector(`#${headId} .th-area[data-col-idx="${insertAt}"]`);
  if (newTh) { newTh.focus(); newTh.select(); }
  toast('Đã thêm cột mới — gõ tên cột rồi tiếp tục nhập!');
};

document.getElementById('btnDelCol').onclick = () => {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
  const colIdx = getCursorColumnIndex(currentMold);
  if (colIdx < 0) return toast('Hãy đặt trỏ chuột vào cột muốn xóa!');
  const cols = tableColumns[currentMold];
  const target = cols[colIdx];
  if (!target) return;
  if (target.is_stt) return toast('Không thể xóa cột Số TT tự động!');
  const editableCols = cols.filter(c => !c.is_stt);
  if (editableCols.length <= 1) return toast('Bảng phải giữ lại ít nhất 1 cột dữ liệu!');

  recordSnapshot(true);
  const saved = collectPayload(currentMold);
  cols.splice(colIdx, 1);
  rebalanceColumnWidths(cols);
  saved.columns = JSON.parse(JSON.stringify(cols));
  applyPayload(currentMold, saved);
  activeCursorEl = null;
  saveLocal();
  recordSnapshot(true);
  toast(`Đã xóa cột "${target.label.replace(/\n/g, ' ')}"`);
};

// ---- Configurable & Smart (>50% Title Similarity + Cross-Sheet) Duplicate Detector ----
const DUP_STORE_KEY = 'chinhly_dup_cols_v1';
let dupSelectedCols = {
  mlvb: ['so_ky_hieu'],
  mlhs: [],
  hop: [],
  bangke: [],
};
let dupSmartMode = true;
let dupSmartThreshold = 85; // 75 | 85 | 90 (%)
let dupSmartSameDateTitle = true;
let dupShowOnlyByMold = { mlvb: false, mlhs: false, hop: false, bangke: false };
try {
  const savedDup = JSON.parse(localStorage.getItem(DUP_STORE_KEY) || '{}');
  if (savedDup && typeof savedDup === 'object') {
    ['mlvb', 'mlhs', 'hop', 'bangke'].forEach(m => {
      if (Array.isArray(savedDup[m])) dupSelectedCols[m] = savedDup[m];
    });
    if (typeof savedDup._smart === 'boolean') dupSmartMode = savedDup._smart;
    if ([75, 85, 90].includes(Number(savedDup._thresh))) dupSmartThreshold = Number(savedDup._thresh);
    if (typeof savedDup._sameDateTitle === 'boolean') dupSmartSameDateTitle = savedDup._sameDateTitle;
  }
} catch (_) {}

function saveDupConfig() {
  try {
    localStorage.setItem(DUP_STORE_KEY, JSON.stringify({
      ...dupSelectedCols,
      _smart: dupSmartMode,
      _thresh: dupSmartThreshold,
      _sameDateTitle: dupSmartSameDateTitle,
    }));
  } catch (_) {}
}

function normTitleSmart(s) {
  return normVN(s)
    .replace(/\bv\/v\b/g, 've viec')
    .replace(/\bqd\b/g, 'quyet dinh')
    .replace(/\bcv\b/g, 'cong van')
    .replace(/\btb\b/g, 'thong bao')
    .replace(/\bbc\b/g, 'bao cao')
    .replace(/\bkl\b/g, 'ket luan')
    .replace(/\bnq\b/g, 'nghi quyet')
    .replace(/\bhd\b/g, 'huong dan')
    .replace(/\s+/g, ' ')
    .trim();
}

function normVN(s) {
  return stripBreakProtectChars(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function normDocCode(s) {
  return stripBreakProtectChars(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, '')
    .trim();
}

function charBigramDice(na, nb) {
  if (na.length < 2 || nb.length < 2) return na === nb ? 1 : 0;
  const bgA = new Map();
  for (let i = 0; i < na.length - 1; i++) {
    const g = na.slice(i, i + 2);
    bgA.set(g, (bgA.get(g) || 0) + 1);
  }
  let hits = 0;
  for (let j = 0; j < nb.length - 1; j++) {
    const g = nb.slice(j, j + 2);
    const c = bgA.get(g) || 0;
    if (c > 0) { hits++; bgA.set(g, c - 1); }
  }
  return (2 * hits) / ((na.length - 1) + (nb.length - 1));
}

function extractDistinctMarkers(s) {
  const raw = String(s || '').trim();
  if (!raw) return null;
  const markers = {};
  const mParen = raw.match(/\(\s*(?:(?:phan|phần|tap|tập|dot|đợt|lan|lần|quyen|quyển|ban|bản|to|tờ|so|số|bo|bộ|muc|mục)\s*)?(\d+|[ivx]+)\s*\)\s*$/i);
  if (mParen) markers.paren = mParen[1].replace(/^0+(?=\d)/, '').toLowerCase();
  const nv = normVN(raw);
  const mParts = nv.match(/\b(phan|tap|dot|lan|quyen|quy|thang|nam)\s+(\d+|[ivx]+)\b/g);
  if (mParts) markers.parts = mParts.map(x => x.replace(/\b0+(?=\d)/g, '')).join('|');
  return (markers.paren || markers.parts) ? markers : null;
}

function hasConflictingPartTag(a, b) {
  const ma = extractDistinctMarkers(a);
  const mb = extractDistinctMarkers(b);
  if (!ma || !mb) return false;
  if (ma.paren && mb.paren && ma.paren !== mb.paren) return true;
  if (ma.parts && mb.parts && ma.parts !== mb.parts) return true;
  return false;
}

function titleSimilarity(a, b) {
  if (hasConflictingPartTag(a, b)) return 0;
  const na = normTitleSmart(a);
  const nb = normTitleSmart(b);
  if (!na && !nb) return 1;
  if (!na || !nb) return 0;
  if (na === nb) return 1;
  const wa = na.split(' ').filter(Boolean);
  const wb = nb.split(' ').filter(Boolean);
  if (!wa.length || !wb.length) return 0;
  const mapA = {};
  wa.forEach(w => { mapA[w] = (mapA[w] || 0) + 1; });
  let overlap = 0;
  wb.forEach(w => {
    if (mapA[w] > 0) { overlap++; mapA[w]--; }
  });
  const wordDice = (2 * overlap) / (wa.length + wb.length);
  const minLen = Math.min(wa.length, wb.length);
  const contain = minLen >= 3 ? (overlap / minLen) : 0;
  const bigram = charBigramDice(na, nb);
  return Math.max(wordDice, contain * 0.85, bigram);
}

function getTbodyForMold(mold) {
  const idMap = { mlvb: 'mlvbBody', mlhs: 'mlhsBody', hop: 'hopBody', bangke: 'bkBody' };
  const id = idMap[mold] || '';
  return id ? document.getElementById(id) : null;
}

function updateDupPopupCountPill(dupRowCount, isEnabled) {
  const pill = document.getElementById('dupPopupCountPill');
  if (!pill) return;
  pill.classList.remove('has-dup', 'is-clean');
  if (!isEnabled) {
    pill.textContent = 'Đang tắt';
    return;
  }
  if (dupRowCount > 0) {
    pill.textContent = `${dupRowCount} hàng trùng`;
    pill.classList.add('has-dup');
  } else {
    pill.textContent = 'Không trùng';
    pill.classList.add('is-clean');
  }
}

function renderDupColMenu(mold = currentMold) {
  const smartWrap = document.getElementById('dupSmartWrap');
  const smartChk = document.getElementById('chkSmartDup');
  const sameDateChk = document.getElementById('chkSmartSameDateTitle');
  if (smartWrap) smartWrap.style.display = (mold === 'mlvb') ? 'flex' : 'none';
  if (smartChk) smartChk.checked = dupSmartMode;
  if (sameDateChk) sameDateChk.checked = dupSmartSameDateTitle;
  document.querySelectorAll('#dupPopup .dup-thresh-btn').forEach(btn => {
    btn.classList.toggle('active', Number(btn.dataset.thresh) === dupSmartThreshold);
  });

  const listEl = document.getElementById('dupColList');
  if (!listEl || !tableColumns[mold]) return;
  const cols = tableColumns[mold].filter(c => !c.is_stt);
  const activeSet = new Set((mold === 'mlvb' && dupSmartMode) ? [] : (dupSelectedCols[mold] || []));
  listEl.innerHTML = cols.map(c => {
    const label = (c.label || c.key).replace(/\n/g, ' ');
    return `
      <label class="dup-col-item">
        <input type="checkbox" class="dup-col-chk" value="${esc(c.key)}" ${activeSet.has(c.key) ? 'checked' : ''} />
        <span title="${esc(label)}">${esc(label)}</span>
      </label>
    `;
  }).join('');

  listEl.querySelectorAll('.dup-col-chk').forEach(chk => {
    chk.onchange = () => {
      const checked = [...listEl.querySelectorAll('.dup-col-chk:checked')].map(x => x.value);
      dupSelectedCols[mold] = checked;
      if (mold === 'mlvb' && checked.length) {
        dupSmartMode = false;
        if (smartChk) smartChk.checked = false;
      }
      if (!checked.length && !(mold === 'mlvb' && dupSmartMode)) {
        dupShowOnlyByMold[mold] = false;
        const onlyChk = document.getElementById('chkShowOnlyDup');
        if (onlyChk) onlyChk.checked = false;
      }
      saveDupConfig();
      checkDuplicates(mold);
    };
  });

  const onlyChk = document.getElementById('chkShowOnlyDup');
  if (onlyChk) onlyChk.checked = Boolean(dupShowOnlyByMold[mold]);
}

function checkDuplicates(mold = currentMold) {
  const tbody = getTbodyForMold(mold);
  const badge = document.getElementById('dupCountBadge');
  if (!tbody) {
    if (badge) badge.classList.add('hidden');
    return;
  }
  const rows = [...tbody.querySelectorAll('tr')];

  // SMART MODE FOR MLVB: Mã trùng + Tiêu đề giống >= threshold (harmonizing V/v, QĐ, CV, TB, BC...) + same-date near-exact fallback + cross-sheet!
  if (mold === 'mlvb' && dupSmartMode) {
    const showOnly = Boolean(dupShowOnlyByMold.mlvb);
    const thresh = Math.max(0.5, Math.min(1, dupSmartThreshold / 100));
    const items = rows.map((tr, idx) => {
      if (tr.dataset.group === '1') return { tr, idx, isGroup: true, reasons: [] };
      const codeEl = tr.querySelector('[data-k="so_ky_hieu"]');
      const dateEl = tr.querySelector('[data-k="ngay_thang"]');
      const titleEl = tr.querySelector('[data-k="trich_yeu"]');
      const codeRaw = codeEl ? codeEl.value.trim() : '';
      const dateRaw = dateEl ? dateEl.value.trim().replace(/\s+/g, '') : '';
      const titleRaw = titleEl ? titleEl.value.trim() : '';
      return {
        tr, idx, isGroup: false, codeEl, dateEl, titleEl, codeRaw, dateRaw, titleRaw,
        code: normDocCode(codeRaw),
        titleNorm: normTitleSmart(titleRaw),
        rowId: tr.dataset.rowId || '',
        reasons: [],
      };
    });

    // 1. Local sheet comparison: same normalized code AND titleSimilarity >= threshold
    const byCode = new Map();
    items.forEach(it => {
      if (it.isGroup || !it.code || it.code === '//') return;
      if (!byCode.has(it.code)) byCode.set(it.code, []);
      byCode.get(it.code).push(it);
    });
    byCode.forEach(bucket => {
      if (bucket.length < 2) return;
      for (let i = 0; i < bucket.length; i++) {
        for (let j = i + 1; j < bucket.length; j++) {
          const a = bucket[i];
          const b = bucket[j];
          const sim = titleSimilarity(a.titleRaw, b.titleRaw);
          if (sim >= thresh) {
            const pct = Math.round(sim * 100);
            a.reasons.push(`Trùng hàng #${b.idx + 1} (giống ${pct}%): "${b.titleRaw || b.codeRaw}"`);
            b.reasons.push(`Trùng hàng #${a.idx + 1} (giống ${pct}%): "${a.titleRaw || a.codeRaw}"`);
          }
        }
      }
    });

    // 1b. Secondary smart check: same Date + near-identical title (>= 95%) even when doc code differs/blank
    if (dupSmartSameDateTitle) {
      const byDate = new Map();
      items.forEach(it => {
        if (it.isGroup || !it.dateRaw || it.dateRaw.length < 6 || !it.titleNorm || it.titleNorm.length < 12) return;
        if (!byDate.has(it.dateRaw)) byDate.set(it.dateRaw, []);
        byDate.get(it.dateRaw).push(it);
      });
      byDate.forEach(bucket => {
        if (bucket.length < 2) return;
        for (let i = 0; i < bucket.length; i++) {
          for (let j = i + 1; j < bucket.length; j++) {
            const a = bucket[i];
            const b = bucket[j];
            if (a.code && b.code && a.code === b.code) continue; // already checked above
            const sim = titleSimilarity(a.titleRaw, b.titleRaw);
            if (sim >= 0.95) {
              const pct = Math.round(sim * 100);
              const ma = `Cùng ngày ${a.dateRaw} với hàng #${b.idx + 1} (tiêu đề giống ${pct}%)`;
              const mb = `Cùng ngày ${b.dateRaw} với hàng #${a.idx + 1} (tiêu đề giống ${pct}%)`;
              if (!a.reasons.includes(ma)) a.reasons.push(ma);
              if (!b.reasons.includes(mb)) b.reasons.push(mb);
            }
          }
        }
      });
    }

    // 2. Cross-sheet conflicts from Google Sheets
    const crossList = (typeof gsState !== 'undefined' && Array.isArray(gsState.crossConflicts)) ? gsState.crossConflicts : [];
    if (crossList.length) {
      items.forEach(it => {
        if (it.isGroup || !it.code) return;
        crossList.forEach(c => {
          if (!c.cross_sheet) return;
          const sameId = it.rowId && c.row_id && it.rowId === c.row_id;
          const sameCodeAndSim = normDocCode(c.code) === it.code && titleSimilarity(it.titleRaw, c.match_title) >= thresh;
          if (sameId || sameCodeAndSim) {
            const msg = `TRÙNG TAB "${c.match_sheet}" (dòng ${c.match_row} · giống ${c.similarity}%): "${c.match_title || c.code}"`;
            if (!it.reasons.includes(msg)) it.reasons.push(msg);
          }
        });
      });
    }

    let dupRowCount = 0;
    items.forEach(it => {
      if (it.isGroup) {
        it.tr.classList.remove('row-dup', 'row-dup-hidden');
        return;
      }
      const isDup = it.reasons.length > 0;
      if (isDup) dupRowCount++;
      it.tr.classList.toggle('row-dup', isDup);
      it.tr.classList.toggle('row-dup-hidden', showOnly && !isDup);
      const tip = isDup ? '⚠ ' + it.reasons.join(' | ') : '';
      it.tr.querySelectorAll('textarea[data-k]').forEach(el => {
        const isKeyCell = isDup && (el.dataset.k === 'so_ky_hieu' || el.dataset.k === 'trich_yeu');
        el.classList.toggle('cell-dup-key', isKeyCell);
        el.title = isKeyCell ? tip : '';
      });
    });

    if (mold === currentMold && badge) {
      badge.textContent = String(dupRowCount);
      badge.classList.toggle('hidden', dupRowCount === 0);
    }
    if (mold === currentMold) updateDupPopupCountPill(dupRowCount, true);
    if (typeof updateSheetStats === 'function') updateSheetStats(mold);
    return;
  }

  // MANUAL COLUMN-SELECT MODE
  const keys = (dupSelectedCols[mold] || []).filter(k =>
    (tableColumns[mold] || []).some(c => c.key === k && !c.is_stt)
  );
  const showOnly = Boolean(dupShowOnlyByMold[mold]) && keys.length > 0;

  if (!keys.length) {
    rows.forEach(tr => {
      tr.classList.remove('row-dup', 'row-dup-hidden');
      tr.querySelectorAll('.cell-dup-key').forEach(el => { el.classList.remove('cell-dup-key'); el.title = ''; });
    });
    if (mold === currentMold && badge) badge.classList.add('hidden');
    if (mold === currentMold) updateDupPopupCountPill(0, false);
    return;
  }

  const counts = new Map();
  const rowKeys = rows.map(tr => {
    if (tr.dataset.group === '1') return { tr, sig: '', vals: [] };
    const vals = keys.map(k => {
      const inp = tr.querySelector(`[data-k="${CSS.escape(k)}"]`);
      return inp ? inp.value.trim() : '';
    });
    const hasMeaningful = vals.some(v => v && v !== '//');
    const sig = hasMeaningful ? vals.join('\u0001') : '';
    if (sig) counts.set(sig, (counts.get(sig) || 0) + 1);
    return { tr, sig, vals };
  });

  let dupRowCount = 0;
  const colNames = keys.map(k => ((tableColumns[mold] || []).find(c => c.key === k)?.label || k).replace(/\n/g, ' ')).join(' + ');

  rowKeys.forEach(({ tr, sig, vals }) => {
    const cnt = sig ? (counts.get(sig) || 0) : 0;
    const isDup = cnt >= 2;
    if (isDup) dupRowCount++;
    tr.classList.toggle('row-dup', isDup);
    tr.classList.toggle('row-dup-hidden', showOnly && !isDup && tr.dataset.group !== '1');
    tr.querySelectorAll('textarea[data-k]').forEach(el => {
      const matchKey = isDup && keys.includes(el.dataset.k);
      el.classList.toggle('cell-dup-key', matchKey);
      el.title = matchKey ? `⚠ Trùng [${colNames}]: "${vals.join(' | ')}" (${cnt} hàng)!` : '';
    });
  });

  if (mold === currentMold && badge) {
    badge.textContent = String(dupRowCount);
    badge.classList.toggle('hidden', dupRowCount === 0);
  }
  if (mold === currentMold) updateDupPopupCountPill(dupRowCount, true);
  if (typeof updateSheetStats === 'function') updateSheetStats(mold);
}

function checkDuplicateDocNumbers() {
  checkDuplicates(currentMold);
}

document.getElementById('btnDupPicker').onclick = (e) => {
  e.stopPropagation();
  renderDupColMenu(currentMold);
  document.getElementById('dupPopup').classList.toggle('hidden');
};
document.addEventListener('click', (e) => {
  if (!e.target.closest('#dupPickerWrap')) {
    document.getElementById('dupPopup')?.classList.add('hidden');
  }
});
document.getElementById('chkSmartDup').onchange = (e) => {
  dupSmartMode = e.target.checked;
  if (dupSmartMode) {
    dupSelectedCols.mlvb = [];
  }
  saveDupConfig();
  renderDupColMenu(currentMold);
  checkDuplicates(currentMold);
};
document.getElementById('chkSmartSameDateTitle')?.addEventListener('change', (e) => {
  dupSmartSameDateTitle = e.target.checked;
  saveDupConfig();
  checkDuplicates(currentMold);
});
document.querySelectorAll('#dupPopup .dup-thresh-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    const t = Number(btn.dataset.thresh);
    if (![75, 85, 90].includes(t)) return;
    dupSmartThreshold = t;
    document.querySelectorAll('#dupPopup .dup-thresh-btn').forEach(b => b.classList.toggle('active', b === btn));
    saveDupConfig();
    if (!dupSmartMode && currentMold === 'mlvb') {
      dupSmartMode = true;
      renderDupColMenu('mlvb');
    }
    checkDuplicates(currentMold);
  });
});
document.getElementById('chkShowOnlyDup').onchange = (e) => {
  const hasRule = (currentMold === 'mlvb' && dupSmartMode) || (dupSelectedCols[currentMold] || []).length > 0;
  if (e.target.checked && !hasRule) {
    e.target.checked = false;
    return toast('Hãy bật lọc thông minh hoặc tích chọn ít nhất 1 cột trước!');
  }
  dupShowOnlyByMold[currentMold] = e.target.checked;
  checkDuplicates(currentMold);
};
document.getElementById('btnClearDupCols').onclick = () => {
  dupSelectedCols[currentMold] = [];
  if (currentMold === 'mlvb') dupSmartMode = false;
  dupShowOnlyByMold[currentMold] = false;
  saveDupConfig();
  renderDupColMenu(currentMold);
  checkDuplicates(currentMold);
  toast('Đã tắt lọc trùng cho bảng hiện tại');
};

// ---- Live Summary Stats Pill (Visible Rows + Total Pages/Sheets) ----
let _statsTimer = null;
function scheduleSheetStats(mold = currentMold) {
  clearTimeout(_statsTimer);
  _statsTimer = setTimeout(() => updateSheetStats(mold), 180);
}

function updateSheetStats(mold = currentMold) {
  const wrap = document.getElementById('sheetStatsWrap');
  const pill = document.getElementById('sheetStatsPill');
  if (!wrap || !pill) return;
  const isTable = (mold === 'mlvb' || mold === 'mlhs' || mold === 'hop' || mold === 'bangke');
  wrap.style.display = isTable ? 'inline-flex' : 'none';
  if (!isTable) return;

  const tbodyMap = { mlvb: 'mlvbBody', mlhs: 'mlhsBody', hop: 'hopBody', bangke: 'bkBody' };
  const tbodyId = tbodyMap[mold] || 'bkBody';
  const tbody = document.getElementById(tbodyId);
  if (!tbody) return;

  const parseNum = (s) => {
    const m = String(s || '').replace(/,/g, '.').match(/\d+(\.\d+)?/);
    return m ? parseFloat(m[0]) : 0;
  };

  let totalNonEmpty = 0;
  let visibleNonEmpty = 0;
  let totalPages = 0;
  let bcCount = 0;
  let bsCount = 0;

  [...tbody.querySelectorAll('tr')].forEach(tr => {
    if (tr.dataset.group === '1') return;
    const tas = [...tr.querySelectorAll('textarea[data-k]')];
    const hasData = tas.some(el => (el.value || '').trim() !== '');
    if (!hasData) return;
    totalNonEmpty++;
    const isHidden = tr.classList.contains('row-dup-hidden') || tr.style.display === 'none';
    if (isHidden) return;
    visibleNonEmpty++;

    if (mold === 'mlvb') {
      const totVal = parseNum(tr.querySelector('[data-k="tong_trang"]')?.value);
      const stVal = parseNum(tr.querySelector('[data-k="so_trang"]')?.value);
      const sbVal = parseNum(tr.querySelector('[data-k="so_ban"]')?.value);
      if (totVal > 0) totalPages += totVal;
      else if (stVal > 0) totalPages += stVal * (sbVal > 0 ? sbVal : 1);
      const bgc = (tr.querySelector('[data-k="ban_goc_chinh"]')?.value || '').trim();
      const bs = (tr.querySelector('[data-k="ban_sao"]')?.value || '').trim();
      const bcbs = (tr.querySelector('[data-k="ban_chinh_sao"]')?.value || '').trim().toUpperCase();
      if (bgc || bcbs === 'BC') bcCount++;
      if (bs || bcbs === 'BS') bsCount++;
    } else if (mold === 'mlhs') {
      totalPages += parseNum(tr.querySelector('[data-k="so_trang"]')?.value);
    } else if (mold === 'bangke') {
      totalPages += parseNum(tr.querySelector('[data-k="so_to"]')?.value);
    }
  });

  const isFiltered = visibleNonEmpty < totalNonEmpty;
  pill.classList.toggle('filtered', isFiltered);
  const rowText = isFiltered ? `${visibleNonEmpty} / ${totalNonEmpty}` : `${totalNonEmpty}`;
  document.getElementById('statRowCount').textContent = rowText;
  document.getElementById('statRowUnit').textContent = mold === 'mlvb' ? 'VB' : (mold === 'bangke' ? 'ĐVBQ' : 'hồ sơ');

  const showPages = (mold === 'mlvb' || mold === 'mlhs' || mold === 'bangke');
  document.getElementById('statPageSep').style.display = showPages ? '' : 'none';
  document.getElementById('statPageWrap').style.display = showPages ? '' : 'none';
  if (showPages) {
    document.getElementById('statPageCount').textContent = Number.isInteger(totalPages) ? String(totalPages) : totalPages.toFixed(1);
    document.getElementById('statPageUnit').textContent = mold === 'bangke' ? 'tờ' : 'trang';
  }

  if (mold === 'mlvb') {
    pill.title = `Đang hiện: ${rowText} văn bản · Tổng: ${totalPages} trang` +
      ((bcCount || bsCount) ? ` · Bản chính (BC): ${bcCount} · Bản sao (BS): ${bsCount}` : '');
    pill.classList.remove('is-clickable');
  } else if (mold === 'bangke') {
    pill.title = `Đang hiện: ${rowText} đơn vị bảo quản · Tổng: ${totalPages} tờ`;
    pill.classList.remove('is-clickable');
  } else if (mold === 'mlhs') {
    pill.title = 'Bấm để xem tổng kết số trang theo Hộp/Cặp số & đồng bộ Google Sheet';
    pill.classList.add('is-clickable');
  } else {
    pill.title = `Đang hiện: ${rowText} hồ sơ`;
    pill.classList.remove('is-clickable');
  }
}

document.addEventListener('input', (e) => {
  if (e.target?.closest?.('tbody tr')) scheduleSheetStats(currentMold);
});

// Re-check duplicates live on table cell edit (debounced 450ms so typing is 100% butter-smooth!)
let _dupCheckTimer = null;
function scheduleDupCheck(mold = currentMold) {
  clearTimeout(_dupCheckTimer);
  _dupCheckTimer = setTimeout(() => checkDuplicates(mold), 450);
}
document.addEventListener('input', (e) => {
  const el = e.target;
  if (el && el.dataset && el.dataset.k && el.closest('tbody tr')) {
    if (
      (currentMold === 'mlvb' && dupSmartMode && (el.dataset.k === 'so_ky_hieu' || el.dataset.k === 'trich_yeu')) ||
      (dupSelectedCols[currentMold] || []).includes(el.dataset.k)
    ) {
      scheduleDupCheck(currentMold);
    }
  }
});

// ---- KHUÔN 1: MLVB ----
const TWO_DIGIT_MLVB_KEYS = new Set(['so_trang', 'so_ban', 'tong_trang', 'hop', 'so_hoso', 'so_tailieu', 'so_to', 'so_hop', 'so_dvbq']);
function padTwoDigit(v) {
  const s = String(v ?? '').trim();
  if (typeof appSettings !== 'undefined' && !appSettings.autoZeroPad) return s;
  const m = s.match(/^([1-9])([a-zA-ZđĐ]?)$/);
  return m ? ('0' + m[1] + m[2]) : s;
}

function renumberMlvbs() {
  document.querySelectorAll('#mlvbBody tr').forEach((tr, i) => {
    const c = tr.querySelector('.stt-cell');
    if (c) c.textContent = String(i + 1).padStart(2, '0');
  });
  checkDuplicates('mlvb');
}

function addMlvbRow(data = {}, focusField = null, targetParent = null) {
  const tbody = document.getElementById('mlvbBody');
  const cols = tableColumns.mlvb;
  const tr = document.createElement('tr');
  tr.innerHTML = cols.map(c => {
    if (c.is_stt) return `<td class="stt-cell"></td>`;
    const cls = c.align === 'left' ? 'cell-area' : 'cell-area center';
    const rawVal = data[c.key] || '';
    let baseVal = TWO_DIGIT_MLVB_KEYS.has(c.key) ? padTwoDigit(rawVal) : rawVal;
    if (c.key === 'ngay_thang' && baseVal) baseVal = normalizeDate(baseVal);
    const dispVal = PROTECT_BREAK_KEYS.has(c.key) ? protectVietnameseTextBreaks(baseVal) : baseVal;
    return `<td><textarea class="${cls}" rows="1" data-k="${esc(c.key)}">${esc(dispVal)}</textarea></td>`;
  }).join('') + `<td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`;
  (targetParent || tbody).appendChild(tr);
  applyRowStyles(tr, data);
  if (!targetParent) renumberMlvbs();

  const textareas = [...tr.querySelectorAll('textarea')];
  textareas.forEach(ta => {
    if (!targetParent) autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
    if (ta.dataset.k === 'ngay_thang') {
      validateDateCell(ta);
      ta.addEventListener('blur', () => {
        ta.value = normalizeDate(ta.value);
        validateDateCell(ta);
        autoResize(ta);
        saveLocal();
      });
    }
    if (ta.dataset.k === 'so_ky_hieu') {
      ta.addEventListener('blur', () => {
        ta.value = normalizeDocNumber(stripBreakProtectChars(ta.value));
        autoResize(ta);
        scheduleDupCheck('mlvb');
        saveLocal();
      });
    } else if (PROTECT_BREAK_KEYS.has(ta.dataset.k)) {
      ta.addEventListener('blur', () => {
        const next = protectVietnameseTextBreaks(ta.value);
        if (next !== ta.value) {
          ta.value = next;
          autoResize(ta);
          saveLocal();
        }
      });
    }
    if (ta.dataset.k === 'so_trang' || ta.dataset.k === 'so_ban') {
      const recalcTongTrang = () => {
        if (!appSettings.autoCalcTotalPages) return;
        const totEl = tr.querySelector('[data-k="tong_trang"]');
        if (!totEl) return;
        const stRaw = String(tr.querySelector('[data-k="so_trang"]')?.value || '').trim();
        const sbRaw = String(tr.querySelector('[data-k="so_ban"]')?.value || '').trim();
        const st = parseInt(stRaw.replace(/\D/g, ''), 10) || 0;
        const sb = parseInt(sbRaw.replace(/\D/g, ''), 10) || 0;
        if (st > 0 && sb > 0) {
          totEl.value = padTwoDigit(st * sb);
          autoResize(totEl);
        } else if (!stRaw || !sbRaw) {
          totEl.value = '';
          autoResize(totEl);
        }
      };
      ta.addEventListener('input', recalcTongTrang);
      ta.addEventListener('blur', () => {
        ta.value = padTwoDigit(ta.value);
        recalcTongTrang();
        autoResize(ta);
        if (typeof updateSheetStats === 'function') updateSheetStats('mlvb');
        saveLocal();
      });
    }
    if (ta.dataset.k === 'tong_trang') {
      ta.addEventListener('blur', () => {
        ta.value = padTwoDigit(ta.value);
        autoResize(ta);
        saveLocal();
      });
    }
    if (ta.dataset.k === 'ban_chinh_sao') {
      const normBcBs = (el, onBlur = false) => {
        const next = applyShorthandRules(el.value, 'ban_chinh_sao', onBlur);
        if (next !== el.value) el.value = next;
      };
      ta.addEventListener('input', () => { normBcBs(ta, false); autoResize(ta); });
      ta.addEventListener('blur', () => { normBcBs(ta, true); autoResize(ta); saveLocal(); });
    }
  });

  // Tab in the last cell of last row adds a new row (like Microsoft Word!)
  const lastCellInRow = textareas[textareas.length - 1];
  if (lastCellInRow) {
    lastCellInRow.addEventListener('keydown', (e) => {
      if (e.key === 'Tab' && !e.shiftKey && tr === tbody.lastElementChild) {
        e.preventDefault();
        recordSnapshot(true);
        const cur = readMlvbRow(tr);
        const next = {
          so_ky_hieu: '',
          ngay_thang: cur.ngay_thang || '',
          trich_yeu: '',
          tac_gia: cur.tac_gia || appSettings.defaultTacGia || '',
          ban_goc_chinh: cur.ban_goc_chinh || appSettings.defaultBanGocChinh || '',
          ban_sao: '',
          do_mat: cur.do_mat || appSettings.defaultDoMat || '',
          so_trang: '',
          ghi_chu: '',
        };
        const firstKey = (cols.find(c => !c.is_stt) || {}).key;
        addMlvbRow(next, firstKey);
        saveLocal();
        recordSnapshot(true);
      }
    });
  }

  tr.querySelector('.btn-del-row').onclick = () => {
    recordSnapshot(true);
    tr.remove();
    renumberMlvbs();
    saveLocal();
    recordSnapshot(true);
  };

  if (focusField) {
    const f = tr.querySelector(`[data-k="${focusField}"]`) || tr.querySelector('.cell-area');
    if (f) { f.focus(); if (f.select) f.select(); }
  }
}

function batchAutoResize(container) {
  if (!container) return;
  if (SUPPORTS_FIELD_SIZING) {
    container.querySelectorAll('textarea').forEach(ta => {
      if (ta.style.height) ta.style.height = '';
    });
    return;
  }
  requestAnimationFrame(() => {
    const tas = [...container.querySelectorAll('textarea')];
    tas.forEach(ta => { ta.style.height = 'auto'; });
    const heights = tas.map(ta => (ta.value ? Math.max(24, ta.scrollHeight + 2) : 24));
    tas.forEach((ta, i) => {
      ta.style.height = heights[i] + 'px';
    });
  });
}

function gsGenRowId() {
  return 'r_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
}

function readRowWithStyles(tr) {
  if (!tr.dataset.rowId) tr.dataset.rowId = gsGenRowId();
  const obj = { _row_id: tr.dataset.rowId };
  if (tr.dataset.updatedBy) obj._updated_by = tr.dataset.updatedBy;
  if (tr.dataset.updatedAt) obj._updated_at = tr.dataset.updatedAt;
  if (tr.dataset.rawPages) obj._raw_pages = tr.dataset.rawPages;
  if (tr.dataset.legacyBcbs) obj._legacy_bcbs = tr.dataset.legacyBcbs;
  if (tr.dataset.legacySoBan) obj._legacy_so_ban = tr.dataset.legacySoBan;
  if (tr.dataset.legacyTongTrang) obj._legacy_tong_trang = tr.dataset.legacyTongTrang;
  if (tr.dataset.srcTab) obj._src_tab = tr.dataset.srcTab;
  const styles = {};
  tr.querySelectorAll('textarea[data-k], input[data-k], select[data-k]').forEach(el => {
    const k = el.dataset.k;
    obj[k] = String(el.value ?? '').trim();
    if (el.dataset.bold !== undefined || el.dataset.italic === '1' || el.dataset.underline === '1' || el.dataset.color || el.dataset.align || el.dataset.valign || el.dataset.size || el.dataset.font || el.dataset.lineHeight) {
      const st = getElStyle(el);
      styles[k] = {
        bold: st.bold,
        italic: st.italic,
        underline: st.underline,
        color: st.color,
        align: st.align,
        valign: st.valign,
        size: st.size,
        font: st.font,
        lineHeight: st.lineHeight,
      };
    }
  });
  if (Object.keys(styles).length) obj._styles = styles;
  const merges = {};
  tr.querySelectorAll('td').forEach(td => {
    const cs = td.colSpan || 1;
    const rs = td.rowSpan || 1;
    if (cs > 1 || rs > 1) {
      const area = td.querySelector('.cell-area[data-k]');
      if (area && area.dataset.k) {
        merges[area.dataset.k] = { cs, rs };
      }
    }
  });
  if (Object.keys(merges).length) obj._merges = merges;
  return obj;
}

function applyTableMerges(tbody, rowsData) {
  if (!tbody) return;
  const trs = [...tbody.children];
  trs.forEach(tr => {
    if (tr.classList.contains('group-row') || tr.dataset?.group === '1') return;
    tr.querySelectorAll('td').forEach(td => {
      td.colSpan = 1;
      td.rowSpan = 1;
      td.classList.remove('merged-hidden');
    });
  });
  if (!Array.isArray(rowsData) || !rowsData.length) return;
  for (let rIdx = 0; rIdx < trs.length && rIdx < rowsData.length; rIdx++) {
    const tr = trs[rIdx];
    const rowObj = rowsData[rIdx];
    const merges = rowObj && rowObj._merges;
    if (!merges || typeof merges !== 'object') continue;
    if (tr.classList.contains('group-row') || tr.dataset?.group === '1') continue;
    const areas = [...tr.querySelectorAll('.cell-area[data-k]')];
    if (!areas.length) continue;
    // Compute max contiguous non-group rows starting at rIdx
    let maxRs = 0;
    for (let rr = rIdx; rr < trs.length; rr++) {
      if (trs[rr].classList.contains('group-row')) break;
      maxRs++;
    }
    Object.entries(merges).forEach(([colKey, spec]) => {
      if (!spec || typeof spec !== 'object') return;
      const cIdx = areas.findIndex(a => a.dataset.k === colKey);
      if (cIdx < 0) return;
      const anchorTd = areas[cIdx].closest('td');
      if (!anchorTd || anchorTd.classList.contains('merged-hidden')) return;
      const cs = Math.max(1, Math.min(parseInt(spec.cs, 10) || 1, areas.length - cIdx));
      const rs = Math.max(1, Math.min(parseInt(spec.rs, 10) || 1, maxRs));
      if (cs <= 1 && rs <= 1) return;
      anchorTd.colSpan = cs;
      anchorTd.rowSpan = rs;
      for (let rr = rIdx; rr < rIdx + rs; rr++) {
        const targetAreas = [...trs[rr].querySelectorAll('.cell-area[data-k]')];
        for (let cc = cIdx; cc < cIdx + cs; cc++) {
          if (rr === rIdx && cc === cIdx) continue;
          const slaveTd = targetAreas[cc]?.closest('td');
          if (slaveTd) slaveTd.classList.add('merged-hidden');
        }
      }
    });
  }
}

function applyRowStyles(tr, data) {
  tr.dataset.rowId = (data && data._row_id) ? data._row_id : gsGenRowId();
  if (data && data._updated_by) tr.dataset.updatedBy = data._updated_by;
  if (data && data._updated_at) tr.dataset.updatedAt = data._updated_at;
  if (data && data._raw_pages !== undefined && String(data._raw_pages).trim() !== '') {
    tr.dataset.rawPages = String(data._raw_pages).trim();
  }
  if (data && data._legacy_bcbs) tr.dataset.legacyBcbs = String(data._legacy_bcbs);
  if (data && data._legacy_so_ban) tr.dataset.legacySoBan = String(data._legacy_so_ban);
  if (data && data._legacy_tong_trang) tr.dataset.legacyTongTrang = String(data._legacy_tong_trang);
  if (data && data._src_tab) tr.dataset.srcTab = String(data._src_tab);
  const styles = data && data._styles;
  if (!styles) return;
  Object.entries(styles).forEach(([k, st]) => {
    const el = tr.querySelector(`[data-k="${k}"]`);
    if (el) applyElStyle(el, st);
  });
}

function readMlvbRow(tr) {
  return readRowWithStyles(tr);
}

// ---- KHUÔN 8: MỤC LỤC HỒ SƠ (8 CỘT) ----
const MLHS_RETENTION_PRESETS = [
  'Vĩnh viễn',
  '70 năm ĐG',
  '20 năm ĐG',
  '10 năm ĐG',
  '05 năm ĐG',
  '01 năm ĐG',
];
let _mlhsRetTargetEl = null;

function ensureMlhsRetentionPopup() {
  let pop = document.getElementById('mlhsRetentionPopup');
  if (!pop) {
    pop = document.createElement('div');
    pop.id = 'mlhsRetentionPopup';
    pop.className = 'mlhs-ret-popup no-print hidden';
    pop.setAttribute('role', 'listbox');
    document.body.appendChild(pop);
    document.addEventListener('mousedown', (e) => {
      if (pop.classList.contains('hidden')) return;
      if (e.target.closest('#mlhsRetentionPopup')) return;
      if (_mlhsRetTargetEl && e.target === _mlhsRetTargetEl) return;
      closeMlhsRetentionPopup();
    });
    window.addEventListener('scroll', closeMlhsRetentionPopup, true);
    window.addEventListener('resize', closeMlhsRetentionPopup);
  }
  return pop;
}

function closeMlhsRetentionPopup() {
  const pop = document.getElementById('mlhsRetentionPopup');
  if (pop) pop.classList.add('hidden');
  _mlhsRetTargetEl = null;
}

function openMlhsRetentionPopup(ta) {
  if (!ta || currentMold !== 'mlhs') return;
  const pop = ensureMlhsRetentionPopup();
  _mlhsRetTargetEl = ta;
  const curVal = String(ta.value || '').trim().toLowerCase();
  pop.innerHTML = `<div class="mlhs-ret-title">Thời hạn bảo quản</div>` + MLHS_RETENTION_PRESETS.map(opt => {
    const isAct = curVal === opt.toLowerCase();
    return `<button type="button" class="mlhs-ret-opt${isAct ? ' active' : ''}" data-val="${esc(opt)}"><span>${esc(opt)}</span>${isAct ? '<span>✓</span>' : ''}</button>`;
  }).join('');
  pop.querySelectorAll('.mlhs-ret-opt').forEach(btn => {
    btn.addEventListener('mousedown', (e) => {
      e.preventDefault();
      if (!_mlhsRetTargetEl) return;
      const val = btn.dataset.val || '';
      if (_mlhsRetTargetEl.value !== val) {
        recordSnapshot(true);
        _mlhsRetTargetEl.value = val;
        autoResize(_mlhsRetTargetEl);
        saveLocal();
        recordSnapshot(true);
      }
      closeMlhsRetentionPopup();
    });
  });
  pop.classList.remove('hidden');
  const rect = ta.getBoundingClientRect();
  const popH = pop.offsetHeight || 220;
  const popW = pop.offsetWidth || 156;
  const topBelow = rect.bottom + 4;
  const top = (topBelow + popH <= window.innerHeight - 8)
    ? topBelow
    : Math.max(8, rect.top - popH - 4);
  const left = Math.max(8, Math.min(rect.left, window.innerWidth - popW - 8));
  pop.style.top = `${Math.round(top)}px`;
  pop.style.left = `${Math.round(left)}px`;
}

function renumberMlhsSoHoSo(_onlyFillEmpty = false) {
  // Auto-increment/renumbering disabled for Mục lục HS to preserve exact Hộp/Cặp số & Số hồ sơ.
  return;
}

function addMlhsRow(data = {}, focus = false, targetParent = null) {
  const tbody = document.getElementById('mlhsBody');
  const cols = tableColumns.mlhs;
  const tr = document.createElement('tr');
  const MLHS_PAD_KEYS = new Set(['hop', 'so_hoso', 'so_trang', 'so_tailieu']);
  tr.innerHTML = cols.map(c => {
    if (c.is_stt) return `<td class="stt-cell"></td>`;
    const cls = c.align === 'left' ? 'cell-area' : 'cell-area center';
    const rawVal = data[c.key] || '';
    const baseVal = MLHS_PAD_KEYS.has(c.key) ? padTwoDigit(rawVal) : rawVal;
    const dispVal = PROTECT_BREAK_KEYS.has(c.key) ? protectVietnameseTextBreaks(baseVal) : baseVal;
    return `<td><textarea class="${cls}" rows="1" data-k="${esc(c.key)}">${esc(dispVal)}</textarea></td>`;
  }).join('') + `<td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`;
  (targetParent || tbody).appendChild(tr);
  applyRowStyles(tr, data);
  const textareas = [...tr.querySelectorAll('textarea')];
  textareas.forEach(ta => {
    if (!targetParent) autoResize(ta);
    const k = ta.dataset.k;
    ta.addEventListener('input', () => {
      autoResize(ta);
      saveLocal();
    });
    if (MLHS_PAD_KEYS.has(k)) {
      ta.addEventListener('blur', () => {
        const fmt = padTwoDigit(ta.value);
        if (fmt !== ta.value) {
          ta.value = fmt;
          autoResize(ta);
          saveLocal();
        }
        if (k === 'hop' || k === 'so_hoso') scheduleDupCheck('mlhs');
      });
    } else if (k === 'thoi_gian') {
      ta.addEventListener('blur', () => {
        const fmt = formatMultiLineDates(ta.value, 'mlhs');
        if (fmt !== ta.value) {
          ta.value = fmt;
          autoResize(ta);
          saveLocal();
        }
      });
    } else if (k === 'thoi_han') {
      ta.addEventListener('focus', () => openMlhsRetentionPopup(ta));
      ta.addEventListener('click', () => openMlhsRetentionPopup(ta));
      ta.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') closeMlhsRetentionPopup();
      });
      ta.addEventListener('blur', () => {
        setTimeout(() => {
          if (_mlhsRetTargetEl === ta && document.activeElement !== ta) {
            closeMlhsRetentionPopup();
          }
        }, 120);
      });
    } else if (PROTECT_BREAK_KEYS.has(k)) {
      ta.addEventListener('blur', () => {
        const next = protectVietnameseTextBreaks(ta.value);
        if (next !== ta.value) {
          ta.value = next;
          autoResize(ta);
          saveLocal();
        }
      });
    }
  });
  const lastCell = textareas[textareas.length - 1];
  if (lastCell) {
    lastCell.addEventListener('keydown', (e) => {
      if (e.key === 'Tab' && !e.shiftKey && tr === tbody.lastElementChild) {
        e.preventDefault();
        recordSnapshot(true);
        addMlhsRow({}, true);
        saveLocal();
        recordSnapshot(true);
      }
    });
  }
  tr.querySelector('.btn-del-row').onclick = () => { recordSnapshot(true); tr.remove(); renumberMlhsSoHoSo(); checkDuplicates('mlhs'); saveLocal(); recordSnapshot(true); };
  if (focus) textareas[0]?.focus();
}

// ---- KHUÔN 2: HOP ----
function renumberHops() {
  document.querySelectorAll('#hopBody tr').forEach((tr, i) => {
    const c = tr.querySelector('.stt-cell');
    if (c) c.textContent = `${i + 1}`;
  });
  checkDuplicates('hop');
}

function addHopRow(data = {}, focus = false, targetParent = null) {
  const tbody = document.getElementById('hopBody');
  const cols = tableColumns.hop;
  const tr = document.createElement('tr');
  tr.innerHTML = cols.map(c => {
    if (c.is_stt) return `<td class="stt-cell"></td>`;
    const cls = c.align === 'left' ? 'cell-area' : 'cell-area center';
    const rawVal = data[c.key] || '';
    const baseVal = c.key === 'so_dvbq' ? padTwoDigit(rawVal) : rawVal;
    const dispVal = PROTECT_BREAK_KEYS.has(c.key) ? protectVietnameseTextBreaks(baseVal) : baseVal;
    return `<td><textarea class="${cls}" rows="1" data-k="${esc(c.key)}">${esc(dispVal)}</textarea></td>`;
  }).join('') + `<td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`;
  (targetParent || tbody).appendChild(tr);
  applyRowStyles(tr, data);
  if (!targetParent) renumberHops();
  const textareas = [...tr.querySelectorAll('textarea')];
  textareas.forEach(ta => {
    if (!targetParent) autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
    if (ta.dataset.k === 'so_dvbq') {
      ta.addEventListener('blur', () => {
        const fmt = padTwoDigit(ta.value);
        if (fmt !== ta.value) {
          ta.value = fmt;
          autoResize(ta);
          saveLocal();
        }
      });
    } else if (PROTECT_BREAK_KEYS.has(ta.dataset.k)) {
      ta.addEventListener('blur', () => {
        const next = protectVietnameseTextBreaks(ta.value);
        if (next !== ta.value) {
          ta.value = next;
          autoResize(ta);
          saveLocal();
        }
      });
    }
  });
  const lastHopCell = textareas[textareas.length - 1];
  if (lastHopCell) {
    lastHopCell.addEventListener('keydown', (e) => {
      if (e.key === 'Tab' && !e.shiftKey && tr === tbody.lastElementChild) {
        e.preventDefault();
        recordSnapshot(true);
        addHopRow({}, true);
        saveLocal();
        recordSnapshot(true);
      }
    });
  }
  tr.querySelector('.btn-del-row').onclick = () => { recordSnapshot(true); tr.remove(); renumberHops(); saveLocal(); recordSnapshot(true); };
  if (focus) textareas[0]?.focus();
}

// ---- KHUÔN 3: BANG KE ----
function parseArchivalOrderNum(val) {
  const s = String(val || '').trim();
  if (!s) return Number.MAX_SAFE_INTEGER;
  const m = s.match(/\d+/);
  return m ? parseInt(m[0], 10) : Number.MAX_SAFE_INTEGER;
}

function renumberBkDvbq(preserveSheetDvbq = false) {
  const rows = [...document.querySelectorAll('#bkBody tr:not(.group-row)')];
  const anySheetDvbq = preserveSheetDvbq || rows.some(tr => tr.dataset.hasSheetDvbq === '1');
  let idx = 0;
  rows.forEach(tr => {
    const dvbqEl = tr.querySelector('[data-k="so_dvbq"]');
    if (!dvbqEl) return;
    const hasContent = ['ten_dvbq', 'ngay', 'so_to', 'so_hop', 'ghi_chu'].some(k => {
      return String(tr.querySelector(`[data-k="${k}"]`)?.value || '').trim() !== '';
    });
    const curDvbq = String(dvbqEl.value || '').trim();
    if (anySheetDvbq && curDvbq) {
      const m = curDvbq.match(/\d+/);
      if (m) idx = Math.max(idx, parseInt(m[0], 10));
      return;
    }
    if (hasContent || curDvbq) {
      idx++;
      const nextVal = String(idx).padStart(2, '0');
      if (dvbqEl.value !== nextVal) {
        dvbqEl.value = nextVal;
        autoResize(dvbqEl);
      }
    }
  });
}

function addBkRow(data = {}, focus = false, targetParent = null) {
  const tbody = document.getElementById('bkBody');
  const cols = tableColumns.bangke;
  const tr = document.createElement('tr');
  const BK_PAD_KEYS = new Set(['so_dvbq', 'so_hop']);
  if (data.is_group) {
    const isSub = Number(data.group_level) === 2 || (!data.group_level && /^\s*\d+[.)]\s*/.test(String(data.ten_dvbq || '')));
    tr.className = isSub ? 'group-row sub-group' : 'group-row';
    tr.dataset.group = '1';
    tr.dataset.groupLevel = isSub ? '2' : '1';
    const span = Math.max(1, cols.length - 1);
    const defaultLbl = isSub ? '1. ' : 'I. TÀI LIỆU ĐẠI HỘI ĐẢNG ỦY KHỐI DOANH NGHIỆP';
    tr.innerHTML = cols.length > 1
      ? `<td></td><td colspan="${span}"><textarea class="cell-area" rows="1" data-k="ten_dvbq">${esc(data.ten_dvbq ?? defaultLbl)}</textarea></td><td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`
      : `<td><textarea class="cell-area" rows="1" data-k="ten_dvbq">${esc(data.ten_dvbq ?? defaultLbl)}</textarea></td><td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`;
  } else {
    tr.innerHTML = cols.map(c => {
      const cls = c.align === 'left' ? 'cell-area' : 'cell-area center';
      const rawVal = (c.key === 'thoi_han' && data[c.key] === undefined) ? (appSettings.defaultThoiHan || 'Vĩnh viễn') : (data[c.key] || '');
      const baseVal = BK_PAD_KEYS.has(c.key) ? padTwoDigit(rawVal) : rawVal;
      const dispVal = PROTECT_BREAK_KEYS.has(c.key) ? protectVietnameseTextBreaks(baseVal) : baseVal;
      return `<td><textarea class="${cls}" rows="1" data-k="${esc(c.key)}">${esc(dispVal)}</textarea></td>`;
    }).join('') + `<td class="col-act"><span class="row-drag-handle no-print" draggable="true" title="Kéo thả để di chuyển nguyên hàng này">⋮⋮</span><button class="btn-del-row" title="Xóa dòng">✕</button></td>`;
  }
  (targetParent || tbody).appendChild(tr);
  applyRowStyles(tr, data);
  const textareas = [...tr.querySelectorAll('textarea')];
  textareas.forEach(ta => {
    if (!targetParent) autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
    const k = ta.dataset.k;
    if (BK_PAD_KEYS.has(k)) {
      ta.addEventListener('blur', () => {
        const fmt = padTwoDigit(ta.value);
        if (fmt !== ta.value) {
          ta.value = fmt;
          autoResize(ta);
          saveLocal();
        }
        if (k === 'so_dvbq') scheduleDupCheck('bangke');
      });
    } else if (k === 'ngay') {
      ta.addEventListener('blur', () => {
        const fmt = formatMultiLineDates(ta.value);
        if (fmt !== ta.value) {
          ta.value = fmt;
          autoResize(ta);
        }
        renumberBkDvbq();
        saveLocal();
      });
    } else if (k === 'ten_dvbq' || k === 'ghi_chu') {
      ta.addEventListener('blur', () => {
        const next = protectVietnameseTextBreaks(ta.value);
        if (next !== ta.value) {
          ta.value = next;
          autoResize(ta);
        }
        renumberBkDvbq();
        saveLocal();
      });
    }
  });
  const lastBkCell = textareas[textareas.length - 1];
  if (lastBkCell) {
    lastBkCell.addEventListener('keydown', (e) => {
      if (e.key === 'Tab' && !e.shiftKey && tr === tbody.lastElementChild) {
        e.preventDefault();
        recordSnapshot(true);
        addBkRow({}, true);
        renumberBkDvbq();
        saveLocal();
        recordSnapshot(true);
      }
    });
  }
  tr.querySelector('.btn-del-row').onclick = () => { recordSnapshot(true); tr.remove(); renumberBkDvbq(); saveLocal(); recordSnapshot(true); };
  if (focus) (tr.querySelector('[data-k="ten_dvbq"]') || textareas[0])?.focus();
}

// ---- KHUÔN 5: DAN GAY ----
function addDanGayLabel(data = {}) {
  const grid = document.getElementById('dangayGrid');
  const div = document.createElement('div');
  div.className = 'dangay-cell';
  div.innerHTML = `
    <button class="btn-del-row dangay-del" title="Xóa nhãn">✕</button>
    <textarea rows="1" class="title-input" data-k="l1">${esc(data.l1 ?? 'TÀI LIỆU LƯU TRỮ')}</textarea>
    <textarea rows="1" class="title-input" data-k="l2">${esc(data.l2 ?? 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH')}</textarea>
    <textarea rows="1" class="title-input" data-k="l3">${esc(data.l3 ?? 'NHIỆM KỲ 2020-2025')}</textarea>
    <input class="title-input" data-k="l4" value="${esc(data.l4 ?? '-----')}" />
    <textarea rows="1" class="title-input" data-k="l5">${esc(data.l5 ?? 'HỘP SỐ 01')}</textarea>
  `;
  grid.appendChild(div);
  div.querySelectorAll('textarea').forEach(ta => {
    autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
  });
  div.querySelectorAll('input').forEach(i => i.addEventListener('input', saveLocal));
  div.querySelector('.dangay-del').onclick = () => { div.remove(); saveLocal(); };
}

// ---- KHUÔN 6: DÁN NHÃN HỘP ----
function addNhanHopLabel(data = {}) {
  const grid = document.getElementById('nhanhopGrid');
  const div = document.createElement('div');
  div.className = 'dangay-cell';
  div.innerHTML = `
    <button class="btn-del-row dangay-del" title="Xóa nhãn">✕</button>
    <textarea rows="1" class="title-input" data-k="l1">${esc(data.l1 ?? 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH')}</textarea>
    <textarea rows="1" class="title-input" data-k="l2">${esc(data.l2 ?? 'Phông số: 24')}</textarea>
    <textarea rows="1" class="title-input" data-k="l3">${esc(data.l3 ?? 'ĐVBQ: 01-10')}</textarea>
    <textarea rows="1" class="title-input" data-k="l4">${esc(data.l4 ?? 'Hộp số: 01')}</textarea>
  `;
  grid.appendChild(div);
  div.querySelectorAll('textarea').forEach(ta => {
    autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
  });
  div.querySelector('.dangay-del').onclick = () => { recordSnapshot(true); div.remove(); saveLocal(); recordSnapshot(true); };
}

// ---- KHUÔN 9: NHÃN CẶP HỘP (VIỀN KÉP 2x2 · TỰ ĐỘNG PHÂN TRANG) ----
function getNh2PageLayout(rawW, rawH) {
  const cur = (typeof getNh2CardSizeCm === 'function') ? getNh2CardSizeCm() : { w: 9, h: 11 };
  const w = Math.max(5, Math.min(20, Math.round((parseFloat(rawW ?? cur.w) || 9) * 10) / 10));
  const h = Math.max(6, Math.min(26, Math.round((parseFloat(rawH ?? cur.h) || 11) * 10) / 10));
  const isLand = (typeof getMoldOrientation === 'function') && getMoldOrientation('nhanhop2') === 'landscape';
  const p = (typeof getPagePaperSize === 'function') ? getPagePaperSize() : { wCm: 21, hCm: 29.7 };
  const pageW = isLand ? p.hCm : p.wCm;
  const pageH = isLand ? p.wCm : p.hCm;
  const availW = Math.max(6, pageW - 1.4);
  const availH = Math.max(8, pageH - 2.4);
  const maxCols = isLand ? 4 : 3;
  const fitCols = Math.max(1, Math.min(maxCols, Math.floor((availW + 0.5) / (w + 0.5))));
  const fitRows = Math.max(1, Math.floor((availH + 0.5) / (h + 0.5)));
  return { w, h, isLand, fitCols, fitRows, perPage: Math.max(1, fitCols * fitRows) };
}

function syncNh2Pagination() {
  const grid = document.getElementById('nhanhop2Grid');
  if (!grid) return;
  const layout = getNh2PageLayout();
  grid.style.setProperty('--nh2-cols', String(layout.fitCols));

  const cards = [...grid.querySelectorAll('.nh2-card')];
  const activeEl = (document.activeElement && grid.contains(document.activeElement)) ? document.activeElement : null;
  let selStart = null;
  let selEnd = null;
  if (activeEl && typeof activeEl.selectionStart === 'number') {
    try { selStart = activeEl.selectionStart; selEnd = activeEl.selectionEnd; } catch (_) {}
  }

  const perPage = layout.perPage;
  const totalPages = Math.max(1, Math.ceil(cards.length / perPage));
  const frag = document.createDocumentFragment();

  for (let pIdx = 0; pIdx < totalPages; pIdx++) {
    const chunk = cards.slice(pIdx * perPage, (pIdx + 1) * perPage);
    const sec = document.createElement('section');
    sec.className = 'nh2-page-sheet';
    sec.dataset.page = String(pIdx + 1);

    const badge = document.createElement('div');
    badge.className = 'nh2-page-badge no-print';
    badge.textContent = `Trang ${pIdx + 1} / ${totalPages} · ${chunk.length} nhãn`;
    sec.appendChild(badge);

    const pageGrid = document.createElement('div');
    pageGrid.className = 'nh2-page-grid';
    chunk.forEach(card => pageGrid.appendChild(card));
    sec.appendChild(pageGrid);

    frag.appendChild(sec);
  }

  grid.innerHTML = '';
  grid.appendChild(frag);

  if (activeEl && grid.contains(activeEl)) {
    try {
      activeEl.focus({ preventScroll: true });
      if (selStart !== null && typeof activeEl.setSelectionRange === 'function') {
        activeEl.setSelectionRange(selStart, selEnd ?? selStart);
      }
    } catch (_) {}
  }
}

function addNhanHop2Label(data = {}, opts = {}) {
  const grid = document.getElementById('nhanhop2Grid');
  if (!grid) return null;
  const div = document.createElement('div');
  div.className = 'nh2-card';
  const capVal = padTwoDigit(data.cap_so ?? '14');
  div.innerHTML = `
    <button class="btn-del-row dangay-del no-print" title="Xóa nhãn">✕</button>
    <div class="nh2-top">
      <textarea rows="1" class="nh2-inp nh2-phong" data-k="phong">${esc(data.phong ?? 'PHÔNG 24')}</textarea>
      <textarea rows="1" class="nh2-inp nh2-subphong" data-k="sub_phong">${esc(data.sub_phong ?? 'PHÔNG LƯU TRỮ')}</textarea>
      <textarea rows="1" class="nh2-inp nh2-coquan" data-k="co_quan">${esc(data.co_quan ?? 'ĐẢNG ỦY KHỐI DOANH NGHIỆP')}</textarea>
      <textarea rows="1" class="nh2-inp nh2-khoa no-upper" data-k="khoa">${esc(data.khoa ?? 'Khóa III: từ năm 2010 đến năm 2015')}</textarea>
    </div>
    <textarea rows="2" class="nh2-inp nh2-noidung no-upper" data-k="noi_dung">${esc(data.noi_dung ?? 'Tài liệu của Tỉnh ủy Đồng Nai ban hành, chỉ đạo, hướng dẫn chung')}</textarea>
    <div class="nh2-meta">
      <div class="nh2-kv">
        <input class="nh2-inline nh2-kv-lbl-inp" data-k="dvbq_lbl" value="${esc(data.dvbq_lbl ?? 'Đơn vị bảo quản:')}" />
        <input class="nh2-inline nh2-dvbq" data-k="dvbq" value="${esc(data.dvbq ?? '44 - 45')}" />
      </div>
      <div class="nh2-kv">
        <input class="nh2-inline nh2-kv-lbl-inp" data-k="cap_so_lbl" value="${esc(data.cap_so_lbl ?? 'Cặp (hộp) số:')}" />
        <input class="nh2-inline nh2-capso" data-k="cap_so" value="${esc(capVal)}" />
      </div>
    </div>
    <textarea rows="1" class="nh2-inp nh2-thbq no-upper" data-k="thbq">${esc(data.thbq ?? `THBQ: ${appSettings.defaultThoiHan || 'Vĩnh viễn'}`)}</textarea>
  `;
  if (opts.insertAfter && grid.contains(opts.insertAfter)) {
    opts.insertAfter.insertAdjacentElement('afterend', div);
  } else {
    const lastPageGrid = grid.querySelector('.nh2-page-sheet:last-child .nh2-page-grid');
    (lastPageGrid || grid).appendChild(div);
  }
  const stMap = data && data._styles ? data._styles : {};
  div.querySelectorAll('[data-k]').forEach(el => {
    const k = el.dataset.k;
    if (stMap[k]) applyElStyle(el, stMap[k]);
    el.addEventListener('focus', () => {
      activeCursorEl = el;
      syncRibbonFromEl(el);
    });
    el.addEventListener('keydown', (e) => {
      if (e.ctrlKey && e.key.toLowerCase() === 'b') { e.preventDefault(); document.getElementById('rbBold')?.click(); }
      else if (e.ctrlKey && e.key.toLowerCase() === 'i') { e.preventDefault(); document.getElementById('rbItalic')?.click(); }
      else if (e.ctrlKey && e.key.toLowerCase() === 'u') { e.preventDefault(); document.getElementById('rbUnderline')?.click(); }
      else if (e.ctrlKey && !e.shiftKey && !e.altKey && !e.metaKey && e.key.toLowerCase() === 'j') { e.preventDefault(); e.stopPropagation(); document.querySelector('#headerRibbon [data-align="justify"]')?.click(); }
    });
  });
  div.querySelectorAll('textarea').forEach(ta => {
    autoResize(ta);
    ta.addEventListener('input', () => { autoResize(ta); saveLocal(); });
  });
  div.querySelectorAll('input').forEach(inp => {
    inp.addEventListener('input', saveLocal);
    if (inp.dataset.k === 'cap_so') {
      inp.addEventListener('blur', () => {
        const fmt = padTwoDigit(inp.value);
        if (fmt !== inp.value) {
          inp.value = fmt;
          saveLocal();
        }
      });
    }
  });
  div.querySelector('.dangay-del').onclick = () => {
    recordSnapshot(true);
    div.remove();
    syncNh2Pagination();
    saveLocal();
    recordSnapshot(true);
  };
  if (!opts.skipPaginate) syncNh2Pagination();
  return div;
}

function collectTitles(sheetId) {
  return [...document.querySelectorAll(`#${sheetId} .paper-titles .title-input`)].map(getTitleStyle);
}

function renderTitles(sheetId, titlesArr, defaults) {
  const cont = document.querySelector(`#${sheetId} .paper-titles`);
  if (!cont) return;
  const list = (titlesArr && titlesArr.length) ? titlesArr : defaults;
  cont.innerHTML = '';
  list.forEach(item => {
    const ta = document.createElement('textarea');
    ta.rows = 1;
    ta.className = 'title-input';
    ta.value = item.text ?? '';
    if (item.placeholder) ta.placeholder = item.placeholder;
    cont.appendChild(ta);
    applyTitleStyleToEl(ta, item);
    bindTitleElement(ta);
  });
}

function normalizeDropdownValue(key, rawVal) {
  const s = String(rawVal ?? '').normalize('NFC').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  if (typeof appSettings !== 'undefined' && appSettings.autoNormalizeDropdown === false) return s;
  const low = s.toLowerCase();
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

// ---- Collect / Restore Payload ----
function collectPayload(mold = currentMold) {
  if (mold === 'mlvb') {
    const titles = collectTitles('sheet-mlvb');
    const rows = [...document.querySelectorAll('#mlvbBody tr')].map(tr => {
      const r = readMlvbRow(tr);
      ['ban_goc_chinh', 'ban_sao', 'do_mat', 'ghi_chu'].forEach(k => {
        if (r[k] !== undefined && r[k] !== '') r[k] = normalizeDropdownValue(k, r[k]);
      });
      return r;
    });
    return {
      titles,
      columns: JSON.parse(JSON.stringify(tableColumns.mlvb)),
      title1: titles[0]?.text || '',
      title2: titles[1]?.text || '',
      title3: titles[2]?.text || '',
      use_ditto: false,
      filename: titles[1]?.text || titles[0]?.text || 'MUC_LUC_VAN_BAN',
      rows,
    };
  }
  if (mold === 'mlhs') {
    const titles = collectTitles('sheet-mlhs');
    const rows = [...document.querySelectorAll('#mlhsBody tr')].map(readMlvbRow);
    return {
      titles,
      columns: JSON.parse(JSON.stringify(tableColumns.mlhs)),
      title1: titles[0]?.text || '',
      title2: titles[1]?.text || '',
      filename: titles[0]?.text || 'MUC_LUC_HO_SO',
      rows,
    };
  }
  if (mold === 'hop') {
    const titles = collectTitles('sheet-hop');
    const rows = [...document.querySelectorAll('#hopBody tr')].map(readMlvbRow);
    return {
      titles,
      columns: JSON.parse(JSON.stringify(tableColumns.hop)),
      filename: titles[titles.length - 1]?.text || 'HOP_SO',
      rows,
    };
  }
  if (mold === 'bangke') {
    const titles = collectTitles('sheet-bangke');
    const rows = [...document.querySelectorAll('#bkBody tr')].map(tr => {
      if (tr.dataset.group === '1') {
        if (!tr.dataset.rowId) tr.dataset.rowId = gsGenRowId();
        return {
          is_group: true,
          group_level: Number(tr.dataset.groupLevel) || 1,
          _row_id: tr.dataset.rowId,
          ten_dvbq: tr.querySelector('[data-k="ten_dvbq"]').value.trim(),
        };
      }
      return { is_group: false, ...readMlvbRow(tr) };
    });
    return {
      titles,
      columns: JSON.parse(JSON.stringify(tableColumns.bangke)),
      group_num_style: groupNumStyle,
      group_sub_prefix: groupSubPrefix,
      filename: titles[1]?.text || 'BANG_KE_DVBQ',
      rows,
    };
  }
  if (mold === 'bia') {
    const topLines = [...document.querySelectorAll('#sheet-bia .bia-top .bia-input')].map(getElStyle);
    const midLines = [...document.querySelectorAll('#sheet-bia .bia-mid .bia-input')].map(getElStyle);
    return {
      top_lines: topLines,
      mid_lines: midLines,
      line1: topLines[0]?.text || '',
      line2: topLines[1]?.text || '',
      line3: topLines[2]?.text || '',
      line4: midLines[0]?.text || '',
      line5: midLines[1]?.text || '',
      line6: midLines[2]?.text || '',
      phong_so: document.getElementById('bia_phong').value,
      mlhs: document.getElementById('bia_mlhs').value,
      so_trang: document.getElementById('bia_trang').value,
      thoi_han: document.getElementById('bia_thoihan').value,
      filename: 'BIA_' + (topLines[1]?.text || 'MUC_LUC'),
    };
  }
  if (mold === 'dangay') {
    const labels = [...document.querySelectorAll('#dangayGrid .dangay-cell')].map(div => {
      const o = {};
      div.querySelectorAll('[data-k]').forEach(i => { o[i.dataset.k] = i.value; });
      return o;
    });
    return { filename: 'DAN_GAY_HO_SO', labels };
  }
  if (mold === 'nhanhop') {
    const labels = [...document.querySelectorAll('#nhanhopGrid .dangay-cell')].map(div => {
      const o = {};
      div.querySelectorAll('[data-k]').forEach(i => { o[i.dataset.k] = i.value; });
      return o;
    });
    return { filename: 'DAN_NHAN_HOP', labels };
  }
  if (mold === 'nhanhop2') {
    const labels = [...document.querySelectorAll('#nhanhop2Grid .nh2-card')].map(div => {
      const o = {};
      const styles = {};
      div.querySelectorAll('[data-k]').forEach(el => {
        const k = el.dataset.k;
        o[k] = el.value;
        if (el.dataset.bold !== undefined || el.dataset.italic === '1' || el.dataset.underline === '1' || el.dataset.color || el.dataset.align || el.dataset.size || el.dataset.font || el.dataset.lineHeight) {
          const st = getElStyle(el);
          styles[k] = {
            bold: st.bold,
            italic: st.italic,
            underline: st.underline,
            color: st.color,
            align: st.align,
            size: st.size,
            font: st.font,
            lineHeight: st.lineHeight,
          };
        }
      });
      if (Object.keys(styles).length) o._styles = styles;
      return o;
    });
    const sz = getNh2CardSizeCm();
    return { filename: 'NHAN_CAP_HOP', compound_type: getNh2CompoundType(), card_w_cm: sz.w, card_h_cm: sz.h, labels };
  }
  if (mold === 'biahoso') {
    const g = (id) => document.getElementById(id)?.value || '';
    const hs = g('bhs_ho_so_so');
    const tdLines = [g('bhs_td1'), g('bhs_td2'), g('bhs_td3'), g('bhs_td4'), g('bhs_td5')];
    return {
      filename: 'BIA_HO_SO' + (hs ? '_' + hs : ''),
      phong_ten: g('bhs_phong_ten'),
      nhiem_ky: g('bhs_nhiem_ky'),
      td1: tdLines[0], td2: tdLines[1], td3: tdLines[2], td4: tdLines[3], td5: tdLines[4],
      tieu_de: tdLines.filter(Boolean).join('\n'),
      phong_so: g('bhs_phong_so'),
      muc_luc_so: g('bhs_muc_luc_so'),
      ho_so_so: hs,
      so_tai_lieu: g('bhs_so_tai_lieu'),
      so_trang: g('bhs_so_trang'),
      bat_dau: g('bhs_bat_dau'),
      ket_thuc: g('bhs_ket_thuc'),
      thoi_han: g('bhs_thoi_han'),
      ct_so_trang: g('bhs_ct_so_trang'),
      ct_bang_chu: g('bhs_ct_bang_chu'),
      ct_tu: g('bhs_ct_tu'),
      ct_den: g('bhs_ct_den'),
      ct_trung: g('bhs_ct_trung'),
      ct_khuyet: g('bhs_ct_khuyet'),
      ct_ml_trang: g('bhs_ct_ml_trang'),
      ct_tinh_trang: g('bhs_ct_tinh_trang'),
      ct_tinh_trang2: g('bhs_ct_tinh_trang2'),
      ct_tinh_trang3: g('bhs_ct_tinh_trang3'),
      ct_diadanh: g('bhs_ct_diadanh'),
      ct_ngay: g('bhs_ct_ngay'),
      ct_thang: g('bhs_ct_thang'),
      ct_nam: g('bhs_ct_nam'),
      ct_nguoilap: g('bhs_ct_nguoilap'),
    };
  }
  return {};
}

function applyPayload(mold, data) {
  if (mold === 'mlvb') {
    const incomingCols = (data.columns && data.columns.length) ? JSON.parse(JSON.stringify(data.columns)) : null;
    const isOldMlvbCols = incomingCols && !incomingCols.some(c => c.key === 'ban_goc_chinh') && (incomingCols.some(c => c.key === 'ban_chinh_sao') || incomingCols.some(c => c.key === 'tong_trang'));
    tableColumns.mlvb = (incomingCols && !isOldMlvbCols)
      ? incomingCols
      : JSON.parse(JSON.stringify(DEFAULT_COLUMNS.mlvb));
    // Auto-upgrade unmodified single-line Col 6 header so Portrait print never splits mid-word (gốc/B / ản)
    tableColumns.mlvb.forEach(c => {
      if (c && c.key === 'ban_goc_chinh' && String(c.label || '').trim() === 'Bản gốc/Bản chính') {
        c.label = 'Bản gốc/\nBản chính';
      }
    });
    // Auto-upgrade unmodified legacy MLVB default column widths to tightened compact widths (36.5% trich_yeu, crisp 10 cols)
    const cTrang = tableColumns.mlvb.find(c => c && c.key === 'so_trang');
    const cTy = tableColumns.mlvb.find(c => c && c.key === 'trich_yeu');
    const cGc = tableColumns.mlvb.find(c => c && c.key === 'ghi_chu');
    if (cTrang && cTy && cGc && (cTy.width_pct === 27.0 || cTy.width_pct === 28.5) && (cTrang.width_pct === 8.0 || cTrang.width_pct === 7.0) && cGc.width_pct === 7.5) {
      const defByKey = Object.fromEntries(DEFAULT_COLUMNS.mlvb.map(c => [c.key, c.width_pct]));
      tableColumns.mlvb.forEach(c => { if (defByKey[c.key]) c.width_pct = defByKey[c.key]; });
      rebalanceColumnWidths(tableColumns.mlvb);
    }
    renderTableHead('mlvb');
    const isMlvbLand = getMoldOrientation('mlvb') === 'landscape';
    const defT = [
      { text: smartWrapMlvbTitle(data.title1 ?? 'MỤC LỤC TÀI LIỆU VĂN BẢN', isMlvbLand), bold: true, size: 14, align: 'center' },
      { text: smartWrapMlvbTitle(data.title2 ?? '', isMlvbLand), bold: true, size: 14, align: 'center', placeholder: 'NHẬP TÊN LOẠI TÀI LIỆU / TIÊU ĐỀ (VD: KẾ HOẠCH CHUNG NĂM 2025)' },
      { text: smartWrapMlvbTitle(data.title3 ?? '', isMlvbLand), bold: true, size: 14, align: 'center', placeholder: 'NHẬP TÊN CƠ QUAN / NHIỆM KỲ (VD: CỦA ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH)' },
    ];
    const normTitles = Array.isArray(data.titles) && data.titles.length
      ? data.titles.map(t => (typeof t === 'string'
        ? { text: smartWrapMlvbTitle(t, isMlvbLand), bold: true, size: 14, align: 'center' }
        : { ...t, text: smartWrapMlvbTitle(t.text || '', isMlvbLand) }))
      : null;
    renderTitles('sheet-mlvb', normTitles, defT);
    const tbody = document.getElementById('mlvbBody');
    tbody.innerHTML = '';
    const frag = document.createDocumentFragment();
    const isColIdxRow = (r) => {
      if (!r || typeof r !== 'object') return false;
      const vals = Object.entries(r)
        .filter(([k, v]) => !k.startsWith('_') && k !== 'stt' && String(v || '').trim() !== '')
        .map(([, v]) => String(v || '').trim());
      if (vals.length < 3) return false;
      if (!vals.every(v => /^\(?\d{1,2}\)?\.?$/.test(v))) return false;
      return String(r.so_ky_hieu || '').trim().replace(/[().]/g, '') === '2'
        && String(r.ngay_thang || '').trim().replace(/[().]/g, '') === '3'
        && String(r.trich_yeu || '').trim().replace(/[().]/g, '') === '4';
    };
    const rawRows = (data.rows && data.rows.length ? data.rows.map(x => ({ ...(x || {}) })) : [{}, {}, {}, {}, {}])
      .filter(r => !isColIdxRow(r));
    if (!rawRows.length) rawRows.push({}, {}, {}, {}, {});
    rawRows.forEach(r => {
      // Auto-migrate legacy BC/BS + Số bản into Bản gốc/Bản chính & Bản sao if blank
      if (r && !String(r.ban_goc_chinh || '').trim() && !String(r.ban_sao || '').trim() && r.ban_chinh_sao) {
        const bcbs = String(r.ban_chinh_sao || '').trim().toUpperCase();
        const sb = String(r.so_ban || '').trim();
        if (bcbs === 'BC') r.ban_goc_chinh = sb || 'x';
        else if (bcbs === 'BS') r.ban_sao = sb || 'x';
      }
      addMlvbRow(r, null, frag);
    });
    tbody.appendChild(frag);
    applyTableMerges(tbody, rawRows);
    renumberMlvbs();
    batchAutoResize(tbody);
  } else if (mold === 'mlhs') {
    let mlhsCols = (data.columns && data.columns.length)
      ? JSON.parse(JSON.stringify(data.columns))
      : JSON.parse(JSON.stringify(DEFAULT_COLUMNS.mlhs));
    // Backward compatibility: auto-inject "Thời hạn bảo quản" (thoi_han) right before ghi_chu for legacy 7-col payloads
    if (!mlhsCols.some(c => c.key === 'thoi_han')) {
      const thCol = { key: 'thoi_han', label: 'Thời hạn bảo quản', width_pct: 12.0, align: 'center' };
      const gcIdx = mlhsCols.findIndex(c => c.key === 'ghi_chu');
      if (gcIdx >= 0) mlhsCols.splice(gcIdx, 0, thCol);
      else mlhsCols.push(thCol);
      rebalanceColumnWidths(mlhsCols);
    }
    // Auto-upgrade unmodified legacy default column labels to official MLHS headers
    const legacyMlhsLabelMap = {
      hop: { old: /^hộp$/i, next: 'Hộp/Cặp\nsố', w: 8.5 },
      so_hoso: { old: /^số\s+hồ\s+sơ$/i, next: 'Số, ký\nhiệu hồ sơ', w: 9.0 },
      tieu_de: { old: /^nhiệm\s+kỳ\s+và\s+tiêu\s+đề\s+hồ\s+sơ$/i, next: 'Tên hồ sơ (đvbq)', w: 31.0 },
      thoi_gian: { old: /^thời\s+gian\s+bắt\s+đầu\s+và\s+kết\s+thúc$/i, next: 'Thời gian bắt\nđầu/kết thúc', w: 15.5 },
      so_trang: { old: /^số\s+trang$/i, next: 'Số trang', w: 8.0 },
      so_tailieu: { old: /^số\s+tài\s+liệu$/i, next: 'Số tài liệu', w: 8.0 },
      thoi_han: { old: /^thời\s+hạn\s+bảo\s+quản$/i, next: 'Thời hạn bảo quản', w: 12.0 },
    };
    let upgradedLegacyCols = false;
    mlhsCols.forEach(c => {
      const rule = legacyMlhsLabelMap[c.key];
      if (!rule) return;
      const normLbl = String(c.label || '').replace(/\s+/g, ' ').trim();
      if (rule.old.test(normLbl)) {
        if (c.label !== rule.next) {
          c.label = rule.next;
          upgradedLegacyCols = true;
        }
      }
    });
    if (upgradedLegacyCols) {
      const defWidthByKey = Object.fromEntries(DEFAULT_COLUMNS.mlhs.map(c => [c.key, c.width_pct]));
      mlhsCols.forEach(c => { if (defWidthByKey[c.key]) c.width_pct = defWidthByKey[c.key]; });
      rebalanceColumnWidths(mlhsCols);
    }
    tableColumns.mlhs = mlhsCols;
    renderTableHead('mlhs');

    // Auto-migrate legacy 3-line hardcoded default titles from localStorage to official 2-line titles
    const defT = [
      { text: 'MỤC LỤC HỒ SƠ, TÀI LIỆU NỘP LƯU', bold: true, size: 14, align: 'center' },
      { text: 'NĂM ....', bold: true, size: 14, align: 'center' },
    ];
    let incomingTitles = Array.isArray(data.titles) ? data.titles.slice() : null;
    if (incomingTitles && incomingTitles.length) {
      const t1 = String(incomingTitles[0]?.text ?? incomingTitles[0] ?? '').trim();
      const t2 = String(incomingTitles[1]?.text ?? incomingTitles[1] ?? '').trim();
      const t3 = String(incomingTitles[2]?.text ?? incomingTitles[2] ?? '').trim();
      const isLegacyDefaultTitles = /mục\s*lục\s*hồ\s*sơ/i.test(t1)
        && !/nộp\s*lưu/i.test(t1)
        && (/đảng\s*ủy\s*khối/i.test(t2) || /mã\s*phông\s*24/i.test(t3));
      if (isLegacyDefaultTitles) {
        incomingTitles = null;
      } else if (incomingTitles.length > 2) {
        incomingTitles = incomingTitles.slice(0, 2);
      }
    } else if (data.title1 !== undefined || data.title2 !== undefined) {
      const t1 = String(data.title1 ?? '').trim();
      const t2 = String(data.title2 ?? '').trim();
      const t3 = String(data.title3 ?? '').trim();
      const isLegacyDefaultTitles = /mục\s*lục\s*hồ\s*sơ/i.test(t1)
        && !/nộp\s*lưu/i.test(t1)
        && (/đảng\s*ủy\s*khối/i.test(t2) || /mã\s*phông\s*24/i.test(t3));
      if (!isLegacyDefaultTitles) {
        defT[0].text = data.title1 ?? defT[0].text;
        defT[1].text = data.title2 ?? defT[1].text;
      }
    }
    renderTitles('sheet-mlhs', incomingTitles, defT);
    const tbody = document.getElementById('mlhsBody');
    tbody.innerHTML = '';
    const frag = document.createDocumentFragment();
    const rows = data.rows && data.rows.length ? data.rows : [{}, {}, {}, {}, {}];
    rows.forEach(r => addMlhsRow(r, false, frag));
    tbody.appendChild(frag);
    applyTableMerges(tbody, rows);
    renumberMlhsSoHoSo(true);
    checkDuplicates('mlhs');
    batchAutoResize(tbody);
  } else if (mold === 'hop') {
    tableColumns.hop = (data.columns && data.columns.length)
      ? JSON.parse(JSON.stringify(data.columns))
      : JSON.parse(JSON.stringify(DEFAULT_COLUMNS.hop));
    renderTableHead('hop');
    const defT = [
      { text: data.title1 ?? 'TÀI LIỆU LƯU TRỮ', bold: true, size: 16, align: 'center' },
      { text: data.title2 ?? 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH', bold: true, size: 16, align: 'center' },
      { text: data.title3 ?? 'NHIỆM KỲ (2020-2025)', bold: true, size: 15, align: 'center' },
      { text: data.title4 ?? '-----', bold: true, size: 14, align: 'center' },
      { text: data.title5 ?? 'HỘP SỐ 01', bold: true, size: 16, align: 'center' },
    ];
    renderTitles('sheet-hop', data.titles, defT);
    const tbody = document.getElementById('hopBody');
    tbody.innerHTML = '';
    const frag = document.createDocumentFragment();
    const rows = data.rows && data.rows.length ? data.rows : [{}, {}, {}, {}];
    rows.forEach(r => addHopRow(r, false, frag));
    tbody.appendChild(frag);
    applyTableMerges(tbody, rows);
    renumberHops();
    batchAutoResize(tbody);
  } else if (mold === 'bangke') {
    if (data.group_num_style) {
      groupNumStyle = data.group_num_style;
      document.getElementById('lblAddGroup').textContent = STYLE_LABELS[groupNumStyle] || 'Mục';
      document.querySelectorAll('#numGrid .num-card').forEach(c => c.classList.toggle('active', c.dataset.style === groupNumStyle));
    }
    if (data.group_sub_prefix) {
      groupSubPrefix = data.group_sub_prefix;
      const inpP = document.getElementById('inpSubPrefix');
      if (inpP) inpP.value = groupSubPrefix;
    }
    const hasNewBkSchema = Array.isArray(data.columns) && data.columns.some(c => c.key === 'so_tai_lieu');
    tableColumns.bangke = (data.columns && data.columns.length && hasNewBkSchema)
      ? JSON.parse(JSON.stringify(data.columns))
      : JSON.parse(JSON.stringify(DEFAULT_COLUMNS.bangke));
    renderTableHead('bangke');
    const defT = [
      { text: data.title1 ?? 'BẢNG KÊ ĐƠN VỊ BẢO QUẢN PHÔNG LƯU TRỮ', bold: true, size: 16, align: 'center' },
      { text: data.title2 ?? 'ĐẢNG ỦY KHỐI DOANH NGHIỆP NHIỆM KỲ (2020-2025)', bold: true, size: 14, align: 'center' },
    ];
    const DEFAULT_BK_ROWS = [
      { is_group: true, ten_dvbq: 'I. TÀI LIỆU ĐẠI HỘI ĐẢNG ỦY KHỐI DOANH NGHIỆP' },
      {},
      { is_group: true, ten_dvbq: 'II. HỒ SƠ CÁC HỘI NGHỊ CỦA ĐẢNG ỦY KHỐI DOANH NGHIỆP' },
      {},
      { is_group: true, ten_dvbq: 'III. TÀI LIỆU ĐẢNG ỦY KHỐI DOANH NGHIỆP PHÁT HÀNH' },
      {},
    ];
    const OLD_DEFAULT_BK_GROUPS = new Set([
      'I. TÀI LIỆU CƠ QUAN PHÁT HÀNH',
      'I. TÀI LIỆU ĐẠI HỘI ĐẢNG BỘ TỈNH',
      'II. HỒ SƠ CÁC HỘI NGHỊ CỦA TỈNH ỦY',
      'III. TÀI LIỆU TỈNH ỦY PHÁT HÀNH',
    ]);
    const isOldBlankBkDefault = Array.isArray(data.rows) && data.rows.length > 0 &&
      data.rows.every((r) => {
        if (!r) return true;
        if (r.is_group) return OLD_DEFAULT_BK_GROUPS.has(String(r.ten_dvbq || '').trim());
        return !Object.entries(r).some(([k, v]) => !k.startsWith('_') && k !== 'is_group' && k !== 'thoi_han' && String(v || '').trim() !== '');
      });
    const isOldDefaultTitle = Array.isArray(data.titles) && data.titles.length === 2 &&
      String(data.titles[1]?.text || '').trim().toUpperCase() === 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH NHIỆM KỲ (2020-2025)';
    renderTitles('sheet-bangke', (isOldBlankBkDefault && isOldDefaultTitle) ? null : data.titles, defT);
    const tbody = document.getElementById('bkBody');
    tbody.innerHTML = '';
    const frag = document.createDocumentFragment();
    const rows = (data.rows && data.rows.length && !isOldBlankBkDefault) ? data.rows : DEFAULT_BK_ROWS;
    rows.forEach(r => addBkRow(r, false, frag));
    tbody.appendChild(frag);
    applyTableMerges(tbody, rows);
    renumberBkDvbq();
    batchAutoResize(tbody);
    checkDuplicates('bangke');
  } else if (mold === 'bia') {
    const defTop = [
      { text: data.line1 ?? 'ĐẢNG BỘ THÀNH PHỐ ĐỒNG NAI', bold: false, size: 18, align: 'center' },
      { text: data.line2 ?? 'ĐẢNG ỦY KHỐI DOANH NGHIỆP', bold: true, size: 18, align: 'center' },
      { text: data.line3 ?? '***********************', bold: true, size: 18, align: 'center' },
    ];
    const defMid = [
      { text: data.line4 ?? 'MỤC LỤC HỒ SƠ', bold: true, size: 36, align: 'center' },
      { text: data.line5 ?? 'PHÔNG LƯU TRỮ ĐẢNG ỦY KHỐI DOANH NGHIỆP', bold: false, size: 24, align: 'center' },
      { text: data.line6 ?? '(NHIỆM KỲ 2020-2025)', bold: false, size: 24, align: 'center' },
    ];
    // Migrate legacy Bình Phước default text -> Đồng Nai default text if untouched
    let topData = Array.isArray(data.top_lines) && data.top_lines.length ? data.top_lines.map(x => ({ ...x })) : null;
    if (topData && topData.length >= 2 && String(topData[0]?.text || '').trim() === 'ĐẢNG BỘ TỈNH BÌNH PHƯỚC') {
      topData[0].text = 'ĐẢNG BỘ THÀNH PHỐ ĐỒNG NAI';
      if (String(topData[1]?.text || '').trim() === 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH') {
        topData[1].text = 'ĐẢNG ỦY KHỐI DOANH NGHIỆP';
      }
    }
    // Migrate legacy saved default mid sizes (24/26, 20, 20) -> new standard (36, 24, 24) & legacy Bình Phước text
    let midData = Array.isArray(data.mid_lines) && data.mid_lines.length ? data.mid_lines.map(x => ({ ...x })) : null;
    if (midData && midData.length >= 2) {
      if (String(midData[1]?.text || '').trim() === 'PHÔNG LƯU TRỮ ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH') {
        midData[1].text = 'PHÔNG LƯU TRỮ ĐẢNG ỦY KHỐI DOANH NGHIỆP';
      }
      const s0 = Number(midData[0]?.size || 0);
      const restLegacy = midData.slice(1).every(x => !x?.size || Number(x.size) === 20);
      if ((s0 === 24 || s0 === 26 || !s0) && restLegacy) {
        midData[0].size = 36;
        for (let i = 1; i < midData.length; i++) midData[i].size = 24;
      }
    }
    const fillBiaBlock = (sel, arr, defs, isMidBlock) => {
      const cont = document.querySelector(sel);
      if (!cont) return;
      cont.innerHTML = '';
      (arr && arr.length ? arr : defs).forEach((item, idx) => {
        const ta = document.createElement('textarea');
        ta.rows = 1;
        const sizeCls = isMidBlock ? (idx === 0 ? 'bia-26' : 'bia-20') : 'bia-18';
        ta.className = `bia-input ${sizeCls}`;
        ta.value = item.text ?? '';
        cont.appendChild(ta);
        applyElStyle(ta, item);
        bindTitleElement(ta);
      });
    };
    fillBiaBlock('#sheet-bia .bia-top', topData, defTop, false);
    fillBiaBlock('#sheet-bia .bia-mid', midData, defMid, true);
    document.getElementById('bia_phong').value = (data.phong_so && String(data.phong_so).trim() && String(data.phong_so).trim() !== '01') ? data.phong_so : '24';
    if (data.mlhs !== undefined) document.getElementById('bia_mlhs').value = data.mlhs;
    if (data.so_trang !== undefined) document.getElementById('bia_trang').value = data.so_trang;
    document.getElementById('bia_thoihan').value = (data.thoi_han !== undefined && String(data.thoi_han).trim() !== '') ? data.thoi_han : 'Vĩnh viễn';
  } else if (mold === 'dangay') {
    document.getElementById('dangayGrid').innerHTML = '';
    const labels = data.labels && data.labels.length ? data.labels : [
      { l5: 'HỘP SỐ 01' }, { l5: 'HỘP SỐ 02' }, { l5: 'HỘP SỐ 03' }, { l5: 'HỘP SỐ 04' },
    ];
    labels.forEach(l => addDanGayLabel(l));
  } else if (mold === 'nhanhop') {
    document.getElementById('nhanhopGrid').innerHTML = '';
    const labels = data.labels && data.labels.length ? data.labels : [
      { l4: 'Hộp số: 01' }, { l4: 'Hộp số: 02' }, { l4: 'Hộp số: 03' }, { l4: 'Hộp số: 04' },
    ];
    labels.forEach(l => addNhanHopLabel(l));
  } else if (mold === 'nhanhop2') {
    const g2 = document.getElementById('nhanhop2Grid');
    if (g2) g2.innerHTML = '';
    if (data.compound_type) applyNh2CompoundType(data.compound_type, false);
    else applyNh2CompoundType(getNh2CompoundType(), false);
    const curSz = getNh2CardSizeCm();
    applyNh2CardSizeCm(data.card_w_cm || curSz.w, data.card_h_cm || curSz.h, false);
    const isNh2Land = (typeof getMoldOrientation === 'function') && getMoldOrientation('nhanhop2') === 'landscape';
    const maxPerSheet = isNh2Land ? 3 : 4;
    const defNh2 = isNh2Land
      ? [{ cap_so: '01' }, { cap_so: '02' }, { cap_so: '03' }]
      : [{ cap_so: '01' }, { cap_so: '02' }, { cap_so: '03' }, { cap_so: '04' }];
    let labels = (data.labels && data.labels.length) ? data.labels : defNh2;
    // If localStorage had leftover auto-generated default cards (> 4 Portrait or > 3 Landscape) with default sample text, trim cleanly to 1 page!
    if (labels.length > maxPerSheet) {
      const allSampleDefault = labels.every(l =>
        !l || !l.noi_dung || String(l.noi_dung).includes('Tài liệu của Tỉnh ủy Đồng Nai ban hành')
      );
      if (allSampleDefault) {
        labels = labels.slice(0, maxPerSheet);
      }
    }
    labels.forEach(l => addNhanHop2Label(l, { skipPaginate: true }));
    syncNh2Pagination();
  } else if (mold === 'biahoso') {
    const map = {
      bhs_phong_ten: data.phong_ten ?? '',
      bhs_nhiem_ky: data.nhiem_ky ?? '',
      bhs_td1: data.td1 ?? '',
      bhs_td2: data.td2 ?? '',
      bhs_td3: data.td3 ?? '',
      bhs_td4: data.td4 ?? '',
      bhs_td5: data.td5 ?? '',
      bhs_phong_so: (data.phong_so !== undefined && String(data.phong_so).trim() !== '') ? data.phong_so : '24',
      bhs_muc_luc_so: data.muc_luc_so ?? '',
      bhs_ho_so_so: data.ho_so_so ?? '',
      bhs_so_tai_lieu: data.so_tai_lieu ?? '',
      bhs_so_trang: data.so_trang ?? '',
      bhs_bat_dau: data.bat_dau ?? '',
      bhs_ket_thuc: data.ket_thuc ?? '',
      bhs_thoi_han: (data.thoi_han !== undefined && String(data.thoi_han).trim() !== '') ? data.thoi_han : 'Vĩnh viễn',
      bhs_ct_so_trang: data.ct_so_trang ?? '',
      bhs_ct_bang_chu: data.ct_bang_chu ?? '',
      bhs_ct_tu: data.ct_tu ?? '',
      bhs_ct_den: data.ct_den ?? '',
      bhs_ct_trung: data.ct_trung ?? '',
      bhs_ct_khuyet: data.ct_khuyet ?? '',
      bhs_ct_ml_trang: data.ct_ml_trang ?? '',
      bhs_ct_tinh_trang: data.ct_tinh_trang ?? '',
      bhs_ct_tinh_trang2: data.ct_tinh_trang2 ?? '',
      bhs_ct_tinh_trang3: data.ct_tinh_trang3 ?? '',
      bhs_ct_diadanh: data.ct_diadanh ?? '',
      bhs_ct_ngay: data.ct_ngay ?? '',
      bhs_ct_thang: data.ct_thang ?? '',
      bhs_ct_nam: data.ct_nam ?? '',
      bhs_ct_nguoilap: data.ct_nguoilap ?? '',
    };
    Object.entries(map).forEach(([id, val]) => {
      const el = document.getElementById(id);
      if (el) el.value = val;
    });
  }
}

let _saveLocalTimer = null;
function flushSaveLocal() {
  clearTimeout(_saveLocalTimer);
  try {
    const all = JSON.parse(localStorage.getItem('chinhly_v3') || '{}');
    all[currentMold] = collectPayload(currentMold);
    all._active = currentMold;
    localStorage.setItem('chinhly_v3', JSON.stringify(all));
  } catch (_) {}
}

function saveLocal(immediate = false) {
  if (immediate) {
    flushSaveLocal();
  } else {
    clearTimeout(_saveLocalTimer);
    _saveLocalTimer = setTimeout(flushSaveLocal, 950);
  }
  recordSnapshot(false);
  if (typeof gsOnLocalChange === 'function') gsOnLocalChange();
}

window.addEventListener('beforeunload', flushSaveLocal);

// Keep cursor alive when clicking toolbar Add / Delete / Move Row / Undo buttons
['btnAddRow', 'btnDelRow', 'btnMoveRowUp', 'btnMoveRowDown', 'btnUndo', 'btnAddGroup', 'btnGroupStyleMenu', 'btnAddSubGroup', 'btnSubGroupStyleMenu', 'btnPickDateFromSheet', 'btnBulkImportFromSheet'].forEach(id => {
  const b = document.getElementById(id);
  if (b) b.addEventListener('mousedown', (e) => e.preventDefault());
});

// ---- Move Entire Row (Buttons, Alt+Shift+Up/Down, and Drag & Drop) ----
function finalizeRowMove(tbody, movedTr, focusEl = null) {
  if (tbody.id === 'mlvbBody') renumberMlvbs();
  else if (tbody.id === 'mlhsBody') renumberMlhsSoHoSo();
  else if (tbody.id === 'hopBody') renumberHops();
  else if (tbody.id === 'bkBody') {
    if (movedTr.dataset.group === '1') renumberAllGroups();
    renumberBkDvbq();
  }
  if (movedTr.dataset.rowId && typeof gsState !== 'undefined') gsState.dirtyIds.add(movedTr.dataset.rowId);
  saveLocal(true);
  recordSnapshot(true);
  if (focusEl) {
    focusEl.focus();
    activeCursorEl = focusEl;
  }
}

function shiftActiveRow(delta) {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
  const sheet = document.getElementById(`sheet-${currentMold}`);
  const tr = activeCursorEl && sheet?.contains(activeCursorEl) ? activeCursorEl.closest('tbody tr') : null;
  if (!tr) return toast('Hãy bấm vào 1 ô trong hàng muốn di chuyển!');
  const tbody = tr.parentElement;
  const target = delta < 0 ? tr.previousElementSibling : tr.nextElementSibling;
  if (!target) return toast(delta < 0 ? 'Hàng này đã ở trên cùng!' : 'Hàng này đã ở dưới cùng!');

  const keepFocus = activeCursorEl;
  recordSnapshot(true);
  if (delta < 0) tbody.insertBefore(tr, target);
  else target.insertAdjacentElement('afterend', tr);
  finalizeRowMove(tbody, tr, keepFocus);
  const pos = [...tbody.children].indexOf(tr) + 1;
  toast(`Đã di chuyển hàng sang vị trí #${pos}`);
}

document.getElementById('btnMoveRowUp').onclick = () => shiftActiveRow(-1);
document.getElementById('btnMoveRowDown').onclick = () => shiftActiveRow(1);

document.addEventListener('keydown', (e) => {
  if (e.altKey && e.shiftKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
    if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) return;
    const sheet = document.getElementById(`sheet-${currentMold}`);
    if (!activeCursorEl || !sheet?.contains(activeCursorEl) || !activeCursorEl.closest('tbody tr')) return;
    e.preventDefault();
    shiftActiveRow(e.key === 'ArrowUp' ? -1 : 1);
  }
});

let _dragRowState = null;

document.addEventListener('dragstart', (e) => {
  const handle = e.target?.closest?.('.row-drag-handle');
  if (!handle) return;
  const tr = handle.closest('tbody tr');
  if (!tr || !tr.parentElement) return;
  _dragRowState = { tr, tbody: tr.parentElement };
  tr.classList.add('tr-dragging');
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', 'row'); } catch (_) {}
});

document.addEventListener('dragover', (e) => {
  if (!_dragRowState) return;
  const targetTr = e.target?.closest?.('tbody tr');
  if (!targetTr || targetTr.parentElement !== _dragRowState.tbody) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  _dragRowState.tbody.querySelectorAll('tr').forEach(r => r.classList.remove('tr-drop-top', 'tr-drop-bottom'));
  if (targetTr === _dragRowState.tr) return;
  const rect = targetTr.getBoundingClientRect();
  const isBottom = (e.clientY - rect.top) > (rect.height / 2);
  targetTr.classList.add(isBottom ? 'tr-drop-bottom' : 'tr-drop-top');
});

document.addEventListener('drop', (e) => {
  if (!_dragRowState) return;
  const targetTr = e.target?.closest?.('tbody tr');
  const { tr, tbody } = _dragRowState;
  tbody.querySelectorAll('tr').forEach(r => r.classList.remove('tr-dragging', 'tr-drop-top', 'tr-drop-bottom'));
  _dragRowState = null;
  if (!targetTr || targetTr.parentElement !== tbody || targetTr === tr) return;
  e.preventDefault();
  const rect = targetTr.getBoundingClientRect();
  const isBottom = (e.clientY - rect.top) > (rect.height / 2);
  recordSnapshot(true);
  if (isBottom) targetTr.insertAdjacentElement('afterend', tr);
  else tbody.insertBefore(tr, targetTr);
  finalizeRowMove(tbody, tr, null);
  const pos = [...tbody.children].indexOf(tr) + 1;
  toast(`Đã di chuyển hàng sang vị trí #${pos}`);
});

document.addEventListener('dragend', () => {
  if (!_dragRowState) return;
  _dragRowState.tbody.querySelectorAll('tr').forEach(r => r.classList.remove('tr-dragging', 'tr-drop-top', 'tr-drop-bottom'));
  _dragRowState = null;
});

document.getElementById('btnUndo').onclick = performUndo;

// ---- Smart Cursor-Aware Add Row (Header OR Table OR Dan Gay; does nothing if no cursor!) ----
document.getElementById('btnAddRow').onclick = () => {
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (!activeCursorEl || !sheet || !sheet.contains(activeCursorEl)) {
    return toast('Hãy đặt trỏ chuột vào 1 dòng tiêu đề hoặc 1 dòng trong bảng trước!');
  }

  // Case 1: Cursor is inside Header (.paper-titles) OR Cover block (.bia-top / .bia-mid) -> insert new line right below cursor
  const titlesCont = activeCursorEl.closest('.paper-titles, .bia-top, .bia-mid');
  if (titlesCont) {
    recordSnapshot(true);
    const curStyle = getElStyle(activeCursorEl);
    const isBia = titlesCont.classList.contains('bia-top') || titlesCont.classList.contains('bia-mid');
    const ta = document.createElement('textarea');
    ta.rows = 1;
    ta.className = isBia ? 'bia-input' : 'title-input';
    ta.placeholder = 'Nhập dòng mới...';
    activeCursorEl.insertAdjacentElement('afterend', ta);
    applyElStyle(ta, { ...curStyle, text: '' });
    bindTitleElement(ta);
    ta.focus();
    saveLocal();
    recordSnapshot(true);
    return;
  }

  // Case 2: Cursor is inside a Table row -> insert new row right below cursor's row
  const tr = activeCursorEl.closest('tbody tr');
  if (tr) {
    recordSnapshot(true);
    const tbody = tr.parentElement;
    if (tbody.id === 'mlvbBody') {
      addMlvbRow({}, null);
      const newTr = tbody.lastElementChild;
      tr.insertAdjacentElement('afterend', newTr);
      renumberMlvbs();
      newTr.querySelector('[data-k="so_ky_hieu"]')?.focus();
    } else if (tbody.id === 'mlhsBody') {
      addMlhsRow({}, false);
      const newTr = tbody.lastElementChild;
      tr.insertAdjacentElement('afterend', newTr);
      newTr.querySelector('[data-k="hop"]')?.focus();
    } else if (tbody.id === 'hopBody') {
      addHopRow({}, false);
      const newTr = tbody.lastElementChild;
      tr.insertAdjacentElement('afterend', newTr);
      renumberHops();
      newTr.querySelector('[data-k="noi_dung"]')?.focus();
    } else if (tbody.id === 'bkBody') {
      addBkRow({}, false);
      const newTr = tbody.lastElementChild;
      tr.insertAdjacentElement('afterend', newTr);
      newTr.querySelector('[data-k="ten_dvbq"]')?.focus();
    }
    saveLocal();
    recordSnapshot(true);
    return;
  }

  // Case 3b: Nhãn cặp hộp (nhanhop2) — clone exact card at cursor (values + styles) WITHOUT incrementing Cặp (hộp) số!
  if (currentMold === 'nhanhop2') {
    recordSnapshot(true);
    const grid = document.getElementById('nhanhop2Grid');
    const allCards = [...(grid?.querySelectorAll('.nh2-card') || [])];
    const refCard = (activeCursorEl && grid?.contains(activeCursorEl))
      ? activeCursorEl.closest('.nh2-card')
      : (allCards[allCards.length - 1] || null);
    const cloneData = {};
    const cloneStyles = {};
    if (refCard) {
      refCard.querySelectorAll('[data-k]').forEach(el => {
        const k = el.dataset.k;
        cloneData[k] = el.value;
        const st = getElStyle(el);
        if (st && Object.keys(st).length) cloneStyles[k] = st;
      });
      if (Object.keys(cloneStyles).length) cloneData._styles = cloneStyles;
    } else {
      cloneData.cap_so = '01';
    }
    const newCard = addNhanHop2Label(cloneData, { insertAfter: refCard });
    newCard?.querySelector('[data-k="noi_dung"]')?.focus();
    newCard?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    saveLocal(true);
    recordSnapshot(true);
    return;
  }

  // Case 3: Cursor is inside Dán gáy / Nhãn hộp cell -> insert new label right after it
  const dgCell = activeCursorEl.closest('.dangay-cell');
  if (dgCell) {
    recordSnapshot(true);
    const isNhanHop = currentMold === 'nhanhop';
    const grid = document.getElementById(isNhanHop ? 'nhanhopGrid' : 'dangayGrid');
    const nextNum = String(grid.children.length + 1).padStart(2, '0');
    if (isNhanHop) {
      addNhanHopLabel({
        l1: dgCell.querySelector('[data-k="l1"]')?.value || 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH',
        l2: dgCell.querySelector('[data-k="l2"]')?.value || 'Phông số: 24',
        l3: dgCell.querySelector('[data-k="l3"]')?.value || 'ĐVBQ: ...',
        l4: `Hộp số: ${nextNum}`,
      });
    } else {
      addDanGayLabel({
        l1: dgCell.querySelector('[data-k="l1"]')?.value || 'TÀI LIỆU LƯU TRỮ',
        l2: dgCell.querySelector('[data-k="l2"]')?.value || 'ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH',
        l3: dgCell.querySelector('[data-k="l3"]')?.value || 'NHIỆM KỲ 2020-2025',
        l4: '-----',
        l5: `HỘP SỐ ${nextNum}`,
      });
    }
    const newCell = grid.lastElementChild;
    dgCell.insertAdjacentElement('afterend', newCell);
    newCell.querySelector(isNhanHop ? '[data-k="l4"]' : '[data-k="l5"]')?.focus();
    saveLocal(true);
    recordSnapshot(true);
    return;
  }

  toast('Hãy đặt trỏ chuột vào 1 dòng tiêu đề hoặc 1 dòng trong bảng trước!');
};

// ---- Smart Cursor-Aware Delete Row (Header OR Table OR Dan Gay) ----
document.getElementById('btnDelRow').onclick = () => {
  const sheet = document.getElementById(`sheet-${currentMold}`);
  if (!activeCursorEl || !sheet || !sheet.contains(activeCursorEl)) {
    return toast('Hãy đặt trỏ chuột vào dòng muốn xóa!');
  }

  const titlesCont = activeCursorEl.closest('.paper-titles, .bia-top, .bia-mid');
  if (titlesCont) {
    const items = titlesCont.querySelectorAll('.title-input, .bia-input');
    if (items.length <= 1) return toast('Phải giữ ít nhất 1 dòng!');
    recordSnapshot(true);
    const nextFocus = activeCursorEl.previousElementSibling || activeCursorEl.nextElementSibling;
    activeCursorEl.remove();
    activeCursorEl = nextFocus;
    activeTitleEl = nextFocus;
    nextFocus?.focus();
    saveLocal();
    recordSnapshot(true);
    return;
  }

  const tr = activeCursorEl.closest('tbody tr');
  if (tr) {
    const tbody = tr.parentElement;
    recordSnapshot(true);
    if (tr.dataset.rowId && typeof gsState !== 'undefined') gsState.deletedIds.add(tr.dataset.rowId);
    const nextTr = tr.nextElementSibling || tr.previousElementSibling;
    tr.remove();
    if (tbody.id === 'mlvbBody') renumberMlvbs();
    else if (tbody.id === 'hopBody') renumberHops();
    const nextField = nextTr?.querySelector('.cell-area') || null;
    activeCursorEl = nextField;
    nextField?.focus();
    saveLocal();
    recordSnapshot(true);
    return;
  }

  const dgCell = activeCursorEl.closest('.dangay-cell, .nh2-card');
  if (dgCell) {
    recordSnapshot(true);
    const isNh2 = dgCell.classList.contains('nh2-card');
    let nextCell = null;
    if (isNh2) {
      const allCards = [...document.querySelectorAll('#nhanhop2Grid .nh2-card')];
      const idx = allCards.indexOf(dgCell);
      nextCell = allCards[idx + 1] || allCards[idx - 1] || null;
      dgCell.remove();
      syncNh2Pagination();
    } else {
      nextCell = dgCell.nextElementSibling || dgCell.previousElementSibling;
      dgCell.remove();
    }
    const nextField = nextCell?.querySelector('[data-k="l1"], [data-k="phong"]') || null;
    activeCursorEl = nextField;
    nextField?.focus();
    saveLocal();
    recordSnapshot(true);
    return;
  }
};

// ---- Word-Style Group Numbering Library (I., 1., 1), A., a), a., i., 1.1, None) ----
let groupNumStyle = 'roman_upper';
let groupSubPrefix = '1';

const STYLE_LABELS = {
  none: 'Mục (Không số)',
  roman_upper: 'Mục (I, II)',
  num_dot: 'Mục (1. 2.)',
  num_paren: 'Mục (1) 2))',
  alpha_upper: 'Mục (A. B.)',
  alpha_paren: 'Mục (a) b))',
  alpha_dot: 'Mục (a. b.)',
  roman_lower: 'Mục (i. ii.)',
  sub_dot: 'Mục (1.1, 1.2)',
};

function toRoman(n) {
  const vals = [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
  let res = '';
  for (const [v, s] of vals) { while (n >= v) { res += s; n -= v; } }
  return res || String(n);
}

function toAlpha(n) {
  let s = '';
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

let subGroupNumStyle = 'num_dot';
try {
  const savedSubSt = localStorage.getItem('chinhly_sub_group_style');
  if (savedSubSt) subGroupNumStyle = savedSubSt;
} catch (_) {}
const SUB_STYLE_LABELS = {
  none: '+ Mục con',
  roman_upper: '+ Mục con (I, II)',
  roman_lower: '+ Mục con (i, ii)',
  num_dot: '+ Mục con (1, 2)',
  num_paren: '+ Mục con (1), 2))',
  alpha_upper: '+ Mục con (A, B)',
  alpha_dot: '+ Mục con (a., b.)',
  alpha_paren: '+ Mục con (a), b))',
  sub_dot: '+ Mục con (1.1, 1.2)',
};
let _numPopupMode = 'major'; // 'major' | 'sub'

const _lblSubInit = document.getElementById('lblAddSubGroup');
if (_lblSubInit) _lblSubInit.textContent = SUB_STYLE_LABELS[subGroupNumStyle] || '+ Mục con (1, 2)';

function formatGroupPrefix(style, idx, parentMajorIdx = 0) {
  if (style === 'none') return '';
  if (style === 'roman_upper') return `${toRoman(idx)}. `;
  if (style === 'roman_lower') return `${toRoman(idx).toLowerCase()}. `;
  if (style === 'num_dot') return `${idx}. `;
  if (style === 'num_paren') return `${idx}) `;
  if (style === 'alpha_upper') return `${toAlpha(idx)}. `;
  if (style === 'alpha_dot') return `${toAlpha(idx).toLowerCase()}. `;
  if (style === 'alpha_paren') return `${toAlpha(idx).toLowerCase()}) `;
  if (style === 'sub_dot') {
    const pfx = parentMajorIdx > 0 ? String(parentMajorIdx) : (groupSubPrefix || '1');
    return `${pfx}.${idx} `;
  }
  return '';
}

function stripGroupPrefix(text) {
  return String(text || '').replace(/^\s*(?:[IVXLCDMivxlcdm]+\.|[A-Za-z][.)]|\d+\.\d+\.?|\d+[.)])\s*/, '');
}

function renumberAllGroups() {
  const rows = [...document.querySelectorAll('#bkBody tr.group-row')];
  let majorIdx = 0;
  let subIdx = 0;
  rows.forEach((tr) => {
    const ta = tr.querySelector('[data-k="ten_dvbq"]');
    if (!ta) return;
    const isSub = tr.classList.contains('sub-group') || Number(tr.dataset.groupLevel) === 2;
    const bodyText = stripGroupPrefix(ta.value);
    if (isSub) {
      subIdx++;
      ta.value = formatGroupPrefix(subGroupNumStyle, subIdx, majorIdx) + bodyText;
    } else {
      majorIdx++;
      subIdx = 0; // Reset sub-group numbering inside each major section!
      ta.value = formatGroupPrefix(groupNumStyle, majorIdx) + bodyText;
    }
    autoResize(ta);
  });
}

function openNumberingLibraryPopup(mode) {
  const popup = document.getElementById('numLibraryPopup');
  if (!popup) return;
  const wasOpenSame = !popup.classList.contains('hidden') && _numPopupMode === mode;
  if (wasOpenSame) {
    popup.classList.add('hidden');
    return;
  }
  _numPopupMode = mode;
  const activeStyle = mode === 'sub' ? subGroupNumStyle : groupNumStyle;
  const titleEl = document.getElementById('numPopupTitle');
  if (titleEl) {
    titleEl.textContent = mode === 'sub'
      ? 'Thư viện kiểu đánh số Mục con (Word)'
      : 'Thư viện kiểu đánh số Mục cha (Word)';
  }
  document.querySelectorAll('#numGrid .num-card').forEach(c => {
    c.classList.toggle('active', c.dataset.style === activeStyle);
  });
  popup.classList.remove('hidden');
}

document.getElementById('btnGroupStyleMenu').onclick = (e) => {
  e.stopPropagation();
  openNumberingLibraryPopup('major');
};

document.getElementById('btnSubGroupStyleMenu')?.addEventListener('click', (e) => {
  e.stopPropagation();
  openNumberingLibraryPopup('sub');
});

document.addEventListener('click', (e) => {
  if (!e.target.closest('#groupNumWrap')) {
    document.getElementById('numLibraryPopup')?.classList.add('hidden');
  }
});

document.querySelectorAll('#numGrid .num-card').forEach(card => {
  card.onclick = () => {
    recordSnapshot(true);
    const chosen = card.dataset.style;
    if (_numPopupMode === 'sub') {
      subGroupNumStyle = chosen;
      try { localStorage.setItem('chinhly_sub_group_style', subGroupNumStyle); } catch (_) {}
      const lblSub = document.getElementById('lblAddSubGroup');
      if (lblSub) lblSub.textContent = SUB_STYLE_LABELS[subGroupNumStyle] || '+ Mục con';
      renumberAllGroups();
      document.getElementById('numLibraryPopup').classList.add('hidden');
      saveLocal();
      recordSnapshot(true);
      toast(`Đã đổi kiểu đánh số Mục con: ${SUB_STYLE_LABELS[subGroupNumStyle] || chosen}`);
    } else {
      groupNumStyle = chosen;
      document.getElementById('lblAddGroup').textContent = STYLE_LABELS[groupNumStyle] || 'Mục';
      renumberAllGroups();
      document.getElementById('numLibraryPopup').classList.add('hidden');
      saveLocal();
      recordSnapshot(true);
      toast(`Đã đổi kiểu đánh số Mục cha: ${STYLE_LABELS[groupNumStyle]}`);
    }
    document.querySelectorAll('#numGrid .num-card').forEach(c => c.classList.toggle('active', c === card));
  };
});

document.getElementById('inpSubPrefix').oninput = (e) => {
  groupSubPrefix = e.target.value.trim() || '1';
  if (groupNumStyle === 'sub_dot' || subGroupNumStyle === 'sub_dot') {
    renumberAllGroups();
    saveLocal();
  }
};

function getActiveBangKeRow() {
  const sheet = document.getElementById('sheet-bangke');
  if (!sheet) return null;
  if (activeCursorEl && sheet.contains(activeCursorEl)) {
    return activeCursorEl.closest('#bkBody tr');
  }
  if (document.activeElement && sheet.contains(document.activeElement)) {
    return document.activeElement.closest('#bkBody tr');
  }
  return null;
}

document.getElementById('btnAddGroup').onclick = () => {
  recordSnapshot(true);
  // Capture the user's current row BEFORE addBkRow modifies focus/activeCursorEl!
  const curTr = getActiveBangKeRow();
  const tbody = document.getElementById('bkBody');
  const existingMajor = document.querySelectorAll('#bkBody tr.group-row:not(.sub-group)').length;
  const prefix = formatGroupPrefix(groupNumStyle, existingMajor + 1);
  addBkRow({ is_group: true, group_level: 1, ten_dvbq: prefix }, false);
  const newTr = tbody?.lastElementChild;
  if (curTr && newTr && curTr !== newTr) {
    curTr.insertAdjacentElement('afterend', newTr);
  }
  renumberAllGroups();
  const ta = newTr?.querySelector('[data-k="ten_dvbq"]');
  if (ta) {
    ta.focus();
    ta.setSelectionRange(ta.value.length, ta.value.length);
  }
  saveLocal();
  recordSnapshot(true);
};

document.getElementById('btnAddSubGroup')?.addEventListener('click', () => {
  recordSnapshot(true);
  // Capture the user's current row BEFORE addBkRow modifies focus/activeCursorEl!
  const curTr = getActiveBangKeRow();
  const tbody = document.getElementById('bkBody');
  addBkRow({ is_group: true, group_level: 2, ten_dvbq: formatGroupPrefix(subGroupNumStyle, 1) }, false);
  const newTr = tbody?.lastElementChild;
  if (curTr && newTr && curTr !== newTr) {
    curTr.insertAdjacentElement('afterend', newTr);
  }
  renumberAllGroups();
  const ta = newTr?.querySelector('[data-k="ten_dvbq"]');
  if (ta) {
    ta.focus();
    ta.setSelectionRange(ta.value.length, ta.value.length);
  }
  saveLocal();
  recordSnapshot(true);
});

// ---- Auto-fill Start & End Dates from any Google Sheets Tab ----
let _datePickTargetEl = null;

function formatMultiLineDates(raw, mold = currentMold) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const fmtOne = (part) => formatViAdminDateStr(normalizeDate(part));
  // Split by newline OR explicit range dash (" - ", " – ", " — ", "\u2011") between two date tokens
  const parts = s
    .split(/\s*(?:\n|[-–—\u2011])\s*/)
    .map(p => fmtOne(p.trim()))
    .filter(Boolean);
  if (parts.length === 2) {
    return mold === 'mlhs' ? `${parts[0]}-\n${parts[1]}` : `${parts[0]} - ${parts[1]}`;
  }
  return s
    .split('\n')
    .map(line => fmtOne(line))
    .join('\n');
}

function extractDatesFromCellText(raw) {
  const s = String(raw || '').trim();
  if (!s) return [];
  const found = [];
  const pad2 = (n) => String(n).padStart(2, '0');
  // Match dd/mm/yyyy or d/m/yyyy (with / . - \)
  const reDmy = /(\d{1,2})\s*[/.\-\\]\s*(\d{1,2})\s*[/.\-\\]\s*(\d{2,4})/g;
  let m;
  while ((m = reDmy.exec(s)) !== null) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    let y = parseInt(m[3], 10);
    if (y < 100) y += (y >= 50 ? 1900 : 2000);
    if (y >= 1900 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
      const ts = new Date(y, mo - 1, d).getTime();
      if (!isNaN(ts)) found.push({ ts, year: y, label: `${pad2(d)}/${formatViAdminMonth(mo)}/${y}` });
    }
  }
  // Fallback: yyyy-mm-dd
  if (!found.length) {
    const reYmd = /(\d{4})-(\d{1,2})-(\d{1,2})/g;
    while ((m = reYmd.exec(s)) !== null) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const d = parseInt(m[3], 10);
      if (y >= 1900 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        found.push({ ts: new Date(y, mo - 1, d).getTime(), year: y, label: `${pad2(d)}/${formatViAdminMonth(mo)}/${y}` });
      }
    }
  }
  return found;
}

function detectTermRange(minYear, maxYear) {
  if (!minYear || !maxYear) return '';
  const span = Math.max(1, Math.min(20, parseInt(appSettings.termYears, 10) || 5));
  let start, end;
  if (maxYear % span === 0 && minYear < maxYear) {
    start = maxYear - span;
    end = maxYear;
  } else {
    start = Math.floor(minYear / span) * span;
    end = start + span;
  }
  return `${start}–${end}`;
}

function formatArchivalTitle(raw) {
  return String(raw || '').normalize('NFC').replace(/\s+/g, ' ').trim();
}

function parseMlhsTitleParts(rawTitle, minYear, maxYear, minDateStr = '', maxDateStr = '') {
  let s = formatArchivalTitle(rawTitle);
  // Strip trailing placeholder dots/underscores/dashes
  s = s.replace(/[\s.…_–\-]+$/, '').trim();
  // Strip empty/placeholder time range like "TỪ THÁNG ... ĐẾN THÁNG ..." or "TỪ NGÀY ... ĐẾN NGÀY ..."
  s = s.replace(/\s*từ\s+(?:tháng|ngày)\s+[.…_\s]+(?:đến\s+(?:tháng|ngày)\s+[.…_\s]*)?$/i, '').trim();

  const letters = s.replace(/[^A-Za-zÀ-ỹ]/g, '');
  const upperCount = (letters.match(/[A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ]/g) || []).length;
  const isAllCaps = letters.length === 0 || (upperCount / letters.length) > 0.65;
  const tuNgayLbl = isAllCaps ? 'TỪ NGÀY' : 'từ ngày';
  const denNgayLbl = isAllCaps ? 'ĐẾN NGÀY' : 'đến ngày';
  const tuThangLbl = isAllCaps ? 'TỪ THÁNG' : 'từ tháng';
  const denThangLbl = isAllCaps ? 'ĐẾN THÁNG' : 'đến tháng';
  const thangLbl = isAllCaps ? 'THÁNG' : 'tháng';
  const ngayLbl = isAllCaps ? 'NGÀY' : 'ngày';
  const pad2 = (n) => String(parseInt(n, 10)).padStart(2, '0');
  const expand2 = (yy) => {
    const n = parseInt(yy, 10);
    return n >= 50 ? 1900 + n : 2000 + n;
  };
  const parseDMY = (ds) => {
    const m = String(ds || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) return null;
    const dd = parseInt(m[1], 10);
    const mm = parseInt(m[2], 10);
    if (dd < 1 || dd > 31 || mm < 1 || mm > 12) return null;
    return formatViAdminDateStr(`${dd}/${mm}/${m[3]}`);
  };

  // Keep non-breaking hyphen in 4-digit year ranges inside body
  s = s.replace(/\b(19\d{2}|20\d{2})\s*[-–—]\s*(19\d{2}|20\d{2})\b/g, '$1\u2011$2');

  let extractedFullDateRange = '';
  let extractedMonthRange = '';

  // Pattern B (first so full dd/mm/yyyy isn't partially matched by month-year):
  // Full date-to-date range (e.g. TỪ 14/05/2021 - 24/05/2021, TỪ NGÀY 01/01/2022 ĐẾN NGÀY 31/12/2022, TỪ NGÀY 20/11 - 20/11/2019)
  const patB = /(?<![A-Za-zÀ-ỹ])(?:từ\s+)?(?:ngày\s+)?(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?\s*(?:[-–—\u2011]|đ[ếé]n)\s*(?:ngày\s+)?(\d{1,2})\/(\d{1,2})\/(\d{4})/gi;
  s = s.replace(patB, (match, d1, m1, y1, d2, m2, y2) => {
    const n1 = parseInt(m1, 10);
    const n2 = parseInt(m2, 10);
    const day1 = parseInt(d1, 10);
    const day2 = parseInt(d2, 10);
    if (n1 < 1 || n1 > 12 || n2 < 1 || n2 > 12 || day1 < 1 || day1 > 31 || day2 < 1 || day2 > 31) return match;
    if (!extractedFullDateRange) {
      const f1 = formatViAdminDateStr(`${day1}/${n1}/${y1 || y2}`);
      const f2 = formatViAdminDateStr(`${day2}/${n2}/${y2}`);
      extractedFullDateRange = `${tuNgayLbl} ${f1} ${denNgayLbl} ${f2}`;
    }
    return ' ';
  });

  // Pattern A: Month-year range (e.g. TỪ THÁNG 10/2020 ĐẾN THÁNG 02/2023, ĐÉN typo, missing separator "TỪ THÁNG 01/2021 THÁNG 01/2025", T11/18-T12/18, TỪ THÁNG 10 NĂM 2020 ĐẾN THÁNG 02 NĂM 2023)
  const patA = /(?<![A-Za-zÀ-ỹ])(?:từ\s+)?(?:tháng\s+|t\s*)(\d{1,2})(?:\s*\/\s*|\s+năm\s+)(\d{4}|\d{2})(?![\d])(?:\s*(?:[-–—\u2011]|đ[ếé]n|[ \t]+(?=(?:tháng|t)\s*\d)))\s*(?:tháng\s+|t\s*)?(\d{1,2})(?:\s*\/\s*|\s+năm\s+)(\d{4}|\d{2})(?![\d])/gi;
  s = s.replace(patA, (match, m1, y1, m2, y2) => {
    const n1 = parseInt(m1, 10);
    const n2 = parseInt(m2, 10);
    if (n1 < 1 || n1 > 12 || n2 < 1 || n2 > 12) return match;
    const fy1 = y1.length === 2 ? expand2(y1) : parseInt(y1, 10);
    const fy2 = y2.length === 2 ? expand2(y2) : parseInt(y2, 10);
    if (!extractedMonthRange) {
      extractedMonthRange = `${tuThangLbl} ${formatViAdminMonth(n1)}/${fy1} ${denThangLbl} ${formatViAdminMonth(n2)}/${fy2}`;
    }
    return ' ';
  });

  // Pattern A2: Year-only range with TỪ NĂM (e.g. TỪ NĂM 2021 - 2024, TỪ NĂM 2020 ĐẾN NĂM 2024)
  s = s.replace(/(?<![A-Za-zÀ-ỹ])từ\s+năm\s+(19\d{2}|20\d{2})\s*(?:[-–—\u2011]|đ[ếé]n\s*(?:năm\s*)?)\s*(19\d{2}|20\d{2})/gi, ' ');

  // Pattern C: Trailing single month/year or T12/2019 or single NGÀY dd/mm/yyyy
  const patC = /(?<![A-Za-zÀ-ỹ])(?:từ\s+)?(?:tháng\s+|t\s*)(\d{1,2})(?:\s*\/\s*|\s+năm\s+)(\d{4}|\d{2})\s*$/gi;
  s = s.replace(patC, (match, m1, y1) => {
    const n1 = parseInt(m1, 10);
    if (n1 < 1 || n1 > 12) return match;
    const fy1 = y1.length === 2 ? expand2(y1) : parseInt(y1, 10);
    if (!extractedMonthRange) {
      extractedMonthRange = `${thangLbl} ${formatViAdminMonth(n1)}/${fy1}`;
    }
    return ' ';
  });

  const patSingleDate = /(?<![A-Za-zÀ-ỹ])(?:từ\s+)?ngày\s+(\d{1,2})\/(\d{1,2})\/(\d{4})\s*$/gi;
  s = s.replace(patSingleDate, (match, d1, m1, y1) => {
    const day1 = parseInt(d1, 10);
    const n1 = parseInt(m1, 10);
    if (day1 < 1 || day1 > 31 || n1 < 1 || n1 > 12) return match;
    if (!extractedFullDateRange) {
      extractedFullDateRange = `${ngayLbl} ${formatViAdminDateStr(`${day1}/${n1}/${y1}`)}`;
    }
    return ' ';
  });

  // Strip ALL NHIỆM KỲ / NK occurrences completely (termPart is ALWAYS '')
  const termPart = '';
  const patTerm = /(?<![A-Za-zÀ-ỹ])(?:nhiệm\s*kỳ|nk)\s*(?:\(\s*)?(?:(?:19\d{2}|20\d{2})\s*[-–—\u2011]\s*(?:19\d{2}|20\d{2})|\d{2}\s*[-–—\u2011]\s*\d{2})?(?:\s*\))?/gi;
  s = s.replace(patTerm, ' ');

  // Strip standalone parenthesized term tag at the end like "(2020-2025)" or "(2015-2020)" (5-year term tag only; keep historical ranges like "(1975-2020)")
  s = s.replace(/\(\s*(19\d{2}|20\d{2})\s*[-–—\u2011]\s*(19\d{2}|20\d{2})\s*\)\s*$/g, (match, y1, y2) => {
    const a = parseInt(y1, 10);
    const b = parseInt(y2, 10);
    return (b - a === 5 && a % 5 === 0) ? ' ' : match;
  });

  // Build exact day-level rangePart: ALWAYS prefer exact minDateStr..maxDateStr when provided
  let rangePart = '';
  const exactMin = parseDMY(minDateStr);
  const exactMax = parseDMY(maxDateStr);
  if (exactMin && exactMax) {
    rangePart = `${tuNgayLbl} ${exactMin} ${denNgayLbl} ${exactMax}`;
  } else if (extractedFullDateRange) {
    rangePart = extractedFullDateRange;
  } else if (extractedMonthRange) {
    rangePart = extractedMonthRange;
  }

  // Clean remaining body
  const body = s
    .replace(/\s+/g, ' ')
    .replace(/[\s,:;\-–—\u2011.…_]+$/, '')
    .trim();

  return { body, termPart, rangePart, isAllCaps };
}

function composeMlhsTitleLayout(parts, termFitsFn) {
  const { body, rangePart } = parts || {};
  if (!body) return rangePart || '';
  if (!rangePart) return body;
  return `${body}\n${rangePart}`;
}

let _mlhsWidthProbeEl = null;

function doesMlhsTermFitOnBodyLine(body, termPart, targetEl = null) {
  if (!body || !termPart) return false;
  if (typeof document === 'undefined' || typeof window === 'undefined' || !document.body) return false;
  const el = (targetEl && targetEl.clientWidth > 0)
    ? targetEl
    : document.querySelector('#sheet-mlhs tbody textarea[data-k="tieu_de"]');
  if (!el || el.clientWidth <= 0) return false;

  const cs = window.getComputedStyle(el);
  const padL = parseFloat(cs.paddingLeft) || 0;
  const padR = parseFloat(cs.paddingRight) || 0;
  const innerW = el.clientWidth - padL - padR;
  if (innerW <= 0) return false;

  if (!_mlhsWidthProbeEl) {
    _mlhsWidthProbeEl = document.createElement('div');
    _mlhsWidthProbeEl.style.cssText = 'position:fixed;visibility:hidden;pointer-events:none;top:-9999px;left:-9999px;white-space:pre-wrap;word-wrap:break-word;overflow-wrap:break-word;box-sizing:border-box;padding:0;border:0;margin:0;';
    document.body.appendChild(_mlhsWidthProbeEl);
  }
  const probe = _mlhsWidthProbeEl;
  probe.style.fontFamily = cs.fontFamily;
  probe.style.fontSize = cs.fontSize;
  probe.style.fontWeight = cs.fontWeight;
  probe.style.fontStyle = cs.fontStyle;
  probe.style.letterSpacing = cs.letterSpacing;
  probe.style.lineHeight = cs.lineHeight;
  probe.style.width = `${Math.max(120, innerW * 0.94)}px`;

  probe.textContent = body;
  const hBody = probe.getBoundingClientRect().height;
  probe.textContent = `${body} ${termPart}`;
  const hCombined = probe.getBoundingClientRect().height;
  return hCombined <= hBody + 2;
}

function buildMlhsTitleWithTerm(rawTitle, _minYear, _maxYear, _minDateStr = '', _maxDateStr = '', _targetEl = null) {
  // Keep verbatim title from Google Sheets (preserving NHIỆM KỲ / NK and original wording; no "từ ngày... đến ngày..." appended)
  return formatArchivalTitle(rawTitle);
}

function formatAllMlhsTitles() {
  if (currentMold !== 'mlhs') return;
  const tbody = document.getElementById('mlhsBody');
  if (!tbody) return;
  const trs = [...tbody.querySelectorAll('tr:not(.group-row)')];
  let total = 0;
  let updated = 0;
  recordSnapshot(true);
  trs.forEach(tr => {
    const titleEl = tr.querySelector('[data-k="tieu_de"]');
    if (!titleEl) return;
    const curVal = String(titleEl.value || '').trim();
    if (!curVal) return;
    total++;
    const dateEl = tr.querySelector('[data-k="thoi_gian"]');
    const dateVal = String(dateEl?.value || '').trim();
    if (dateEl && dateVal) {
      const fmtDate = formatMultiLineDates(dateVal, 'mlhs');
      if (fmtDate !== dateVal) {
        dateEl.value = fmtDate;
        autoResize(dateEl);
        updated++;
      }
    }
    const nextVal = protectVietnameseTextBreaks(formatArchivalTitle(curVal));
    if (nextVal && nextVal !== curVal) {
      titleEl.value = nextVal;
      autoResize(titleEl);
      updated++;
    }
  });
  if (total === 0) {
    return toast('Chưa có hồ sơ nào để chuẩn hóa tiêu đề!');
  }
  saveLocal(true);
  recordSnapshot(true);
  toast(`Đã chuẩn hóa tiêu đề ${updated}/${total} hồ sơ`);
}

document.getElementById('btnFormatMlhsTitles')?.addEventListener('click', formatAllMlhsTitles);

// ---- 3-Level MLHS Hierarchy Classifier & Sorter (Sort rows ONLY, no group headers) ----
function classifyMlhsTreeRank(titleText, retentionText = '') {
  const s = String(titleText || '')
    .normalize('NFC')
    .replace(/[\u00A0\u2060]/g, ' ')
    .replace(/\u2011/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  const ret = String(retentionText || '').normalize('NFC').toLowerCase();

  const isDocTypeHead = /^(?:nghị\s*quyết|nq|quyết\s*định|qđ|kết\s*luận|kl|quy\s*chế|qc|quy\s*định|qđịnh|hướng\s*dẫn|hd|thông\s*báo|tb|báo\s*cáo|bc|kế\s*hoạch|kh|chương\s*trình|ct|tờ\s*trình|ttr|công\s*văn|cv|biên\s*bản|bb)(?![A-Za-zÀ-ỹ])/.test(s);
  if (!isDocTypeHead && /^(?:tài\s*liệu\s*)?hội\s*nghị(?![A-Za-zÀ-ỹ])/.test(s)) {
    return [2, 0, 0];
  }
  if (!isDocTypeHead && (/(?:^|(?<![A-Za-zÀ-ỹ]))(?:tài\s*liệu\s*)?đại\s*hội(?![A-Za-zÀ-ỹ])/.test(s))) {
    return [1, 0, 0];
  }

  const isCanBoChung = /cán\s*bộ\s*chung|cán\s*bộ\s*\(\s*tổ\s*chức\s*\)|tổ\s*chức.*cán\s*bộ|cán\s*bộ.*tổ\s*chức/.test(s);
  const isCanBoCuThe = /cán\s*bộ\s*cụ\s*thể|cá\s*nhân|\(\s*nhóm\s*\)|(?<![A-Za-zÀ-ỹ])nhóm(?![A-Za-zÀ-ỹ])|k[ỉỷ]\s*luật|70\s*năm/.test(s) || /70\s*năm/.test(ret);
  const hasCanBo = /cán\s*bộ/.test(s);

  // Leading doc-type token wins
  if (/^(?:nghị\s*quyết|nq)(?![A-Za-zÀ-ỹ])/.test(s)) return [3, 1, 0];

  if (/^(?:quyết\s*định|qđ)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/ban\s*hành/.test(s) && /quy\s*chế|quy\s*định/.test(s)) return [3, 2, 1];
    if (/thành\s*lập|kiện\s*toàn|giải\s*thể|sáp\s*nhập|chia\s*tách/.test(s)) return [3, 2, 2];
    if (isCanBoChung) return [3, 2, 4];
    if (isCanBoCuThe || hasCanBo) return [3, 2, 5];
    if (/xây\s*dựng\s*đảng|đảng\s*viên|kết\s*nạp|phát\s*thẻ|huy\s*hiệu|xóa\s*tên|tổ\s*chức\s*cơ\s*sở/.test(s)) return [3, 2, 3];
    return [3, 2, 6];
  }

  if (/^(?:kết\s*luận|kl)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/cán\s*bộ|tiêu\s*chuẩn\s*chính\s*trị|nhận\s*xét|đánh\s*giá/.test(s) || /70\s*năm/.test(ret)) return [3, 3, 2];
    return [3, 3, 1];
  }

  if (/^(?:quy\s*chế|qc)(?![A-Za-zÀ-ỹ])/.test(s)) return [3, 4, 0];
  if (/^(?:quy\s*định|qđịnh)(?![A-Za-zÀ-ỹ])/.test(s)) return [3, 5, 0];
  if (/^(?:hướng\s*dẫn|hd)(?![A-Za-zÀ-ỹ])/.test(s)) return [3, 6, 0];

  if (/^(?:thông\s*báo|tb)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/cuộc\s*họp|hội\s*nghị|kết\s*luận.*họp/.test(s)) return [3, 7, 1];
    if (/kiểm\s*tra|giám\s*sát/.test(s)) return [3, 7, 2];
    if (isCanBoChung) return [3, 7, 3];
    if (isCanBoCuThe || hasCanBo) return [3, 7, 4];
    return [3, 7, 5];
  }

  if (/^(?:báo\s*cáo|bc)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/báo\s*cáo\s*năm|công\s*tác\s*năm|tình\s*hình\s*năm/.test(s)) return [3, 8, 1];
    if (/sơ\s*kết|tổng\s*kết/.test(s)) return [3, 8, 2];
    if (/kiểm\s*tra|giám\s*sát/.test(s)) return [3, 8, 3];
    if (isCanBoChung) return [3, 8, 4];
    if (isCanBoCuThe || hasCanBo) return [3, 8, 5];
    return [3, 8, 6];
  }

  if (/^(?:kế\s*hoạch|kh)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/sơ\s*kết|tổng\s*kết|triển\s*khai|thực\s*hiện/.test(s)) return [3, 9, 1];
    return [3, 9, 2];
  }

  if (/^(?:chương\s*trình|ct)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/nghị\s*quyết|thực\s*hiện/.test(s)) return [3, 10, 1];
    if (/kiểm\s*tra|giám\s*sát/.test(s)) return [3, 10, 2];
    return [3, 10, 3];
  }

  if (/^(?:tờ\s*trình|ttr)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (isCanBoChung) return [3, 11, 1];
    if (isCanBoCuThe || hasCanBo) return [3, 11, 2];
    return [3, 11, 3];
  }

  if (/^(?:công\s*văn|cv)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/sao\s*gửi/.test(s)) return [3, 12, 1];
    if (/cán\s*bộ|cá\s*nhân|\(\s*nhóm\s*\)|(?<![A-Za-zÀ-ỹ])nhóm(?![A-Za-zÀ-ỹ])/.test(s) || /70\s*năm/.test(ret)) return [3, 12, 2];
    return [3, 12, 4];
  }

  if (/^(?:biên\s*bản|bb)(?![A-Za-zÀ-ỹ])/.test(s)) {
    if (/\bbch\b|ban\s*chấp\s*hành/.test(s)) return [3, 13, 1];
    if (/\bbtv\b|ban\s*thường\s*vụ/.test(s)) return [3, 13, 2];
    if (/\bbtt\b|ban\s*thường\s*trực/.test(s)) return [3, 13, 3];
    if (/hội\s*nghị/.test(s)) return [3, 13, 4];
    return [3, 13, 5];
  }

  return [3, 14, 0];
}

function compareMlhsTreeRows(a, b) {
  const ra = a.rank;
  const rb = b.rank;
  for (let i = 0; i < 3; i++) {
    if (ra[i] !== rb[i]) return ra[i] - rb[i];
  }
  const ta = a.minTs || Number.MAX_SAFE_INTEGER;
  const tb = b.minTs || Number.MAX_SAFE_INTEGER;
  if (ta !== tb) return ta - tb;
  return String(a.title || '').localeCompare(String(b.title || ''), 'vi');
}

function sortMlhsByHierarchyTree() {
  if (currentMold !== 'mlhs') return;
  const tbody = document.getElementById('mlhsBody');
  if (!tbody) return;
  const allTrs = [...tbody.querySelectorAll('tr')];
  const nonEmpty = [];
  const trailingBlank = [];
  allTrs.forEach(tr => {
    const hasVal = [...tr.querySelectorAll('textarea, input')].some(el => String(el.value || '').trim() !== '');
    if (!hasVal) {
      trailingBlank.push(tr);
      return;
    }
    const title = String(tr.querySelector('[data-k="tieu_de"]')?.value || '').trim();
    const ret = String(tr.querySelector('[data-k="thoi_han"]')?.value || '').trim();
    const dateVal = String(tr.querySelector('[data-k="thoi_gian"]')?.value || '').trim();
    const dates = extractDatesFromCellText(dateVal);
    dates.sort((a, b) => a.ts - b.ts);
    const minTs = dates.length ? dates[0].ts : Number.MAX_SAFE_INTEGER;
    nonEmpty.push({ tr, title, rank: classifyMlhsTreeRank(title, ret), minTs });
  });
  if (nonEmpty.length < 2) {
    return toast('Cần ít nhất 2 hồ sơ có dữ liệu để sắp xếp theo cây!');
  }
  recordSnapshot(true);
  nonEmpty.sort(compareMlhsTreeRows);
  const frag = document.createDocumentFragment();
  nonEmpty.forEach(x => frag.appendChild(x.tr));
  trailingBlank.forEach(tr => frag.appendChild(tr));
  tbody.appendChild(frag);
  renumberMlhsSoHoSo();
  saveLocal(true);
  recordSnapshot(true);
  toast(`Đã sắp xếp ${nonEmpty.length} hồ sơ theo cây Mục lục HS`);
}

document.getElementById('btnSortMlhsTree')?.addEventListener('click', sortMlhsByHierarchyTree);

let _dsColorFilter = 'all';
let _dsPickBusy = false;
let _dsLoadTimerId = null;
let _dsLoadStartTs = 0;

function dsSetLoadingStep(stepNum, pct, titleText, isDone = false) {
  const fill = document.getElementById('dsProgressFill');
  if (fill) fill.style.width = `${pct}%`;
  const titleEl = document.getElementById('dsLoadTitle');
  if (titleEl && titleText) titleEl.textContent = titleText;
  document.querySelectorAll('#dsLoadSteps .ds-step').forEach(el => {
    const s = parseInt(el.dataset.step || '0', 10);
    el.classList.toggle('done', isDone || s < stepNum);
    el.classList.toggle('active', !isDone && s === stepNum);
  });
  const wrap = document.getElementById('dsSpinnerWrap');
  const core = document.getElementById('dsSpinnerCore');
  if (wrap) wrap.classList.toggle('done', isDone);
  if (core) {
    core.innerHTML = isDone
      ? '✓'
      : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>';
  }
}

let _dsBatchCancelled = false;

function dsShowLoading(tabName, showCancel = false) {
  const ov = document.getElementById('dateSheetLoadingOverlay');
  if (!ov) return;
  _dsBatchCancelled = false;
  const cancelWrap = document.getElementById('dsLoadCancelWrap');
  const cancelBtn = document.getElementById('btnDsCancelBatch');
  if (cancelWrap) cancelWrap.classList.toggle('hidden', !showCancel);
  if (cancelBtn) {
    cancelBtn.disabled = false;
    cancelBtn.textContent = 'Dừng';
  }
  const pill = document.getElementById('dsLoadTabName');
  if (pill) pill.textContent = tabName || 'Google Sheets';
  const hint = document.getElementById('dsLoadHint');
  if (hint) hint.textContent = 'Dữ liệu an toàn · Chỉ đọc';
  const timerEl = document.getElementById('dsLoadTimer');
  _dsLoadStartTs = Date.now();
  if (timerEl) timerEl.textContent = '⏱ 0.0s';
  clearInterval(_dsLoadTimerId);
  _dsLoadTimerId = setInterval(() => {
    const sec = ((Date.now() - _dsLoadStartTs) / 1000).toFixed(1);
    if (timerEl) timerEl.textContent = `⏱ ${sec}s`;
  }, 100);
  dsSetLoadingStep(1, 28, 'Đang kết nối & tải dữ liệu Tab...', false);
  ov.classList.remove('hidden');
}

function dsHideLoading() {
  clearInterval(_dsLoadTimerId);
  _dsLoadTimerId = null;
  document.getElementById('dsLoadCancelWrap')?.classList.add('hidden');
  document.getElementById('dateSheetLoadingOverlay')?.classList.add('hidden');
}

function dsHideFailedTabsBox() {
  document.getElementById('dsFailedTabsBox')?.classList.add('hidden');
}

function dsShowFailedTabsBox(failed, totalCount) {
  const box = document.getElementById('dsFailedTabsBox');
  const titleEl = document.getElementById('dsFailedTabsTitle');
  const listEl = document.getElementById('dsFailedTabsList');
  const retryBtn = document.getElementById('btnDsRetryFailed');
  if (!box || !listEl) return;
  if (!Array.isArray(failed) || !failed.length) {
    box.classList.add('hidden');
    return;
  }
  if (titleEl) {
    titleEl.textContent = `Không đọc được ${failed.length}/${totalCount} tab (các tab khác đã được lưu vào bảng):`;
  }
  if (retryBtn) {
    retryBtn.textContent = `Thử lại ${failed.length} tab bị lỗi`;
  }
  listEl.innerHTML = failed.map(f => {
    const nm = String(f?.tab?.name || f?.sheet_name || '');
    const err = String(f?.error || 'Lỗi không xác định');
    return `<div class="ds-failed-item"><span class="ds-failed-name">${esc(nm)}</span><span class="ds-failed-err">${esc(err)}</span></div>`;
  }).join('');
  box.classList.remove('hidden');
}

function renderDateSheetColorBar() {
  const bar = document.getElementById('dateSheetColorBar');
  if (!bar) return;
  const allSheets = gsState.sheets || [];
  const counts = new Map();
  let noColorCnt = 0;
  allSheets.forEach(s => {
    const hex = gsNormHex(s.tab_color);
    if (hex) counts.set(hex, (counts.get(hex) || 0) + 1);
    else noColorCnt++;
  });
  if (!counts.size) {
    bar.classList.add('hidden');
    bar.innerHTML = '';
    return;
  }
  bar.classList.remove('hidden');
  let html = `<button type="button" class="ds-color-pill${_dsColorFilter === 'all' ? ' active' : ''}" data-color="all">Tất cả (${allSheets.length})</button>`;
  [...counts.entries()].sort((a, b) => b[1] - a[1]).forEach(([hex, cnt]) => {
    html += `<button type="button" class="ds-color-pill${_dsColorFilter === hex ? ' active' : ''}" data-color="${hex}" title="Lọc Tab màu ${hex}"><span class="ds-c-dot" style="background:${hex}"></span>${cnt}</button>`;
  });
  if (noColorCnt > 0) {
    html += `<button type="button" class="ds-color-pill${_dsColorFilter === 'none' ? ' active' : ''}" data-color="none">Không màu (${noColorCnt})</button>`;
  }
  bar.innerHTML = html;
}

const _dsSelectedTabs = new Set();
let _dsLastFilteredSheets = [];

function extractTabTermAndYears(tabName) {
  const s = String(tabName || '').normalize('NFC').toUpperCase();
  const yearSet = new Set();
  let term = '';

  const expandTwoDigitYear = (yy) => {
    const n = parseInt(yy, 10);
    return n >= 90 ? 1900 + n : 2000 + n;
  };
  const addRange = (y1, y2) => {
    if (y1 >= 1990 && y2 <= 2035 && y2 >= y1 && (y2 - y1) <= 10) {
      for (let y = y1; y <= y2; y++) yearSet.add(y);
    }
  };
  const normalize5YrTerm = (y1, y2) => {
    if (y2 - y1 === 5 && y1 % 5 === 0) return `${y1}-${y2}`;
    return '';
  };

  // 1. Explicit [NK 20-25] or NK 20-25 / NK 2020-2025
  const nk4 = s.match(/\bNK\s*(19\d{2}|20\d{2})\s*[-–\u2011]\s*(19\d{2}|20\d{2})\b/);
  if (nk4) {
    const y1 = parseInt(nk4[1], 10);
    const y2 = parseInt(nk4[2], 10);
    term = `${y1}-${y2}`;
    addRange(y1, y2);
  } else {
    const nk2 = s.match(/\bNK\s*(\d{2})\s*[-–\u2011]\s*(\d{2})\b/);
    if (nk2) {
      const y1 = expandTwoDigitYear(nk2[1]);
      const y2 = expandTwoDigitYear(nk2[2]);
      term = `${y1}-${y2}`;
      addRange(y1, y2);
    }
  }

  // 2. Month/year ranges like T10/2022-T6/2024 or 10/2022 - 06/2024
  const myRangeRe = /\bT?\d{1,2}\s*[/_\-.]\s*(19\d{2}|20\d{2})\s*[-–\u2011]\s*T?\d{1,2}\s*[/_\-.]\s*(19\d{2}|20\d{2})\b/g;
  let m;
  while ((m = myRangeRe.exec(s)) !== null) {
    addRange(parseInt(m[1], 10), parseInt(m[2], 10));
  }

  // 3. Explicit 4-digit year ranges like 2020-2025, 2021-2024
  const y4RangeRe = /\b(19\d{2}|20\d{2})\s*[-–\u2011]\s*(19\d{2}|20\d{2})\b/g;
  while ((m = y4RangeRe.exec(s)) !== null) {
    const y1 = parseInt(m[1], 10);
    const y2 = parseInt(m[2], 10);
    addRange(y1, y2);
    if (!term) term = normalize5YrTerm(y1, y2);
  }

  // 4. Short 2-digit 5-year term hints like 20-25, 15-20, 10-15, 05-10, 00-05, 95-00
  if (!term) {
    const shortTermRe = /\b(95|00|05|10|15|20)\s*[-–\u2011]\s*(00|05|10|15|20|25)\b/;
    const sm = s.match(shortTermRe);
    if (sm) {
      const y1 = expandTwoDigitYear(sm[1]);
      const y2 = expandTwoDigitYear(sm[2]);
      const t5 = normalize5YrTerm(y1, y2);
      if (t5) {
        term = t5;
        addRange(y1, y2);
      }
    }
  }

  // 5. Individual 4-digit years anywhere (e.g. 2019, T10/2022)
  const singleYears = (s.match(/\b(199\d|20[0-3]\d)\b/g) || []).map(y => parseInt(y, 10));
  singleYears.forEach(y => yearSet.add(y));

  // 6. Infer 5-year term if still empty and we have non-boundary explicit years
  const years = [...yearSet].sort((a, b) => a - b);
  if (!term && years.length) {
    const nonBoundary = years.filter(y => y % 5 !== 0);
    const refYear = nonBoundary.length ? nonBoundary[0] : years[0];
    const start = Math.floor(refYear / 5) * 5;
    term = `${start}-${start + 5}`;
  }

  // Build concise year badge label (prefer specific non-term years if present, else range)
  let yearLabel = '';
  if (years.length === 1) {
    yearLabel = String(years[0]);
  } else if (years.length > 1) {
    const minY = years[0];
    const maxY = years[years.length - 1];
    if (`${minY}-${maxY}` !== term) {
      yearLabel = `${minY}–${maxY}`;
    }
  }

  return { term, years, yearLabel };
}

function normTabMatchKey(s) {
  return String(s || '')
    .normalize('NFC')
    .replace(/\u2011/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function getAlreadyImportedTabSet(mold = currentMold) {
  const tbodyId = mold === 'mlhs' ? 'mlhsBody' : (mold === 'bangke' ? 'bkBody' : '');
  const srcTabs = new Set();
  const titles = new Set();
  if (tbodyId) {
    const tbody = document.getElementById(tbodyId);
    const titleKey = mold === 'mlhs' ? 'tieu_de' : 'ten_dvbq';
    tbody?.querySelectorAll('tr:not(.group-row)').forEach(tr => {
      if (tr.dataset.srcTab) srcTabs.add(normTabMatchKey(tr.dataset.srcTab));
      const tv = String(tr.querySelector(`[data-k="${titleKey}"]`)?.value || '').trim();
      if (tv) {
        const nk = normTabMatchKey(tv);
        titles.add(nk);
        const stripped = nk.replace(/\s+nhiệm\s*kỳ\s*\d{4}\s*[-–]\s*\d{4}\s*$/i, '').trim();
        if (stripped && stripped.length >= 6) titles.add(stripped);
      }
    });
  }
  const isImported = (tabName) => {
    const nk = normTabMatchKey(tabName);
    if (!nk) return false;
    if (srcTabs.has(nk) || titles.has(nk)) return true;
    const noParen = nk.replace(/\s*\([^)]*\)\s*$/, '').trim();
    if (noParen && noParen.length >= 6 && titles.has(noParen)) return true;
    if (typeof gsTabSummaryCache !== 'undefined' && typeof gsSummaryCacheKey === 'function') {
      const cached = gsTabSummaryCache.get(gsSummaryCacheKey(tabName));
      if (cached && cached.sheet_title) {
        const ck = normTabMatchKey(cached.sheet_title);
        if (ck && titles.has(ck)) return true;
      }
    }
    return false;
  };
  return { srcTabs, titles, isImported };
}

function populateDateSheetFilterOptions() {
  const allSheets = gsState.sheets || [];
  const termSel = document.getElementById('dsFilterTerm');
  const catSel = document.getElementById('dsFilterCat');
  const yearSel = document.getElementById('dsFilterYear');
  const yearSet = new Set();
  const extraTerms = new Set();
  const catCounts = new Map();
  const baseTerms = new Set(['2020-2025', '2015-2020', '2010-2015', '2005-2010', '2000-2005', '1995-2000']);

  allSheets.forEach(s => {
    const nm = String(s.name || '').trim();
    if (!nm || nm.startsWith('_META') || nm.startsWith('__') || nm.toUpperCase() === 'KHUÔN MẪU') return;
    const info = extractTabTermAndYears(nm);
    info.years.forEach(y => yearSet.add(y));
    if (info.term && !baseTerms.has(info.term)) extraTerms.add(info.term);
    if (typeof reorgGetCategory === 'function') {
      const catName = reorgGetCategory(nm).name;
      catCounts.set(catName, (catCounts.get(catName) || 0) + 1);
    }
  });

  if (termSel) {
    const prev = termSel.value || 'all';
    const allTerms = [...baseTerms, ...[...extraTerms].sort().reverse()];
    termSel.innerHTML = `<option value="all">Tất cả nhiệm kỳ</option>` + allTerms.map(t => (
      `<option value="${esc(t)}">NK ${esc(t)}</option>`
    )).join('');
    termSel.value = [...termSel.options].some(o => o.value === prev) ? prev : 'all';
  }
  if (catSel) {
    const prev = catSel.value || 'all';
    const cats = typeof DEFAULT_REORG_CATEGORIES !== 'undefined' ? DEFAULT_REORG_CATEGORIES : [];
    catSel.innerHTML = `<option value="all">Tất cả chủ đề</option>` + cats.map(c => {
      const cnt = catCounts.get(c) || 0;
      return `<option value="${esc(c)}">${esc(c)}${cnt > 0 ? ` (${cnt})` : ''}</option>`;
    }).join('');
    catSel.value = [...catSel.options].some(o => o.value === prev) ? prev : 'all';
  }
  if (yearSel) {
    const prev = yearSel.value || 'all';
    const yearsDesc = [...yearSet].sort((a, b) => b - a);
    yearSel.innerHTML = `<option value="all">Tất cả năm</option>` + yearsDesc.map(y => (
      `<option value="${y}">Năm ${y}</option>`
    )).join('');
    yearSel.value = [...yearSel.options].some(o => o.value === prev) ? prev : 'all';
  }
}

function syncDsSelectionUI() {
  const cnt = _dsSelectedTabs.size;
  const badge = document.getElementById('dsSelectedCount');
  const btnImp = document.getElementById('btnDsImportSelected');
  if (badge) badge.textContent = `Đã chọn: ${cnt} tab`;
  if (btnImp) {
    btnImp.disabled = cnt === 0;
    btnImp.textContent = `📥 Lấy ${cnt} tab đã chọn`;
  }
}

function renderDateSheetPickerList() {
  const listEl = document.getElementById('dateSheetList');
  if (!listEl) return;
  const searchInp = document.getElementById('inpDateSheetSearch');
  const rawQ = (searchInp?.value || '').trim();
  const clearBtn = document.getElementById('btnDateSheetSearchClear');
  if (clearBtn) clearBtn.classList.toggle('hidden', !rawQ);

  const termVal = document.getElementById('dsFilterTerm')?.value || 'all';
  const catVal = document.getElementById('dsFilterCat')?.value || 'all';
  const yearVal = document.getElementById('dsFilterYear')?.value || 'all';
  const yearNum = yearVal !== 'all' ? parseInt(yearVal, 10) : 0;
  const hideImported = Boolean(document.getElementById('dsHideImported')?.checked);
  let tStart = 0, tEnd = 0;
  const tm = termVal.match(/^(\d{4})-(\d{4})$/);
  if (tm) { tStart = parseInt(tm[1], 10); tEnd = parseInt(tm[2], 10); }

  const importedTracker = getAlreadyImportedTabSet(currentMold);
  const qLower = rawQ.toLowerCase();
  const qNorm = gsNormSearch(rawQ);
  const allSheets = gsState.sheets || [];

  const filtered = allSheets.filter(s => {
    const name = String(s.name || '').trim();
    if (!name || name.startsWith('_META') || name.startsWith('__') || name.toUpperCase() === 'KHUÔN MẪU') return false;
    const hex = gsNormHex(s.tab_color);
    if (_dsColorFilter === 'none' && hex) return false;
    if (_dsColorFilter !== 'all' && _dsColorFilter !== 'none' && hex !== _dsColorFilter) return false;
    if (rawQ && !name.toLowerCase().includes(qLower) && !gsNormSearch(name).includes(qNorm)) return false;

    // Sync 1:1 with getBatchPrintFilteredTabs(): matchTabTermHint !== 'no' & reorgGetCategory === catVal
    if (tm) {
      const hint = matchTabTermHint(name, tStart, tEnd);
      if (hint === 'no') return false;
    }
    if (catVal !== 'all' && typeof reorgGetCategory === 'function') {
      if (reorgGetCategory(name).name !== catVal) return false;
    }
    if (yearNum) {
      const meta = extractTabTermAndYears(name);
      if (!meta.years.includes(yearNum)) return false;
    }
    if (hideImported && importedTracker.isImported(name)) return false;
    return true;
  });

  // Sort identically to getBatchPrintFilteredTabs() for 1:1 cross-checking
  if (typeof extractTabSortTs === 'function') {
    filtered.sort((a, b) => extractTabSortTs(a.name) - extractTabSortTs(b.name));
  }

  _dsLastFilteredSheets = filtered;

  const badge = document.getElementById('dateSheetCountBadge');
  if (badge) {
    badge.textContent = (filtered.length === allSheets.length)
      ? `${allSheets.length} Tab`
      : `${filtered.length} / ${allSheets.length} Tab`;
  }

  syncDsSelectionUI();

  if (!filtered.length) {
    listEl.innerHTML = `<div class="gs-tab-empty">Không tìm thấy Tab nào khớp bộ lọc${rawQ ? ` "${esc(rawQ)}"` : ''}</div>`;
    return;
  }

  listEl.innerHTML = filtered.map(s => {
    const name = String(s.name || '');
    const hex = gsNormHex(s.tab_color);
    const borderStyle = hex ? `border-left-color:${hex}` : '';
    const dotHtml = hex
      ? `<span class="gs-color-dot" style="background:${hex}"></span>`
      : `<span class="gs-color-dot none"></span>`;
    const meta = extractTabTermAndYears(name);
    const catName = typeof reorgGetCategory === 'function' ? reorgGetCategory(name).name : '';
    const imported = importedTracker.isImported(name);
    const checked = _dsSelectedTabs.has(name);
    const badges = [];
    if (catName) badges.push(`<span class="ds-badge-cat">${esc(catName)}</span>`);
    if (meta.term) badges.push(`<span class="ds-badge-term">NK ${esc(meta.term)}</span>`);
    if (meta.yearLabel) badges.push(`<span class="ds-badge-year">${esc(meta.yearLabel)}</span>`);
    if (imported) badges.push(`<span class="ds-badge-imported">✓ Đã lấy</span>`);
    const badgesHtml = badges.length ? `<div class="ds-tab-badges">${badges.join('')}</div>` : '';
    const cardCls = `ds-tab-card${checked ? ' is-selected' : ''}${imported ? ' ds-tab-imported' : ''}`;

    return `<div class="${cardCls}" data-tab="${esc(name)}" style="${borderStyle}">
      <div class="ds-tab-left">
        <input type="checkbox" class="ds-tab-chk" ${checked ? 'checked' : ''} aria-label="Chọn tab ${esc(name)}" />
        ${dotHtml}
        <div class="ds-tab-body">
          <span class="ds-tab-name">${esc(name)}</span>
          ${badgesHtml}
        </div>
      </div>
      <div class="ds-tab-right">
        <button type="button" class="ds-tab-pick-pill" data-pick="1" title="Điền ngay Tab này vào dòng đang chọn">Lấy →</button>
      </div>
    </div>`;
  }).join('');
}

function extractLastPageFromCell(rawPg) {
  const s = String(rawPg ?? '').trim();
  if (!s) return '';
  if (s.includes('/')) {
    const afterSlash = s.slice(s.lastIndexOf('/') + 1).trim();
    const afterNums = afterSlash.match(/\d+/g);
    if (afterNums && afterNums.length) return String(parseInt(afterNums[afterNums.length - 1], 10));
  }
  const nums = s.match(/\d+/g);
  return (nums && nums.length) ? String(parseInt(nums[nums.length - 1], 10)) : '';
}

function extractSheetPageAndDocMetrics(rows) {
  const dataRows = (Array.isArray(rows) ? rows : []).filter(r => {
    if (!r || r.is_group) return false;
    if (typeof bpIsColIdxRow === 'function' && bpIsColIdxRow(r)) return false;
    return Object.entries(r).some(([k, v]) => !k.startsWith('_') && String(v ?? '').trim() !== '');
  });
  let lastPage = '';
  for (let i = dataRows.length - 1; i >= 0; i--) {
    const r = dataRows[i];
    const pg = extractLastPageFromCell(r.so_trang ?? r.trang_so ?? r.so_to ?? '');
    if (pg) { lastPage = pg; break; }
  }
  let lastStt = '';
  for (let i = dataRows.length - 1; i >= 0; i--) {
    const rawStt = String(dataRows[i].stt ?? '').trim();
    if (!rawStt) continue;
    const m = rawStt.match(/\d+/g);
    if (m && m.length) {
      lastStt = String(parseInt(m[m.length - 1], 10));
      break;
    }
  }
  if (!lastStt && dataRows.length > 0) {
    lastStt = String(dataRows.length);
  }
  return { dataRows, lastPage, lastStt };
}

function detectMlhsRetentionPeriod(title, tabName = '') {
  const rawTitle = String(title || '').normalize('NFC').toLowerCase();
  const txt = `${title || ''} ${tabName || ''}`.normalize('NFC').toLowerCase();

  // 1. 05 năm ĐG — 7.7 Thông báo tạm thời (lịch trực, giới thiệu chữ ký...)
  if (/thông\s*báo\s*tạm\s*thời|lịch\s*trực|chữ\s*ký|giới\s*thiệu\s*chữ\s*ký|mẫu\s*chữ\s*ký/.test(txt)) {
    return '05 năm ĐG';
  }

  // 2. 10 năm ĐG — 8.7 Báo cáo & 10.4 Chương trình công tác tháng, quý, 6 tháng, 9 tháng
  const isBcOrCtr = /(?:^|[\s\W])(báo\s*cáo|bc|chương\s*trình|ctr)(?:$|[\s\W])/.test(txt);
  const isSoTongKet = /sơ\s*kết|tổng\s*kết/.test(rawTitle);
  if (isBcOrCtr && !isSoTongKet && /tháng\s*,\s*quý|6\s*tháng|9\s*tháng|công\s*tác\s*tháng|nhiệm\s*vụ\s*tháng|nv\s*tháng|quý\s*,\s*6\s*tháng/.test(txt)) {
    return '10 năm ĐG';
  }

  // 3. 70 năm ĐG — 12.1 Công văn sao gửi
  const isCv = /(?:^|[\s\W])(công\s*văn|cv)(?:$|[\s\W])/.test(txt);
  if (isCv && /sao\s*gửi/.test(txt)) {
    return '70 năm ĐG';
  }

  // 4. 70 năm ĐG — Công tác cán bộ cụ thể / (cá nhân) (2.5 QĐ, 7.5 TB, 8.5 BC, 11.2 TTr, 12.3 CV)
  //    Không áp dụng cho "cán bộ chung" / "(nhóm)" và không áp dụng cho Kết luận (3.1–3.6 Vĩnh viễn)
  const isKetLuan = /^\s*(kết\s*luận|kl)\b/.test(rawTitle);
  const isCanBoCuThe = /cán\s*bộ\s*(?:\(\s*)?(?:cụ\s*thể|cá\s*nhân)(?:\s*\))?|ctcb\s*\(\s*(?:cụ\s*thể|cá\s*nhân)\s*\)|\(\s*cá\s*nhân\s*\)|\(\s*cụ\s*thể\s*\)/.test(txt);
  const isCanBoChung = /cán\s*bộ\s*(?:\(\s*)?(?:chung|nhóm)(?:\s*\))?|\(\s*nhóm\s*\)/.test(txt);
  if (!isKetLuan && isCanBoCuThe && !isCanBoChung) {
    return '70 năm ĐG';
  }

  // 5. Mặc định: Vĩnh viễn
  return 'Vĩnh viễn';
}

function extractMeetingTitleDateRange(rawTitle, tabName = '') {
  const titleStr = String(rawTitle || '').normalize('NFC');
  const combo = `${titleStr} ${tabName || ''}`.normalize('NFC').toLowerCase();
  // Chỉ áp dụng cho nhóm Hội nghị / Họp / Đại hội
  if (!/(?:^|[\s\W])(hội\s*nghị|họp|đại\s*hội)(?:$|[\s\W])/.test(combo)) return null;
  const src = titleStr.trim() ? titleStr : String(tabName || '').normalize('NFC');
  const dates = [];
  const re = /\b(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{4})\b/g;
  let m;
  while ((m = re.exec(src)) !== null) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    const y = parseInt(m[3], 10);
    if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12 && y >= 1950 && y <= 2100) {
      dates.push({ ts: new Date(y, mo - 1, d).getTime(), label: formatViAdminDateStr(`${d}/${mo}/${y}`) });
    }
  }
  if (!dates.length) return null;
  dates.sort((a, b) => a.ts - b.ts);
  return {
    startLabel: dates[0].label,
    endLabel: dates[dates.length - 1].label,
  };
}

function formatArchivalDateRange(rawTitle, tabName, minDateLabel, maxDateLabel, mold = currentMold) {
  const sep = mold === 'mlhs' ? '-\n' : ' -\n';
  const meetingOverride = extractMeetingTitleDateRange(rawTitle, tabName);
  if (meetingOverride) {
    return `${meetingOverride.startLabel}${sep}${meetingOverride.endLabel}`;
  }
  const s = formatViAdminDateStr(minDateLabel || maxDateLabel);
  const e = formatViAdminDateStr(maxDateLabel || minDateLabel);
  if (!s) return '';
  return (s === e) ? s : `${s}${sep}${e}`;
}

function gsParseSummaryYear(dateStr, tsVal) {
  const m = String(dateStr || '').match(/(\d{4})\s*$/);
  if (m) return parseInt(m[1], 10);
  if (Number.isFinite(Number(tsVal)) && Number(tsVal) > 0) {
    return new Date(Number(tsVal)).getFullYear();
  }
  return 0;
}

function updateDateSheetApiTipUI() {
  const tipEl = document.getElementById('dateSheetApiTip');
  if (!tipEl) return;
  tipEl.classList.remove('tip-danger', 'tip-warn', 'tip-ok');
  if (_gasSupportsSummaryApi === false) {
    tipEl.classList.add('tip-danger');
    tipEl.innerHTML = 'Apps Script hiện tại là bản cũ (&lt; v3.13) nên đọc rất chậm (~30–55s/tab). Hãy vào mục <b>Sheets → Hướng dẫn</b>, copy mã <b>v3.14</b> mới, dán đè và triển khai <b>Phiên bản mới</b>.';
    tipEl.classList.remove('hidden');
  } else if (_gasLastUsedSheetsApi === false) {
    tipEl.classList.add('tip-warn');
    tipEl.innerHTML = `Apps Script đã là <b>v${esc(_gasVersion || '3.13+')}</b> nhưng <b>CHƯA bật dịch vụ Google Sheets API</b>. Trong Apps Script, bấm dấu <b>+</b> cạnh <b>Dịch vụ (Services)</b> → thêm <b>Google Sheets API</b> → Lưu &amp; triển khai <b>Phiên bản mới</b>.`;
    tipEl.classList.remove('hidden');
  } else if (_gasLastUsedSheetsApi === true) {
    tipEl.classList.add('tip-ok');
    tipEl.innerHTML = `Đang dùng <b>Google Sheets API</b> tốc độ cao (<b>v${esc(_gasVersion || '3.13+')}</b>) — đọc gộp ~25 tab/lần.`;
    tipEl.classList.remove('hidden');
  } else {
    tipEl.classList.add('hidden');
  }
}

async function applyDatesFromSheet(tabName) {
  if (_dsPickBusy) return;
  _dsPickBusy = true;
  const statusEl = document.getElementById('dateSheetStatus');
  if (statusEl) {
    statusEl.classList.remove('err');
    statusEl.innerHTML = `Đang đọc tóm tắt từ Tab <b>${esc(tabName)}</b>...`;
  }
  dsShowLoading(tabName);
  try {
    const summary = await gsFetchTabSummary(tabName, gsGetSheetId(tabName));
    updateDateSheetApiTipUI();
    dsSetLoadingStep(2, 72, 'Đang xử lý mốc ngày & thông số hồ sơ...', false);

    const minLabel = String(summary.min_date || '').trim();
    const maxLabel = String(summary.max_date || '').trim();
    const dateCount = Number(summary.date_count || 0);
    if (!minLabel && !maxLabel) {
      dsHideLoading();
      if (statusEl) {
        statusEl.classList.add('err');
        statusEl.innerHTML = `⚠️ Tab <b>${esc(tabName)}</b> không có ngày tháng hợp lệ nào!`;
      }
      return toast(`Tab "${tabName}" không tìm thấy ngày tháng hợp lệ!`);
    }
    let rawSheetTitle = String(summary.sheet_title || '').trim();
    if (!rawSheetTitle || /^\d+$/.test(rawSheetTitle) || rawSheetTitle.length < 4) {
      rawSheetTitle = String(tabName || '').replace(/\s*\([^)]*\)\s*$/, '').trim();
    }

    const startLabel = formatViAdminDateStr(minLabel || maxLabel);
    const endLabel = formatViAdminDateStr(maxLabel || minLabel);
    const formattedDate = formatArchivalDateRange(rawSheetTitle, tabName, minLabel, maxLabel, currentMold);
    const minYear = gsParseSummaryYear(startLabel, summary.min_ts);
    const maxYear = gsParseSummaryYear(endLabel, summary.max_ts) || minYear;

    const lastPage = String(summary.last_page || '').trim();
    const docCountNum = Number(summary.doc_count || 0);
    const lastStt = docCountNum > 0 ? String(docCountNum) : String(summary.last_stt || '').trim();

    dsSetLoadingStep(3, 100, `Hoàn tất! (${startLabel} → ${endLabel}${summary.cached ? ' · Cache 0ms' : ''})`, true);
    const hint = document.getElementById('dsLoadHint');
    if (hint) hint.textContent = summary.cached ? '⚡ Từ bộ nhớ đệm · Đã điền vào bảng' : '✓ Đã điền vào bảng';

    let filledTitle = '';
    if (_datePickTargetEl) {
      recordSnapshot(true);
      _datePickTargetEl.value = formattedDate;
      autoResize(_datePickTargetEl);

      // On Mục lục HS: auto-fill Hộp/Cặp số (so_hop), Số ĐVBQ (so_hoso), Tiêu đề, Số trang, Số tài liệu, Thời hạn bảo quản
      const sheetSoHop = String(summary.so_hop || '').trim();
      const sheetSoDvbq = String(summary.so_dvbq || '').trim();
      if (currentMold === 'mlhs') {
        const tr = _datePickTargetEl.closest('tr');
        if (tr) tr.dataset.srcTab = tabName;
        const hopEl = tr?.querySelector('[data-k="hop"]');
        if (hopEl && sheetSoHop) {
          hopEl.value = padTwoDigit(sheetSoHop);
          autoResize(hopEl);
        }
        const hsEl = tr?.querySelector('[data-k="so_hoso"]');
        if (hsEl && sheetSoDvbq) {
          hsEl.value = padTwoDigit(sheetSoDvbq);
          autoResize(hsEl);
          if (tr) tr.dataset.hasSheetDvbq = '1';
        }
        const titleEl = tr?.querySelector('[data-k="tieu_de"]');
        if (titleEl && rawSheetTitle) {
          filledTitle = buildMlhsTitleWithTerm(rawSheetTitle, minYear, maxYear, startLabel, endLabel, titleEl);
          titleEl.value = filledTitle;
          autoResize(titleEl);
        }
        const trangEl = tr?.querySelector('[data-k="so_trang"]');
        if (trangEl && lastPage) {
          trangEl.value = padTwoDigit(lastPage);
          autoResize(trangEl);
        }
        const tlEl = tr?.querySelector('[data-k="so_tailieu"]');
        if (tlEl && lastStt) {
          tlEl.value = padTwoDigit(lastStt);
          autoResize(tlEl);
        }
        const thEl = tr?.querySelector('[data-k="thoi_han"]');
        if (thEl && !String(thEl.value || '').trim()) {
          thEl.value = detectMlhsRetentionPeriod(rawSheetTitle, tabName);
          autoResize(thEl);
        }
        renumberMlhsSoHoSo(true);
      } else if (currentMold === 'bangke') {
        const tr = _datePickTargetEl.closest('tr');
        if (tr) tr.dataset.srcTab = tabName;
        const toEl = tr?.querySelector('[data-k="so_to"]');
        if (toEl && !String(toEl.value || '').trim() && lastPage) {
          toEl.value = padTwoDigit(lastPage);
          autoResize(toEl);
        }
        const tlEl = tr?.querySelector('[data-k="so_tai_lieu"]');
        if (tlEl && !String(tlEl.value || '').trim() && lastStt) {
          tlEl.value = padTwoDigit(lastStt);
          autoResize(tlEl);
        }
      }

      if (typeof updateSheetStats === 'function') updateSheetStats(currentMold);
      saveLocal(true);
      recordSnapshot(true);
    }

    await new Promise(r => setTimeout(r, summary.cached ? 160 : 320));
    dsHideLoading();
    closeModal('modalPickSheetDate');
    if (_datePickTargetEl) {
      _datePickTargetEl.focus();
      const extraMeta = (currentMold === 'mlhs' && (lastPage || lastStt))
        ? ` · ${lastPage ? padTwoDigit(lastPage) + ' trang' : ''}${lastPage && lastStt ? ', ' : ''}${lastStt ? padTwoDigit(lastStt) + ' tài liệu' : ''}`
        : '';
      toast(
        filledTitle
          ? `Đã điền: "${filledTitle}" · Ngày ${startLabel} - ${endLabel}${extraMeta}!`
          : `Đã điền ngày từ "${tabName}": ${startLabel} - ${endLabel}${dateCount ? ` (${dateCount} mốc ngày)` : ''}${extraMeta}!`
      );
    }
  } catch (err) {
    dsHideLoading();
    if (statusEl) {
      statusEl.classList.add('err');
      statusEl.innerHTML = `⚠️ Lỗi đọc Tab: ${esc(err.message || err)}`;
    }
    toast('Lỗi lấy ngày từ Sheet: ' + (err.message || err));
  } finally {
    _dsPickBusy = false;
  }
}

function detectBangkeTermFromTitle() {
  const titleText = [...document.querySelectorAll('#sheet-bangke .paper-titles textarea')]
    .map(el => String(el.value || '').trim())
    .join(' ');
  const m = titleText.match(/\b(20\d{2})\s*[-–\u2011]\s*(20\d{2})\b/);
  if (m) {
    const start = parseInt(m[1], 10);
    const end = parseInt(m[2], 10);
    if (end > start) return { start, end, label: `${start}-${end}` };
  }
  return null;
}

const OFFICIAL_TERM_BOUNDS = {
  '1995-2000': { start: new Date(1990, 0, 1).getTime(),  end: new Date(2000, 6, 18, 23, 59, 59).getTime() }, // trước 19/07/2000
  '2000-2005': { start: new Date(2000, 6, 19).getTime(), end: new Date(2005, 9, 18, 23, 59, 59).getTime() }, // 19/07/2000 - 18/10/2005
  '2005-2010': { start: new Date(2005, 9, 19).getTime(), end: new Date(2010, 7, 20, 23, 59, 59).getTime() }, // 19/10/2005 - 20/08/2010
  '2010-2015': { start: new Date(2010, 7, 21).getTime(), end: new Date(2015, 7, 5, 23, 59, 59).getTime() },  // 21/08/2010 - 05/08/2015
  '2015-2020': { start: new Date(2015, 7, 6).getTime(),  end: new Date(2020, 7, 3, 23, 59, 59).getTime() },  // 06/08/2015 - 03/08/2020
  '2020-2025': { start: new Date(2020, 7, 4).getTime(),  end: new Date(2025, 11, 31, 23, 59, 59).getTime() }, // từ 04/08/2020 đến 2025
  '2025-2030': { start: new Date(2026, 0, 1).getTime(),  end: new Date(2030, 11, 31, 23, 59, 59).getTime() },
};

function classifyExactTermByTimestamp(ts) {
  if (!Number.isFinite(ts) || ts <= 0) return '';
  for (const [k, b] of Object.entries(OFFICIAL_TERM_BOUNDS)) {
    if (ts >= b.start && ts <= b.end) return k;
  }
  return '';
}

function extractTabExplicitDatesTs(tabName) {
  const s = String(tabName || '').normalize('NFC').toUpperCase();
  const pts = [];
  const expandY = (yStr) => {
    const n = parseInt(yStr, 10);
    if (yStr.length === 4) return n;
    return n >= 90 ? 1900 + n : 2000 + n;
  };
  let m;
  // 1. Full dates: dd/mm/yyyy, dd/mm/yy, dd-mm-yyyy
  const dmyRe = /\b(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*((?:19|20)\d{2}|\d{2})\b/g;
  while ((m = dmyRe.exec(s)) !== null) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    const y = expandY(m[3]);
    if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12 && y >= 1990 && y <= 2035) {
      pts.push(new Date(y, mo - 1, d, 12, 0, 0).getTime());
    }
  }
  // 2. Vietnamese prose full dates: "NGÀY 21 THÁNG 4/2010" or "25 THÁNG 01 NĂM 2010"
  const viDmyRe = /(\d{1,2})\s+THÁNG\s+(\d{1,2})(?:\s+NĂM\s+|\s*[/.\-]\s*)((?:19|20)\d{2})\b/g;
  while ((m = viDmyRe.exec(s)) !== null) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    const y = parseInt(m[3], 10);
    if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12 && y >= 1990 && y <= 2035) {
      pts.push(new Date(y, mo - 1, d, 12, 0, 0).getTime());
    }
  }
  // 3. Month/year: T08/2020, T8/20, 08/2020, THÁNG 8/2020, THÁNG 8 NĂM 2020 (excluding dd/mm/yyyy already captured)
  const masked = s.replace(dmyRe, ' ').replace(viDmyRe, ' ');
  const myRe = /(?:THÁNG\s+|T\s*|\b)(\d{1,2})(?:\s+NĂM\s+|\s*[/._]\s*)((?:19|20)\d{2}|\d{2})\b/g;
  while ((m = myRe.exec(masked)) !== null) {
    const mo = parseInt(m[1], 10);
    const y = expandY(m[2]);
    if (mo >= 1 && mo <= 12 && y >= 1990 && y <= 2035) {
      // Mid-month (day 15) cleanly places T7/2020 in 2015-2020 and T8/2020 in 2020-2025
      pts.push(new Date(y, mo - 1, 15, 12, 0, 0).getTime());
    }
  }
  return pts;
}

function matchTabTermHint(tabName, targetStart, targetEnd) {
  const s = String(tabName || '').normalize('NFC').toUpperCase();
  if (!s || s === 'KHUÔN MẪU' || s.startsWith('_META') || s.startsWith('__')) return 'no';
  const targetKey = `${targetStart}-${targetEnd}`;

  // 1. Trọn bộ Đại hội (luôn thuộc đúng nhiệm kỳ của khóa Đại hội đó)
  if (/^\s*(?:[1-9]|1[0-8])\s*\.\s*(?:VĂN BẢN|QUYẾT ĐỊNH|TÀI LIỆU|BCTT|BCCT|NHÂN SỰ|DỰ THẢO|TL KỲ HỌP|QĐ TRIỆU TẬP|ĐỀ ÁN|NGHỊ QUYẾT|PHỤC VỤ|TL LƯU)/.test(s)
      || /\b(?:ĐẠI HỘI|ĐH|KHÓA|KHOÁ|LẦN THỨ)\s*V\b/.test(s)) {
    return targetKey === '2020-2025' ? 'yes' : 'no';
  }
  if (/\b(?:ĐẠI HỘI|ĐH|KHÓA|KHOÁ|LẦN THỨ)\s*IV\b/.test(s) || /^ĐẠI HỘI IV/.test(s)) {
    return targetKey === '2015-2020' ? 'yes' : 'no';
  }
  if (/\b(?:ĐẠI HỘI|ĐH|KHÓA|KHOÁ|LẦN THỨ)\s*III\b/.test(s) || /^ĐẠI HỘI III/.test(s)) {
    return targetKey === '2010-2015' ? 'yes' : 'no';
  }
  if (/\b(?:ĐẠI HỘI|ĐH|KHÓA|KHOÁ|LẦN THỨ)\s*II\b/.test(s) || /^ĐẠI HỘI II/.test(s) || /^ĐẠI HÔI II/.test(s)) {
    return targetKey === '2005-2010' ? 'yes' : 'no';
  }
  if (/\b(?:ĐẠI HỘI|ĐH|KHÓA|KHOÁ|LẦN THỨ)\s*I\b/.test(s) || /^ĐẠI HỘI I\b/.test(s)) {
    return targetKey === '2000-2005' ? 'yes' : 'no';
  }

  // 2. Ngày/tháng cụ thể trong tên Tab -> phân định CHÍNH XÁC theo mốc ngày Đại hội (tránh lọt chỗ giao thoa năm!)
  const datePts = extractTabExplicitDatesTs(s);
  if (datePts.length) {
    const minTs = Math.min(...datePts);
    const maxTs = Math.max(...datePts);
    const midTs = Math.round((minTs + maxTs) / 2);
    const detectedTerm = classifyExactTermByTimestamp(midTs);
    if (detectedTerm) {
      return detectedTerm === targetKey ? 'yes' : 'no';
    }
  }

  // 3. Cached summary min_ts/max_ts từ Google Sheets (nếu đã quét cache)
  if (typeof gsTabSummaryCache !== 'undefined' && typeof gsSummaryCacheKey === 'function') {
    const cache = gsTabSummaryCache.get(gsSummaryCacheKey(tabName));
    if (cache && Number(cache.min_ts) > 0) {
      const cMin = Number(cache.min_ts);
      const cMax = Number(cache.max_ts) > 0 ? Number(cache.max_ts) : cMin;
      const detected = classifyExactTermByTimestamp(Math.round((cMin + cMax) / 2));
      if (detected) return detected === targetKey ? 'yes' : 'no';
    }
  }

  // 4. Nhãn [NK xx-yy] hoặc khoảng nhiệm kỳ 4 chữ số (1995-2000, 2015-2020, 2020-2025...)
  const shortTarget = `${String(targetStart).slice(-2)}-${String(targetEnd).slice(-2)}`;
  const nkMatch = s.match(/\[?NK\s*(\d{2}\s*[-–\u2011]\s*\d{2})\]?/);
  if (nkMatch) {
    const nkNorm = nkMatch[1].replace(/\s+/g, '').replace(/[–\u2011]/g, '-');
    return nkNorm === shortTarget ? 'yes' : 'no';
  }

  const rangeRe = /\b((?:19|20)\d{2})\s*[-–\u2011]\s*((?:19|20)\d{2})\b/g;
  let rm;
  const ranges = [];
  while ((rm = rangeRe.exec(s)) !== null) {
    ranges.push([parseInt(rm[1], 10), parseInt(rm[2], 10)]);
  }
  if (ranges.length) {
    const [rStart, rEnd] = ranges[0];
    if (rStart === targetStart && rEnd === targetEnd) return 'yes';
    if (rStart > targetStart && rEnd <= targetEnd) return 'yes';
    if (rEnd <= targetStart || rStart >= targetEnd) return 'no';
    return 'maybe';
  }

  const shortRe = /\b(95|00|05|10|15|20)\s*[-–]\s*(00|05|10|15|20|25)\b/;
  const sm = s.match(shortRe);
  if (sm) {
    const foundShort = `${sm[1]}-${sm[2]}`;
    return foundShort === shortTarget ? 'yes' : 'no';
  }

  // 5. Fallback chỉ có năm đơn lẻ (không có ngày/tháng)
  const years = (s.match(/\b(?:19|20)\d{2}\b/g) || []).map(y => parseInt(y, 10));
  if (years.length) {
    const allInsideStrict = years.every(y => y > targetStart && y < targetEnd);
    if (allInsideStrict) return 'yes';
    const allOutside = years.every(y => y < targetStart || y > targetEnd);
    if (allOutside) return 'no';
    return 'maybe';
  }

  return 'maybe';
}

function isDateListInTerm(allDates, targetStart, targetEnd) {
  if (!allDates || !allDates.length) return false;
  const startBoundary = new Date(targetStart, 7, 5).getTime(); // 05/08/targetStart
  const endBoundary = new Date(targetEnd, 7, 5).getTime();     // 05/08/targetEnd
  let inTerm = 0;
  let minTs = Number.MAX_SAFE_INTEGER;
  allDates.forEach(d => {
    if (d.ts < minTs) minTs = d.ts;
    if (d.ts >= startBoundary && d.ts < endBoundary) inTerm++;
  });
  const preTermCutoff = new Date(targetStart - 1, 0, 1).getTime();
  if (minTs < preTermCutoff && inTerm < allDates.length * 0.75) return false;
  return inTerm * 2 > allDates.length;
}

function isGreenTabHex(hex) {
  const h = gsNormHex(hex);
  if (!h || h.length !== 7) return false;
  const r = parseInt(h.slice(1, 3), 16);
  const g = parseInt(h.slice(3, 5), 16);
  const b = parseInt(h.slice(5, 7), 16);
  return g >= 90 && (g - r) >= 25 && (g - b) >= 25;
}

const BULK_CAT_ORDER_KEY = 'chinhly_bulk_cat_order_v1';

function getSavedBulkCatOrder() {
  const def = typeof DEFAULT_REORG_CATEGORIES !== 'undefined' ? [...DEFAULT_REORG_CATEGORIES] : [];
  try {
    const raw = JSON.parse(localStorage.getItem(BULK_CAT_ORDER_KEY) || 'null');
    if (Array.isArray(raw) && raw.length) {
      const expanded = [];
      raw.forEach(c => {
        if (c === 'QUY CHẾ - QUY ĐỊNH') expanded.push('QUY CHẾ', 'QUY ĐỊNH');
        else expanded.push(c);
      });
      const valid = expanded.filter((c, i) => def.includes(c) && expanded.indexOf(c) === i);
      def.forEach(c => { if (!valid.includes(c)) valid.push(c); });
      return valid;
    }
  } catch (_) {}
  return def;
}

function saveBulkCatOrder(order) {
  try { localStorage.setItem(BULK_CAT_ORDER_KEY, JSON.stringify(order)); } catch (_) {}
}

function openBulkCatOrderModal(matched, termLabel, confirmText = 'Đổ vào Mục III', showReplaceOpt = false) {
  return new Promise((resolve) => {
    const modal = document.getElementById('modalBulkCatOrder');
    const listEl = document.getElementById('bulkCatOrderList');
    const badge = document.getElementById('bulkCatSummaryBadge');
    const bookBar = document.getElementById('bulkBookModeBar');
    const bookBtns = document.querySelectorAll('#bulkBookSeg .bulk-book-btn');
    const chkMat = document.getElementById('chkBulkMatLast');
    const lblAutoMat = document.getElementById('lblBulkAutoMatNote');
    const chkAutoMat = document.getElementById('chkBulkAutoMatNote');
    const lblReplace = document.getElementById('lblBulkReplaceSec3');
    const chkReplace = document.getElementById('chkBulkReplaceSec3');
    const btnOk = document.getElementById('btnBulkCatConfirm');
    const btnCancel = document.getElementById('btnBulkCatCancel');
    const btnClose = document.getElementById('btnBulkCatClose');
    const btnReset = document.getElementById('btnBulkCatReset');
    if (!modal || !listEl || !btnOk) {
      return resolve({ order: getSavedBulkCatOrder(), matLast: false, replaceSec3: true, bookMode: 'mixed', autoMatNote: false });
    }
    btnOk.textContent = confirmText;
    if (bookBar) bookBar.style.display = showReplaceOpt ? 'flex' : 'none';
    if (lblReplace) lblReplace.style.display = showReplaceOpt ? 'inline-flex' : 'none';
    if (lblAutoMat) lblAutoMat.style.display = showReplaceOpt ? 'inline-flex' : 'none';
    if (chkMat) chkMat.checked = false;
    if (chkAutoMat) chkAutoMat.checked = false;

    let bookMode = 'mixed';
    const syncBookBtns = () => {
      bookBtns.forEach(b => b.classList.toggle('active', b.dataset.mode === bookMode));
      if (lblAutoMat) lblAutoMat.style.display = (showReplaceOpt && bookMode === 'mixed') ? 'inline-flex' : 'none';
    };
    syncBookBtns();

    const getCounts = () => {
      const subset = (showReplaceOpt && bookMode === 'mat_only')
        ? matched.filter(m => m.hasMat)
        : matched;
      const counts = {};
      subset.forEach(m => { counts[m.catName] = (counts[m.catName] || 0) + 1; });
      if (badge) {
        badge.textContent = (showReplaceOpt && bookMode === 'mat_only')
          ? `${subset.length} Tab Mật · ${termLabel}`
          : `${subset.length} Tab · ${termLabel}`;
      }
      return counts;
    };

    let order = getSavedBulkCatOrder();
    let dragSrcIdx = -1;

    const renderList = () => {
      const counts = getCounts();
      listEl.innerHTML = '';
      order.forEach((cat, idx) => {
        const cnt = counts[cat] || 0;
        const item = document.createElement('div');
        item.className = 'bulk-cat-item' + (cnt === 0 ? ' is-empty' : '');
        item.draggable = true;
        item.dataset.idx = String(idx);
        item.innerHTML = `
          <span class="bulk-cat-drag" title="Kéo để đổi vị trí">⋮⋮</span>
          <span class="bulk-cat-num">${idx + 1}.</span>
          <span class="bulk-cat-name">${esc(cat)}</span>
          <span class="bulk-cat-count">${cnt} tab</span>
          <span class="bulk-cat-actions">
            <button type="button" class="bulk-cat-move-btn" data-dir="-1" title="Đưa lên" ${idx === 0 ? 'disabled' : ''}>↑</button>
            <button type="button" class="bulk-cat-move-btn" data-dir="1" title="Đưa xuống" ${idx === order.length - 1 ? 'disabled' : ''}>↓</button>
          </span>
        `;

        item.querySelectorAll('.bulk-cat-move-btn').forEach(btn => {
          btn.addEventListener('click', (e) => {
            e.stopPropagation();
            const dir = parseInt(btn.dataset.dir, 10);
            const target = idx + dir;
            if (target < 0 || target >= order.length) return;
            const [moved] = order.splice(idx, 1);
            order.splice(target, 0, moved);
            saveBulkCatOrder(order);
            renderList();
          });
        });

        item.addEventListener('dragstart', (e) => {
          dragSrcIdx = idx;
          item.classList.add('dragging');
          if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
        });
        item.addEventListener('dragend', () => {
          item.classList.remove('dragging');
          listEl.querySelectorAll('.bulk-cat-item').forEach(el => el.classList.remove('drag-over'));
        });
        item.addEventListener('dragover', (e) => {
          e.preventDefault();
          if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
          item.classList.add('drag-over');
        });
        item.addEventListener('dragleave', () => {
          item.classList.remove('drag-over');
        });
        item.addEventListener('drop', (e) => {
          e.preventDefault();
          item.classList.remove('drag-over');
          if (dragSrcIdx < 0 || dragSrcIdx === idx) return;
          const [moved] = order.splice(dragSrcIdx, 1);
          order.splice(idx, 0, moved);
          dragSrcIdx = -1;
          saveBulkCatOrder(order);
          renderList();
        });

        listEl.appendChild(item);
      });
    };

    renderList();
    openModal('modalBulkCatOrder');

    bookBtns.forEach(b => {
      b.onclick = () => {
        bookMode = b.dataset.mode || 'mixed';
        syncBookBtns();
        renderList();
      };
    });

    const cleanup = (val) => {
      closeModal('modalBulkCatOrder');
      btnOk.onclick = null;
      btnCancel.onclick = null;
      btnClose.onclick = null;
      btnReset.onclick = null;
      bookBtns.forEach(b => { b.onclick = null; });
      resolve(val);
    };

    btnReset.onclick = () => {
      order = [...DEFAULT_REORG_CATEGORIES];
      saveBulkCatOrder(order);
      renderList();
      toast('Đã khôi phục thứ tự chủ đề mặc định');
    };
    btnOk.onclick = () => {
      saveBulkCatOrder(order);
      cleanup({
        order,
        matLast: chkMat ? chkMat.checked : false,
        replaceSec3: chkReplace ? chkReplace.checked : true,
        bookMode,
        autoMatNote: chkAutoMat ? chkAutoMat.checked : false,
      });
    };
    btnCancel.onclick = () => cleanup(null);
    btnClose.onclick = () => cleanup(null);
  });
}

function detectRetentionPeriod(title, tabName = '') {
  const mlhsRet = detectMlhsRetentionPeriod(title, tabName);
  if (mlhsRet === '05 năm ĐG') return '5 năm';
  if (mlhsRet === '10 năm ĐG') return '10 năm';
  if (mlhsRet === '70 năm ĐG') return '70 năm';
  return appSettings.defaultThoiHan || 'Vĩnh viễn';
}

async function bulkImportFromSheetToBangke() {
  if (_dsPickBusy) return;
  if (currentMold !== 'bangke') return toast('Chức năng này dùng cho Bảng kê ĐVBQ!');

  // Capture which major section (I / II / III...) the cursor is currently inside BEFORE modals steal focus!
  let _targetBkSecRow = null;
  const _bkBodyInit = document.getElementById('bkBody');
  if (activeCursorEl && _bkBodyInit && _bkBodyInit.contains(activeCursorEl)) {
    let probe = activeCursorEl.closest('tr');
    while (probe) {
      if (probe.classList.contains('group-row') && !probe.classList.contains('sub-group')) {
        _targetBkSecRow = probe;
        break;
      }
      probe = probe.previousElementSibling;
    }
  }

  let term = detectBangkeTermFromTitle();
  if (!term) {
    const inp = prompt('Không tìm thấy nhiệm kỳ (vd: 2020-2025) trên tiêu đề. Nhập nhiệm kỳ cần lấy:', '2020-2025');
    if (!inp) return;
    const m = inp.trim().match(/^(20\d{2})\s*[-–]\s*(20\d{2})$/);
    if (!m) return toast('Định dạng nhiệm kỳ không hợp lệ (vd: 2020-2025)!');
    term = { start: parseInt(m[1], 10), end: parseInt(m[2], 10), label: `${m[1]}-${m[2]}` };
  }

  if (!gsState.connected) {
    toast('Vui lòng kết nối Google Sheets trước!');
    openModal('modalGSheets');
    return;
  }

  const greenTabs = (gsState.sheets || []).filter(s => isGreenTabHex(s.tab_color));
  if (!greenTabs.length) {
    return toast('Không tìm thấy Tab nào được tô màu xanh lá trên Google Sheets!');
  }

  // Pre-filter tabs whose name already clearly excludes target term before hitting GAS
  const candidateTabs = greenTabs.filter(sh => matchTabTermHint(String(sh.name || '').trim(), term.start, term.end) !== 'no');
  if (!candidateTabs.length) {
    return toast(`Không tìm thấy Tab màu xanh nào thuộc nhiệm kỳ ${term.label} trên Google Sheets!`);
  }

  _dsPickBusy = true;
  openModal('modalPickSheetDate');
  dsShowLoading(`Nhiệm kỳ ${term.label} · ${candidateTabs.length} Tab xanh`, true);
  dsSetLoadingStep(1, 10, `Đang quét nhanh ${candidateTabs.length} Tab màu xanh (25 tab/lượt)...`, false);

  try {
    const matched = [];
    const totalTabs = candidateTabs.length;
    const batchOut = await gsFetchTabsSummaryBatch(candidateTabs, {
      onProgress: (doneCnt, total, okCnt, failCnt, statusMsg) => {
        const pct = Math.min(92, Math.max(12, Math.round((doneCnt / Math.max(1, total)) * 90)));
        const txt = statusMsg || `Đã quét ${doneCnt}/${total} Tab xanh (${term.label})${failCnt ? ` · ${failCnt} lỗi` : ''}...`;
        dsSetLoadingStep(2, pct, txt, false);
      },
      isCancelled: () => _dsBatchCancelled,
    });
    const batchResults = batchOut.results || [];
    const batchFailed = batchOut.failed || [];
    updateDateSheetApiTipUI();

    const startBoundary = new Date(term.start, 7, 5).getTime();
    const endBoundary = new Date(term.end, 7, 5).getTime();

    for (const { tab: sh, summary } of batchResults) {
      if (!summary || !summary.ok) continue;
      const tabName = String(sh.name || '').trim();
      const hint = matchTabTermHint(tabName, term.start, term.end);
      if (hint === 'no') continue;

      const docCount = Number(summary.doc_count || 0);
      if (docCount <= 0 && !summary.min_date && !summary.last_page) continue;

      const minTs = Number.isFinite(Number(summary.min_ts)) && Number(summary.min_ts) > 0
        ? Number(summary.min_ts)
        : Number.MAX_SAFE_INTEGER;
      const maxTs = Number.isFinite(Number(summary.max_ts)) && Number(summary.max_ts) > 0
        ? Number(summary.max_ts)
        : minTs;

      if (hint === 'maybe' && minTs < Number.MAX_SAFE_INTEGER) {
        const midTs = Math.round((minTs + maxTs) / 2);
        if (midTs < startBoundary || midTs >= endBoundary) continue;
      }

      const rawTitle = String(summary.sheet_title || '').trim();
      const cleanTitle = (rawTitle && !/^\d+$/.test(rawTitle) && rawTitle.length >= 4) ? rawTitle : tabName;

      const minLabel = String(summary.min_date || '').trim();
      const maxLabel = String(summary.max_date || '').trim();
      const ngayStr = formatArchivalDateRange(cleanTitle, tabName, minLabel, maxLabel, 'bangke');

      const matCount = Number(summary.mat_count || 0);
      const hasMat = /-\s*MẬT\b/i.test(tabName) || Boolean(summary.has_mat) || matCount > 0;
      const isAllMat = /-\s*MẬT\b/i.test(tabName) || (matCount > 0 && docCount > 0 && matCount >= docCount);
      const lastTrangSo = String(summary.last_page || '').trim();
      const lastStt = docCount > 0 ? String(docCount) : String(summary.last_stt || '').trim();

      const catInfo = reorgGetCategory(cleanTitle);
      const rawHop = String(summary.so_hop || '').trim();
      const rawDvbq = String(summary.so_dvbq || '').trim();
      matched.push({
        tabName,
        so_hop: rawHop ? padTwoDigit(rawHop) : '',
        so_dvbq: rawDvbq ? padTwoDigit(rawDvbq) : '',
        ten_dvbq: cleanTitle,
        ngay: ngayStr,
        matNgay: ngayStr,
        so_to: lastTrangSo,
        matSoTo: lastTrangSo,
        so_tai_lieu: lastStt,
        matSoTaiLieu: String(matCount || docCount || lastStt),
        isMat: isAllMat,
        hasMat,
        catIdx: catInfo.idx,
        catName: catInfo.name,
        minTs,
        matMinTs: minTs,
      });
    }

    dsSetLoadingStep(3, 100, `Hoàn tất quét! Tìm thấy ${matched.length} Tab màu xanh thuộc nhiệm kỳ ${term.label}`, true);
    await new Promise(r => setTimeout(r, 300));
    dsHideLoading();
    closeModal('modalPickSheetDate');

    if (!matched.length) {
      return toast(batchFailed.length
        ? `Cảnh báo: ${batchFailed.length} tab bị lỗi không tải được và không có tab nào khớp nhiệm kỳ ${term.label}!`
        : `Không tìm thấy Tab màu xanh nào thuộc nhiệm kỳ ${term.label} trên Google Sheets!`);
    }
    if (batchFailed.length > 0) {
      toast(`Cảnh báo: ${batchFailed.length} tab bị lỗi không tải được (vẫn tiếp tục với ${matched.length} tab hợp lệ)`);
    }

    const sortChoice = await openBulkCatOrderModal(matched, term.label, 'Đổ vào Mục III', true);
    if (!sortChoice) return;

    const isMatBook = sortChoice.bookMode === 'mat_only';
    const finalList = isMatBook ? matched.filter(m => m.hasMat) : [...matched];
    if (!finalList.length) {
      return toast(`Không có Tab màu xanh nào chứa tài liệu Mật trong nhiệm kỳ ${term.label}!`);
    }

    const catOrderMap = new Map(sortChoice.order.map((c, i) => [c, i]));
    const anyBoxNum = finalList.some(m => parseArchivalOrderNum(m.so_hop) < Number.MAX_SAFE_INTEGER);
    finalList.sort((a, b) => {
      if (anyBoxNum) {
        const ha = parseArchivalOrderNum(a.so_hop);
        const hb = parseArchivalOrderNum(b.so_hop);
        if (ha !== hb) return ha - hb;
        const da = parseArchivalOrderNum(a.so_dvbq);
        const db = parseArchivalOrderNum(b.so_dvbq);
        if (da !== db) return da - db;
      }
      const oa = catOrderMap.has(a.catName) ? catOrderMap.get(a.catName) : 999;
      const ob = catOrderMap.has(b.catName) ? catOrderMap.get(b.catName) : 999;
      if (oa !== ob) return oa - ob;
      if (!isMatBook && sortChoice.matLast && a.isMat !== b.isMat) return (a.isMat ? 1 : 0) - (b.isMat ? 1 : 0);
      const ta = isMatBook ? a.matMinTs : a.minTs;
      const tb = isMatBook ? b.matMinTs : b.minTs;
      return ta - tb;
    });

    recordSnapshot(true);
    const tbody = document.getElementById('bkBody');
    let sec3Row = (_targetBkSecRow && tbody.contains(_targetBkSecRow))
      ? _targetBkSecRow
      : [...tbody.querySelectorAll('tr.group-row')].find(tr => {
          const txt = String(tr.querySelector('[data-k="ten_dvbq"]')?.value || '').trim().toUpperCase();
          return /^III\b/.test(txt);
        });
    if (!sec3Row) {
      addBkRow({ is_group: true, group_level: 1, ten_dvbq: 'III. TÀI LIỆU ĐẢNG ỦY KHỐI DOANH NGHIỆP PHÁT HÀNH' }, false);
      sec3Row = tbody.lastElementChild;
    }
    const secTitleRaw = String(sec3Row.querySelector('[data-k="ten_dvbq"]')?.value || '').trim();
    const secLabelMatch = secTitleRaw.match(/^([IVXLC]+)\b/i);
    const secLabel = secLabelMatch ? `Mục ${secLabelMatch[1].toUpperCase()}` : (secTitleRaw || 'Mục đã chọn');

    // Remove old/placeholder rows in Section III (if replaceSec3 is checked, remove all non-major-group rows under Section III)
    let cur = sec3Row.nextElementSibling;
    while (cur && !(cur.classList.contains('group-row') && !cur.classList.contains('sub-group'))) {
      const nxt = cur.nextElementSibling;
      if (sortChoice.replaceSec3) {
        cur.remove();
      } else if (!cur.classList.contains('group-row')) {
        const dvbq = String(cur.querySelector('[data-k="ten_dvbq"]')?.value || '').trim();
        const ngay = String(cur.querySelector('[data-k="ngay"]')?.value || '').trim();
        const soTo = String(cur.querySelector('[data-k="so_to"]')?.value || '').trim();
        if (!dvbq && !ngay && !soTo) cur.remove();
      }
      cur = nxt;
    }

    // Continue Số ĐVBQ from last numbered row before Section III
    let lastDvbq = 0;
    let prev = sec3Row.previousElementSibling;
    while (prev) {
      if (!prev.classList.contains('group-row')) {
        const v = parseInt(String(prev.querySelector('[data-k="so_dvbq"]')?.value || '').replace(/\D/g, ''), 10);
        if (v > 0) { lastDvbq = v; break; }
      }
      prev = prev.previousElementSibling;
    }

    let anchor = sec3Row;
    let detectedBoxCnt = 0;
    let detectedDvbqCnt = 0;
    finalList.forEach((item, idx) => {
      const noteVal = isMatBook ? 'Mật' : (sortChoice.autoMatNote && item.isMat ? 'Mật' : '');
      if (item.so_hop) detectedBoxCnt++;
      if (item.so_dvbq) detectedDvbqCnt++;
      addBkRow({
        _src_tab: item.tabName,
        so_hop: item.so_hop || '',
        so_dvbq: item.so_dvbq || String(lastDvbq + idx + 1),
        ten_dvbq: item.ten_dvbq,
        ngay: isMatBook ? item.matNgay : item.ngay,
        so_to: isMatBook ? item.matSoTo : item.so_to,
        so_tai_lieu: isMatBook ? item.matSoTaiLieu : item.so_tai_lieu,
        thoi_han: detectRetentionPeriod(item.ten_dvbq, item.tabName),
        ghi_chu: noteVal,
      }, false);
      const newTr = tbody.lastElementChild;
      if (newTr && item.so_dvbq) newTr.dataset.hasSheetDvbq = '1';
      anchor.insertAdjacentElement('afterend', newTr);
      anchor = newTr;
    });

    renumberBkDvbq(detectedDvbqCnt > 0);
    if (typeof updateSheetStats === 'function') updateSheetStats('bangke');
    saveLocal(true);
    recordSnapshot(true);
    const boxNote = detectedBoxCnt > 0 ? ` · đã nhận ${detectedBoxCnt} Số hộp & xếp Hộp nhỏ→lớn` : '';
    toast(`Đã nhập ${finalList.length} Tab ${isMatBook ? 'Mật ' : ''}(${term.label}) vào ${secLabel}${boxNote}!`);
  } catch (err) {
    dsHideLoading();
    closeModal('modalPickSheetDate');
    toast('Lỗi lấy dữ liệu hàng loạt: ' + (err.message || err));
  } finally {
    _dsPickBusy = false;
  }
}

document.getElementById('btnBulkImportFromSheet')?.addEventListener('click', bulkImportFromSheetToBangke);

async function sortBangkeByCategoryOrder() {
  if (currentMold !== 'bangke') return toast('Chức năng này dùng cho Bảng kê ĐVBQ!');
  const tbody = document.getElementById('bkBody');
  if (!tbody) return;

  const allTrs = [...tbody.querySelectorAll('tr')];
  const nonEmptyItems = [];
  const blocks = [];
  let curBlock = [];

  allTrs.forEach(tr => {
    if (tr.classList.contains('group-row')) {
      if (curBlock.length) { blocks.push({ type: 'rows', rows: curBlock }); curBlock = []; }
      blocks.push({ type: 'group', row: tr });
      return;
    }
    const title = String(tr.querySelector('[data-k="ten_dvbq"]')?.value || '').trim();
    const ngay = String(tr.querySelector('[data-k="ngay"]')?.value || '').trim();
    const gc = String(tr.querySelector('[data-k="ghi_chu"]')?.value || '').trim();
    if (!title && !ngay) {
      curBlock.push({ tr, empty: true });
      return;
    }
    const catName = reorgGetCategory(title).name;
    const dates = extractDatesFromCellText(ngay);
    dates.sort((a, b) => a.ts - b.ts);
    const minTs = dates.length ? dates[0].ts : Number.MAX_SAFE_INTEGER;
    const isMat = /mật/i.test(gc) || /-\s*mật\b/i.test(title);
    const meta = { tr, empty: false, catName, minTs, isMat };
    curBlock.push(meta);
    nonEmptyItems.push(meta);
  });
  if (curBlock.length) blocks.push({ type: 'rows', rows: curBlock });

  if (!nonEmptyItems.length) return toast('Bảng kê chưa có dòng dữ liệu để sắp xếp!');

  const sortChoice = await openBulkCatOrderModal(nonEmptyItems, 'Bảng hiện tại', 'Sắp xếp ngay');
  if (!sortChoice) return;

  const catOrderMap = new Map(sortChoice.order.map((c, i) => [c, i]));
  recordSnapshot(true);

  const frag = document.createDocumentFragment();
  blocks.forEach(b => {
    if (b.type === 'group') {
      frag.appendChild(b.row);
      return;
    }
    const filled = b.rows.filter(x => !x.empty);
    const empties = b.rows.filter(x => x.empty);
    filled.sort((a, b2) => {
      const oa = catOrderMap.has(a.catName) ? catOrderMap.get(a.catName) : 999;
      const ob = catOrderMap.has(b2.catName) ? catOrderMap.get(b2.catName) : 999;
      if (oa !== ob) return oa - ob;
      if (sortChoice.matLast && a.isMat !== b2.isMat) return (a.isMat ? 1 : 0) - (b2.isMat ? 1 : 0);
      return a.minTs - b2.minTs;
    });
    filled.forEach(x => {
      const ngayEl = x.tr.querySelector('[data-k="ngay"]');
      if (ngayEl && /^\s*\d{2}\/\d{2}\/\d{4}\s*-\s*\d{2}\/\d{2}\/\d{4}\s*$/.test(ngayEl.value)) {
        ngayEl.value = ngayEl.value.trim().replace(/\s*-\s*/, ' -\n');
        autoResize(ngayEl);
      }
      frag.appendChild(x.tr);
    });
    empties.forEach(x => frag.appendChild(x.tr));
  });

  tbody.appendChild(frag);
  renumberBkDvbq();
  saveLocal(true);
  recordSnapshot(true);
  toast(`Đã sắp xếp ${nonEmptyItems.length} dòng theo thứ tự chủ đề & đánh lại Số ĐVBQ!`);
}

document.getElementById('btnSortBkCategory')?.addEventListener('click', sortBangkeByCategoryOrder);

document.getElementById('btnPickDateFromSheet')?.addEventListener('click', async () => {
  const sheet = document.getElementById(`sheet-${currentMold}`);
  const dateKey = currentMold === 'mlhs' ? 'thoi_gian' : 'ngay';
  let target = null;
  if (activeCursorEl && sheet && sheet.contains(activeCursorEl)) {
    if (activeCursorEl.dataset?.k === dateKey) {
      target = activeCursorEl;
    } else {
      const tr = activeCursorEl.closest('tbody tr');
      if (tr) target = tr.querySelector(`[data-k="${dateKey}"]`);
    }
  }
  if (!target) {
    return toast('Hãy bấm đặt con trỏ vào ô "Ngày bắt đầu, ngày kết thúc" (hoặc 1 dòng trong bảng) trước!');
  }
  if (!gsState.connected) {
    if (gsState.url) {
      toast('Đang kết nối Google Sheets...');
      const ok = await gsConnect(true);
      if (!ok) return toast('Chưa kết nối được Google Sheets — hãy mở mục Google Sheets để kiểm tra!');
    } else {
      openModal('modalGSheets');
      return toast('Hãy kết nối Google Sheets trước rồi bấm "📅 Lấy từ Sheet"!');
    }
  }
  _datePickTargetEl = target;
  _dsColorFilter = 'all';
  dsHideLoading();
  const searchInp = document.getElementById('inpDateSheetSearch');
  if (searchInp) searchInp.value = '';
  const statusEl = document.getElementById('dateSheetStatus');
  if (statusEl) {
    statusEl.classList.remove('err');
    statusEl.innerHTML = currentMold === 'mlhs'
      ? 'Chọn 1 Tab — tự điền <b>Tiêu đề</b>, <b>Ngày BĐ - KT</b>, <b>Số trang</b>, <b>Số tài liệu</b> &amp; <b>Thời hạn BQ</b>.'
      : 'Chọn 1 Tab — tự quét ngày sớm nhất &amp; muộn nhất rồi điền dạng <b>dd/mm/yyyy - dd/mm/yyyy</b>.';
  }
  const chipsEl = document.getElementById('dateSheetAutoChips');
  if (chipsEl) {
    chipsEl.innerHTML = currentMold === 'mlhs'
      ? '<span>Tự động điền:</span><span class="ds-chip">📅 Ngày BĐ - KT</span><span class="ds-chip">📝 Tiêu đề</span><span class="ds-chip">📄 Số trang</span><span class="ds-chip">📑 Số TL</span><span class="ds-chip">⏳ Thời hạn BQ</span>'
      : '<span>Tự động điền:</span><span class="ds-chip">📅 Ngày BĐ - Ngày KT</span>';
  }
  const bulkMlhsBtn = document.getElementById('btnDsBulkMlhsGreen');
  if (bulkMlhsBtn) bulkMlhsBtn.classList.toggle('hidden', currentMold !== 'mlhs');
  _dsSelectedTabs.clear();
  dsHideFailedTabsBox();
  populateDateSheetFilterOptions();
  updateDateSheetApiTipUI();
  renderDateSheetColorBar();
  renderDateSheetPickerList();
  openModal('modalPickSheetDate');
  setTimeout(() => searchInp?.focus(), 40);
});

function dsBuildImportRowItem(sh, summary, mold) {
  const rawTabName = String(sh.name || '');
  const tabName = rawTabName.trim();
  const minLabel = String(summary.min_date || '').trim();
  const maxLabel = String(summary.max_date || '').trim();
  const startLabel = formatViAdminDateStr(minLabel || maxLabel);
  const endLabel = formatViAdminDateStr(maxLabel || minLabel);
  const minYear = gsParseSummaryYear(startLabel, summary.min_ts);
  const maxYear = gsParseSummaryYear(endLabel, summary.max_ts) || minYear;
  let rawTitle = String(summary.sheet_title || '').trim();
  if (!rawTitle || /^\d+$/.test(rawTitle) || rawTitle.length < 4) {
    rawTitle = tabName.replace(/\s*\([^)]*\)\s*$/, '').trim();
  }
  const thoiGian = formatArchivalDateRange(rawTitle, tabName, minLabel, maxLabel, mold);
  const liveTitleRef = document.querySelector('#sheet-mlhs tbody textarea[data-k="tieu_de"]');
  const tieuDe = mold === 'mlhs'
    ? buildMlhsTitleWithTerm(rawTitle, minYear, maxYear, startLabel, endLabel, liveTitleRef)
    : formatArchivalTitle(rawTitle);
  const lastPage = String(summary.last_page || '').trim();
  const docCountNum = Number(summary.doc_count || 0);
  const lastStt = docCountNum > 0 ? String(docCountNum) : String(summary.last_stt || '').trim();
  const minTs = Number.isFinite(Number(summary.min_ts)) && Number(summary.min_ts) > 0
    ? Number(summary.min_ts)
    : extractTabSortTs(tabName);
  const rawHop = String(summary.so_hop || '').trim();
  const rawDvbq = String(summary.so_dvbq || '').trim();
  return {
    rawTabName,
    tabName,
    rawTitle,
    so_hop: rawHop ? padTwoDigit(rawHop) : '',
    so_dvbq: rawDvbq ? padTwoDigit(rawDvbq) : '',
    tieu_de: tieuDe,
    thoi_gian: thoiGian,
    so_trang: lastPage ? padTwoDigit(lastPage) : '',
    so_tailieu: lastStt ? padTwoDigit(lastStt) : '',
    thoi_han: mold === 'mlhs'
      ? detectMlhsRetentionPeriod(rawTitle, tabName)
      : detectRetentionPeriod(rawTitle, tabName),
    ghi_chu: summary.has_mat ? 'Mật' : '',
    minTs,
  };
}

function dsAppendBatchItemsToSheet(chunkItems, mold, newlyInsertedRows) {
  if (!chunkItems.length) return;
  if (mold === 'mlhs') {
    const tbody = document.getElementById('mlhsBody');
    if (!tbody) return;
    while (tbody.lastElementChild) {
      const tr = tbody.lastElementChild;
      const hasVal = [...tr.querySelectorAll('textarea, input')].some(el => String(el.value || '').trim() !== '');
      if (!hasVal) tr.remove();
      else break;
    }
    const frag = document.createDocumentFragment();
    chunkItems.forEach(item => {
      addMlhsRow({
        _src_tab: item.tabName,
        hop: item.so_hop || '',
        so_hoso: item.so_dvbq || '',
        tieu_de: item.tieu_de,
        thoi_gian: item.thoi_gian,
        so_trang: item.so_trang,
        so_tailieu: item.so_tailieu,
        thoi_han: item.thoi_han,
        ghi_chu: item.ghi_chu,
      }, false, frag);
      const tr = frag.lastElementChild;
      if (tr) {
        if (item.so_dvbq) tr.dataset.hasSheetDvbq = '1';
        newlyInsertedRows.push({
          tr,
          minTs: item.minTs,
          soHopNum: parseArchivalOrderNum(item.so_hop),
          soDvbqNum: parseArchivalOrderNum(item.so_dvbq),
        });
      }
    });
    tbody.appendChild(frag);
    renumberMlhsSoHoSo(true);
    batchAutoResize(tbody);
    checkDuplicates('mlhs');
    if (typeof updateSheetStats === 'function') updateSheetStats('mlhs');
  } else if (mold === 'bangke') {
    const tbody = document.getElementById('bkBody');
    if (!tbody) return;
    // Find the section (I / II / III...) containing _datePickTargetEl so items land right where the user clicked!
    let anchorRow = null;
    if (_datePickTargetEl && tbody.contains(_datePickTargetEl)) {
      let probe = _datePickTargetEl.closest('tr');
      let secRow = null;
      while (probe) {
        if (probe.classList.contains('group-row') && !probe.classList.contains('sub-group')) {
          secRow = probe;
          break;
        }
        probe = probe.previousElementSibling;
      }
      if (secRow) {
        // Walk to the last row inside this section (before the next major group-row)
        let cur = secRow;
        while (cur.nextElementSibling && !(cur.nextElementSibling.classList.contains('group-row') && !cur.nextElementSibling.classList.contains('sub-group'))) {
          cur = cur.nextElementSibling;
        }
        // Trim trailing blank placeholder rows inside THIS section
        while (cur !== secRow && !cur.classList.contains('group-row')) {
          const hasVal = ['ten_dvbq', 'ngay', 'so_to', 'so_hop', 'ghi_chu'].some(k => String(cur.querySelector(`[data-k="${k}"]`)?.value || '').trim() !== '');
          if (!hasVal) {
            const prev = cur.previousElementSibling;
            cur.remove();
            cur = prev;
          } else {
            break;
          }
        }
        anchorRow = cur;
      }
    }
    if (!anchorRow) {
      while (tbody.lastElementChild && !tbody.lastElementChild.classList.contains('group-row')) {
        const tr = tbody.lastElementChild;
        const hasVal = ['ten_dvbq', 'ngay', 'so_to', 'so_hop', 'ghi_chu'].some(k => String(tr.querySelector(`[data-k="${k}"]`)?.value || '').trim() !== '');
        if (!hasVal) tr.remove();
        else break;
      }
    }
    const frag = document.createDocumentFragment();
    let lastAdded = null;
    chunkItems.forEach(item => {
      addBkRow({
        _src_tab: item.tabName,
        so_hop: item.so_hop || '',
        so_dvbq: item.so_dvbq || '',
        ten_dvbq: item.tieu_de,
        ngay: item.thoi_gian,
        so_to: item.so_trang,
        so_tai_lieu: item.so_tailieu,
        thoi_han: item.thoi_han,
        ghi_chu: item.ghi_chu,
      }, false, frag);
      const tr = frag.lastElementChild;
      if (tr) {
        if (item.so_dvbq) tr.dataset.hasSheetDvbq = '1';
        newlyInsertedRows.push({
          tr,
          minTs: item.minTs,
          soHopNum: parseArchivalOrderNum(item.so_hop),
          soDvbqNum: parseArchivalOrderNum(item.so_dvbq),
        });
        lastAdded = tr;
      }
    });
    if (anchorRow) {
      let cursor = anchorRow;
      while (frag.firstChild) {
        const node = frag.firstChild;
        cursor.insertAdjacentElement('afterend', node);
        cursor = node;
      }
      if (lastAdded) _datePickTargetEl = lastAdded;
    } else {
      tbody.appendChild(frag);
    }
    renumberBkDvbq(true);
    batchAutoResize(tbody);
    checkDuplicates('bangke');
    if (typeof updateSheetStats === 'function') updateSheetStats('bangke');
  }
}

function dsSortNewlyInsertedRows(mold, newlyInsertedRows) {
  if (!newlyInsertedRows || !newlyInsertedRows.length) return;
  const tbody = document.getElementById(mold === 'mlhs' ? 'mlhsBody' : 'bkBody');
  if (!tbody) return;
  if (mold === 'mlhs') {
    const allTrs = [...tbody.children];
    const nonEmpty = [];
    const blankRows = [];
    let anyHasHop = false;
    let anyHasDvbq = false;
    allTrs.forEach(tr => {
      const hasVal = [...tr.querySelectorAll('textarea, input')].some(el => String(el.value || '').trim() !== '');
      if (!hasVal) {
        blankRows.push(tr);
        return;
      }
      const title = String(tr.querySelector('[data-k="tieu_de"]')?.value || '').trim();
      const ret = String(tr.querySelector('[data-k="thoi_han"]')?.value || '').trim();
      const dateVal = String(tr.querySelector('[data-k="thoi_gian"]')?.value || '').trim();
      const dates = extractDatesFromCellText(dateVal);
      dates.sort((a, b) => a.ts - b.ts);
      const minTs = dates.length ? dates[0].ts : Number.MAX_SAFE_INTEGER;
      const hopNum = parseArchivalOrderNum(tr.querySelector('[data-k="hop"]')?.value);
      const dvbqNum = parseArchivalOrderNum(tr.querySelector('[data-k="so_hoso"]')?.value);
      if (hopNum < Number.MAX_SAFE_INTEGER) anyHasHop = true;
      if (dvbqNum < Number.MAX_SAFE_INTEGER) anyHasDvbq = true;
      nonEmpty.push({
        tr,
        title,
        rank: classifyMlhsTreeRank(title, ret),
        minTs,
        soHopNum: hopNum,
        soDvbqNum: dvbqNum,
      });
    });
    if (nonEmpty.length < 2) {
      renumberMlhsSoHoSo(true);
      return;
    }
    nonEmpty.sort((a, b) => {
      if (anyHasHop && a.soHopNum !== b.soHopNum) return a.soHopNum - b.soHopNum;
      if ((anyHasHop || anyHasDvbq) && a.soDvbqNum !== b.soDvbqNum) return a.soDvbqNum - b.soDvbqNum;
      return compareMlhsTreeRows(a, b);
    });
    const frag = document.createDocumentFragment();
    nonEmpty.forEach(x => frag.appendChild(x.tr));
    blankRows.forEach(tr => frag.appendChild(tr));
    tbody.appendChild(frag);
    renumberMlhsSoHoSo(true);
    return;
  }
  if (newlyInsertedRows.length < 2) return;
  const alive = newlyInsertedRows.filter(x => x.tr && x.tr.parentNode === tbody);
  if (alive.length < 2) return;
  alive.sort((a, b) => {
    const ha = Number.isFinite(a.soHopNum) ? a.soHopNum : parseArchivalOrderNum(a.tr.querySelector('[data-k="so_hop"]')?.value);
    const hb = Number.isFinite(b.soHopNum) ? b.soHopNum : parseArchivalOrderNum(b.tr.querySelector('[data-k="so_hop"]')?.value);
    if (ha !== hb) return ha - hb;
    const da = Number.isFinite(a.soDvbqNum) ? a.soDvbqNum : parseArchivalOrderNum(a.tr.querySelector('[data-k="so_dvbq"]')?.value);
    const db = Number.isFinite(b.soDvbqNum) ? b.soDvbqNum : parseArchivalOrderNum(b.tr.querySelector('[data-k="so_dvbq"]')?.value);
    if (da !== db) return da - db;
    return (a.minTs || 0) - (b.minTs || 0);
  });
  // Anchor in-place BEFORE detaching so sorting keeps rows inside their exact section (I / II / III)!
  const domOrder = [...tbody.children];
  let firstIdx = Infinity;
  alive.forEach(x => {
    const idx = domOrder.indexOf(x.tr);
    if (idx >= 0 && idx < firstIdx) firstIdx = idx;
  });
  const anchorNode = firstIdx < domOrder.length ? domOrder[firstIdx] : null;
  const marker = document.createComment('ds-sort-anchor');
  if (anchorNode) tbody.insertBefore(marker, anchorNode);
  else tbody.appendChild(marker);

  const frag = document.createDocumentFragment();
  alive.forEach(x => frag.appendChild(x.tr));
  tbody.insertBefore(frag, marker);
  marker.remove();
  renumberBkDvbq(true);
}

async function importSelectedTabsFromModal() {
  if (_dsPickBusy) return;
  if (currentMold !== 'mlhs' && currentMold !== 'bangke') return;
  const selectedNames = [..._dsSelectedTabs];
  if (!selectedNames.length) return toast('Hãy tích chọn ít nhất 1 Tab để lấy!');

  const importedTracker = getAlreadyImportedTabSet(currentMold);
  const toImportNames = [];
  let skippedDup = 0;
  selectedNames.forEach(nm => {
    if (importedTracker.isImported(nm)) skippedDup++;
    else toImportNames.push(nm);
  });

  if (!toImportNames.length) {
    _dsSelectedTabs.clear();
    dsHideFailedTabsBox();
    renderDateSheetPickerList();
    return toast(`Tất cả ${skippedDup} Tab đã chọn đều đã có trong bảng!`);
  }

  const sheetMap = new Map((gsState.sheets || []).map(s => [String(s.name || ''), s]));
  const sheetNormMap = new Map((gsState.sheets || []).map(s => [
    String(s.name || '').replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase(),
    s
  ]));
  const tabsToFetch = toImportNames.map(nm => {
    const exact = sheetMap.get(nm);
    if (exact) return exact;
    const norm = String(nm || '').replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase();
    return sheetNormMap.get(norm) || { name: nm, sheet_id: gsGetSheetId(nm) };
  });
  const mold = currentMold;

  _dsPickBusy = true;
  dsHideFailedTabsBox();
  dsShowLoading(`Đang lấy ${tabsToFetch.length} Tab đã chọn`, true);
  dsSetLoadingStep(1, 10, `Đang tải nhanh ${tabsToFetch.length} Tab đã chọn...`, false);

  let insertedCount = 0;
  let tookStartSnapshot = false;
  const newlyInsertedRows = [];

  try {
    const batchOut = await gsFetchTabsSummaryBatch(tabsToFetch, {
      onProgress: (doneCnt, total, okCnt, failCnt, statusMsg) => {
        const pct = Math.min(94, Math.max(12, Math.round((doneCnt / Math.max(1, total)) * 90)));
        const txt = statusMsg || `Đã đọc ${doneCnt}/${total} Tab (thành công ${okCnt}${failCnt ? `, lỗi ${failCnt}` : ''})...`;
        dsSetLoadingStep(2, pct, txt, false);
      },
      onChunkDone: (chunkItems) => {
        const validItems = chunkItems
          .filter(x => x && x.summary && x.summary.ok)
          .map(x => dsBuildImportRowItem(x.tab, x.summary, mold));
        if (!validItems.length) return;
        if (!tookStartSnapshot) {
          recordSnapshot(true);
          tookStartSnapshot = true;
        }
        dsAppendBatchItemsToSheet(validItems, mold, newlyInsertedRows);
        validItems.forEach(it => {
          if (it.rawTabName) _dsSelectedTabs.delete(it.rawTabName);
          _dsSelectedTabs.delete(it.tabName);
        });
        insertedCount += validItems.length;
        saveLocal(true);
      },
      isCancelled: () => _dsBatchCancelled,
    });
    updateDateSheetApiTipUI();

    if (insertedCount > 0) {
      dsSortNewlyInsertedRows(mold, newlyInsertedRows);
      saveLocal(true);
      recordSnapshot(true);
    }

    const failed = batchOut.failed || [];
    const cancelled = Boolean(batchOut.cancelled);

    dsSetLoadingStep(3, 100, `Hoàn tất! Đã lưu ${insertedCount} hồ sơ${failed.length ? ` · ${failed.length} tab lỗi` : ''}`, true);
    await new Promise(r => setTimeout(r, 220));
    dsHideLoading();

    if (failed.length > 0 || cancelled) {
      // Keep ONLY failed/unfinished tabs checked so user can 1-click retry!
      if (failed.length > 0) {
        _dsSelectedTabs.clear();
        failed.forEach(f => {
          const nm = String(f?.tab?.name || '');
          if (nm) _dsSelectedTabs.add(nm);
        });
        dsShowFailedTabsBox(failed, tabsToFetch.length);
      }
      renderDateSheetPickerList();
      if (cancelled) {
        toast(`Đã dừng: đã lưu ${insertedCount} tab vào bảng${failed.length ? ` (${failed.length} tab lỗi)` : ''}.`);
      } else {
        toast(`Đã lấy ${insertedCount} tab — ${failed.length} tab bị lỗi (bấm "Thử lại" để lấy tiếp).`);
      }
    } else {
      _dsSelectedTabs.clear();
      dsHideFailedTabsBox();
      renderDateSheetPickerList();
      closeModal('modalPickSheetDate');
      toast(`Đã lấy ${insertedCount} tab${skippedDup > 0 ? ` (bỏ qua ${skippedDup} tab trùng)` : ''}!`);
    }
  } catch (err) {
    dsHideLoading();
    toast('Lỗi lấy các Tab đã chọn: ' + (err.message || err));
  } finally {
    _dsPickBusy = false;
  }
}

async function bulkImportGreenTabsToMlhs() {
  if (_dsPickBusy) return;
  if (currentMold !== 'mlhs') return;
  if (!gsState.connected) {
    toast('Vui lòng kết nối Google Sheets trước!');
    return;
  }
  const kw = gsNormSearch(document.getElementById('inpDateSheetSearch')?.value || '');
  const importedTracker = getAlreadyImportedTabSet('mlhs');
  const greenTabs = (gsState.sheets || []).filter(s => {
    const nm = String(s.name || '').trim();
    if (!nm || nm.startsWith('_META') || nm.startsWith('__') || nm.toUpperCase() === 'KHUÔN MẪU') return false;
    if (!isGreenTabHex(s.tab_color)) return false;
    if (kw && !gsNormSearch(nm).includes(kw)) return false;
    if (importedTracker.isImported(nm)) return false;
    return true;
  });
  if (!greenTabs.length) {
    return toast(kw ? `Không có Tab xanh lá mới nào khớp từ khóa "${kw}"!` : 'Tất cả Tab xanh lá đã có trong bảng hoặc không tìm thấy Tab xanh lá!');
  }

  _dsPickBusy = true;
  dsHideFailedTabsBox();
  dsShowLoading(`Nhập hàng loạt · ${greenTabs.length} Tab xanh`, true);
  dsSetLoadingStep(1, 10, `Đang tải nhanh ${greenTabs.length} Tab màu xanh...`, false);

  let insertedCount = 0;
  let tookStartSnapshot = false;
  const newlyInsertedRows = [];

  try {
    const batchOut = await gsFetchTabsSummaryBatch(greenTabs, {
      onProgress: (doneCnt, total, okCnt, failCnt, statusMsg) => {
        const pct = Math.min(94, Math.max(12, Math.round((doneCnt / Math.max(1, total)) * 90)));
        const txt = statusMsg || `Đã đọc ${doneCnt}/${total} Tab xanh (thành công ${okCnt}${failCnt ? `, lỗi ${failCnt}` : ''})...`;
        dsSetLoadingStep(2, pct, txt, false);
      },
      onChunkDone: (chunkItems) => {
        const validItems = chunkItems
          .filter(x => x && x.summary && x.summary.ok)
          .map(x => dsBuildImportRowItem(x.tab, x.summary, 'mlhs'));
        if (!validItems.length) return;
        if (!tookStartSnapshot) {
          recordSnapshot(true);
          tookStartSnapshot = true;
        }
        dsAppendBatchItemsToSheet(validItems, 'mlhs', newlyInsertedRows);
        insertedCount += validItems.length;
        saveLocal(true);
      },
      isCancelled: () => _dsBatchCancelled,
    });
    updateDateSheetApiTipUI();

    if (insertedCount > 0) {
      dsSortNewlyInsertedRows('mlhs', newlyInsertedRows);
      saveLocal(true);
      recordSnapshot(true);
    }

    const failed = batchOut.failed || [];
    const cancelled = Boolean(batchOut.cancelled);

    dsSetLoadingStep(3, 100, `Hoàn tất! Đã lưu ${insertedCount} hồ sơ vào Mục lục HS`, true);
    await new Promise(r => setTimeout(r, 220));
    dsHideLoading();

    if (failed.length > 0 || cancelled) {
      if (failed.length > 0) {
        _dsSelectedTabs.clear();
        failed.forEach(f => {
          const nm = String(f?.tab?.name || '');
          if (nm) _dsSelectedTabs.add(nm);
        });
        dsShowFailedTabsBox(failed, greenTabs.length);
      }
      renderDateSheetPickerList();
      toast(cancelled
        ? `Đã dừng: đã lưu ${insertedCount} Tab xanh vào Mục lục HS.`
        : `Đã nhập ${insertedCount} Tab xanh — ${failed.length} tab bị lỗi (bấm "Thử lại" để lấy tiếp).`);
    } else {
      dsHideFailedTabsBox();
      renderDateSheetPickerList();
      closeModal('modalPickSheetDate');
      toast(`Đã nhập hàng loạt ${insertedCount} Tab xanh lá vào Mục lục HS!`);
    }
  } catch (err) {
    dsHideLoading();
    toast('Lỗi nhập hàng loạt Tab xanh: ' + (err.message || err));
  } finally {
    _dsPickBusy = false;
  }
}

document.getElementById('btnDsBulkMlhsGreen')?.addEventListener('click', bulkImportGreenTabsToMlhs);
document.getElementById('btnDsImportSelected')?.addEventListener('click', importSelectedTabsFromModal);
document.getElementById('btnDsRetryFailed')?.addEventListener('click', importSelectedTabsFromModal);
document.getElementById('btnDsHideFailed')?.addEventListener('click', dsHideFailedTabsBox);
document.getElementById('btnDsCancelBatch')?.addEventListener('click', () => {
  _dsBatchCancelled = true;
  const btn = document.getElementById('btnDsCancelBatch');
  if (btn) {
    btn.disabled = true;
    btn.textContent = 'Đang dừng sau lượt này...';
  }
});

document.getElementById('inpDateSheetSearch')?.addEventListener('input', renderDateSheetPickerList);
document.getElementById('dsFilterTerm')?.addEventListener('change', renderDateSheetPickerList);
document.getElementById('dsFilterCat')?.addEventListener('change', renderDateSheetPickerList);
document.getElementById('dsFilterYear')?.addEventListener('change', renderDateSheetPickerList);
document.getElementById('dsHideImported')?.addEventListener('change', renderDateSheetPickerList);
document.getElementById('btnDateSheetSearchClear')?.addEventListener('click', () => {
  const inp = document.getElementById('inpDateSheetSearch');
  if (inp) { inp.value = ''; inp.focus(); }
  renderDateSheetPickerList();
});
document.getElementById('btnDsSelectFiltered')?.addEventListener('click', () => {
  const importedTracker = getAlreadyImportedTabSet(currentMold);
  _dsLastFilteredSheets.forEach(s => {
    const nm = String(s.name || '');
    if (nm.trim() && !importedTracker.isImported(nm)) _dsSelectedTabs.add(nm);
  });
  renderDateSheetPickerList();
});
document.getElementById('btnDsClearSelection')?.addEventListener('click', () => {
  _dsSelectedTabs.clear();
  renderDateSheetPickerList();
});
document.getElementById('dateSheetColorBar')?.addEventListener('click', (e) => {
  const pill = e.target.closest('.ds-color-pill');
  if (!pill) return;
  _dsColorFilter = pill.dataset.color || 'all';
  renderDateSheetColorBar();
  renderDateSheetPickerList();
});
document.getElementById('dateSheetList')?.addEventListener('click', (e) => {
  const item = e.target.closest('.ds-tab-card');
  if (!item) return;
  const tabName = item.dataset.tab || '';
  if (!tabName) return;
  // Direct 1-tab fill when clicking the "Lấy →" button
  if (e.target.closest('[data-pick="1"]')) {
    applyDatesFromSheet(tabName);
    return;
  }
  const chk = item.querySelector('.ds-tab-chk');
  const nextChecked = e.target === chk ? chk.checked : !_dsSelectedTabs.has(tabName);
  if (nextChecked) _dsSelectedTabs.add(tabName);
  else _dsSelectedTabs.delete(tabName);
  if (chk) chk.checked = nextChecked;
  item.classList.toggle('is-selected', nextChecked);
  syncDsSelectionUI();
});

function incrementCodeNumber(raw) {
  const s = String(raw || '').trim();
  const m = s.match(/^(\d+)(.*)$/);
  if (!m) return s;
  const origLen = m[1].length;
  const nextNum = String(parseInt(m[1], 10) + 1);
  const padded = (m[1].startsWith('0') && origLen > 1) ? nextNum.padStart(origLen, '0') : nextNum;
  return padded + m[2];
}

// Remember "+1 số khi nhân bản" preference
const chkDupIncEl = document.getElementById('chkDupInc');
if (chkDupIncEl) {
  try { chkDupIncEl.checked = localStorage.getItem('chinhly_dup_inc') === '1'; } catch (_) {}
  chkDupIncEl.onchange = () => {
    try { localStorage.setItem('chinhly_dup_inc', chkDupIncEl.checked ? '1' : '0'); } catch (_) {}
  };
}

function duplicateLast() {
  const shouldInc = Boolean(document.getElementById('chkDupInc')?.checked);
  if (currentMold === 'mlvb') {
    const rows = document.querySelectorAll('#mlvbBody tr');
    if (!rows.length) return addMlvbRow({}, 'so_ky_hieu');
    const last = readMlvbRow(rows[rows.length - 1]);
    const nextRow = { ...last };
    if (shouldInc && nextRow.so_ky_hieu) {
      nextRow.so_ky_hieu = incrementCodeNumber(nextRow.so_ky_hieu);
    }
    addMlvbRow(nextRow, 'trich_yeu');
    toast(shouldInc && nextRow.so_ky_hieu ? `Đã nhân bản dòng (${nextRow.so_ky_hieu})!` : 'Đã nhân bản dòng cuối!');
  } else if (currentMold === 'mlhs') {
    const rows = document.querySelectorAll('#mlhsBody tr');
    if (!rows.length) return addMlhsRow({}, true);
    const last = readMlvbRow(rows[rows.length - 1]);
    const nextRow = { ...last };
    addMlhsRow(nextRow, true);
    toast('Đã nhân bản dòng cuối!');
  } else if (currentMold === 'hop') {
    const rows = document.querySelectorAll('#hopBody tr');
    const last = rows[rows.length - 1];
    addHopRow({
      noi_dung: last?.querySelector('[data-k="noi_dung"]')?.value || '',
      so_dvbq: '',
    }, true);
  } else if (currentMold === 'bangke') {
    const rows = document.querySelectorAll('#bkBody tr:not(.group-row)');
    const last = rows[rows.length - 1];
    const obj = {};
    last?.querySelectorAll('[data-k]').forEach(el => { obj[el.dataset.k] = el.value; });
    obj.so_dvbq = '';
    addBkRow(obj, true);
  } else if (currentMold === 'dangay' || currentMold === 'nhanhop' || currentMold === 'nhanhop2') {
    document.getElementById('btnAddRow').click();
  }
  saveLocal();
}
document.getElementById('btnDupRow').onclick = duplicateLast;

// ---- Multi-Cell Selection (Word / Excel style: Drag, Shift+Click, Shift+Arrow, Copy/Paste/Delete) ----
const selState = {
  tbody: null,
  anchor: null,   // { r, c }
  focus: null,    // { r, c }
  dragging: false,
  movedToOtherCell: false,
};

function getCellCoords(el) {
  const td = el?.closest?.('td');
  const tr = td?.closest?.('tr');
  const tbody = tr?.parentElement;
  if (!td || !tr || !tbody || !['mlvbBody', 'mlhsBody', 'hopBody', 'bkBody'].includes(tbody.id)) return null;
  const rows = [...tbody.children];
  const r = rows.indexOf(tr);
  const areas = [...tr.querySelectorAll('.cell-area')];
  const area = td.querySelector('.cell-area');
  if (!area) return null;
  const c = areas.indexOf(area);
  return { tbody, tr, td, area, r, c };
}

function getSelectedCells() {
  if (!selState.tbody) return [];
  if (selState.colKey) {
    const rows = [...selState.tbody.children];
    const out = [];
    for (let r = 0; r < rows.length; r++) {
      if (rows[r].classList.contains('group-row')) continue;
      const area = rows[r].querySelector(`.cell-area[data-k="${selState.colKey}"]`);
      if (area) {
        out.push([{ td: area.closest('td'), area, r, c: 0 }]);
      }
    }
    return out;
  }
  if (!selState.anchor || !selState.focus) return [];
  let r1 = Math.min(selState.anchor.r, selState.focus.r);
  let r2 = Math.max(selState.anchor.r, selState.focus.r);
  let c1 = Math.min(selState.anchor.c, selState.focus.c);
  let c2 = Math.max(selState.anchor.c, selState.focus.c);
  const rows = [...selState.tbody.children];
  // Iteratively expand bounding box to include full span of any intersecting merged cell (Excel-style)
  let changed = true;
  let guard = 0;
  while (changed && guard++ < 20) {
    changed = false;
    for (let r = 0; r < rows.length; r++) {
      if (rows[r].classList.contains('group-row')) continue;
      const areas = [...rows[r].querySelectorAll('.cell-area')];
      for (let c = 0; c < areas.length; c++) {
        const td = areas[c].closest('td');
        if (!td || td.classList.contains('merged-hidden')) continue;
        const cs = td.colSpan || 1;
        const rs = td.rowSpan || 1;
        if (cs <= 1 && rs <= 1) continue;
        const mr2 = r + rs - 1;
        const mc2 = c + cs - 1;
        if (r <= r2 && mr2 >= r1 && c <= c2 && mc2 >= c1) {
          if (r < r1) { r1 = r; changed = true; }
          if (mr2 > r2) { r2 = mr2; changed = true; }
          if (c < c1) { c1 = c; changed = true; }
          if (mc2 > c2) { c2 = mc2; changed = true; }
        }
      }
    }
  }
  const out = [];
  for (let r = r1; r <= r2 && r < rows.length; r++) {
    const areas = [...rows[r].querySelectorAll('.cell-area')];
    const rowCells = [];
    for (let c = c1; c <= c2 && c < areas.length; c++) {
      const td = areas[c].closest('td');
      if (td && td.classList.contains('merged-hidden')) continue;
      rowCells.push({ td, area: areas[c], r, c });
    }
    if (rowCells.length) out.push(rowCells);
  }
  return out;
}

function getSelectedCellBounds() {
  if (!selState.tbody || !selState.anchor || !selState.focus) return null;
  const rows = [...selState.tbody.children];
  let r1 = Math.min(selState.anchor.r, selState.focus.r);
  let r2 = Math.max(selState.anchor.r, selState.focus.r);
  let c1 = Math.min(selState.anchor.c, selState.focus.c);
  let c2 = Math.max(selState.anchor.c, selState.focus.c);
  let changed = true;
  let guard = 0;
  while (changed && guard++ < 20) {
    changed = false;
    for (let r = 0; r < rows.length; r++) {
      if (rows[r].classList.contains('group-row')) continue;
      const areas = [...rows[r].querySelectorAll('.cell-area')];
      for (let c = 0; c < areas.length; c++) {
        const td = areas[c].closest('td');
        if (!td || td.classList.contains('merged-hidden')) continue;
        const cs = td.colSpan || 1;
        const rs = td.rowSpan || 1;
        if (cs <= 1 && rs <= 1) continue;
        const mr2 = r + rs - 1;
        const mc2 = c + cs - 1;
        if (r <= r2 && mr2 >= r1 && c <= c2 && mc2 >= c1) {
          if (r < r1) { r1 = r; changed = true; }
          if (mr2 > r2) { r2 = mr2; changed = true; }
          if (c < c1) { c1 = c; changed = true; }
          if (mc2 > c2) { c2 = mc2; changed = true; }
        }
      }
    }
  }
  return { tbody: selState.tbody, rows, r1, r2, c1, c2 };
}

function mergeOrUnmergeSelectedCells() {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
    return toast('Chức năng gộp ô chỉ áp dụng cho bảng biểu (MLVB, MLHS, Hộp, Bảng kê)!');
  }
  const tbody = getTbodyForMold(currentMold);
  if (!tbody) return;
  let bounds = getSelectedCellBounds();
  if (!bounds && activeCursorEl && tbody.contains(activeCursorEl)) {
    const pos = getCellCoords(activeCursorEl);
    if (pos) {
      selState.tbody = tbody;
      selState.anchor = { r: pos.r, c: pos.c };
      selState.focus = { r: pos.r, c: pos.c };
      selState.colKey = null;
      bounds = getSelectedCellBounds();
    }
  }
  if (!bounds) {
    return toast('Hãy chọn ít nhất 2 ô để gộp, hoặc 1 ô đã gộp để tách!');
  }
  const { rows, r1, r2, c1, c2 } = bounds;
  for (let r = r1; r <= r2 && r < rows.length; r++) {
    if (rows[r].classList.contains('group-row')) {
      return toast('Không thể gộp qua dòng tiêu đề nhóm!');
    }
  }
  const grid = getSelectedCells();
  const visibleCells = grid.flat();
  if (visibleCells.length === 1) {
    const only = visibleCells[0];
    const cs = only.td.colSpan || 1;
    const rs = only.td.rowSpan || 1;
    if (cs > 1 || rs > 1) {
      recordSnapshot(true);
      only.td.colSpan = 1;
      only.td.rowSpan = 1;
      for (let rr = only.r; rr < only.r + rs && rr < rows.length; rr++) {
        const targetAreas = [...rows[rr].querySelectorAll('.cell-area')];
        for (let cc = only.c; cc < only.c + cs && cc < targetAreas.length; cc++) {
          const td = targetAreas[cc]?.closest('td');
          if (td) td.classList.remove('merged-hidden');
        }
      }
      batchAutoResize(tbody);
      saveLocal();
      recordSnapshot(true);
      renderCellSelection();
      syncRibbonFromEl(only.area);
      return toast('Đã tách ô!');
    }
    return toast('Hãy chọn ít nhất 2 ô để gộp!');
  }

  const totalSlots = (r2 - r1 + 1) * (c2 - c1 + 1);
  if (totalSlots < 2) return toast('Hãy chọn ít nhất 2 ô để gộp!');

  recordSnapshot(true);
  // First unmerge any existing merged cells inside (r1..r2, c1..c2)
  for (let rr = r1; rr <= r2 && rr < rows.length; rr++) {
    const targetAreas = [...rows[rr].querySelectorAll('.cell-area')];
    for (let cc = c1; cc <= c2 && cc < targetAreas.length; cc++) {
      const td = targetAreas[cc]?.closest('td');
      if (td) {
        td.colSpan = 1;
        td.rowSpan = 1;
        td.classList.remove('merged-hidden');
      }
    }
  }

  // Collect non-empty text in row-major order into anchor (r1, c1)
  const parts = [];
  let anchorArea = null;
  let anchorTd = null;
  for (let rr = r1; rr <= r2 && rr < rows.length; rr++) {
    const targetAreas = [...rows[rr].querySelectorAll('.cell-area')];
    for (let cc = c1; cc <= c2 && cc < targetAreas.length; cc++) {
      const area = targetAreas[cc];
      const val = String(area?.value || '').trim();
      if (val) parts.push(val);
      if (rr === r1 && cc === c1) {
        anchorArea = area;
        anchorTd = area?.closest('td') || null;
      } else if (area) {
        area.value = '';
      }
    }
  }
  if (!anchorTd || !anchorArea) return;
  anchorArea.value = parts.join('\n');
  const maxCols = rows[r1].querySelectorAll('.cell-area').length;
  const cs = Math.max(1, Math.min(c2 - c1 + 1, maxCols - c1));
  const rs = Math.max(1, Math.min(r2 - r1 + 1, rows.length - r1));
  anchorTd.colSpan = cs;
  anchorTd.rowSpan = rs;
  for (let rr = r1; rr < r1 + rs && rr < rows.length; rr++) {
    const targetAreas = [...rows[rr].querySelectorAll('.cell-area')];
    for (let cc = c1; cc < c1 + cs && cc < targetAreas.length; cc++) {
      if (rr === r1 && cc === c1) continue;
      const slaveTd = targetAreas[cc]?.closest('td');
      if (slaveTd) slaveTd.classList.add('merged-hidden');
    }
  }
  activeCursorEl = anchorArea;
  selState.anchor = { r: r1, c: c1 };
  selState.focus = { r: r1, c: c1 };
  selState.colKey = null;
  batchAutoResize(tbody);
  saveLocal();
  recordSnapshot(true);
  renderCellSelection();
  syncRibbonFromEl(anchorArea);
  toast(`Đã gộp ${cs * rs} ô!`);
}

document.getElementById('btnMergeCells')?.addEventListener('click', mergeOrUnmergeSelectedCells);

function clearCellSelection() {
  document.querySelectorAll('td.cell-selected').forEach(td => td.classList.remove('cell-selected'));
  selState.tbody = null;
  selState.anchor = null;
  selState.focus = null;
  selState.colKey = null;
}

function selectEntireTableColumn(mold = currentMold, colKey = '') {
  if (!colKey) return false;
  const tbody = getTbodyForMold(mold);
  if (!tbody) return false;
  const areas = [...tbody.querySelectorAll(`tr:not(.group-row) .cell-area[data-k="${colKey}"]`)];
  if (!areas.length) return false;
  clearCellSelection();
  selState.tbody = tbody;
  selState.colKey = colKey;
  const firstPos = getCellCoords(areas[0]);
  const lastPos = getCellCoords(areas[areas.length - 1]);
  if (firstPos) {
    selState.anchor = { r: firstPos.r, c: firstPos.c };
    selState.focus = { r: lastPos ? lastPos.r : firstPos.r, c: firstPos.c };
  }
  activeCursorEl = areas[0];
  renderCellSelection();
  syncRibbonFromEl(areas[0]);
  toast(`Đã chọn toàn bộ cột (${areas.length} ô) — bấm Ctrl+J hoặc nút định dạng để áp dụng`);
  return true;
}

function justifyEntireCurrentColumn() {
  const colKey = activeCursorEl?.dataset?.k
    || selState.colKey
    || getSelectedCells()[0]?.[0]?.area?.dataset?.k
    || '';
  if (!colKey) {
    return toast('Hãy bấm vào 1 ô trong cột muốn căn đều trước!');
  }
  if (!selectEntireTableColumn(currentMold, colKey)) {
    return toast('Không tìm thấy cột để căn đều!');
  }
  applyFormatChange(() => ({ align: 'justify' }));
}

function renderCellSelection() {
  document.querySelectorAll('td.cell-selected').forEach(td => td.classList.remove('cell-selected'));
  const grid = getSelectedCells();
  const total = grid.reduce((s, row) => s + row.length, 0);
  if (total <= 1) return; // Single cell uses normal caret editing
  grid.forEach(row => row.forEach(cell => cell.td.classList.add('cell-selected')));
}

function isMultiSelected() {
  const grid = getSelectedCells();
  return grid.reduce((s, row) => s + row.length, 0) > 1;
}

document.addEventListener('mousedown', (e) => {
  if (e.button !== 0) return;
  const pos = getCellCoords(e.target);
  if (!pos) {
    if (!e.target.closest('.modal, #headerRibbon, .unified-bar, .topbar, .color-popup, .rb-menu, .rb-lh-menu, .rb-size-menu, .rb-font-menu, .rb-justify-menu, .col-num-cell')) {
      clearCellSelection();
    }
    return;
  }
  if (e.shiftKey && selState.tbody === pos.tbody && selState.anchor) {
    e.preventDefault();
    selState.focus = { r: pos.r, c: pos.c };
    renderCellSelection();
    return;
  }
  clearCellSelection();
  selState.tbody = pos.tbody;
  selState.anchor = { r: pos.r, c: pos.c };
  selState.focus = { r: pos.r, c: pos.c };
  selState.dragging = true;
  selState.movedToOtherCell = false;
});

document.addEventListener('mouseover', (e) => {
  if (!selState.dragging || !selState.anchor) return;
  const pos = getCellCoords(e.target);
  if (!pos || pos.tbody !== selState.tbody) return;
  if (pos.r !== selState.anchor.r || pos.c !== selState.anchor.c) {
    selState.movedToOtherCell = true;
    document.body.classList.add('is-selecting-cells');
    window.getSelection?.().removeAllRanges?.();
  }
  if (selState.movedToOtherCell) {
    selState.focus = { r: pos.r, c: pos.c };
    renderCellSelection();
  }
});

document.addEventListener('mouseup', () => {
  if (selState.dragging) {
    selState.dragging = false;
    document.body.classList.remove('is-selecting-cells');
    if (selState.movedToOtherCell) {
      window.getSelection?.().removeAllRanges?.();
    }
  }
});

// Copy: multi-cell selection as TSV, OR entire focused table cell when caret is blinking (no text highlighted)
document.addEventListener('copy', (e) => {
  if (isMultiSelected()) {
    e.preventDefault();
    const grid = getSelectedCells();
    const tsv = grid.map(row => row.map(cell => stripBreakProtectChars(cell.area.value).replace(/\t/g, ' ')).join('\t')).join('\n');
    e.clipboardData.setData('text/plain', tsv);
    toast(`Đã copy ${grid.reduce((s, r) => s + r.length, 0)} ô!`);
    return;
  }
  const el = document.activeElement;
  if (el && (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') && el.closest('.word-table td, .word-table th')) {
    const hasTextSel = (typeof el.selectionStart === 'number' && el.selectionStart !== el.selectionEnd);
    if (!hasTextSel) {
      e.preventDefault();
      e.clipboardData.setData('text/plain', stripBreakProtectChars(el.value || ''));
      toast('Đã sao chép ô!');
    } else {
      const selStr = (el.value || '').slice(el.selectionStart, el.selectionEnd);
      if (/[\u00A0\u2011\u2060]/.test(selStr)) {
        e.preventDefault();
        e.clipboardData.setData('text/plain', stripBreakProtectChars(selStr));
      }
    }
  }
});

// Cut: multi-cell selection as TSV + clear, OR entire focused table cell when caret is blinking (no text highlighted)
document.addEventListener('cut', (e) => {
  if (isMultiSelected()) {
    e.preventDefault();
    recordSnapshot(true);
    const grid = getSelectedCells();
    const tsv = grid.map(row => row.map(cell => stripBreakProtectChars(cell.area.value).replace(/\t/g, ' ')).join('\t')).join('\n');
    e.clipboardData.setData('text/plain', tsv);
    grid.forEach(row => row.forEach(cell => {
      cell.area.value = '';
      cell.area.dispatchEvent(new Event('input', { bubbles: true }));
    }));
    saveLocal();
    recordSnapshot(true);
    toast(`Đã cắt ${grid.reduce((s, r) => s + r.length, 0)} ô!`);
    return;
  }
  const el = document.activeElement;
  if (el && (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') && el.closest('.word-table td, .word-table th')) {
    const hasTextSel = (typeof el.selectionStart === 'number' && el.selectionStart !== el.selectionEnd);
    if (!hasTextSel) {
      e.preventDefault();
      recordSnapshot(true);
      e.clipboardData.setData('text/plain', stripBreakProtectChars(el.value || ''));
      el.value = '';
      el.dispatchEvent(new Event('input', { bubbles: true }));
      saveLocal();
      recordSnapshot(true);
      toast('Đã cắt ô!');
    } else {
      const start = el.selectionStart;
      const end = el.selectionEnd;
      const selStr = (el.value || '').slice(start, end);
      if (/[\u00A0\u2011\u2060]/.test(selStr)) {
        e.preventDefault();
        recordSnapshot(true);
        e.clipboardData.setData('text/plain', stripBreakProtectChars(selStr));
        el.value = el.value.slice(0, start) + el.value.slice(end);
        el.setSelectionRange(start, start);
        el.dispatchEvent(new Event('input', { bubbles: true }));
        saveLocal();
        recordSnapshot(true);
      }
    }
  }
});

// Paste into multi-cell selection (fill all selected cells if 1 value, or paste matrix!)
document.addEventListener('paste', (e) => {
  const pos = getCellCoords(e.target);
  const multi = isMultiSelected();
  if (!multi && !pos) return;
  const text = e.clipboardData?.getData('text/plain') || '';
  if (!text) return;

  const lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
  const matrix = lines.map(l => l.split('\t'));
  const isSingleVal = (matrix.length === 1 && matrix[0].length === 1);

  if (multi && isSingleVal) {
    // Fill every selected cell with the single copied value (e.g. "BC" or "ĐUCCQ ĐẢNG")
    e.preventDefault();
    const val = matrix[0][0];
    const grid = getSelectedCells();
    grid.forEach(row => row.forEach(cell => {
      cell.area.value = val;
      autoResize(cell.area);
    }));
    saveLocal();
    toast(`Đã điền vào ${grid.reduce((s, r) => s + r.length, 0)} ô!`);
    return;
  }

  if (matrix.length > 1 || matrix[0].length > 1) {
    // Matrix paste starting from top-left selected cell (or focused cell)
    e.preventDefault();
    const tbody = multi ? selState.tbody : pos.tbody;
    const startR = multi ? Math.min(selState.anchor.r, selState.focus.r) : pos.r;
    const startC = multi ? Math.min(selState.anchor.c, selState.focus.c) : pos.c;

    // Auto-add missing rows if pasted matrix exceeds current row count
    while (tbody.children.length < startR + matrix.length) {
      if (tbody.id === 'mlvbBody') addMlvbRow({});
      else if (tbody.id === 'mlhsBody') addMlhsRow({});
      else if (tbody.id === 'hopBody') addHopRow({});
      else if (tbody.id === 'bkBody') addBkRow({});
      else break;
    }
    const rows = [...tbody.children];
    for (let dr = 0; dr < matrix.length; dr++) {
      const tr = rows[startR + dr];
      if (!tr) break;
      const areas = [...tr.querySelectorAll('.cell-area')];
      for (let dc = 0; dc < matrix[dr].length; dc++) {
        const target = areas[startC + dc];
        if (!target) break;
        target.value = matrix[dr][dc];
        autoResize(target);
      }
    }
    saveLocal();
    toast(`Đã dán ${matrix.length} dòng vào bảng!`);
  }
});

document.addEventListener('keydown', (e) => {
  if (e.ctrlKey && e.shiftKey && !e.altKey && !e.metaKey && e.key.toLowerCase() === 'j') {
    e.preventDefault();
    justifyEntireCurrentColumn();
    return;
  }
  if (e.ctrlKey && !e.shiftKey && !e.altKey && !e.metaKey && e.key.toLowerCase() === 'j') {
    const active = document.activeElement;
    if (isMultiSelected() || (active && active.closest && active.closest('.paper'))) {
      e.preventDefault();
      document.querySelector('#headerRibbon [data-align="justify"]')?.click();
      return;
    }
  }
  if (e.ctrlKey && !e.shiftKey && e.key.toLowerCase() === 'z') {
    e.preventDefault();
    performUndo();
    return;
  }
  if (e.ctrlKey && (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))) {
    e.preventDefault();
    performRedo();
    return;
  }
  if (e.ctrlKey && e.key.toLowerCase() === 'd') {
    e.preventDefault();
    recordSnapshot(true);
    duplicateLast();
    recordSnapshot(true);
    return;
  }

  // Delete / Backspace clears all multi-selected cells; Escape clears selection
  if (isMultiSelected()) {
    if (e.key === 'Escape') {
      clearCellSelection();
      return;
    }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      const grid = getSelectedCells();
      grid.forEach(row => row.forEach(cell => {
        cell.area.value = '';
        autoResize(cell.area);
      }));
      saveLocal();
      toast(`Đã xóa nội dung ${grid.reduce((s, r) => s + r.length, 0)} ô!`);
      return;
    }
  }

  // Excel/Word-style Arrow Key navigation (+ Shift+Arrow to extend multi-cell selection!)
  const el = e.target;
  if (!el || !el.classList?.contains('cell-area')) return;
  if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) return;

  const pos = getCellCoords(el);
  if (!pos) return;
  const { tbody, tr, r, c } = pos;

  if (e.shiftKey) {
    e.preventDefault();
    if (selState.tbody !== tbody || !selState.anchor) {
      selState.tbody = tbody;
      selState.anchor = { r, c };
      selState.focus = { r, c };
    }
    const rowsCount = tbody.children.length;
    const colsCount = tr.querySelectorAll('.cell-area').length;
    let nr = selState.focus.r;
    let nc = selState.focus.c;
    if (e.key === 'ArrowUp') nr = Math.max(0, nr - 1);
    if (e.key === 'ArrowDown') nr = Math.min(rowsCount - 1, nr + 1);
    if (e.key === 'ArrowLeft') nc = Math.max(0, nc - 1);
    if (e.key === 'ArrowRight') nc = Math.min(colsCount - 1, nc + 1);
    selState.focus = { r: nr, c: nc };
    renderCellSelection();
    return;
  }

  const cellsInRow = [...tr.querySelectorAll('.cell-area')];
  const colIdx = cellsInRow.indexOf(el);
  const val = el.value || '';
  const start = el.selectionStart ?? 0;
  const end = el.selectionEnd ?? 0;
  const allSelected = (start === 0 && end === val.length);
  const forceJump = e.ctrlKey;

  if (e.key === 'ArrowLeft') {
    if (forceJump || (start === 0 && end === 0) || allSelected) {
      const prevCell = cellsInRow[colIdx - 1];
      if (prevCell) {
        e.preventDefault();
        clearCellSelection();
        prevCell.focus();
        prevCell.setSelectionRange(prevCell.value.length, prevCell.value.length);
      }
    }
  } else if (e.key === 'ArrowRight') {
    if (forceJump || (start === val.length && end === val.length) || allSelected) {
      const nextCell = cellsInRow[colIdx + 1];
      if (nextCell) {
        e.preventDefault();
        clearCellSelection();
        nextCell.focus();
        nextCell.setSelectionRange(0, 0);
      }
    }
  } else if (e.key === 'ArrowUp') {
    const beforeCursor = val.slice(0, start);
    const onFirstLine = !beforeCursor.includes('\n');
    if (forceJump || onFirstLine || allSelected) {
      const prevTr = tr.previousElementSibling;
      if (prevTr) {
        const targetCells = [...prevTr.querySelectorAll('.cell-area')];
        const target = targetCells[Math.min(colIdx, targetCells.length - 1)];
        if (target) {
          e.preventDefault();
          clearCellSelection();
          target.focus();
          target.setSelectionRange(target.value.length, target.value.length);
        }
      }
    }
  } else if (e.key === 'ArrowDown') {
    const afterCursor = val.slice(end);
    const onLastLine = !afterCursor.includes('\n');
    if (forceJump || onLastLine || allSelected) {
      const nextTr = tr.nextElementSibling;
      if (nextTr) {
        const targetCells = [...nextTr.querySelectorAll('.cell-area')];
        const target = targetCells[Math.min(colIdx, targetCells.length - 1)];
        if (target) {
          e.preventDefault();
          clearCellSelection();
          target.focus();
          target.setSelectionRange(target.value.length, target.value.length);
        }
      }
    }
  }
});

function parseDateSortKey(raw) {
  const s = String(raw || '').trim();
  if (!s) return Infinity;
  // 1. dd/mm/yyyy (only compare Year & Month, ignore Day per archival convention)
  const mFull = s.match(/(\d{1,2})\s*[/.\-\\]+\s*(\d{1,2})\s*[/.\-\\]+\s*(\d{2,4})/);
  if (mFull) {
    const mm = parseInt(mFull[2], 10);
    let yy = parseInt(mFull[3], 10);
    if (mFull[3].length === 2) yy += 2000;
    return yy * 100 + mm;
  }
  // 2. mm/yyyy or mm//yyyy
  const mMonth = s.match(/(\d{1,2})\s*[/.\-\\]+\s*(\d{4})/);
  if (mMonth) {
    return parseInt(mMonth[2], 10) * 100 + parseInt(mMonth[1], 10);
  }
  // 3. yyyy
  const mYear = s.match(/\b(19\d{2}|20\d{2})\b/);
  if (mYear) {
    return parseInt(mYear[1], 10) * 100;
  }
  return Infinity - 1;
}

function parseDocNumKey(skh) {
  const m = String(skh || '').trim().match(/^(\d+)/);
  return m ? parseInt(m[1], 10) : Infinity;
}

function parseDocCodeParts(skh) {
  const s = String(skh || '').trim();
  if (!s) return { num: Infinity, sub: '', suffix: '' };
  // Match leading number + optional attached sub-letter (e.g. 161, 161a, 161b, 161đ, 161a-QĐ/ĐU)
  const m = s.match(/^(\d+)([a-zA-ZÀ-ỹ]*)(.*)$/);
  if (m) {
    return {
      num: parseInt(m[1], 10),
      sub: (m[2] || '').toLowerCase(),
      suffix: (m[3] || '').trim().toLowerCase(),
    };
  }
  return { num: Infinity - 1, sub: '', suffix: s.toLowerCase() };
}

function cmpDateKey(a, b, dir = 1) {
  const aValid = Number.isFinite(a) && a < Infinity - 1;
  const bValid = Number.isFinite(b) && b < Infinity - 1;
  if (!aValid && !bValid) return 0;
  if (!aValid) return 1; // Blank/invalid dates ALWAYS stay at the bottom
  if (!bValid) return -1;
  return (a - b) * dir;
}

function cmpDocParts(a, b, dir = 1) {
  const aValid = Number.isFinite(a.num) && a.num < Infinity - 1;
  const bValid = Number.isFinite(b.num) && b.num < Infinity - 1;
  if (!aValid && !bValid) return a.suffix.localeCompare(b.suffix, 'vi', { numeric: true }) * dir;
  if (!aValid) return 1; // Empty doc/case numbers ALWAYS stay at the bottom
  if (!bValid) return -1;
  if (a.num !== b.num) return (a.num - b.num) * dir;
  // Base number (sub='') ALWAYS comes before lettered sub-numbers ('a' < 'b' < 'c' < 'd' < 'đ')
  if (a.sub !== b.sub) {
    if (!a.sub) return -1 * dir;
    if (!b.sub) return 1 * dir;
    return a.sub.localeCompare(b.sub, 'vi') * dir;
  }
  return a.suffix.localeCompare(b.suffix, 'vi', { numeric: true }) * dir;
}

// Next click direction per mold (1 = asc ↑, -1 = desc ↓) — action buttons, NOT sticky switches!
const nextDateDirByMold = { mlvb: 1, mlhs: 1, bangke: 1 };
const nextDocDirByMold = { mlvb: 1, mlhs: 1 };
const lastDateSortByMold = { mlvb: 0, mlhs: 0, bangke: 0 }; // 0 = none, 1 = asc, -1 = desc

function syncSortButtonsUI(mold = currentMold) {
  const dBtn = document.getElementById('btnSortDate');
  const nBtn = document.getElementById('btnSortDocNum');
  // Never leave sticky blue "switch" state on action buttons
  dBtn?.classList.remove('strip-active');
  nBtn?.classList.remove('strip-active');
  const dLbl = document.getElementById('lblSortDate');
  if (dLbl) dLbl.textContent = (nextDateDirByMold[mold] === -1) ? 'Xếp ngày ↓' : 'Xếp ngày ↑';
  const nLbl = document.getElementById('lblSortDocNum');
  if (nLbl) {
    const base = mold === 'mlhs' ? 'Xếp số HS' : 'Xếp số KH';
    nLbl.textContent = (nextDocDirByMold[mold] === -1) ? `${base} ↓` : `${base} ↑`;
  }
}

function isRowBlank(r, keys) {
  return !keys.some(k => String(r[k] || '').trim() !== '');
}

document.getElementById('btnSortDate').onclick = () => {
  if (currentMold !== 'mlvb' && currentMold !== 'mlhs' && currentMold !== 'bangke') return;
  recordSnapshot(true);
  const saved = collectPayload(currentMold);
  const rows = saved.rows || [];
  const dir = nextDateDirByMold[currentMold] || 1;
  const dirTxt = dir === 1 ? 'tăng dần (cũ → mới) ↑' : 'giảm dần (mới → cũ) ↓';

  if (currentMold === 'mlvb') {
    const dataKeys = (saved.columns || []).filter(c => !c.is_stt).map(c => c.key);
    const nonEmpty = [];
    const empty = [];
    rows.forEach((r, idx) => {
      if (isRowBlank(r, dataKeys)) empty.push(r);
      else nonEmpty.push({ r, idx, dk: parseDateSortKey(r.ngay_thang), dp: parseDocCodeParts(r.so_ky_hieu) });
    });
    if (nonEmpty.length < 2) return toast('Cần ít nhất 2 dòng có dữ liệu để sắp xếp!');
    nonEmpty.sort((a, b) => cmpDateKey(a.dk, b.dk, dir) || cmpDocParts(a.dp, b.dp, dir) || (a.idx - b.idx));
    saved.rows = [...nonEmpty.map(x => x.r), ...empty];
    applyPayload('mlvb', saved);
    lastDateSortByMold.mlvb = dir;
    nextDateDirByMold.mlvb = -dir;
    syncSortButtonsUI('mlvb');
    saveLocal(true);
    recordSnapshot(true);
    toast(`Đã sắp xếp ${nonEmpty.length} văn bản theo Ngày tháng ${dirTxt}!`);
  } else if (currentMold === 'mlhs') {
    const dataKeys = (saved.columns || []).filter(c => !c.is_stt).map(c => c.key);
    const nonEmpty = [];
    const empty = [];
    rows.forEach((r, idx) => {
      if (isRowBlank(r, dataKeys)) empty.push(r);
      else nonEmpty.push({ r, idx, dk: parseDateSortKey(r.thoi_gian), hop: parseDocCodeParts(r.hop), hs: parseDocCodeParts(r.so_hoso) });
    });
    if (nonEmpty.length < 2) return toast('Cần ít nhất 2 hồ sơ có dữ liệu để sắp xếp!');
    nonEmpty.sort((a, b) => cmpDateKey(a.dk, b.dk, dir) || cmpDocParts(a.hop, b.hop, dir) || cmpDocParts(a.hs, b.hs, dir) || (a.idx - b.idx));
    saved.rows = [...nonEmpty.map(x => x.r), ...empty];
    applyPayload('mlhs', saved);
    renumberMlhsSoHoSo();
    lastDateSortByMold.mlhs = dir;
    nextDateDirByMold.mlhs = -dir;
    syncSortButtonsUI('mlhs');
    saveLocal(true);
    recordSnapshot(true);
    toast(`Đã sắp xếp ${nonEmpty.length} hồ sơ theo Thời gian ${dirTxt}!`);
  } else if (currentMold === 'bangke') {
    const dataKeys = (saved.columns || []).map(c => c.key);
    const result = [];
    let bucket = [];
    const flushBucket = () => {
      if (!bucket.length) return;
      const nonEmpty = [];
      const empty = [];
      bucket.forEach((r, idx) => {
        if (isRowBlank(r, dataKeys)) empty.push(r);
        else nonEmpty.push({ r, idx, dk: parseDateSortKey(r.ngay) });
      });
      nonEmpty.sort((a, b) => cmpDateKey(a.dk, b.dk, dir) || (a.idx - b.idx));
      result.push(...nonEmpty.map(x => x.r), ...empty);
      bucket = [];
    };
    rows.forEach(r => {
      if (r.is_group) {
        flushBucket();
        result.push(r);
      } else {
        bucket.push(r);
      }
    });
    flushBucket();
    saved.rows = result;
    applyPayload('bangke', saved);
    lastDateSortByMold.bangke = dir;
    nextDateDirByMold.bangke = -dir;
    syncSortButtonsUI('bangke');
    saveLocal(true);
    recordSnapshot(true);
    toast(`Đã sắp xếp các ĐVBQ theo Ngày bắt đầu ${dirTxt}!`);
  }
};

document.getElementById('btnSortDocNum')?.addEventListener('click', () => {
  if (currentMold !== 'mlvb' && currentMold !== 'mlhs') return;
  recordSnapshot(true);
  const saved = collectPayload(currentMold);
  const rows = saved.rows || [];
  const dataKeys = (saved.columns || []).filter(c => !c.is_stt).map(c => c.key);
  const dir = nextDocDirByMold[currentMold] || 1;
  const dateDir = lastDateSortByMold[currentMold] || 0;
  const dirTxt = dir === 1 ? 'tăng dần ↑' : 'giảm dần ↓';

  if (currentMold === 'mlvb') {
    const nonEmpty = [];
    const empty = [];
    rows.forEach((r, idx) => {
      if (isRowBlank(r, dataKeys)) empty.push(r);
      else nonEmpty.push({ r, idx, dk: parseDateSortKey(r.ngay_thang), dp: parseDocCodeParts(r.so_ky_hieu) });
    });
    if (nonEmpty.length < 2) return toast('Cần ít nhất 2 văn bản có dữ liệu để sắp xếp!');
    if (dateDir !== 0) {
      nonEmpty.sort((a, b) => cmpDateKey(a.dk, b.dk, dateDir) || cmpDocParts(a.dp, b.dp, dir) || (a.idx - b.idx));
    } else {
      nonEmpty.sort((a, b) => cmpDocParts(a.dp, b.dp, dir) || cmpDateKey(a.dk, b.dk, dir) || (a.idx - b.idx));
    }
    saved.rows = [...nonEmpty.map(x => x.r), ...empty];
    applyPayload('mlvb', saved);
    nextDocDirByMold.mlvb = -dir;
    syncSortButtonsUI('mlvb');
    saveLocal(true);
    recordSnapshot(true);
    toast(dateDir !== 0
      ? `Đã xếp ${nonEmpty.length} VB theo Ngày tháng → Số, ký hiệu ${dirTxt}!`
      : `Đã sắp xếp ${nonEmpty.length} VB theo Số, ký hiệu ${dirTxt}!`);
  } else if (currentMold === 'mlhs') {
    const nonEmpty = [];
    const empty = [];
    rows.forEach((r, idx) => {
      if (isRowBlank(r, dataKeys)) empty.push(r);
      else nonEmpty.push({
        r, idx,
        dk: parseDateSortKey(r.thoi_gian),
        hop: parseDocCodeParts(r.hop),
        hs: parseDocCodeParts(r.so_hoso),
      });
    });
    if (nonEmpty.length < 2) return toast('Cần ít nhất 2 hồ sơ có dữ liệu để sắp xếp!');
    lastDateSortByMold.mlhs = 0;
    nonEmpty.sort((a, b) => cmpDocParts(a.hs, b.hs, dir) || cmpDocParts(a.hop, b.hop, dir) || cmpDateKey(a.dk, b.dk, dir) || (a.idx - b.idx));
    saved.rows = [...nonEmpty.map(x => x.r), ...empty];
    applyPayload('mlhs', saved);
    nextDocDirByMold.mlhs = -dir;
    syncSortButtonsUI('mlhs');
    saveLocal(true);
    recordSnapshot(true);
    toast(`Đã sắp xếp ${nonEmpty.length} hồ sơ theo Số, ký hiệu hồ sơ ${dirTxt}!`);
  }
});

document.getElementById('btnClearSheet').onclick = () => {
  if (!confirm('Xóa trống dữ liệu trên tờ hiện tại để nhập mới?')) return;
  setActiveMoldDraft(currentMold, null, '');
  // Detach active loadedSheet so clearing local sheet NEVER syncs a mass-delete to Google Sheets!
  if (typeof gsState !== 'undefined') {
    gsState.loadedSheet = '';
    gsState.dirtyIds.clear();
    gsState.deletedIds.clear();
    gsState.baseRowMap.clear();
  }
  applyPayload(currentMold, {});
  saveLocal();
  toast('Đã làm mới khuôn (không ảnh hưởng dữ liệu trên Google Sheets)!');
};

// ---- Print Support (1-sided, Manual 2-sided Odd/Even, Auto-Duplex, Portrait/Landscape) ----
const ORIENT_STORE_KEY = 'chinhly_orientations_v2';
const DEFAULT_ORIENTATIONS = {
  mlvb: 'portrait',
  mlhs: 'portrait',
  hop: 'portrait',
  bangke: 'landscape',
  bia: 'landscape',
  biahoso: 'portrait',
  dangay: 'portrait',
  nhanhop: 'portrait',
  nhanhop2: 'portrait',
};
let moldOrientations = {};
try {
  const savedOri = JSON.parse(localStorage.getItem(ORIENT_STORE_KEY) || '{}');
  if (savedOri && typeof savedOri === 'object') moldOrientations = savedOri;
} catch (_) {}

function detectNaturalMoldOrientation(mold = currentMold) {
  if (DEFAULT_ORIENTATIONS[mold]) return DEFAULT_ORIENTATIONS[mold];
  const sheet = document.getElementById(`sheet-${mold}`);
  if (sheet && sheet.classList.contains('paper-landscape')) return 'landscape';
  return 'portrait';
}

function getMoldOrientation(mold = currentMold) {
  return moldOrientations[mold] || detectNaturalMoldOrientation(mold);
}

const PAGE_NUM_STORE_KEY = 'chinhly_page_numbers_v1';
const DEFAULT_PAGE_NUMBERS = {
  mlvb: true,
  mlhs: true,
  hop: true,
  bangke: true,
  bia: false,
  biahoso: false,
  dangay: false,
  nhanhop: false,
  nhanhop2: false,
};
let moldPageNumbers = {};
try {
  const savedPn = JSON.parse(localStorage.getItem(PAGE_NUM_STORE_KEY) || '{}');
  if (savedPn && typeof savedPn === 'object') moldPageNumbers = savedPn;
} catch (_) {}

function getMoldPageNumbers(mold = currentMold) {
  if (typeof moldPageNumbers[mold] === 'boolean') return moldPageNumbers[mold];
  return Boolean(DEFAULT_PAGE_NUMBERS[mold]);
}

const ORIENT_ICONS = {
  portrait: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M6 2h8l4 4v16H6z"/><polyline points="14 2 14 6 18 6"/></svg>',
  landscape: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 6h20v8l-4 4H2z"/><polyline points="18 18 18 14 22 14"/></svg>',
};

const PAPER_SIZES = {
  A4:     { label: 'A4',     wCm: 21.0, hCm: 29.7, cssSize: 'A4' },
  A3:     { label: 'A3',     wCm: 29.7, hCm: 42.0, cssSize: 'A3' },
  A5:     { label: 'A5',     wCm: 14.8, hCm: 21.0, cssSize: 'A5' },
  Letter: { label: 'Letter', wCm: 21.6, hCm: 27.9, cssSize: 'letter' },
  Legal:  { label: 'Legal',  wCm: 21.6, hCm: 35.6, cssSize: 'legal' },
  B4:     { label: 'B4',     wCm: 25.0, hCm: 35.3, cssSize: '250mm 353mm' },
  B5:     { label: 'B5',     wCm: 17.6, hCm: 25.0, cssSize: '176mm 250mm' },
};
const PAPER_SIZE_STORE_KEY = 'chinhly_paper_size';

function getPagePaperSizeKey() {
  try {
    const saved = localStorage.getItem(PAPER_SIZE_STORE_KEY);
    if (saved && PAPER_SIZES[saved]) return saved;
  } catch (_) {}
  return 'A4';
}

function getPagePaperSize() {
  return PAPER_SIZES[getPagePaperSizeKey()] || PAPER_SIZES.A4;
}

function applyOrientationUI(mold = currentMold) {
  const ori = getMoldOrientation(mold);
  const isLand = ori === 'landscape';
  setPrintPageOrientation(isLand);
  if (mold === 'nhanhop2' && typeof applyNh2CardSizeCm === 'function') {
    const sz = getNh2CardSizeCm();
    applyNh2CardSizeCm(sz.w, sz.h, false);
  }

  const pKey = getPagePaperSizeKey();
  const p = PAPER_SIZES[pKey] || PAPER_SIZES.A4;
  const sheet = document.getElementById(`sheet-${mold}`);
  if (sheet) {
    sheet.classList.toggle('paper-landscape', isLand);
    sheet.classList.toggle('paper-portrait', !isLand);
    if (pKey === 'A4') {
      sheet.style.width = '';
      sheet.style.minHeight = '';
    } else {
      const wCm = isLand ? p.hCm : p.wCm;
      const hCm = isLand ? p.wCm : p.hCm;
      sheet.style.width = `${wCm}cm`;
      sheet.style.minHeight = `${hCm}cm`;
    }
  }

  const trigIcon = document.getElementById('orientTriggerIcon');
  const trigLbl = document.getElementById('orientTriggerLabel');
  if (trigIcon) trigIcon.innerHTML = ORIENT_ICONS[ori] || ORIENT_ICONS.portrait;
  if (trigLbl) trigLbl.textContent = isLand ? 'Landscape Orientation (Khổ ngang)' : 'Portrait Orientation (Khổ dọc)';

  document.querySelectorAll('#orientMenu .orient-opt').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.orient === ori);
  });
  if (typeof syncPageSetupPopoverUI === 'function') syncPageSetupPopoverUI();
}

document.getElementById('btnOrientTrigger').onclick = (e) => {
  e.stopPropagation();
  document.getElementById('orientMenu').classList.toggle('hidden');
};
document.addEventListener('click', (e) => {
  if (!e.target.closest('#orientWrap')) {
    document.getElementById('orientMenu')?.classList.add('hidden');
  }
});
document.querySelectorAll('#orientMenu .orient-opt').forEach(btn => {
  btn.onclick = () => {
    const ori = btn.dataset.orient;
    moldOrientations[currentMold] = ori;
    try { localStorage.setItem(ORIENT_STORE_KEY, JSON.stringify(moldOrientations)); } catch (_) {}
    document.getElementById('orientMenu').classList.add('hidden');
    applyOrientationUI(currentMold);
    loadPrintPreviewAndInfo();
    toast(ori === 'landscape' ? 'Đã chuyển sang Khổ ngang (Landscape)' : 'Đã chuyển sang Khổ dọc (Portrait)');
  };
});

// ---- Customizable Print & Word Page Margins (cm) ----
let pageMarginsCm = { left: 1.5, right: 1.5, top: 1.5, bottom: 1.5 };
try {
  const sm = JSON.parse(localStorage.getItem('chinhly_margins_cm') || 'null');
  if (sm && typeof sm === 'object') pageMarginsCm = { ...pageMarginsCm, ...sm };
} catch (_) {}

function getPageMarginsCm() {
  return {
    left: parseFloat(pageMarginsCm.left) || 1.5,
    right: parseFloat(pageMarginsCm.right) || 1.5,
    top: parseFloat(pageMarginsCm.top) || 1.5,
    bottom: parseFloat(pageMarginsCm.bottom) || 1.5,
  };
}

function syncMarginInputsUI() {
  const m = getPageMarginsCm();
  const l = document.getElementById('inpMarginLeft');
  const r = document.getElementById('inpMarginRight');
  const t = document.getElementById('inpMarginTop');
  const b = document.getElementById('inpMarginBottom');
  if (l) l.value = m.left;
  if (r) r.value = m.right;
  if (t) t.value = m.top;
  if (b) b.value = m.bottom;
  const sel = document.getElementById('selMarginPreset');
  if (sel) {
    const key = `${m.left.toFixed(1)},${m.right.toFixed(1)},${m.top.toFixed(1)},${m.bottom.toFixed(1)}`;
    sel.value = [...sel.options].some(o => o.value === key) ? key : 'custom';
  }
}

function saveAndApplyMargins() {
  const clamp = (v, fb) => Math.max(0.4, Math.min(5.0, Math.round((parseFloat(v) || fb) * 10) / 10));
  pageMarginsCm = {
    left: clamp(document.getElementById('inpMarginLeft')?.value, 1.5),
    right: clamp(document.getElementById('inpMarginRight')?.value, 1.5),
    top: clamp(document.getElementById('inpMarginTop')?.value, 1.5),
    bottom: clamp(document.getElementById('inpMarginBottom')?.value, 1.5),
  };
  try { localStorage.setItem('chinhly_margins_cm', JSON.stringify(pageMarginsCm)); } catch (_) {}
  setPrintPageOrientation(getMoldOrientation(currentMold) === 'landscape');
  syncMarginInputsUI();
}

document.getElementById('selMarginPreset').onchange = (e) => {
  if (e.target.value === 'custom') return;
  const [l, r, t, b] = e.target.value.split(',').map(Number);
  pageMarginsCm = { left: l, right: r, top: t, bottom: b };
  try { localStorage.setItem('chinhly_margins_cm', JSON.stringify(pageMarginsCm)); } catch (_) {}
  syncMarginInputsUI();
  setPrintPageOrientation(getMoldOrientation(currentMold) === 'landscape');
  loadPrintPreviewAndInfo();
};

['inpMarginLeft', 'inpMarginRight', 'inpMarginTop', 'inpMarginBottom'].forEach(id => {
  const el = document.getElementById(id);
  if (el) el.onchange = () => { saveAndApplyMargins(); loadPrintPreviewAndInfo(); };
});

function setPrintPageOrientation(landscape, forceSuppressPageNum = false, opts = {}) {
  let st = document.getElementById('dynamicPrintPage');
  if (!st) {
    st = document.createElement('style');
    st.id = 'dynamicPrintPage';
  }
  // Always keep #dynamicPrintPage as the LAST stylesheet in <head> so @page Layout & Paper Size win 100%
  document.head.appendChild(st);
  const effectiveMold = opts.moldOverride || currentMold;
  const startPageNum = Math.max(1, parseInt(opts.startPageNum, 10) || 1);
  const m = getPageMarginsCm();
  const p = getPagePaperSize();
  const showPageNum = !forceSuppressPageNum && getMoldPageNumbers(effectiveMold);
  // Explicit physical mm dimensions force Edge/Chrome Print Dialog to lock exact Paper Size & Orientation
  const wMm = Math.round((landscape ? p.hCm : p.wCm) * 100) / 10;
  const hMm = Math.round((landscape ? p.wCm : p.hCm) * 100) / 10;
  const sz = `${wMm}mm ${hMm}mm`;
  const isCompactMold = ['nhanhop2', 'nhanhop', 'dangay', 'biahoso'].includes(effectiveMold);
  // NOTE: Do NOT put !important inside @page — Chrome ignores the entire rule if !important is present!
  const pTop = isCompactMold ? 1.0 : m.top;
  const pBot = showPageNum ? (isCompactMold ? 1.3 : Math.max(1.3, m.bottom)) : (isCompactMold ? 1.0 : m.bottom);
  const pLeft = isCompactMold ? 1.0 : m.left;
  const pRight = isCompactMold ? 1.0 : m.right;
  const biaW = Math.max(120, Math.round((wMm - (pLeft + pRight) * 10) * 10) / 10);
  const biaH = Math.max(120, Math.round((hMm - (pTop + pBot) * 10) * 10) / 10);
  if (effectiveMold === 'bia' && !showPageNum) {
    // Honor exact Page Setup margins (pTop/pRight/pBot/pLeft) on the physical sheet so Bìa ML matches Page Setup 1:1
    st.textContent = `@page { size: ${sz}; margin: 0; } @media print { html, body { width: ${wMm}mm !important; height: ${hMm}mm !important; overflow: hidden !important; } body.printing-stage #printStageRoot { width: ${wMm}mm !important; height: ${hMm}mm !important; padding: ${pTop}cm ${pRight}cm ${pBot}cm ${pLeft}cm !important; margin: 0 !important; display: flex !important; box-sizing: border-box !important; } .paper-bia { width: 100% !important; height: 100% !important; padding: 0 !important; margin: 0 !important; display: flex !important; box-sizing: border-box !important; } .paper-bia .bia-frame { width: 100% !important; height: 100% !important; min-height: 0 !important; box-sizing: border-box !important; } }`;
  } else if (effectiveMold === 'nhanhop2' && !showPageNum) {
    // Use real @page margins so EVERY paginated .nh2-page-sheet (Trang 1, 2, 3...) gets identical top/bottom/side margins across all PCs & printer drivers
    st.textContent = `@page { size: ${sz}; margin: ${pTop}cm ${pRight}cm ${pBot}cm ${pLeft}cm; } @media print { #printStageRoot { padding: 0 !important; margin: 0 !important; } }`;
  } else if (showPageNum) {
    const biaPrintCss = effectiveMold === 'bia' ? ` .paper-bia { width: 100% !important; height: ${biaH}mm !important; display: flex !important; } .paper-bia .bia-frame { width: 100% !important; height: 100% !important; min-height: 0 !important; box-sizing: border-box !important; }` : '';
    const counterResetCss = startPageNum > 1 ? ` body.printing-stage #printStageRoot { counter-reset: page ${startPageNum}; }` : '';
    st.textContent = `@page { size: ${sz}; margin: ${pTop}cm ${pRight}cm ${pBot}cm ${pLeft}cm; @top-left { content: ""; } @top-center { content: ""; } @top-right { content: ""; } @bottom-left { content: ""; } @bottom-right { content: ""; } @bottom-center { content: counter(page); font-family: "Times New Roman", Times, serif; font-size: 11pt; color: #000000; vertical-align: top; padding-top: 1.5mm; } } @media print { #printStageRoot { padding: 0 !important; }${counterResetCss}${biaPrintCss} }`;
  } else {
    st.textContent = `@page { size: ${sz}; margin: 0; } @media print { #printStageRoot { padding: ${pTop}cm ${pRight}cm ${pBot}cm ${pLeft}cm !important; } }`;
  }
  ['sheet-mlvb', 'sheet-mlhs', 'sheet-hop', 'sheet-bangke', 'sheet-bia'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.style.padding = `${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm`;
  });
}

let currentTotalPages = 1;

function getSelectedPrintMode() {
  return document.querySelector('input[name="printMode"]:checked')?.value || 'single_page';
}

function updateSinglePageLabel() {
  const inp = document.getElementById('inpPageNum');
  let v = parseInt(inp.value || '1', 10) || 1;
  if (v < 1) v = 1;
  if (v > currentTotalPages) v = currentTotalPages;
  inp.value = v;
  inp.max = currentTotalPages;
  document.getElementById('lblTotalPages').textContent = `/ ${currentTotalPages}`;
  document.getElementById('lblBtnOnePage').textContent = `IN TRANG ${v} (1 TỜ)`;
}

function updatePrintModeUI() {
  const mode = getSelectedPrintMode();
  document.getElementById('panelSinglePage').classList.toggle('hidden', mode !== 'single_page');
  document.getElementById('panelManualDuplex').classList.toggle('hidden', mode !== 'manual_duplex');
  document.getElementById('panelAutoDuplex').classList.toggle('hidden', mode !== 'auto_duplex');
  try { localStorage.setItem('chinhly_print_mode', mode); } catch (_) {}
}

document.querySelectorAll('input[name="printMode"]').forEach(r => {
  r.onchange = updatePrintModeUI;
});

document.getElementById('btnPrevPage').onclick = () => {
  const inp = document.getElementById('inpPageNum');
  inp.value = Math.max(1, (parseInt(inp.value, 10) || 1) - 1);
  updateSinglePageLabel();
};
document.getElementById('btnNextPage').onclick = () => {
  const inp = document.getElementById('inpPageNum');
  inp.value = Math.min(currentTotalPages, (parseInt(inp.value, 10) || 1) + 1);
  updateSinglePageLabel();
};
document.getElementById('inpPageNum').oninput = updateSinglePageLabel;

// Local Windows Printer Driver Bridge (allows live web app on Vercel to talk directly to local PC printer drivers)
const LOCAL_BRIDGE_CANDIDATES = ['http://127.0.0.1:8765', 'http://localhost:8765'];
let localPrintBase = '';
let localBridgeType = 'python'; // 'python' | 'ps_standalone'
let _bridgeRequestInFlight = false;
let _lastBridgePrintersData = null;

function hasDirectPrinterDriver() {
  return !isCloudMode || Boolean(localPrintBase);
}

async function probeLocalPrintBridge() {
  if (!isCloudMode) {
    localPrintBase = '';
    localBridgeType = 'python';
    const r = await fetch('/api/printers');
    const data = await r.json();
    _lastBridgePrintersData = data;
    return data;
  }
  if (_bridgeRequestInFlight && localPrintBase) {
    return _lastBridgePrintersData || { ok: true, bridge: localBridgeType, printers: [], details: [] };
  }
  for (const base of LOCAL_BRIDGE_CANDIDATES) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 4500);
    try {
      const r = await fetch(`${base}/api/printers`, {
        method: 'GET',
        mode: 'cors',
        signal: ctrl.signal,
      });
      clearTimeout(timer);
      if (r.ok) {
        const data = await r.json();
        localPrintBase = base;
        localBridgeType = data.bridge || 'python';
        _lastBridgePrintersData = data;
        return data;
      }
    } catch (_) {
      clearTimeout(timer);
    }
  }
  if (!_bridgeRequestInFlight) {
    localPrintBase = '';
  }
  return null;
}

function arrayBufferToBase64(buf) {
  const bytes = new Uint8Array(buf);
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

async function sendPrintRequest(mode, step = 'all', pageNum = 1) {
  const payload = collectPayload(currentMold);
  payload.orientation = getMoldOrientation(currentMold);
  payload.margins_cm = getPageMarginsCm();
  payload.print_mode = mode;
  payload.print_step = step;
  payload.page_num = pageNum;
  payload.printer = document.getElementById('selPrinter').value || '';
  payload.copies = parseInt(document.getElementById('inpCopies').value || '1', 10) || 1;
  payload.reverse_even = document.getElementById('chkReverseEven').checked;

  // Standalone 1-file PowerShell bridge: render exact .docx on Vercel, then send bytes to local Windows printer driver
  if (isCloudMode && localPrintBase && localBridgeType === 'ps_standalone') {
    const docRes = await fetch(`/api/render/${currentMold}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(applyAutoJustifyToExportPayload(payload)),
    });
    if (!docRes.ok) return { ok: false, error: 'Không tạo được file Word để in!' };
    const b64 = arrayBufferToBase64(await docRes.arrayBuffer());
    const prRes = await fetch(`${localPrintBase}/api/print_docx_raw`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        docx_base64: b64,
        print_mode: mode,
        print_step: step,
        page_num: pageNum,
        printer: payload.printer,
        copies: payload.copies,
        reverse_even: payload.reverse_even,
      }),
    });
    return prRes.json();
  }

  const base = isCloudMode ? localPrintBase : '';
  const res = await fetch(`${base}/api/print/${currentMold}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(applyAutoJustifyToExportPayload(payload)),
  });
  return res.json();
}

// ---- Upgraded Instant Print Preview (Page Breaks, Zoom, Margin Guides, 2-Page Spread) ----
const pvState = {
  zoomMode: 'fit', // 'fit' | 'custom'
  zoom: 1,
  spread: false,
  showMargins: false,
  pageCount: 1,
};

function syncPreviewControlsUI() {
  document.getElementById('btnPvZoomFit')?.classList.toggle('active', pvState.zoomMode === 'fit');
  document.getElementById('btnPvSingle')?.classList.toggle('active', !pvState.spread);
  document.getElementById('btnPvSpread')?.classList.toggle('active', pvState.spread);
  document.getElementById('btnPvMargins')?.classList.toggle('active', pvState.showMargins);
  const lbl = document.getElementById('btnPvZoomReset');
  if (lbl) lbl.textContent = Math.round(pvState.zoom * 100) + '%';
  const wrap = document.getElementById('previewInstantWrap');
  if (wrap) {
    wrap.classList.toggle('pv-spread', pvState.spread && pvState.pageCount >= 2);
    wrap.classList.toggle('show-margin-guides', pvState.showMargins);
  }
}

function applyPreviewScaleOnly() {
  const wrap = document.getElementById('previewInstantWrap');
  const stage = document.getElementById('previewStage');
  if (!wrap || !stage || wrap.classList.contains('hidden')) return;
  const pages = [...wrap.querySelectorAll('.pv-page')];
  if (!pages.length) return;

  const isSpread = pvState.spread && pages.length >= 2;
  wrap.classList.toggle('pv-spread', isSpread);
  wrap.classList.toggle('show-margin-guides', pvState.showMargins);

  const naturalW = pages[0].offsetWidth || 794;
  const naturalH = pages[0].offsetHeight || 1123;
  const availW = Math.max(280, stage.clientWidth - 40);

  let scale = pvState.zoom;
  if (pvState.zoomMode === 'fit') {
    scale = isSpread
      ? Math.min(1, (availW - 20) / (naturalW * 2))
      : Math.min(1, availW / naturalW);
    scale = Math.max(0.25, scale);
    pvState.zoom = scale;
  }

  pages.forEach(pg => {
    const shell = pg.parentElement;
    pg.style.transform = `scale(${scale})`;
    if (shell && shell.classList.contains('preview-scale-shell')) {
      shell.style.width = Math.round(naturalW * scale) + 'px';
      shell.style.height = Math.round(naturalH * scale) + 'px';
    }
  });
  syncPreviewControlsUI();
}

function makeMarginOverlay(m, isBhs = false) {
  const ov = document.createElement('div');
  ov.className = 'pv-margin-overlay';
  const mt = isBhs ? 0.8 : m.top;
  const mr = isBhs ? 0.8 : m.right;
  const mb = isBhs ? 0.8 : m.bottom;
  const ml = isBhs ? 0.8 : m.left;
  ov.style.setProperty('--pv-mt', mt + 'cm');
  ov.style.setProperty('--pv-mr', mr + 'cm');
  ov.style.setProperty('--pv-mb', mb + 'cm');
  ov.style.setProperty('--pv-ml', ml + 'cm');
  ov.innerHTML =
    `<div class="pv-bind-strip"></div>` +
    `<div class="pv-margin-box"><span class="pv-margin-lbl">Lề: T ${ml} · P ${mr} · Trên ${mt} · Dưới ${mb} cm</span></div>`;
  return ov;
}

function buildPaginatedPreviewPages(clone, isLand, m) {
  const wMm = isLand ? '297mm' : '210mm';
  const hMm = isLand ? '210mm' : '297mm';

  // Case 1: Bìa Hồ Sơ 4 mặt -> split into 4 crisp A4 pages
  if (currentMold === 'biahoso') {
    const bhsPages = [...clone.querySelectorAll('.bhs-page')];
    const labels = ['Mặt 1 / 4 · Bìa Hồ Sơ', 'Mặt 2 / 4 · Trống', 'Mặt 3 / 4 · Chứng từ kết thúc', 'Mặt 4 / 4 · Trống'];
    return bhsPages.map((sec, idx) => {
      const pg = document.createElement('div');
      pg.className = 'paper paper-portrait pv-page paper-bhs';
      pg.style.width = '210mm';
      pg.style.height = '297mm';
      pg.style.padding = '0';
      sec.style.margin = '0';
      sec.style.boxShadow = 'none';
      pg.appendChild(sec);
      pg.appendChild(makeMarginOverlay(m, true));
      return { el: pg, label: labels[idx] || `Trang ${idx + 1} / ${bhsPages.length}` };
    });
  }

  // Case 2: Table molds (mlvb, hop, bangke) -> measure exact A4 heights & split with repeating <thead>!
  const table = clone.querySelector('table.word-table');
  const tbody = table?.querySelector('tbody');
  if (table && tbody && tbody.children.length > 0) {
    const measurer = document.createElement('div');
    measurer.style.cssText = 'position:fixed;left:-99999px;top:0;visibility:hidden;pointer-events:none;z-index:-1;';
    clone.classList.toggle('paper-landscape', isLand);
    clone.classList.toggle('paper-portrait', !isLand);
    clone.style.width = wMm;
    clone.style.height = 'auto';
    clone.style.minHeight = '0';
    clone.style.padding = `${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm`;
    measurer.appendChild(clone);
    document.body.appendChild(measurer);

    const pxPerMm = 96 / 25.4;
    const pageHPx = (isLand ? 210 : 297) * pxPerMm;
    const padTopPx = m.top * 10 * pxPerMm;
    const padBotPx = m.bottom * 10 * pxPerMm;
    const usableH = Math.max(200, pageHPx - padTopPx - padBotPx - 6);

    const titlesEl = clone.querySelector('.paper-titles');
    const titlesH = titlesEl ? (titlesEl.offsetHeight + 14) : 0;
    const thead = table.querySelector('thead');
    const theadH = thead ? thead.offsetHeight : 0;
    const rows = [...tbody.querySelectorAll('tr')];
    const rowHeights = rows.map(tr => tr.offsetHeight || 26);

    const pageRowBuckets = [];
    let curBucket = [];
    let usedH = titlesH + theadH;
    rows.forEach((tr, idx) => {
      const rh = rowHeights[idx];
      if (curBucket.length > 0 && usedH + rh > usableH) {
        pageRowBuckets.push(curBucket);
        curBucket = [tr];
        usedH = theadH + rh;
      } else {
        curBucket.push(tr);
        usedH += rh;
      }
    });
    if (curBucket.length) pageRowBuckets.push(curBucket);
    measurer.remove();

    const total = Math.max(1, pageRowBuckets.length);
    return pageRowBuckets.map((bucket, idx) => {
      const pg = document.createElement('div');
      pg.className = `paper ${isLand ? 'paper-landscape' : 'paper-portrait'} pv-page`;
      pg.style.width = wMm;
      pg.style.height = hMm;
      pg.style.padding = `${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm`;
      if (idx === 0 && titlesEl) pg.appendChild(titlesEl.cloneNode(true));
      const tblClone = document.createElement('table');
      tblClone.className = table.className;
      tblClone.style.cssText = table.style.cssText;
      if (thead) tblClone.appendChild(thead.cloneNode(true));
      const tb = document.createElement('tbody');
      bucket.forEach(tr => tb.appendChild(tr));
      tblClone.appendChild(tb);
      pg.appendChild(tblClone);
      pg.appendChild(makeMarginOverlay(m, false));
      return { el: pg, label: `Trang ${idx + 1} / ${total}` };
    });
  }

  // Case 3: Single-page molds (Bìa ML, Dán gáy, Nhãn hộp)
  clone.classList.add('pv-page');
  clone.classList.toggle('paper-landscape', isLand);
  clone.classList.toggle('paper-portrait', !isLand);
  clone.style.width = wMm;
  clone.style.height = hMm;
  clone.style.padding = `${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm`;
  clone.appendChild(makeMarginOverlay(m, false));
  return [{ el: clone, label: 'Trang 1 / 1' }];
}

function showInstantSheetPreview() {
  const wrap = document.getElementById('previewInstantWrap');
  const stage = document.getElementById('previewStage');
  const clone = buildCleanPrintClone(currentMold);
  if (!wrap || !stage || !clone) return;

  const isLand = getMoldOrientation(currentMold) === 'landscape';
  const m = getPageMarginsCm();
  const pageObjs = buildPaginatedPreviewPages(clone, isLand, m);
  pvState.pageCount = pageObjs.length;

  // Update page badge & single-page stepper count
  const badge = document.getElementById('previewPageBadge');
  if (badge) {
    badge.textContent = `${pageObjs.length} trang`;
    badge.classList.remove('hidden');
  }
  currentTotalPages = pageObjs.length;
  updateSinglePageLabel();

  wrap.innerHTML = '';
  pageObjs.forEach(({ el, label }) => {
    const item = document.createElement('div');
    item.className = 'pv-page-item';
    const tag = document.createElement('div');
    tag.className = 'pv-page-tag';
    tag.textContent = label;
    const shell = document.createElement('div');
    shell.className = 'preview-scale-shell';
    shell.appendChild(el);
    item.appendChild(tag);
    item.appendChild(shell);
    wrap.appendChild(item);
  });
  wrap.classList.remove('hidden');

  requestAnimationFrame(applyPreviewScaleOnly);
}

// Preview Toolbar Control Listeners (Zoom, Spread, Margin Guide, Ctrl+Wheel)
document.getElementById('btnPvZoomIn')?.addEventListener('click', () => {
  pvState.zoomMode = 'custom';
  pvState.zoom = Math.min(1.8, Math.round((pvState.zoom + 0.15) * 100) / 100);
  applyPreviewScaleOnly();
});
document.getElementById('btnPvZoomOut')?.addEventListener('click', () => {
  pvState.zoomMode = 'custom';
  pvState.zoom = Math.max(0.35, Math.round((pvState.zoom - 0.15) * 100) / 100);
  applyPreviewScaleOnly();
});
document.getElementById('btnPvZoomFit')?.addEventListener('click', () => {
  pvState.zoomMode = 'fit';
  applyPreviewScaleOnly();
});
document.getElementById('btnPvZoomReset')?.addEventListener('click', () => {
  if (pvState.zoomMode === 'custom' && Math.abs(pvState.zoom - 1) < 0.02) {
    pvState.zoomMode = 'fit';
  } else {
    pvState.zoomMode = 'custom';
    pvState.zoom = 1;
  }
  applyPreviewScaleOnly();
});
document.getElementById('btnPvSingle')?.addEventListener('click', () => {
  pvState.spread = false;
  applyPreviewScaleOnly();
});
document.getElementById('btnPvSpread')?.addEventListener('click', () => {
  pvState.spread = true;
  if (pvState.pageCount < 2) toast('Tài liệu hiện chỉ có 1 trang (chế độ 2 mặt sẽ tự chia đôi khi có từ 2 trang trở lên)');
  applyPreviewScaleOnly();
});
document.getElementById('btnPvMargins')?.addEventListener('click', () => {
  pvState.showMargins = !pvState.showMargins;
  applyPreviewScaleOnly();
});
document.getElementById('previewStage')?.addEventListener('wheel', (e) => {
  if (!e.ctrlKey) return;
  const wrap = document.getElementById('previewInstantWrap');
  if (!wrap || wrap.classList.contains('hidden')) return;
  e.preventDefault();
  pvState.zoomMode = 'custom';
  const delta = e.deltaY < 0 ? 0.1 : -0.1;
  pvState.zoom = Math.max(0.35, Math.min(1.8, Math.round((pvState.zoom + delta) * 100) / 100));
  applyPreviewScaleOnly();
}, { passive: false });

window.addEventListener('resize', () => {
  const modal = document.getElementById('modalPrint');
  const wrap = document.getElementById('previewInstantWrap');
  if (modal && !modal.classList.contains('hidden') && wrap && !wrap.classList.contains('hidden')) {
    applyPreviewScaleOnly();
  }
});

async function loadPrintPreviewAndInfo() {
  const infoBar = document.getElementById('printPageInfo');
  const loading = document.getElementById('previewLoading');
  const frame = document.getElementById('previewFrame');
  const instantWrap = document.getElementById('previewInstantWrap');
  const statusLbl = document.getElementById('previewStatusLabel');
  const dlPdf = document.getElementById('btnDownloadPdf');

  infoBar.textContent = 'Đang dò driver máy in trên máy tính & kiểm tra số trang...';
  statusLbl.textContent = 'Đang xem nhanh (đang dò driver máy in...)';
  dlPdf.classList.add('hidden');
  frame.classList.add('hidden');
  loading.classList.add('hidden');
  showInstantSheetPreview(); // Instant 0ms preview!

  try {
    const prRes = await probeLocalPrintBridge();
    if (!prRes) {
      infoBar.innerHTML = `
        <div style="display:flex;flex-direction:column;gap:6px">
          <div>🖨️ <b>Chế độ in qua hộp thoại Windows:</b> Bấm <b>IN NGAY</b> bên dưới để chọn máy in USB/LAN đã cài trên máy tính.</div>
          <div style="font-size:11.5px;color:#475569;line-height:1.45">
            💡 Muốn web <b>tự nhận diện &amp; in thẳng qua Driver máy in Windows</b> (không cần hộp thoại, in 2 mặt lẻ/chẵn): chạy file cầu nối trên máy rồi bấm <b>Dò lại máy in</b>.
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:2px">
            <a href="/static/KET_NOI_MAY_IN_ONLINE.bat" download="KET_NOI_MAY_IN_ONLINE.bat" class="btn btn-xs btn-primary" style="text-decoration:none">⬇ Tải cầu nối máy in (.bat)</a>
            <button type="button" class="btn btn-xs btn-outline" id="btnRetryDetectPrinter">🔄 Dò lại máy in</button>
          </div>
        </div>`;
      const retryPr = document.getElementById('btnRetryDetectPrinter');
      if (retryPr) retryPr.onclick = loadPrintPreviewAndInfo;
      statusLbl.textContent = 'Bản xem trước trực tiếp A4 (Web Online · Máy in USB / Mạng)';
      document.getElementById('selPrinter').innerHTML = '<option value="">Chọn máy in trong hộp thoại Windows khi bấm In</option>';
      document.getElementById('lblBtnOnePage').textContent = 'IN NGAY (CHỌN MÁY IN WINDOWS)';
      return;
    }

    const sel = document.getElementById('selPrinter');
    const details = Array.isArray(prRes.details) && prRes.details.length ? prRes.details : null;
    const printers = prRes.printers || [];
    const kindLabels = { usb: 'USB', network: 'Mạng LAN', local: 'Cục bộ', virtual: 'Ảo' };
    if (details) {
      sel.innerHTML = details.map(d => {
        const kLbl = d.kind && kindLabels[d.kind] ? kindLabels[d.kind] : (d.port || '');
        const tag = kLbl ? ` [${kLbl}]` : '';
        const defTag = d.is_default || d.name === prRes.default ? ' ★ Mặc định' : '';
        const offTag = d.offline ? ' (Offline)' : '';
        return `<option value="${esc(d.name)}" ${d.is_default || d.name === prRes.default ? 'selected' : ''}>${esc(d.name)}${esc(tag)}${defTag}${offTag}</option>`;
      }).join('');
    } else if (printers.length) {
      sel.innerHTML = printers.map(p => `<option value="${esc(p)}" ${p === prRes.default ? 'selected' : ''}>${esc(p)}${p === prRes.default ? ' (Mặc định)' : ''}</option>`).join('');
    } else {
      sel.innerHTML = '<option value="">Máy in mặc định Windows</option>';
    }

    const bridgeBadge = isCloudMode
      ? '<span style="color:#15803d;font-weight:700">🟢 Đã kết nối Driver máy in Windows</span> · '
      : '';

    const cntRes = await sendPrintRequest('count');
    if (cntRes.ok) {
      const pages = cntRes.pages || 1;
      currentTotalPages = pages;
      document.getElementById('inpPageNum').value = 1;
      updateSinglePageLabel();
      const odds = [];
      const evens = [];
      for (let i = 1; i <= pages; i++) (i % 2 === 1 ? odds : evens).push(i);
      if (pages === 1) {
        infoBar.innerHTML = `${bridgeBadge}Tổng cộng: <b>1 trang</b> (không đánh số trang)`;
        document.getElementById('manualGuide').innerHTML = `Tài liệu chỉ có <b>1 trang</b> — bấm <b>Bước 1</b> là xong.`;
      } else {
        const oddNote = (pages % 2 === 1)
          ? `<br><span style="color:#b45309">Lưu ý: Bỏ tờ cuối (trang ${pages}) ra trước khi lật giấy in Bước 2.</span>`
          : '';
        infoBar.innerHTML = `${bridgeBadge}Tổng cộng: <b>${pages} trang</b> · Lẻ: <b>${odds.join(', ')}</b> · Chẵn: <b>${evens.join(', ')}</b>`;
        document.getElementById('manualGuide').innerHTML = `<b>Bước 1:</b> In ${odds.join(', ')} → Lật giấy → <b>Bước 2:</b> In ${evens.join(', ')}.${oddNote}`;
      }
      if (cntRes.pdf_url) {
        const pdfFullUrl = (isCloudMode ? localPrintBase : '') + cntRes.pdf_url;
        frame.src = pdfFullUrl + '#toolbar=1&navpanes=0&view=FitH';
        instantWrap.classList.add('hidden');
        frame.classList.remove('hidden');
        statusLbl.textContent = cntRes.cached
          ? 'Bản xem trước chuẩn Word 1:1 (Tức thì từ bộ nhớ đệm)'
          : 'Bản xem trước chuẩn Word 1:1 (Chính xác từng trang in)';
        dlPdf.href = pdfFullUrl;
        dlPdf.classList.remove('hidden');
      }
    } else {
      infoBar.innerHTML = `${bridgeBadge}Đã nhận driver máy in! (Không đếm được trang qua Word: ${esc(cntRes.error || 'dùng nút In trình duyệt')})`;
      statusLbl.textContent = 'Đang xem nhanh (Word không khả dụng)';
    }
  } catch (err) {
    infoBar.textContent = 'Lỗi kiểm tra máy in: ' + err.message;
  }
}

function closePageSetupPopover() {
  document.getElementById('pageSetupPopover')?.classList.add('hidden');
}

const PS_MARGIN_PRESETS = {
  nd30:   { top: 2.0, bottom: 2.0, left: 2.0, right: 1.4 },
  medium: { top: 1.5, bottom: 1.5, left: 1.5, right: 1.5 },
  narrow: { top: 1.0, bottom: 1.0, left: 1.0, right: 1.0 },
};

function syncPageSetupPresetHighlight(m) {
  const eq = (a, b) => Math.abs((Number(a) || 0) - b) < 0.05;
  document.querySelectorAll('#psPresets .ps-preset-btn').forEach(btn => {
    const p = PS_MARGIN_PRESETS[btn.dataset.preset];
    const match = p && eq(m.top, p.top) && eq(m.bottom, p.bottom) && eq(m.left, p.left) && eq(m.right, p.right);
    btn.classList.toggle('active', !!match);
  });
}

function savePageMarginsCm(next) {
  const clean = {
    top: Math.max(0.3, Math.min(5.0, Math.round((parseFloat(next.top) || 1.5) * 10) / 10)),
    bottom: Math.max(0.3, Math.min(5.0, Math.round((parseFloat(next.bottom) || 1.5) * 10) / 10)),
    left: Math.max(0.3, Math.min(5.0, Math.round((parseFloat(next.left) || 1.5) * 10) / 10)),
    right: Math.max(0.3, Math.min(5.0, Math.round((parseFloat(next.right) || 1.5) * 10) / 10)),
  };
  pageMarginsCm = { ...clean };
  try { localStorage.setItem('chinhly_margins_cm', JSON.stringify(clean)); } catch (_) {}
  const setV = (id, v) => { const el = document.getElementById(id); if (el) el.value = v; };
  setV('psMarTop', clean.top);
  setV('psMarBottom', clean.bottom);
  setV('psMarLeft', clean.left);
  setV('psMarRight', clean.right);
  setV('inpMarginTop', clean.top);
  setV('inpMarginBottom', clean.bottom);
  setV('inpMarginLeft', clean.left);
  setV('inpMarginRight', clean.right);
  setV('marTop', clean.top);
  setV('marBottom', clean.bottom);
  setV('marLeft', clean.left);
  setV('marRight', clean.right);
  syncPageSetupPresetHighlight(clean);
  setPrintPageOrientation(getMoldOrientation(currentMold) === 'landscape');
  const biaSheet = document.getElementById('sheet-bia');
  if (biaSheet) biaSheet.style.padding = `${clean.top}cm ${clean.right}cm ${clean.bottom}cm ${clean.left}cm`;
}

function syncPageSetupPopoverUI() {
  const ori = getMoldOrientation(currentMold);
  const naturalOri = detectNaturalMoldOrientation(currentMold);
  const isManualOverride = Boolean(moldOrientations[currentMold] && moldOrientations[currentMold] !== naturalOri);
  const pKey = getPagePaperSizeKey();
  const p = PAPER_SIZES[pKey] || PAPER_SIZES.A4;
  const selPaper = document.getElementById('selPsPaperSize');
  if (selPaper) selPaper.value = pKey;
  document.getElementById('btnPsPortrait')?.classList.toggle('active', ori !== 'landscape');
  document.getElementById('btnPsLandscape')?.classList.toggle('active', ori === 'landscape');

  const autoBadge = document.getElementById('psOriAutoBadge');
  const resetBtn = document.getElementById('btnPsOriReset');
  if (autoBadge) {
    const oriTxt = naturalOri === 'landscape' ? 'Ngang' : 'Dọc';
    const moldShort = (typeof MOLD_LABELS !== 'undefined' && MOLD_LABELS[currentMold]) ? MOLD_LABELS[currentMold] : currentMold;
    autoBadge.classList.toggle('custom', isManualOverride);
    autoBadge.textContent = isManualOverride
      ? `Tùy chỉnh · Mặc định: ${oriTxt}`
      : `Theo khuôn (${moldShort}): ${oriTxt}`;
  }
  if (resetBtn) resetBtn.classList.toggle('hidden', !isManualOverride);

  const badge = document.getElementById('psDimBadge');
  if (badge) {
    const dim = ori === 'landscape' ? `${p.hCm}×${p.wCm}` : `${p.wCm}×${p.hCm}`;
    badge.textContent = `${p.label} · ${dim}`;
  }
  const m = getPageMarginsCm();
  const setV = (id, v) => { const el = document.getElementById(id); if (el) el.value = v; };
  setV('psMarTop', m.top);
  setV('psMarBottom', m.bottom);
  setV('psMarLeft', m.left);
  setV('psMarRight', m.right);
  syncPageSetupPresetHighlight(m);

  const pnOn = getMoldPageNumbers(currentMold);
  const pnDef = Boolean(DEFAULT_PAGE_NUMBERS[currentMold]);
  const sw = document.getElementById('btnPsPageNumToggle');
  if (sw) sw.setAttribute('aria-checked', pnOn ? 'true' : 'false');
  const pnSub = document.getElementById('psPageNumSub');
  if (pnSub) {
    const moldShort = (typeof MOLD_LABELS !== 'undefined' && MOLD_LABELS[currentMold]) ? MOLD_LABELS[currentMold] : currentMold;
    pnSub.textContent = (pnOn === pnDef)
      ? `Tự động theo ${moldShort}: ${pnOn ? 'Bật (từ 2 trang trở lên)' : 'Tắt'}`
      : `${pnOn ? 'Đang bật (từ 2 trang trở lên)' : 'Đang tắt'} (tùy chỉnh cho ${moldShort})`;
  }
  if (typeof bpSyncPageSetupUI === 'function') bpSyncPageSetupUI();
}

function triggerDirectPrint() {
  closePageSetupPopover();
  const payload = collectPayload(currentMold);
  const pdfName = resolveExportFilename(payload);
  const prevTitle = document.title;
  document.title = pdfName;
  const restoreTitle = () => {
    document.title = prevTitle;
    window.removeEventListener('afterprint', restoreTitle);
  };
  window.addEventListener('afterprint', restoreTitle);
  setTimeout(restoreTitle, 15000);
  triggerBrowserPrint();
}

// Phương án 1: Bấm "In" là mở thẳng hộp thoại In của trình duyệt (1 click!)
document.getElementById('btnOpenPrint').onclick = triggerDirectPrint;

document.getElementById('btnPageSetup')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const pop = document.getElementById('pageSetupPopover');
  if (!pop) return;
  const opening = pop.classList.contains('hidden');
  if (opening) syncPageSetupPopoverUI();
  pop.classList.toggle('hidden', !opening);
});

document.getElementById('selPsPaperSize')?.addEventListener('change', (e) => {
  const key = PAPER_SIZES[e.target.value] ? e.target.value : 'A4';
  try { localStorage.setItem(PAPER_SIZE_STORE_KEY, key); } catch (_) {}
  applyOrientationUI(currentMold);
  if (['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
    autoFitColumnWidths(currentMold, true);
  }
  syncPageSetupPopoverUI();
  const p = PAPER_SIZES[key];
  toast(`Đã chuyển khổ giấy sang ${p.label} (${p.wCm} × ${p.hCm} cm)`);
});

['btnPsPortrait', 'btnPsLandscape'].forEach(id => {
  document.getElementById(id)?.addEventListener('click', () => {
    const ori = id === 'btnPsLandscape' ? 'landscape' : 'portrait';
    const nat = detectNaturalMoldOrientation(currentMold);
    if (ori === nat) delete moldOrientations[currentMold];
    else moldOrientations[currentMold] = ori;
    try { localStorage.setItem(ORIENT_STORE_KEY, JSON.stringify(moldOrientations)); } catch (_) {}
    applyOrientationUI(currentMold);
    if (['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
      autoFitColumnWidths(currentMold, true);
    }
    syncPageSetupPopoverUI();
    toast(ori === 'landscape' ? 'Đã chuyển khổ giấy Ngang (Landscape)' : 'Đã chuyển khổ giấy Dọc (Portrait)');
  });
});

document.getElementById('btnPsOriReset')?.addEventListener('click', () => {
  delete moldOrientations[currentMold];
  try { localStorage.setItem(ORIENT_STORE_KEY, JSON.stringify(moldOrientations)); } catch (_) {}
  applyOrientationUI(currentMold);
  if (['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
    autoFitColumnWidths(currentMold, true);
  }
  syncPageSetupPopoverUI();
  const nat = detectNaturalMoldOrientation(currentMold);
  toast(`Đã khôi phục hướng giấy tự động theo khuôn (${nat === 'landscape' ? 'Ngang' : 'Dọc'})`);
});

['psMarTop', 'psMarBottom', 'psMarLeft', 'psMarRight'].forEach(id => {
  document.getElementById(id)?.addEventListener('change', () => {
    const g = (elId, def) => {
      const v = parseFloat(document.getElementById(elId)?.value);
      return (!isNaN(v) && v >= 0.3 && v <= 5) ? v : def;
    };
    const next = {
      top: g('psMarTop', 2.0),
      bottom: g('psMarBottom', 2.0),
      left: g('psMarLeft', 2.0),
      right: g('psMarRight', 1.4),
    };
    savePageMarginsCm(next);
  });
});

document.getElementById('psPresets')?.addEventListener('click', (e) => {
  const btn = e.target.closest('.ps-preset-btn[data-preset]');
  if (!btn) return;
  const preset = PS_MARGIN_PRESETS[btn.dataset.preset];
  if (!preset) return;
  savePageMarginsCm({ ...preset });
});

document.getElementById('btnPsPageNumToggle')?.addEventListener('click', () => {
  const next = !getMoldPageNumbers(currentMold);
  const def = Boolean(DEFAULT_PAGE_NUMBERS[currentMold]);
  if (next === def) delete moldPageNumbers[currentMold];
  else moldPageNumbers[currentMold] = next;
  try { localStorage.setItem(PAGE_NUM_STORE_KEY, JSON.stringify(moldPageNumbers)); } catch (_) {}
  setPrintPageOrientation(getMoldOrientation(currentMold) === 'landscape');
  syncPageSetupPopoverUI();
  toast(next ? 'Đã bật đánh số trang (1, 2, 3...) khi in & xuất Word' : 'Đã tắt đánh số trang cho khuôn này');
});

document.getElementById('btnPsPrintNow')?.addEventListener('click', () => {
  const g = (elId, def) => {
    const v = parseFloat(document.getElementById(elId)?.value);
    return (!isNaN(v) && v >= 0.3 && v <= 5) ? v : def;
  };
  const cur = getPageMarginsCm();
  savePageMarginsCm({
    top: g('psMarTop', cur.top),
    bottom: g('psMarBottom', cur.bottom),
    left: g('psMarLeft', cur.left),
    right: g('psMarRight', cur.right),
  });
  triggerDirectPrint();
});

document.addEventListener('click', (e) => {
  if (!e.target.closest('#pageSetupWrap')) closePageSetupPopover();
});
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') closePageSetupPopover();
});

document.getElementById('btnRefreshPreview').onclick = loadPrintPreviewAndInfo;

function optimizePrintTableColumns(clone, mold) {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(mold)) return;
  const tbl = clone.querySelector('.word-table');
  if (!tbl) return;
  const ths = [...tbl.querySelectorAll('thead tr:first-child th')];
  if (ths.length < 3) return;

  const p = (typeof getPagePaperSize === 'function') ? getPagePaperSize() : { wCm: 21.0, hCm: 29.7 };
  const isLand = getMoldOrientation(mold) === 'landscape';
  const m = getPageMarginsCm();
  const availCm = Math.max(10, (isLand ? p.hCm : p.wCm) - m.left - m.right);
  const tablePx = availCm * 37.79527559;

  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  const measurePx = (txt, pt = 13, bold = false) => {
    if (!ctx || !txt) return 0;
    ctx.font = `${bold ? '700' : '400'} ${pt}pt "Times New Roman", Times, serif`;
    return ctx.measureText(String(txt)).width;
  };

  const DATE_KEYS = new Set(['ngay_thang', 'thoi_gian', 'ngay']);
  const SHORT_WORD_KEYS = new Set(['tac_gia', 'ghi_chu', 'so_trang', 'so_ban', 'tong_trang', 'ban_chinh_sao', 'ban_goc_chinh', 'ban_sao', 'do_mat', 'stt', 'hop', 'so_hoso', 'so_to', 'so_hop', 'so_dvbq']);
  const FLEX_KEYS = new Set(['trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung']);

  const tbodyRows = [...tbl.querySelectorAll('tbody tr:not(.group-row)')];
  const colInfos = ths.map((th, idx) => {
    const wMatch = (th.style.width || '').match(/([\d.]+)%/);
    const curPct = wMatch ? parseFloat(wMatch[1]) : (100 / ths.length);
    let key = th.dataset.colKey || th.dataset.k || '';
    if (!key) {
      for (const tr of tbodyRows) {
        const td = tr.children[idx];
        const el = td?.querySelector('[data-k]');
        if (el?.dataset?.k) { key = el.dataset.k; break; }
      }
    }
    return { th, idx, key, curPct, needPct: curPct };
  });

  // Compute minimum safe % for date & short-token columns so dates stay 1 line and words like ĐUKDN / MẬT never split
  colInfos.forEach(ci => {
    if (!DATE_KEYS.has(ci.key) && !SHORT_WORD_KEYS.has(ci.key)) return;
    let maxNeedPx = 0;
    // Measure header longest word so column header doesn't break awkwardly either
    const hdrTxt = (ci.th.textContent || '').trim();
    hdrTxt.split(/\s+/).forEach(w => {
      if (w.length <= 10) maxNeedPx = Math.max(maxNeedPx, measurePx(w, 12.5, true));
    });
    tbodyRows.forEach(tr => {
      const td = tr.children[ci.idx];
      if (!td) return;
      const cellEl = td.querySelector('.print-static-text') || td;
      const val = (cellEl.textContent || '').trim();
      if (!val) return;
      const pt = parseFloat(cellEl.style?.fontSize) || 13;
      const isBold = cellEl.style?.fontWeight === '700' || cellEl.style?.fontWeight === 'bold';
      if (DATE_KEYS.has(ci.key)) {
        val.split('\n').forEach(line => {
          const ln = line.trim();
          if (ln && ln.length <= 16) {
            maxNeedPx = Math.max(maxNeedPx, measurePx(ln, pt, isBold));
          }
        });
      } else {
        val.split(/\s+/).forEach(tok => {
          if (tok && tok.length <= 12) {
            maxNeedPx = Math.max(maxNeedPx, measurePx(tok, pt, isBold));
          }
        });
      }
    });
    if (maxNeedPx > 0) {
      const padPx = DATE_KEYS.has(ci.key) ? 16 : 13;
      const capPct = DATE_KEYS.has(ci.key) ? 17.5 : 13.5;
      const reqPct = Math.min(capPct, ((maxNeedPx + padPx) / tablePx) * 100);
      if (reqPct > ci.curPct) ci.needPct = reqPct;
    }
  });

  // Normalize total % and borrow needed delta cleanly from the widest descriptive column
  const flexCol = colInfos.find(c => FLEX_KEYS.has(c.key)) || colInfos.slice().sort((a, b) => b.curPct - a.curPct)[0];
  let totalDelta = 0;
  colInfos.forEach(ci => {
    if (ci !== flexCol && ci.needPct > ci.curPct) {
      totalDelta += (ci.needPct - ci.curPct);
    }
  });
  if (totalDelta > 0.1 && flexCol) {
    const maxBorrow = Math.max(0, flexCol.curPct - 24);
    const scale = totalDelta > maxBorrow ? (maxBorrow / totalDelta) : 1;
    let borrowed = 0;
    colInfos.forEach(ci => {
      if (ci !== flexCol && ci.needPct > ci.curPct) {
        const add = (ci.needPct - ci.curPct) * scale;
        ci.curPct += add;
        borrowed += add;
      }
    });
    flexCol.curPct -= borrowed;
    const sumPct = colInfos.reduce((a, c) => a + c.curPct, 0) || 100;
    const cols = [...tbl.querySelectorAll('colgroup col')];
    colInfos.forEach((ci, i) => {
      const pctStr = `${((ci.curPct / sumPct) * 100).toFixed(2)}%`;
      ci.th.style.width = pctStr;
      if (cols[i]) cols[i].style.width = pctStr;
    });
  }
}

// 5-layer idempotent Vietnamese line-break protector + cleaner (Web === Print === Word 1:1 parity)
// Keep narrow columns (so_ky_hieu, tac_gia, ghi_chu) OUT of PROTECT_BREAK_KEYS so non-breaking spaces/hyphens never force mid-word splits (BTC/TU, UBK/TTU, mộc đ/ỏ, DOANH NG/HIỆP)!
const PROTECT_BREAK_KEYS = new Set(['trich_yeu', 'tieu_de', 'ten_dvbq', 'noi_dung']);

function stripBreakProtectChars(s) {
  return String(s ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\u2011/g, '-')
    .replace(/\u2060/g, '');
}

function stripBreakProtectFromPayload(payload) {
  if (!payload || typeof payload !== 'object') return payload;
  const cleanRow = (row) => {
    if (!row || typeof row !== 'object') return row;
    const out = { ...row };
    for (const k of Object.keys(out)) {
      if (typeof out[k] === 'string' && !k.startsWith('_')) {
        out[k] = stripBreakProtectChars(out[k]);
      }
    }
    return out;
  };
  const copy = { ...payload };
  if (Array.isArray(copy.rows)) copy.rows = copy.rows.map(cleanRow);
  if (Array.isArray(copy.labels)) copy.labels = copy.labels.map(cleanRow);
  if (Array.isArray(copy.titles)) {
    copy.titles = copy.titles.map(t => (t && typeof t === 'object' && typeof t.text === 'string')
      ? { ...t, text: stripBreakProtectChars(t.text) }
      : t
    );
  }
  return copy;
}

const VI_TONE_VARIANT_PAIRS = [
  ['ủy', 'uỷ'], ['úy', 'uý'], ['ũy', 'uỹ'], ['ụy', 'uỵ'],
  ['òa', 'oà'], ['óa', 'oá'], ['ỏa', 'oả'], ['ọa', 'oạ'],
  ['òe', 'oè'], ['óe', 'oé'], ['ỏe', 'oẻ'], ['ọe', 'oẹ'],
  ['kỷ', 'kỉ'], ['kỹ', 'kĩ'], ['lý', 'lí'], ['mỹ', 'mĩ'],
  ['quy', 'qui'], ['quý', 'quí'], ['quỹ', 'quĩ'], ['quỵ', 'quị'],
];

function expandViToneVariants(phrases) {
  const out = new Set();
  for (const p of phrases) {
    const norm = String(p || '').normalize('NFC').toLowerCase().trim();
    if (!norm) continue;
    out.add(norm);
    let variants = [norm];
    for (const [a, b] of VI_TONE_VARIANT_PAIRS) {
      const next = [];
      for (const v of variants) {
        if (v.includes(a)) next.push(v.replaceAll(a, b));
        if (v.includes(b)) next.push(v.replaceAll(b, a));
      }
      if (next.length) {
        next.forEach(x => out.add(x));
        variants = variants.concat(next);
      }
    }
  }
  return Array.from(out);
}

const VI_COMPOUND_PAIRS = expandViToneVariants([
  'bến xe', 'dự bị', 'chính thức', 'công ty', 'đồng nai', 'bình phước', 'việt nam', 'chí minh',
  'chi bộ', 'đảng ủy', 'đảng bộ', 'đảng viên', 'tỉnh ủy', 'thành ủy', 'huyện ủy', 'bí thư',
  'trung ương', 'chính phủ', 'quốc hội', 'nhà nước', 'ủy ban', 'hội đồng', 'hội nghị', 'đại hội',
  'tổ chức', 'cơ sở', 'doanh nghiệp', 'kinh tế', 'chính trị', 'xã hội', 'văn hóa', 'giáo dục',
  'y tế', 'quốc phòng', 'an ninh', 'cán bộ', 'công chức', 'viên chức', 'quần chúng', 'nhân dân',
  'đoàn viên', 'hội viên', 'lãnh đạo', 'quản lý', 'chỉ đạo', 'hướng dẫn', 'kiểm tra', 'giám sát',
  'khen thưởng', 'kỷ luật', 'kết nạp', 'thành lập', 'giải thể', 'kiện toàn', 'sáp nhập',
  'bổ nhiệm', 'miễn nhiệm', 'điều động', 'luân chuyển', 'quy hoạch', 'đào tạo', 'bồi dưỡng', 'tổng kết',
  'sơ kết', 'báo cáo', 'kế hoạch', 'chương trình', 'nghị quyết', 'quyết định', 'quy định', 'quy chế',
  'kết luận', 'thông báo', 'tờ trình', 'công văn', 'chỉ thị', 'đề án', 'dự án', 'giấy mời',
  'biên bản', 'hồ sơ', 'tài liệu', 'lưu trữ', 'văn thư', 'hành chính', 'nhiệm kỳ', 'chủ tịch',
  'giám đốc', 'thành viên', 'quản trị', 'kiểm soát', 'cổ phần', 'trách nhiệm', 'hữu hạn', 'nhà máy',
  'xí nghiệp', 'chi nhánh', 'văn phòng', 'đại diện', 'trung tâm', 'bệnh viện', 'trường học', 'ngân hàng',
  'bưu điện', 'viễn thông', 'điện lực', 'cấp nước', 'môi trường', 'giao thông', 'vận tải', 'xây dựng',
  'công thương', 'nông nghiệp', 'tài nguyên', 'tài chính', 'lao động', 'thương binh', 'tư pháp', 'nội vụ',
  'ngoại vụ', 'thông tin', 'truyền thông', 'khoa học', 'công nghệ', 'thể thao', 'du lịch', 'dân tộc',
  'tôn giáo', 'mặt trận', 'tổ quốc', 'công đoàn', 'phụ nữ', 'thanh niên', 'nông dân', 'thực hiện',
  'triển khai', 'hoạt động', 'công tác', 'phát triển', 'nâng cao', 'chất lượng', 'hiệu quả', 'công nhận',
  'đánh giá', 'xếp loại', 'tiêu chuẩn', 'thẩm định', 'thẩm tra', 'xác minh', 'xóa tên', 'phát thẻ',
  'huy hiệu', 'tập thể', 'cá nhân', 'đơn vị', 'cơ quan', 'bộ phận', 'địa phương', 'toàn quốc',
  'nhiệm vụ', 'quyền hạn', 'mục tiêu', 'giải pháp', 'kết quả', 'tình hình', 'nguyên nhân', 'hạn chế',
  'khuyết điểm', 'kinh nghiệm', 'phương hướng', 'trọng tâm', 'chuyên đề', 'vấn đề', 'thường trực', 'thường vụ',
  'chấp hành', 'mở rộng', 'bất thường', 'định kỳ', 'đột xuất', 'trực tuyến', 'trực tiếp', 'tập trung',
  'dân chủ', 'công khai', 'minh bạch', 'bảo vệ', 'bí mật', 'nội bộ', 'tư tưởng', 'đạo đức',
  'lối sống', 'phong cách', 'học tập', 'làm theo', 'tham nhũng', 'tiêu cực', 'lãng phí', 'tiết kiệm',
  'cải cách', 'tăng cường', 'đẩy mạnh', 'tiếp tục', 'giữ vững', 'ổn định', 'an toàn', 'trật tự',
  'vệ sinh', 'dịch bệnh', 'thiên tai', 'cháy nổ', 'từ thiện', 'nhân đạo', 'an sinh', 'giảm nghèo',
  'nông thôn', 'đô thị', 'văn minh', 'thi đua', 'yêu nước', 'tuyên truyền', 'vận động', 'đối ngoại',
  'hợp tác', 'quốc tế', 'kinh doanh', 'sản xuất', 'thương mại', 'dịch vụ', 'đầu tư', 'bảo hiểm',
  'ngân sách', 'tài sản', 'đấu thầu', 'mua sắm', 'sử dụng', 'đảng phí', 'kinh phí', 'dự toán',
  'quyết toán', 'kiểm toán', 'thanh tra', 'giải quyết', 'khiếu nại', 'tố cáo', 'phản ánh', 'công dân',
  'pháp luật', 'chính sách', 'chế độ', 'tiền lương', 'phụ cấp', 'trợ cấp', 'hỗ trợ', 'học bổng',
  'giấy khen', 'bằng khen', 'chiến sĩ', 'danh hiệu', 'hoàn thành', 'xuất sắc', 'tiêu biểu', 'điển hình',
  'tiên tiến', 'vững mạnh', 'trong sạch', 'đặc biệt', 'quan trọng', 'cơ bản', 'toàn diện', 'đồng bộ',
  'bền vững', 'lâu dài', 'khẩn trương', 'nghiêm túc', 'kịp thời', 'đầy đủ', 'chính xác', 'khách quan',
  'trung thực', 'công bằng', 'hợp lý', 'hợp pháp', 'vi phạm', 'xử lý', 'khiển trách', 'cảnh cáo',
  'cách chức', 'khai trừ', 'đình chỉ', 'bản án', 'thi hành', 'quyền lợi', 'nghĩa vụ', 'lợi ích',
  'chính đáng', 'đoàn kết', 'kỷ cương', 'nêu gương', 'phê bình', 'chỉnh đốn', 'đổi mới', 'sáng tạo',
  'hội nhập', 'đất nước', 'chủ nghĩa', 'cộng sản', 'cách mạng', 'truyền thống', 'lịch sử', 'kỷ niệm',
  'nguyên đán', 'bầu cử', 'ứng cử', 'đề cử', 'hiệp thương', 'tiếp xúc', 'cử tri', 'kỳ họp',
  'phiên họp', 'cuộc họp', 'giao ban', 'chuyên môn', 'nghiệp vụ', 'hội thảo', 'tọa đàm', 'tập huấn',
  'tổng hợp', 'thống kê', 'rà soát', 'đối chiếu', 'bàn giao', 'tiếp nhận', 'công bố', 'niêm yết',
  'góp ý', 'tham gia', 'phối hợp', 'hiệp y', 'thỏa thuận', 'ký kết', 'hợp đồng', 'cam kết',
  'bảo đảm', 'duy trì', 'phát huy', 'khắc phục', 'chấn chỉnh', 'ngăn chặn', 'đấu tranh', 'phản bác',
  'quan điểm', 'nền tảng', 'tuyển dụng', 'nghỉ hưu', 'thôi việc', 'điều chỉnh', 'bổ sung', 'sửa đổi',
  'thay thế', 'bãi bỏ', 'ban hành', 'phê duyệt', 'thông qua', 'chấp thuận', 'đề nghị', 'kiến nghị',
  'yêu cầu', 'tòa án', 'công an', 'quân sự', 'biên phòng', 'hải quan', 'kho bạc', 'bến cảng',
  'sân bay', 'nhà ga', 'bưu cục', 'cửa hàng', 'siêu thị', 'khách sạn', 'nhà hàng', 'tổng cục',
  'cục trưởng', 'chi cục', 'phòng ban', 'tổ trưởng', 'tổ phó', 'đội trưởng', 'phó phòng', 'trưởng phòng',
  'phó ban', 'trưởng ban', 'tiểu ban', 'văn kiện', 'nhân sự', 'hậu cần', 'phục vụ', 'tài khoản', 'hiện đại',
  'công nghiệp', 'thủ công', 'lâm nghiệp', 'thủy sản', 'thủy lợi', 'khoáng sản', 'dầu khí', 'hóa chất',
  'cơ khí', 'điện tử', 'phần mềm', 'chứng khoán', 'tín dụng', 'tiền tệ', 'vật tư', 'thiết bị',
  'máy móc', 'nguyên liệu', 'nhiên liệu', 'năng lượng', 'hạ tầng', 'kỹ thuật', 'thời gian', 'thời hạn',
  'kết thúc', 'bắt đầu', 'số trang', 'bản gốc', 'bản chính', 'bản sao', 'độ mật', 'tối mật',
  'tuyệt mật', 'vĩnh viễn', 'ghi chú', 'tác giả', 'trích yếu', 'tên loại', 'ký hiệu', 'mục lục',
  'bảng kê', 'chứng từ', 'thường xuyên', 'cụ thể', 'chi tiết', 'cơ cấu', 'biên chế', 'chức danh',
  'chức vụ', 'tiêu chí', 'điều kiện', 'trình tự', 'thủ tục', 'nguyên tắc', 'nội dung', 'hình thức',
  'phạm vi', 'đối tượng', 'thẩm quyền', 'biện pháp', 'cấp ủy', 'tỉnh đoàn', 'thành đoàn', 'huyện đoàn',
  'liên hiệp', 'chỉnh lý', 'số hóa', 'khai thác', 'tra cứu', 'bảo quản', 'công trình', 'nhân viên',
  'công nhân', 'kế toán', 'thủ quỹ', 'chuyên gia', 'chuyên viên', 'giảng viên', 'giáo viên', 'học sinh',
  'sinh viên', 'học viên', 'nghiên cứu', 'bãi xe', 'hội trường', 'phòng họp', 'thư viện', 'bảo tàng',
  'công viên', 'quảng trường', 'liệt sĩ', 'di tích', 'biên giới', 'hải đảo', 'chủ quyền', 'lãnh thổ',
  'độc lập', 'tự do', 'hạnh phúc', 'bình đẳng', 'hòa bình', 'hữu nghị', 'tiến bộ',
  // Expanded enterprise / archival / Đồng Nai compounds
  'chế biến', 'chế tạo', 'chế xuất', 'chế phẩm', 'xuất nhập', 'nhập khẩu', 'xuất khẩu', 'dây đồng',
  'điều lệ', 'đối với', 'về việc', 'tháng đầu', 'tháng cuối', 'đầu năm', 'cuối năm', 'giữa năm',
  'hằng năm', 'hàng năm', 'sáu tháng', 'chín tháng', 'cả năm', 'năm học', 'bê tông', 'cơ điện',
  'vật liệu', 'nông sản', 'lâm sản', 'hải sản', 'thực phẩm', 'lương thực', 'cao su', 'cà phê',
  'gốm sứ', 'bao bì', 'may mặc', 'giày da', 'da giày', 'dệt may', 'xăng dầu', 'khí đốt',
  'hóa dầu', 'phân bón', 'sắt thép', 'kim khí', 'dược phẩm', 'mỹ phẩm', 'chăn nuôi', 'trồng trọt',
  'thủy điện', 'nhiệt điện', 'hàng hải', 'đường bộ', 'đường sắt', 'hàng không', 'gạch ngói', 'in ấn',
  'thức ăn', 'lắp máy', 'xây lắp', 'tổng thầu', 'liên doanh', 'liên kết', 'cổ đông', 'trái phiếu',
  'tiền gửi', 'cho vay', 'bảo lãnh', 'thanh toán', 'hạch toán', 'kiểm kê', 'sở hữu', 'thương hiệu',
  'thị trường', 'khách hàng', 'đối tác', 'địa ốc', 'nhà ở', 'thoát nước', 'chiếu sáng', 'cây xanh',
  'chứng nhận', 'đăng kiểm', 'vận hành', 'cảng biển', 'cửa khẩu', 'lữ hành', 'phòng khám', 'nhà thuốc',
  'truyền hình', 'phát thanh', 'báo chí', 'xuất bản', 'tư vấn', 'thiết kế', 'thi công', 'bảo trì',
  'bảo dưỡng', 'sửa chữa', 'lắp đặt', 'gia công', 'đóng gói', 'phân phối', 'bán lẻ', 'bán buôn',
  'môi giới', 'định giá', 'đấu giá', 'công chứng', 'luật sư', 'thoái vốn', 'tăng vốn', 'giảm vốn',
  'chia tách', 'hợp nhất', 'chuyển đổi', 'tin học', 'giải khát', 'bia rượu', 'bánh kẹo', 'nước sạch',
  'sinh học', 'y dược', 'thú y', 'kho bãi', 'giao nhận', 'chuyển phát', 'bốc xếp', 'cứu hộ',
  'cứu nạn', 'phòng cháy', 'chữa cháy', 'bảo hộ', 'tiền thưởng', 'phúc lợi', 'đoàn thể', 'chính quyền',
  'quốc doanh', 'tư nhân', 'ngoài nước', 'trong nước', 'tỉnh lộ', 'quốc lộ', 'cầu đường', 'nội địa',
  'trực thuộc', 'chuyên ngành', 'đa ngành', 'chủ chốt', 'cốt cán', 'kế cận', 'tập sự', 'thử việc',
  'thời vụ', 'nghỉ việc', 'từ chức', 'bãi nhiệm', 'tái cử', 'biệt phái', 'thuyên chuyển', 'nâng lương',
  'nâng bậc', 'nâng ngạch', 'chuyển ngạch', 'xét tuyển', 'thi tuyển', 'phân loại', 'bình bầu', 'bình xét',
  'phục hồi', 'đổi thẻ', 'cấp lại', 'mất thẻ', 'sinh hoạt', 'chuyển đi', 'chuyển đến', 'cư trú',
  'lý lịch', 'sổ sách', 'con dấu', 'chữ ký', 'bảo mật', 'mật mã', 'cơ yếu', 'đại biểu',
  'danh sách', 'tờ khai', 'phiếu báo', 'bảng điểm', 'biểu mẫu', 'phụ lục', 'kèm theo', 'ban đầu',
  'tiếp theo', 'hiện tại', 'hiện nay', 'hiện hành', 'tương lai', 'quá khứ', 'vừa qua', 'sắp tới',
  'giai đoạn', 'thời kỳ', 'thời điểm', 'thực trạng', 'yếu kém', 'tồn tại', 'ưu điểm', 'thành tích',
  'tiến độ', 'chỉ tiêu', 'đề xuất', 'bộ máy', 'nhân lực', 'nguồn lực', 'vật chất', 'phương tiện',
  'công cụ', 'trụ sở', 'nhà xưởng', 'phân xưởng', 'dây chuyền', 'sáng kiến', 'cải tiến', 'ứng dụng',
  'chuyển giao', 'dân số', 'gia đình', 'trẻ em', 'tuyên giáo', 'dân vận', 'nội chính', 'đồng chí',
  'bản thân', 'nhất trí', 'chặt chẽ', 'sâu sắc', 'rộng rãi', 'thiết thực', 'chủ động', 'tích cực',
  'tự giác', 'gương mẫu', 'bản lĩnh', 'trí tuệ', 'uy tín', 'niềm tin', 'sức mạnh', 'khó khăn',
  'thách thức', 'phức tạp', 'thuận lợi', 'cơ hội', 'tiềm năng', 'chiến lược', 'định hướng', 'chủ trương',
  'đường lối', 'quan hệ', 'gắn bó', 'tốt đẹp', 'phổ biến', 'quán triệt', 'trao đổi', 'trao tặng',
  'làm việc', 'khảo sát', 'thăm hỏi', 'chúc tết', 'chúc mừng', 'tặng quà', 'cứu trợ', 'ủng hộ',
  'quyên góp', 'đóng góp', 'hưởng ứng', 'phát động', 'đăng ký', 'bỏ phiếu', 'kiểm phiếu', 'tín nhiệm',
  'trình bày', 'thảo luận', 'chất vấn', 'trả lời', 'giải trình', 'tiếp thu', 'hoàn thiện', 'chỉnh sửa',
  'soạn thảo', 'trình duyệt', 'ký nháy', 'đóng dấu', 'phát hành', 'thu hồi', 'hủy bỏ', 'tiêu hủy',
  'phục chế', 'sao lục', 'trích sao', 'sao y', 'chứng thực', 'xác nhận', 'cấp phép', 'gia hạn',
  'tạm ngừng', 'tạm hoãn', 'mặt bằng', 'giải phóng', 'bồi thường', 'đền bù', 'chuyển nhượng', 'cho thuê',
  'giao đất', 'dân dụng', 'chuyên trách', 'kiêm nhiệm', 'chính quy', 'tại chức', 'từ xa', 'trung cấp',
  'cao cấp', 'sơ cấp', 'đại học', 'thạc sĩ', 'tiến sĩ', 'cử nhân', 'kỹ sư', 'bác sĩ',
  'dược sĩ', 'giáo sư', 'lái xe', 'tạp vụ', 'phóng viên', 'biên tập', 'nhà khách', 'tiểu học',
  'trung học', 'phổ thông', 'nghĩa trang', 'danh thắng', 'biển đảo', 'toàn vẹn', 'ấm no', 'tự chủ',
  'tự lực', 'tự cường', 'sai phạm', 'nhạy cảm', 'trọng yếu', 'thư ký', 'trợ lý', 'cố vấn',
  'quản đốc', 'xóa đói', 'khởi tố', 'truy tố', 'xét xử', 'tạm giữ', 'tạm giam', 'từ trần',
  'đồng ý', 'cư dân', 'biên hòa', 'long thành', 'long khánh', 'nhơn trạch', 'trảng bom', 'vĩnh cửu',
  'thống nhất', 'cẩm mỹ', 'xuân lộc', 'định quán', 'tân phú', 'bình dương', 'hà nội', 'đà nẵng',
  'cần thơ', 'hải phòng', 'nha trang', 'đà lạt', 'vũng tàu', 'tây ninh', 'long an', 'bình thuận',
  'lâm đồng', 'đắk nông', 'đắk lắk', 'gia lai', 'kon tum', 'sài gòn', 'miền nam', 'miền bắc',
  'miền trung', 'tây nguyên', 'đông nam', 'tây nam',
  // Top corpus compounds from 383-tab audit
  'chấp thuận', 'chủ nhiệm', 'chỉ định', 'dự thảo', 'xác nhận', 'công nghiệp', 'triệu tập', 'tham gia',
  'kiểm điểm', 'học tập', 'hỗ trợ', 'đăng ký', 'sao gửi', 'giới thiệu', 'lý luận', 'kỹ thuật',
  'kiến thức', 'đóng dấu', 'xem xét', 'nông nghiệp', 'thời gian', 'gói thầu', 'lao động', 'phục vụ',
  'nhận xét', 'sử dụng', 'tấm gương', 'đổi tên', 'chào mừng', 'phòng chống', 'thay đổi', 'hệ thống',
  'sửa chữa', 'xét tặng', 'ngoại thương', 'chuyển giao', 'mua sắm', 'phong trào', 'văn bản', 'phê chuẩn',
  'điện máy', 'bảo lãnh', 'hướng tới', 'xây lắp', 'đại diện', 'tổng cục', 'tiếp nhận', 'bàn giao',
  'ban hành',
]);
const VI_COMPOUND_RE = new RegExp(
  `(?<![A-Za-zÀ-ỹ\\u00A0])(${VI_COMPOUND_PAIRS.join('|')})(?![A-Za-zÀ-ỹ\\u00A0])`,
  'gi'
);

function protectVietnameseTextBreaks(text) {
  let s = String(text ?? '');
  if (!s) return s;
  // Normalize & strip pre-existing break-protection chars so repeated calls are 100% idempotent
  s = stripBreakProtectChars(s.normalize('NFC'));

  // Layer 1a. Document reference codes with '-' or '=' (170-QĐ/TW, 02 - QĐ/ĐUK, 28b-QĐ/ĐU, 155a-QĐ-/ĐUK, 29=QĐ/ĐU, 74 - QĐ /ĐU, 01-QCPH/ĐU-BQLKCN)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ0-9])(\d+[A-Za-zÀ-ỹ]?)([ \t]*[-=][ \t]*)([A-ZÀ-Ỹa-zà-ỹĐđ0-9]+(?:(?:-?\/|[ \t]+\/|\/|-)[A-ZÀ-Ỹa-zà-ỹĐđ0-9]+)*)/g,
    (m, num, sep, rest) => {
      // Guard: require at least one letter in RHS (so numeric ranges like 10 - 20 aren't touched), EXCEPT tight 4-digit year ranges (2020-2025)
      if (!/[A-Za-zÀ-ỹĐđ]/.test(rest)) {
        if (/^(?:19|20)\d{2}$/.test(num) && /^(?:19|20)\d{2}$/.test(rest) && sep === '-') {
          return `${num}\u2011${rest}`;
        }
        return m;
      }
      const safeSep = sep.replace(/ /g, '\u00A0').replace(/-/g, '\u2011');
      const safeRest = rest.replace(/ /g, '\u00A0').replace(/\//g, '/\u2060').replace(/-/g, '\u2011');
      return `${num}${safeSep}${safeRest}`;
    }
  );
  // Layer 1b. Document reference codes with ':' separator (01: GXN/ĐUK)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ0-9])(\d+[A-Za-zÀ-ỹ]?)([ \t]*:[ \t]*)([A-ZÀ-ỸĐ][A-ZÀ-Ỹa-zà-ỹĐđ0-9]*\/[A-ZÀ-Ỹa-zà-ỹĐđ0-9\-]+)/g,
    (_, num, sep, rest) => {
      const safeSep = sep.replace(/ /g, '\u00A0');
      const safeRest = rest.replace(/\//g, '/\u2060').replace(/-/g, '\u2011');
      return `${num}${safeSep}${safeRest}`;
    }
  );
  // Layer 1c. Document reference codes with '/' or no-dash attached letters (33b/TB-ĐU, 12/TB-ĐUK, 05/2020/QĐ-UBND, 1419CV/ĐUK; letter required after '/' so dates 07/03/2013 aren't matched)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ0-9])(\d+[A-Za-zÀ-ỹ]*(?:\/\d{4})?\/[A-ZÀ-Ỹa-zà-ỹĐđ][A-ZÀ-Ỹa-zà-ỹĐđ0-9\-]*(?:\/[A-ZÀ-Ỹa-zà-ỹĐđ0-9\-]+)*)/g,
    (match) => match.replace(/\//g, '/\u2060').replace(/-/g, '\u2011')
  );
  // Layer 1d. Keep 4-digit year ranges & date ranges tightly glued on one line (2010 - 2015 -> 2010‑2015, 01/2020 - 12/2024 -> 01/2020‑12/2024)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ0-9])((?:19|20)\d{2})[ \t]*[-–—\u2011][ \t]*((?:19|20)\d{2})(?![A-Za-zÀ-ỹ0-9])/g,
    '$1\u2011$2'
  );
  s = s.replace(
    /(?<![0-9\/])(\d{1,2}\/\d{2,4}(?:\/\d{2,4})?)[ \t]*[-–—\u2011][ \t]*(\d{1,2}\/\d{2,4}(?:\/\d{2,4})?)(?![0-9\/])/g,
    (_, d1, d2) => `${d1.replace(/\//g, '/\u2060')}\u2011${d2.replace(/\//g, '/\u2060')}`
  );
  // Layer 1d. Uppercase Roman numeral + 4-digit year (I/2004, II/2017, III/2020, IV/2021)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ0-9])([IVX]{1,4})\/((?:19|20)\d{2})(?![A-Za-zÀ-ỹ0-9])/g,
    '$1/\u2060$2'
  );
  // Layer 1e. Common slash abbreviations (v/v, đ/c) preserving original case
  s = s.replace(/(?<![A-Za-zÀ-ỹ])([vV]\/[vV]|[đĐ]\/[cC])(?![A-Za-zÀ-ỹ])/g,
    (m) => m.replace('/', '/\u2060')
  );

  // Layer 2a. Archival prefixes + numbers/dates/uppercase Roman numerals (including I/\u20602004)
  s = s.replace(/(?<![A-Za-zÀ-ỹ\u00A0])(số|ngày|tháng|năm|khóa|khoá|lần[ \t]+thứ|tập|đợt|hộp|quý|quí|mục|phần|quyển|điều|khoản|điểm)([ \t]+)([0-9]+(?:[\/.\-–\u2011][0-9A-Za-zÀ-ỹ\u2060]+)*|[IVXLCDM]+(?:\/\u2060?(?:19|20)\d{2})?(?![A-Za-zÀ-ỹ]))/gi,
    (m, pref, _sp, num) => {
      if (!/^[0-9]/.test(num) && !/^[IVXLCDM]+(?:\/\u2060?(?:19|20)\d{2})?$/.test(num)) return m;
      return `${pref.replace(/[ \t]+/g, '\u00A0')}\u00A0${num}`;
    }
  );
  // Layer 2b. Number + time unit (6 tháng, 9 tháng, 12 tháng, 5 năm)
  s = s.replace(/(?<![A-Za-zÀ-ỹ0-9\u00A0])(\d+)[ \t]+(tháng|năm|ngày|tuần|giờ)(?![A-Za-zÀ-ỹ\u00A0])/gi,
    (_, n, unit) => `${n}\u00A0${unit}`
  );
  // Layer 2c. Enterprise & bank abbreviations (Công ty CP, Công ty TNHH, Công ty TNHH MTV, Công ty CNTP, Cty CP, Cty TNHH MTV, Ngân hàng TMCP)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ\u00A0])(công[ \t]+ty|cty|ngân[ \t]+hàng)[ \t]+(CP|TNHH(?:[ \t]+MTV)?|TMCP|CNTP)(?![A-Za-zÀ-ỹ\u00A0])/gi,
    (m, org, suf) => {
      if (suf !== suf.toUpperCase()) return m;
      return `${org.replace(/[ \t]+/g, '\u00A0')}\u00A0${suf.replace(/[ \t]+/g, '\u00A0')}`;
    }
  );

  // Layer 3. Expanded 2-syllable Vietnamese compound dictionary with auto tone variants
  s = s.replace(VI_COMPOUND_RE, (match) => match.replace(/ /g, '\u00A0'));

  // Layer 4a. Structural Title-Case 2-word proper nouns (Đồng Tiến, Phú Cường, Nguyễn Văn...)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ\u00A0])([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ][a-zàáâãèéêìíòóôõùúăđĩũơưạ-ỹ]+) ([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ][a-zàáâãèéêìíòóôõùúăđĩũơưạ-ỹ]+)(?![A-Za-zÀ-ỹ\u00A0])/g,
    (m, w1, w2) => (w1.toLowerCase() === w2.toLowerCase() ? m : `${w1}\u00A0${w2}`)
  );
  // Layer 4b. Trailing single uppercase letter suffix (Phú Cường A -> Phú\u00A0Cường\u00A0A, Loại A -> Loại\u00A0A)
  s = s.replace(
    /(?<![A-Za-zÀ-ỹ])([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ][A-Za-zÀ-ỹ\u00A0]*) ([A-Z])(?![A-Za-zÀ-ỹ0-9\u00A0])/g,
    (m, prev, suf) => (prev.length <= 14 ? `${prev}\u00A0${suf}` : m)
  );

  // Layer 5. Last-2-word orphan (widow) guard per line
  s = s.split('\n').map(line => {
    const tokens = line.split(' ');
    if (tokens.length >= 4) {
      const last = tokens[tokens.length - 1];
      const prev = tokens[tokens.length - 2];
      if (
        last.length > 0 && last.length <= 8 &&
        prev.length > 0 &&
        !last.includes('\u00A0') && !prev.includes('\u00A0') &&
        (prev.length + 1 + last.length) <= 15
      ) {
        tokens[tokens.length - 2] = `${prev}\u00A0${last}`;
        tokens.pop();
        return tokens.join(' ');
      }
    }
    return line;
  }).join('\n');

  return s;
}

const AGENCY_NO_SPLIT_RE = /(?<![A-Za-zÀ-ỹ0-9])(BTCĐUKDN|BTCĐUK|BTCĐU|UBKTĐUKDN|UBKTĐUK|UBKTĐU|UBKTTU|UBKTTW|BTCTU|BTCTW|BTGTU|BTGTW|VPĐUKDN|VPĐUK|VPTU|VPTW|ĐUKDN|ĐUKKT|ĐUKCQ|ĐUK|ĐBKDN|ĐBKKT|BCHTU|BTVTU|BCHTW|BTV|BCH|UBKT|UBND|HĐND|MTTQ|TCCSĐ|BCĐ35|BCĐ07|TBNS|TBVK|CBCQ|ĐCSVN|CTCP|TNHH|TMCP|CNTP|KCN|BTG|BTC|TCT|MTV|TW)(?![A-Za-zÀ-ỹ0-9])/gi;

const _AUTHOR_ATOMIC_PHRASES_JS = [
  'Đảng ủy', 'Đảng uỷ', 'Đảng bộ', 'Chi bộ', 'Tỉnh Ủy', 'Tỉnh Uỷ', 'Tỉnh đoàn', 'Cơ quan',
  'Tiểu ban', 'Nhân sự', 'Văn phòng', 'Tổ chức', 'Tuyên giáo', 'Chỉ đạo', 'Quản lý', 'Thẩm tra',
  'Giúp việc', 'Kiểm tra', 'Thực hiện', 'Tư cách', 'Đại biểu', 'Xác minh',
  'Giải quyết', 'Khiếu nại', 'Trung ương', 'Trung tâm', 'BCH Đoàn', 'Hội CCB', 'Đoàn KT',
  'Công đoàn', 'Doanh nghiệp', 'Công ty', 'Cổ phần', 'Tín Nghĩa', 'Đô thị',
  'Công nghiệp', 'Thực phẩm', 'Phát triển', 'Điện lực', 'Viễn thông', 'Xăng dầu',
  'Đầu tư', 'Xây dựng', 'Vật liệu', 'Chi nhánh', 'Bến xe', 'Dịch vụ', 'Vận tải',
  'Bột giặt', 'Điện tử', 'Ô tô', 'Xổ số', 'Kiến thiết', 'Tổng hợp', 'Thành viên',
  'Bưu chính', 'Tập đoàn', 'TNHH MTV',
  'Đồng Nai', 'Biên Hòa', 'Biên Hoà', 'Việt Nam', 'Chí Minh',
  'Cường Thuận', 'Đinh Thuận', 'Trường Hải', 'Phú Cường',
].sort((a, b) => b.length - a.length);
const _AUTHOR_NO_SPLIT_TOKEN_RE = new RegExp(
  `&[A-Za-zÀ-ỹ0-9]+|(?<![A-Za-zÀ-ỹ0-9])(?:${
    _AUTHOR_ATOMIC_PHRASES_JS.map(p => p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')
  }|(?:Chi bộ|Số|Đoàn)\\s+\\d+|BTCĐUKDN|BTCĐUK|BTCĐU|UBKTĐUKDN|UBKTĐUK|UBKTĐU|UBKTTU|UBKTTW|BTCTU|BTCTW|BTGTU|BTGTW|VPĐUKDN|VPĐUK|VPTU|VPTW|ĐUKDN|ĐUKKT|ĐUKCQ|ĐUK|ĐBKDN|ĐBKKT|BCHTU|BTVTU|BCHTW|BTV|BCH|UBKT|UBND|HĐND|MTTQ|TCCSĐ|BCĐ35|BCĐ07|TBNS|TBVK|CBCQ|ĐCSVN|CTCP|TNHH|TMCP|CNTP|KCN|BTG|BTC|TCT|MTV|TW|NHNN|NHNo|PTNT)(?![A-Za-zÀ-ỹ0-9])`,
  'gi'
);

function formatSafeAgencyCodeHtml(rawVal, allowSlashBreak = true, isDocCodeCol = false, isAuthorCol = false) {
  const clean = stripBreakProtectChars(String(rawVal || ''));
  if (isDocCodeCol) {
    // Match Word standard: if long code (e.g. 6314-CV/BTCTU, 2048-CV/UBKTTU), break cleanly right after '-' (6314- / CV/BTCTU)
    const mDash = clean.trim().match(/^(\d+[A-Za-zÀ-ỹ]?-)(\S+)$/);
    if (mDash) {
      const [, head, tail] = mDash;
      const safeTail = tail.length <= 11
        ? `<span class="no-split-code">${esc(tail)}</span>`
        : esc(tail).replace(/\//g, '/<wbr>').replace(AGENCY_NO_SPLIT_RE, '<span class="no-split-code">$1</span>');
      return `${esc(head)}<wbr>${safeTail}`;
    }
  }
  if (isAuthorCol) {
    // Single non-overlapping pass on plain normalized text: never nest <span> or match inside HTML tags!
    const norm = normalizeMlvbAuthor(clean);
    const out = [];
    let last = 0;
    const emitGap = (seg) => {
      if (!seg) return;
      out.push(
        esc(seg)
          .replace(/-/g, '-<wbr>')
          .replace(/\//g, '/<wbr>')
      );
    };
    _AUTHOR_NO_SPLIT_TOKEN_RE.lastIndex = 0;
    let m;
    while ((m = _AUTHOR_NO_SPLIT_TOKEN_RE.exec(norm)) !== null) {
      if (m.index > last) emitGap(norm.slice(last, m.index));
      const tok = m[0];
      const prefixWbr = tok.startsWith('&') ? '<wbr>' : '';
      const afterCh = norm[m.index + tok.length] || '';
      if (afterCh === '-') {
        out.push(`${prefixWbr}<span class="no-split-code">${esc(tok)}-</span><wbr>`);
        last = m.index + tok.length + 1;
        _AUTHOR_NO_SPLIT_TOKEN_RE.lastIndex = last;
      } else {
        out.push(`${prefixWbr}<span class="no-split-code">${esc(tok)}</span>`);
        last = m.index + tok.length;
      }
    }
    if (last < norm.length) emitGap(norm.slice(last));
    return out.join('');
  }
  let html = esc(clean);
  if (allowSlashBreak) {
    html = html.replace(/\//g, '/<wbr>');
  }
  html = html.replace(AGENCY_NO_SPLIT_RE, '<span class="no-split-code">$1</span>');
  return html;
}

function buildCleanPrintClone(mold = currentMold) {
  if (mold === 'nhanhop2' && typeof syncNh2Pagination === 'function') syncNh2Pagination();
  const src = document.getElementById(`sheet-${mold}`);
  if (!src) return null;
  const clone = src.cloneNode(true);
  clone.removeAttribute('id');
  // Remove ALL descendant IDs (e.g. #mlvbBody, #mlvbHead, #mlvb_t1) so clones in preview/print NEVER collide with live DOM selectors!
  clone.querySelectorAll('[id]').forEach(el => el.removeAttribute('id'));
  clone.classList.add('active');
  clone.querySelectorAll('.col-act, .btn-del-row, .dangay-del, .no-print').forEach(x => x.remove());
  clone.querySelectorAll('.row-dup, .row-dup-hidden, .cell-dup-key, .cell-date-err').forEach(x => {
    x.classList.remove('row-dup', 'row-dup-hidden', 'cell-dup-key', 'cell-date-err');
  });

  // Remove completely blank trailing rows in table molds so printed pages stay neat
  const tbody = clone.querySelector('tbody');
  if (tbody) {
    const trs = [...tbody.querySelectorAll('tr')];
    for (let i = trs.length - 1; i >= 0; i--) {
      const inputs = [...trs[i].querySelectorAll('textarea, input')];
      const hasAny = inputs.some(el => (el.value || '').trim() !== '');
      if (!hasAny) trs[i].remove();
      else break;
    }
  }

  // Convert all <textarea>/<input> to crisp static <div> (or <span> for inline inputs) so Chrome/Edge printing NEVER clips or wraps inline values
  const DATE_KEYS = new Set(['ngay_thang', 'thoi_gian', 'ngay']);
  clone.querySelectorAll('textarea, input').forEach(el => {
    const isInlineInp = el.classList.contains('bia-inline') || el.classList.contains('nh2-inline') || el.classList.contains('bhs-inline-inp');
    const div = document.createElement(isInlineInp ? 'span' : 'div');
    const rawVal = el.value || '';
    const k = el.dataset?.k || '';
    if (el.classList.contains('th-area') && rawVal.includes('/')) {
      // Allow clean break right after "/" in table headers (e.g. Bản gốc/<wbr>Bản chính) so headers never split mid-word
      div.innerHTML = esc(rawVal).replace(/\//g, '/<wbr>');
    } else if (DATE_KEYS.has(k) && rawVal.includes('/')) {
      // Soft break opportunity after "/" as fallback if column is ever squeezed
      div.innerHTML = esc(rawVal).replace(/\//g, '/<wbr>');
    } else if (k === 'so_trang' && /[\/,\-]/.test(rawVal)) {
      // Break cleanly after "/" on 6+ char page ranges (e.g. 140/\n150) so digits NEVER split as 140/15 / 0
      const cleanPg = rawVal.trim();
      if (cleanPg.includes('/') && cleanPg.length >= 6 && !cleanPg.includes('\n')) {
        div.innerHTML = esc(cleanPg).replace(/\s*\/\s*/g, '/<br>');
      } else {
        div.innerHTML = esc(rawVal).replace(/([\/,\-])/g, '$1<wbr>');
      }
    } else if (k === 'so_ky_hieu') {
      // Break cleanly right after '-' (6314- / CV/BTCTU) while keeping agency acronyms intact
      div.innerHTML = formatSafeAgencyCodeHtml(rawVal, true, true);
    } else if (k === 'tac_gia') {
      div.innerHTML = formatSafeAgencyCodeHtml(rawVal, true, false, true);
    } else if (k === 'trich_yeu' && mold === 'mlvb') {
      const trEl = el.closest('tr');
      const skhEl = trEl ? trEl.querySelector('[data-k="so_ky_hieu"]') : null;
      const rowSkh = skhEl ? (skhEl.value ?? skhEl.textContent ?? '') : '';
      const normTy = normalizeMlvbTrichYeu(rawVal, rowSkh);
      div.innerHTML = formatSafeAgencyCodeHtml(protectVietnameseTextBreaks(normTy), false);
    } else if ((k === 'do_mat' || k === 'ghi_chu') && mold === 'mlvb') {
      div.textContent = normalizeMlvbMetaCase(rawVal, k);
    } else if (PROTECT_BREAK_KEYS.has(k)) {
      div.innerHTML = formatSafeAgencyCodeHtml(protectVietnameseTextBreaks(rawVal), false);
    } else {
      div.textContent = rawVal;
    }
    div.className = (el.className || '') + ' print-static-text';
    if (k) div.dataset.k = k;
    if (el.dataset?.align) div.dataset.align = el.dataset.align;
    div.style.cssText = el.style.cssText;
    if (div.style.textAlign === 'justify') {
      div.style.textAlignLast = 'left';
    }
    div.style.height = 'auto';
    div.style.minHeight = '0';
    el.replaceWith(div);
  });

  // Preserve exact 1:1 Web column widths in Print (do NOT call optimizePrintTableColumns which silently steals width from trich_yeu!)
  return clone;
}

function triggerBrowserPrint(guideToast = '') {
  closeModal('modalPrint');
  const isLand = getMoldOrientation(currentMold) === 'landscape';
  setPrintPageOrientation(isLand);

  let stage = document.getElementById('printStageRoot');
  if (!stage) {
    stage = document.createElement('div');
    stage.id = 'printStageRoot';
    document.body.appendChild(stage);
  }
  stage.innerHTML = '';
  const cleanClone = buildCleanPrintClone(currentMold);
  if (cleanClone) {
    // Only show top-left date & time stamp on table molds (Mục lục VB, Hộp số, Bảng kê);
    // skip timestamp on Bìa ML, Bìa Hồ Sơ, Dán gáy, Nhãn hộp
    if (['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
      const now = new Date();
      const pad = (n) => String(n).padStart(2, '0');
      const tsDiv = document.createElement('div');
      tsDiv.className = 'print-timestamp';
      tsDiv.textContent = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
      stage.appendChild(tsDiv);
    }
    stage.appendChild(cleanClone);
    // Smart page numbering: measure exact print height — if table fits on 1 page, suppress redundant "1"!
    let suppressSinglePageNum = false;
    if (getMoldPageNumbers(currentMold) && ['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
      const m = getPageMarginsCm();
      const p = getPagePaperSize();
      const wMm = Math.round((isLand ? p.hCm : p.wCm) * 100) / 10;
      const hMm = Math.round((isLand ? p.wCm : p.hCm) * 100) / 10;
      const availWMm = Math.max(80, wMm - (m.left + m.right) * 10);
      const availHMm = Math.max(80, hMm - (m.top + Math.max(1.3, m.bottom)) * 10);
      const PX_PER_MM = 96 / 25.4;
      stage.classList.add('measuring-print');
      stage.style.width = `${availWMm}mm`;
      const contentPx = stage.scrollHeight;
      stage.classList.remove('measuring-print');
      stage.style.width = '';
      if (contentPx > 0 && contentPx <= availHMm * PX_PER_MM - 4) {
        suppressSinglePageNum = true;
      }
    }
    setPrintPageOrientation(isLand, suppressSinglePageNum);
    document.body.classList.add('printing-stage');
  }

  const origTitle = document.title;
  document.title = ' ';

  const cleanup = () => {
    document.title = origTitle;
    document.body.classList.remove('printing-stage');
    if (stage) stage.innerHTML = '';
    window.removeEventListener('afterprint', cleanup);
  };
  window.addEventListener('afterprint', cleanup);

  if (guideToast) toast(guideToast);
  setTimeout(() => {
    window.print();
    // Fallback cleanup for browsers where afterprint doesn't fire
    setTimeout(cleanup, 1500);
  }, 80);
}

function extractTabSortTs(tabName) {
  const s = String(tabName || '').normalize('NFC').toUpperCase();
  // Try mm/yyyy or Tmm/yyyy or Tmm_yyyy
  const mMy = s.match(/\bT?(\d{1,2})\s*[/_\-.]\s*(20\d{2}|199\d)\b/);
  if (mMy) {
    const mo = Math.min(12, Math.max(1, parseInt(mMy[1], 10)));
    const yr = parseInt(mMy[2], 10);
    return new Date(yr, mo - 1, 1).getTime();
  }
  // Try Tmm/yy or mm/yy (e.g. T1/25, 3/24, 10/22)
  const mShort = s.match(/\bT?(\d{1,2})\s*[/_\-.]\s*(2[0-9]|1[0-9]|0[0-9])\b/);
  if (mShort) {
    const mo = Math.min(12, Math.max(1, parseInt(mShort[1], 10)));
    const yr = 2000 + parseInt(mShort[2], 10);
    return new Date(yr, mo - 1, 1).getTime();
  }
  // Try 4-digit year (smallest non-term-end year or first year)
  const yrs = (s.match(/\b(199\d|20\d{2})\b/g) || []).map(Number);
  if (yrs.length) {
    // If tab has 2020-2025 plus a specific year like 2022, prefer the specific year
    const specific = yrs.filter(y => y !== 2020 && y !== 2025);
    const pick = specific.length ? Math.min(...specific) : Math.min(...yrs);
    return new Date(pick, 0, 1).getTime();
  }
  // Try 2-digit year range like 21-22, 23-24
  const m2 = s.match(/\b(2[0-5])\s*[-–]\s*(2[0-5])\b/);
  if (m2) return new Date(2000 + parseInt(m2[1], 10), 0, 1).getTime();
  return Number.MAX_SAFE_INTEGER;
}

// ---- Batch Print Mục lục VB by Term & Topic (PA 3: 2-Step Word + Chunked Print Studio) ----
const BP_PROGRESS_KEY = 'chinhly_batch_print_progress_v1';
const bpTabDataCache = new Map(); // key: `${spreadsheetId||url}::${sheetName}` -> { data, ts }
let _gasSupportsLoadBatchApi = null; // null = unknown, true = v3.16+, false = legacy GAS (< v3.16)

const bpState = {
  step: 1,
  busy: false,
  printingChunkIdx: -1,
  term: '2020-2025',
  cat: 'QUYẾT ĐỊNH',
  startPage: 1,
  tabNames: [],
  filename: 'MucLucVB_Batch.docx',
  docxBlob: null,
  docxBase64: '',
  docId: '',
  totalPages: 0,
  previewUrl: '',
  bridgeConnected: false,
  printersData: null,
  duplexMode: 'simplex',
  chunkSize: 5,
  chunks: [],
  fetchedTabs: [],
  tabItems: [],
  failedTabs: [],
  selectedTabsSnapshot: [],
  cachedMlhsSig: '',
  cachedSelectionSig: '',
  docxBuilding: false,
  layoutDirty: false,
  mlhsMode: false,
  mlhsMatchedTabs: [],
  mlhsUnmatched: [],
};

function bpComputePageAndColsSig() {
  const cols = (tableColumns.mlvb || []).map(c => `${c.key}:${Number(c.width_pct) || 0}`).join(',');
  const m = getPageMarginsCm();
  return [
    gsState.spreadsheetId || gsState.url || '',
    getMoldOrientation('mlvb'),
    getPagePaperSizeKey(),
    `${m.top}/${m.bottom}/${m.left}/${m.right}`,
    getMoldPageNumbers('mlvb') ? '1' : '0',
    cols,
  ].join('|');
}

function bpComputeMlhsSig() {
  const rows = [...document.querySelectorAll('#mlhsBody tr')];
  const rowSigs = rows.map(tr => {
    const r = readMlvbRow(tr);
    return [
      tr.dataset.srcTab || '',
      (r.hop || '').trim(),
      (r.so_hoso || '').trim(),
      (r.tieu_de || '').trim(),
      (r.thoi_gian || '').trim(),
      (r.so_trang || '').trim(),
      (r.so_tailieu || '').trim(),
    ].join('\x1f');
  });
  return `${bpComputePageAndColsSig()}##${rowSigs.length}##${rowSigs.join('\x1e')}`;
}

function bpComputeSelectionSig(selected, startPage, useLiveLayout) {
  const names = (selected || []).map(s => String(s?.name || '')).join('\x1f');
  return `${bpComputePageAndColsSig()}##${startPage}##${useLiveLayout ? '1' : '0'}##${names}`;
}

function bpSyncPageSetupUI() {
  const pKey = getPagePaperSizeKey();
  const ori = getMoldOrientation('mlvb');
  const m = getPageMarginsCm();
  const pn = getMoldPageNumbers('mlvb');

  const txt = document.getElementById('bpPageSetupText');
  if (txt) {
    const oriLbl = ori === 'landscape' ? 'Khổ ngang (Landscape)' : 'Khổ dọc (Portrait)';
    txt.textContent = `📄 ${pKey} · ${oriLbl} · Lề ${m.top} / ${m.bottom} / ${m.left} / ${m.right} cm · Số trang: ${pn ? 'Bật' : 'Tắt'}`;
  }
  const selPaper = document.getElementById('selBpPaperSize');
  if (selPaper) selPaper.value = pKey;
  document.getElementById('btnBpOriPortrait')?.classList.toggle('active', ori !== 'landscape');
  document.getElementById('btnBpOriLandscape')?.classList.toggle('active', ori === 'landscape');
  const chkPn = document.getElementById('chkBpPageNum');
  if (chkPn) chkPn.checked = pn;

  const setV = (id, v) => { const el = document.getElementById(id); if (el) el.value = String(v); };
  setV('bpMarTop', m.top);
  setV('bpMarBottom', m.bottom);
  setV('bpMarLeft', m.left);
  setV('bpMarRight', m.right);

  const rerenderBtn = document.getElementById('btnBpRerenderDocx');
  if (rerenderBtn) {
    rerenderBtn.classList.toggle('hidden', !(bpState.step === 2 && bpState.layoutDirty && bpState.fetchedTabs.length > 0));
  }
}

function bpMarkLayoutDirtyIfStep2() {
  if (bpState.step === 2 && bpState.fetchedTabs.length > 0) {
    bpState.layoutDirty = true;
  }
  bpSyncPageSetupUI();
}

function bpCaptureLiveMlvbLayout() {
  const colWidthByKey = {};
  const headerStyleByKey = {};
  (tableColumns.mlvb || []).forEach(c => {
    if (c && c.key) {
      colWidthByKey[c.key] = c.width_pct;
      if (c.header_style) headerStyleByKey[c.key] = { ...c.header_style };
    }
  });
  document.querySelectorAll('#mlvbHead th[data-col-key]').forEach(th => {
    const k = th.dataset.colKey;
    const ta = th.querySelector('.th-area');
    if (k && ta) {
      const st = getElStyle(ta);
      if (st.font || st.size || st.bold !== undefined || st.italic || st.color) {
        headerStyleByKey[k] = {
          ...(headerStyleByKey[k] || {}),
          font: st.font,
          size: st.size,
          bold: st.bold,
          italic: st.italic,
          color: st.color,
        };
      }
    }
  });

  const titleStyles = collectTitles('sheet-mlvb').map(t => ({
    font: t.font,
    size: t.size,
    bold: t.bold,
    italic: t.italic,
    underline: t.underline,
    color: t.color,
    align: t.align,
    lineHeight: t.lineHeight,
  }));

  let cellDefaultStyle = null;
  const sampleCell = document.querySelector('#mlvbBody tr textarea[data-k="trich_yeu"]')
    || document.querySelector('#mlvbBody tr textarea.cell-area');
  if (sampleCell) {
    const st = getElStyle(sampleCell);
    const defObj = {};
    if (st.font && st.font !== 'Times New Roman') defObj.font = st.font;
    if (st.size && Number(st.size) > 0 && Number(st.size) !== 12.5) defObj.size = Number(st.size);
    if (st.lineHeight && Number(st.lineHeight) > 0) defObj.lineHeight = Number(st.lineHeight);
    if (Object.keys(defObj).length) cellDefaultStyle = defObj;
  }

  const liveFonts = collectUsedEmbeddedFonts(collectPayload('mlvb'), 'mlvb');
  return { colWidthByKey, headerStyleByKey, titleStyles, cellDefaultStyle, liveFonts };
}

function bpApplyLiveLayoutToTab(tab, liveLayout) {
  if (!tab || !liveLayout) return tab;
  if (Array.isArray(tab.columns) && tab.columns.length) {
    tab.columns.forEach(c => {
      if (liveLayout.colWidthByKey[c.key] !== undefined) {
        c.width_pct = liveLayout.colWidthByKey[c.key];
      }
      if (liveLayout.headerStyleByKey[c.key]) {
        c.header_style = { ...liveLayout.headerStyleByKey[c.key] };
      }
    });
    rebalanceColumnWidths(tab.columns);
  }
  if (Array.isArray(tab.titles) && liveLayout.titleStyles.length) {
    tab.titles = tab.titles.map((t, idx) => {
      const ref = liveLayout.titleStyles[Math.min(idx, liveLayout.titleStyles.length - 1)];
      if (!ref) return t;
      const obj = typeof t === 'string' ? { text: t } : { ...t };
      return { ...ref, text: obj.text ?? '' };
    });
  }
  if (liveLayout.cellDefaultStyle && Array.isArray(tab.rows) && Array.isArray(tab.columns)) {
    const colKeys = tab.columns.filter(c => !c.is_stt).map(c => c.key);
    tab.rows.forEach(r => {
      if (!r || r.is_group) return;
      const styles = r._styles ? { ...r._styles } : {};
      let touched = false;
      colKeys.forEach(k => {
        const cur = styles[k] ? { ...styles[k] } : {};
        let changed = false;
        if (liveLayout.cellDefaultStyle.font && !cur.font) {
          cur.font = liveLayout.cellDefaultStyle.font;
          changed = true;
        }
        if (liveLayout.cellDefaultStyle.size && !cur.size) {
          cur.size = liveLayout.cellDefaultStyle.size;
          changed = true;
        }
        if (liveLayout.cellDefaultStyle.lineHeight && !cur.lineHeight) {
          cur.lineHeight = liveLayout.cellDefaultStyle.lineHeight;
          changed = true;
        }
        if (changed) {
          styles[k] = cur;
          touched = true;
        }
      });
      if (touched) r._styles = styles;
    });
  }
  return tab;
}

function bpSimpleHash(str) {
  let h = 2166136261;
  const s = String(str || '');
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(36);
}

function bpGetProgressStorageKey() {
  return [
    bpState.term,
    bpState.cat,
    bpState.startPage,
    bpState.totalPages,
    bpState.chunkSize,
    bpSimpleHash(bpState.tabNames.join('\n')),
  ].join('|');
}

function bpLoadProgressMap() {
  try {
    const raw = JSON.parse(localStorage.getItem(BP_PROGRESS_KEY) || '{}');
    return (raw && typeof raw === 'object') ? raw : {};
  } catch (_) {
    return {};
  }
}

function bpSaveCurrentProgress() {
  if (!bpState.totalPages || !bpState.chunks.length) return;
  try {
    const map = bpLoadProgressMap();
    const key = bpGetProgressStorageKey();
    const chunkStatuses = {};
    bpState.chunks.forEach(c => {
      if (c.status === 'done' || c.status === 'odd_done') {
        chunkStatuses[c.idx] = c.status;
      }
    });
    map[key] = { chunks: chunkStatuses, updatedAt: Date.now() };
    const keys = Object.keys(map);
    if (keys.length > 30) {
      keys.sort((a, b) => (map[a]?.updatedAt || 0) - (map[b]?.updatedAt || 0));
      keys.slice(0, keys.length - 30).forEach(k => delete map[k]);
    }
    localStorage.setItem(BP_PROGRESS_KEY, JSON.stringify(map));
  } catch (_) {}
}

function bpClearCurrentProgress() {
  try {
    const map = bpLoadProgressMap();
    delete map[bpGetProgressStorageKey()];
    localStorage.setItem(BP_PROGRESS_KEY, JSON.stringify(map));
  } catch (_) {}
  bpState.chunks.forEach(c => {
    c.status = 'pending';
    c.errorMsg = '';
  });
  bpHideCooldownBanner();
  bpRenderChunkList();
  toast('Đã đặt lại tiến độ in các lô');
}

function bpSetStep(stepNum) {
  bpState.step = stepNum;
  const s1 = document.getElementById('bpStep1');
  const s2 = document.getElementById('bpStep2');
  const sub = document.getElementById('batchPrintSubTitle');
  if (s1) s1.classList.toggle('hidden', stepNum !== 1);
  if (s2) s2.classList.toggle('hidden', stepNum !== 2);
  if (sub) {
    sub.textContent = stepNum === 1
      ? 'Gộp các Tab thành 1 file Word liên tục số trang, rồi chia lô in chống nóng máy in'
      : 'In từng lô nhỏ để bảo vệ máy in · Số trang luôn liên tục chuẩn Word';
  }
}

function bpSetBuildProgress(show, pct = 0, text = '') {
  const wrap = document.getElementById('bpBuildProgressWrap');
  const fill = document.getElementById('bpBuildProgressFill');
  const lbl = document.getElementById('bpBuildProgressText');
  const pctEl = document.getElementById('bpBuildProgressPct');
  if (!wrap) return;
  wrap.classList.toggle('hidden', !show);
  if (fill) fill.style.width = `${Math.max(0, Math.min(100, Math.round(pct)))}%`;
  if (lbl && text) lbl.textContent = text;
  if (pctEl) pctEl.textContent = `${Math.max(0, Math.min(100, Math.round(pct)))}%`;
}

function bpShowCooldownBanner(msg) {
  const box = document.getElementById('bpCooldownBanner');
  const txt = document.getElementById('bpCooldownText');
  if (!box || !txt) return;
  txt.textContent = msg;
  box.classList.remove('hidden');
}

function bpHideCooldownBanner() {
  document.getElementById('bpCooldownBanner')?.classList.add('hidden');
}

function bpIsColIdxRow(r) {
  if (!r || typeof r !== 'object') return false;
  const vals = Object.entries(r)
    .filter(([k, v]) => !k.startsWith('_') && k !== 'stt' && String(v || '').trim() !== '')
    .map(([, v]) => String(v || '').trim());
  if (vals.length < 3) return false;
  if (!vals.every(v => /^\(?\d{1,2}\)?\.?$/.test(v))) return false;
  return String(r.so_ky_hieu || '').trim().replace(/[().]/g, '') === '2'
    && String(r.ngay_thang || '').trim().replace(/[().]/g, '') === '3'
    && String(r.trich_yeu || '').trim().replace(/[().]/g, '') === '4';
}

function bpCompactRowStyles(rawStyles) {
  if (!rawStyles || typeof rawStyles !== 'object') return null;
  const out = {};
  for (const [colKey, st] of Object.entries(rawStyles)) {
    if (!st || typeof st !== 'object') continue;
    const clean = {};
    if (st.font && String(st.font).trim() && String(st.font).trim() !== 'Times New Roman') {
      clean.font = String(st.font).trim();
    }
    if (st.size && Number(st.size) > 0) clean.size = Number(st.size);
    if (st.bold) clean.bold = true;
    if (st.italic) clean.italic = true;
    if (st.underline) clean.underline = true;
    if (st.color && String(st.color).trim() && String(st.color).trim().toLowerCase() !== '#000000') {
      clean.color = String(st.color).trim();
    }
    if (st.align) clean.align = st.align;
    if (st.valign) clean.valign = st.valign;
    if (st.lineHeight && Number(st.lineHeight) > 0) clean.lineHeight = Number(st.lineHeight);
    if (Object.keys(clean).length > 0) out[colKey] = clean;
  }
  return Object.keys(out).length > 0 ? out : null;
}

const _MLVB_TITLE_NO_BREAK_RE = [
  /ĐẢNG ỦY KHỐI DOANH NGHIỆP(?:\s+TỈNH)?/g,
  /ĐẢNG BỘ KHỐI DOANH NGHIỆP(?:\s+TỈNH)?/g,
  /ĐẠI HỘI ĐẠI BIỂU/g,
  /BAN CHẤP HÀNH/g,
  /BAN THƯỜNG VỤ/g,
  /BAN THƯỜNG TRỰC/g,
  /TIỂU BAN NHÂN SỰ/g,
  /PHÓ BÍ THƯ/g,
  /CHỦ NHIỆM/g,
  /LẦN THỨ\s+[IVX\d]+/g,
  /KHÓA\s+[IVX\d]+/g,
  /NHIỆM KỲ\s+\d{4}\s*[–\-]\s*\d{4}/g,
  /\d{4}\s*[–\-]\s*\d{4}/g,
  /TỪ\s+(?:THÁNG|NGÀY|NĂM)\s+[\d/]+/g,
  /ĐẾN\s+(?:THÁNG|NGÀY|NĂM)\s+[\d/]+/g,
  /THÁNG,\s*QUÝ,\s*6\s*THÁNG(?:,\s*9\s*THÁNG)?(?:,\s*NĂM)?/g,
  /TIÊU CHUẨN CHÍNH TRỊ/g,
  /CÔNG TÁC CÁN BỘ/g,
  /XÂY DỰNG ĐẢNG/g,
  /CHƯƠNG TRÌNH HÀNH ĐỘNG/g,
  /BÁO CÁO CHÍNH TRỊ/g,
  /BÁO CÁO KIỂM ĐIỂM/g,
  /HƯỚNG DẪN/g,
  /CHUẨN BỊ/g,
];

const _MLVB_TITLE_PREFER_BEFORE = [
  [/^(?:TRÌNH|CHUẨN BỊ|DỰ)\s+ĐẠI HỘI\b/, -650],
  [/^LẦN THỨ\s+[IVX\d]+,\s*NHIỆM KỲ\b/, -620],
  [/^KHÓA\s+[IVX\d]+,\s*NHIỆM KỲ\b/, -580],
  [/^NHIỆM KỲ\s+\d{4}\b/, -420],
  [/^TỪ\s+(?:THÁNG|NGÀY|NĂM)\s+\d/, -550],
  [/^VÀ\s+TIỂU BAN\b/, -520],
  [/^VÀ\s+CÁC\b/, -320],
  [/^HƯỚNG DẪN\b/, -380],
  [/^VỀ\s+(?:VIỆC|CÔNG TÁC|TIÊU CHUẨN|THÀNH LẬP|KẾT LUẬN|KIỂM TRA|SƠ KẾT|CHUYÊN ĐỀ|CHẾ ĐỘ|BIÊN SOẠN|NHẬN XÉT|BAN HÀNH)\b/, -340],
  [/^VỀ\s+/, -220],
];

function smartWrapMlvbTitle(rawText, isLandscape = true) {
  const s = String(rawText || '').trim().toLocaleUpperCase('vi-VN');
  if (!s) return '';
  const maxChars = isLandscape ? 92 : 60;
  const outLines = [];

  for (const rawPara of s.split('\n')) {
    const para = rawPara.replace(/\s+/g, ' ').trim();
    if (!para) continue;
    if (para.length <= maxChars) {
      outLines.push(para);
      continue;
    }

    const words = para.split(' ');
    const n = words.length;
    const starts = [];
    const ends = [];
    let pos = 0;
    for (let i = 0; i < n; i++) {
      starts.push(pos);
      pos += words[i].length;
      ends.push(pos);
      pos += 1;
    }

    const protectedBreaks = new Set();
    for (const rePat of _MLVB_TITLE_NO_BREAK_RE) {
      rePat.lastIndex = 0;
      let m;
      while ((m = rePat.exec(para)) !== null) {
        const ms = m.index;
        const me = ms + m[0].length;
        for (let wi = 1; wi < n; wi++) {
          if (ms < starts[wi] && starts[wi] < me) protectedBreaks.add(wi);
        }
      }
    }

    const breakBonus = new Array(n + 1).fill(0);
    for (let wi = 1; wi < n; wi++) {
      const prevW = words[wi - 1];
      const tailStr = para.slice(starts[wi]);
      let b = 0;
      if (prevW.endsWith(';')) b -= 950;
      else if (prevW.endsWith(',')) b -= 380;
      else if (prevW.endsWith(':')) b -= 300;
      for (const [rePat, bonus] of _MLVB_TITLE_PREFER_BEFORE) {
        if (rePat.test(tailStr)) {
          b = b < 0 ? Math.min(b, bonus) : (b + bonus);
          break;
        }
      }
      if (protectedBreaks.has(wi) && !prevW.endsWith(';') && !prevW.endsWith(',')) {
        b += 900;
      }
      breakBonus[wi] = b;
    }

    const solveK = (kLines) => {
      const INF = 1e18;
      const dp = Array.from({ length: kLines + 1 }, () => new Array(n + 1).fill(INF));
      const parent = Array.from({ length: kLines + 1 }, () => new Array(n + 1).fill(-1));
      dp[0][0] = 0;
      const target = para.length / kLines;
      for (let l = 1; l <= kLines; l++) {
        for (let j = l; j <= n; j++) {
          for (let i = l - 1; i < j; i++) {
            if (dp[l - 1][i] >= INF) continue;
            const lineLen = ends[j - 1] - starts[i];
            if (lineLen > maxChars) continue;
            const diff = lineLen - target;
            let cost = dp[l - 1][i] + diff * diff * 0.22;
            if (lineLen < 22 && l === kLines && !/^(?:LẦN THỨ|KHÓA|NHIỆM KỲ|TỪ\s+THÁNG)/.test(para.slice(starts[i]))) {
              cost += 1200;
            } else if (lineLen < 28) {
              cost += 450;
            }
            if (j < n) cost += breakBonus[j];
            if (cost < dp[l][j]) {
              dp[l][j] = cost;
              parent[l][j] = i;
            }
          }
        }
      }
      if (dp[kLines][n] >= INF) return { lines: null, cost: INF };
      const lines = [];
      let cur = n;
      for (let l = kLines; l >= 1; l--) {
        const prev = parent[l][cur];
        lines.push(words.slice(prev, cur).join(' '));
        cur = prev;
      }
      lines.reverse();
      return { lines, cost: dp[kLines][n] };
    };

    const minK = Math.max(2, Math.ceil(para.length / maxChars));
    let bestLines = null;
    for (let kTry = minK; kTry < minK + 4; kTry++) {
      const r1 = solveK(kTry);
      if (r1.lines) {
        bestLines = r1.lines;
        if (kTry < 4 && para.length >= maxChars * (kTry - 0.15)) {
          const r2 = solveK(kTry + 1);
          if (r2.lines && r2.cost + 250 < r1.cost) bestLines = r2.lines;
        }
        break;
      }
    }
    if (bestLines) outLines.push(...bestLines);
    else outLines.push(para);
  }
  return outLines.join('\n');
}

const _MLVB_AUTHOR_EXACT_MAP = {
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
  'btg': 'Ban Tuyên giáo',
  'ban tuyên giáo': 'Ban Tuyên giáo',
  'btg-đukdn': 'BTG-ĐUKDN',
  'btg-tu': 'BTG-TU',
  'btgtu': 'BTG-TU',
  'ban tuyên giáo-tỉnh ủy': 'Ban Tuyên giáo-Tỉnh Ủy',
  'ban tuyên giáo-tỉnh uỷ': 'Ban Tuyên giáo-Tỉnh Ủy',
  'ubkt': 'UBKT',
  'ubkt-đukdn': 'UBKT-ĐUKDN',
  'ubkt-tu': 'UBKT-TU',
  'ubkttu': 'UBKT-TU',
  'tỉnh ủy đồng nai-ubkt': 'UBKT-TU',
  'tỉnh uỷ đồng nai-ubkt': 'UBKT-TU',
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
  'btc-btg-ubkt-đukdn': 'BTC-BTG-UBKT-ĐUKDN',
  'ban tc-ban tg-ubkt': 'BTC-BTG-UBKT-ĐUKDN',
  'bcđ 07': 'BCĐ-07',
  'bcđ07': 'BCĐ-07',
  'bcđ-07': 'BCĐ-07',
  'bcđ 35': 'BCĐ-35',
  'bcđ35': 'BCĐ-35',
  'bcđ-35': 'BCĐ-35',
  'bcđ36': 'BCĐ-35',
  'ban chỉ đạo thực hiện qcdc': 'BCĐ Thực hiện QCDC',
  'bcđ thực hiện qcdc': 'BCĐ Thực hiện QCDC',
  'đhđb-đbkdn': 'ĐHĐB-ĐBKDN',
  'đhđb-đbkdn tỉnh': 'ĐHĐB-ĐBKDN Tỉnh',
  'tbns-đukdn': 'TBNS-ĐUKDN',
  'tiểu ban nhân sự': 'TBNS-ĐUKDN',
  'tbds-đukdn': 'TBDS-ĐUKDN',
  'tbvk-đukdn': 'TBVK-ĐUKDN',
  'ttđ-đukdn': 'TTĐ-ĐUKDN',
  'bch-đukdn': 'BCH-ĐUKDN',
  'bch-tw': 'BCH-TW',
  'cbcq-đukdn': 'CBCQ-ĐUKDN',
  'cbcqđuk': 'CBCQ-ĐUKDN',
  'chi bộ cơ quan đảng ủy khối': 'CBCQ-ĐUKDN',
  'chi bộ cơ quan đảng uỷ khối': 'CBCQ-ĐUKDN',
  'chi bộ cơ quan': 'CBCQ-ĐUKDN',
  'cqđuk': 'CQ-ĐUKDN',
  'cqđukdn': 'CQ-ĐUKDN',
  'tu': 'Tỉnh Ủy',
  'tỉnh ủy': 'Tỉnh Ủy',
  'tỉnh uỷ': 'Tỉnh Ủy',
  'tỉnh ủy đồng nai': 'Tỉnh Ủy Đồng Nai',
  'tỉnh uỷ đồng nai': 'Tỉnh Ủy Đồng Nai',
  'tỉnh ủy đn': 'Tỉnh Ủy Đồng Nai',
  'tổ giúp việc-tỉnh ủy': 'Tổ Giúp việc-Tỉnh Ủy',
  'tổ giúp việc-tỉnh uỷ': 'Tổ Giúp việc-Tỉnh Ủy',
};

const _AUTHOR_KEEP_UPPER_JS = new Set([
  'BCH', 'BTV', 'BTC', 'BTG', 'UBKT', 'VP', 'TU', 'TW', 'ĐUKDN', 'ĐBKDN', 'ĐUKKT', 'ĐBKKT',
  'ĐUK', 'ĐU', 'ĐN', 'TNHH', 'MTV', 'CP', 'TMCP', 'KCN', 'BQL', 'IDICO', 'BIBICA', 'NET',
  'TTC', 'VN', 'UBND', 'NHNN', 'PTNT', 'ĐT', 'PTVN', 'DVTH', 'XSKT', 'KT', 'QCDC', 'CCB',
  'BCĐ', 'ĐCSVN', 'CB', 'CFT', 'VTĐB', 'CPĐTPT', 'NH', 'BP', 'CNTP', 'PTKCN', 'ĐLĐN',
  'CKCN', 'TTĐ', 'TBNS', 'TBDS', 'TBVK', 'CBCQ', 'CQ', 'ĐHĐB', 'TP', 'HĐND', 'MTTQ',
  'VPĐUKDN', 'ĐUTCTCNTP', 'ĐUTCT', 'ĐUCT', 'CBCĐ', 'CBBQL', 'CBCTDĐ', 'CNTPĐN', 'ĐUBQL',
  'TC', 'TG', 'TN', 'CT',
  'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X',
]);
const _AUTHOR_LOWER_MID_JS = new Set(['và', 'của', 'các', 'tại', 'về', 'số', 'từ', 'đến', 'cho', 'trong', 'theo', 'với']);
const _AUTHOR_BRAND_CASE_JS = {
  SONADEZI: 'Sonadezi',
  DONAFOODS: 'Donafoods',
  AJINOMOTO: 'Ajinomoto',
  'VINACAFÉ': 'Vinacafé',
  VINACAFE: 'Vinacafé',
  BIBICA: 'Bibica',
  NHNO: 'NHNo',
};

function smartTitleCaseAuthorOrg(text) {
  const letters = text.match(/[A-Za-zÀ-ỹ]/g) || [];
  if (letters.length < 5 || !text.includes(' ')) return text;
  const upperCnt = letters.filter(c => c === c.toLocaleUpperCase('vi-VN') && c !== c.toLocaleLowerCase('vi-VN')).length;
  if (upperCnt / letters.length < 0.85) return text;

  const capFirst = (w) => w ? (w.slice(0, 1).toLocaleUpperCase('vi-VN') + w.slice(1).toLocaleLowerCase('vi-VN')) : '';
  const caseSeg = (seg, isFirstSeg) => seg.split(' ').filter(Boolean).map((w, idx) => {
    if (w.includes('&')) return w.split('&').map(p => caseSeg(p, idx === 0 && isFirstSeg)).join('&');
    const m = w.match(/^([^A-Za-zÀ-ỹ0-9]*)([A-Za-zÀ-ỹ0-9.]+)([^A-Za-zÀ-ỹ0-9]*)$/);
    if (!m) return w;
    const [, pre, core, suf] = m;
    if (core.includes('.')) {
      return pre + core.split('.').map(dp => {
        const du = dp.toLocaleUpperCase('vi-VN');
        return (_AUTHOR_KEEP_UPPER_JS.has(du) || (du.length <= 2 && /^[A-Za-z]+$/.test(du))) ? du : capFirst(dp);
      }).join('.') + suf;
    }
    const cu = core.toLocaleUpperCase('vi-VN');
    const cl = core.toLocaleLowerCase('vi-VN');
    if (_AUTHOR_BRAND_CASE_JS[cu]) return pre + _AUTHOR_BRAND_CASE_JS[cu] + suf;
    if (_AUTHOR_KEEP_UPPER_JS.has(cu) || (/\d/.test(cu) && /[A-Za-zÀ-ỹ]/.test(cu))) return pre + cu + suf;
    if (_AUTHOR_LOWER_MID_JS.has(cl) && !(idx === 0 && isFirstSeg)) return pre + cl + suf;
    return pre + capFirst(core) + suf;
  }).join(' ');

  let res = text.split('-').map((sg, i) => caseSeg(sg, i === 0)).join('-');
  const polish = [
    [/Đảng [ỦU][yỷ]/g, 'Đảng ủy'], [/Đảng Bộ/g, 'Đảng bộ'], [/Chi Bộ/g, 'Chi bộ'],
    [/Cơ Quan/g, 'Cơ quan'], [/TP\.([A-ZÀ-Ỹ])/g, 'TP. $1'],
    [/Tỉnh Đoàn/g, 'Tỉnh đoàn'], [/Ban Tổ Chức/g, 'Ban Tổ chức'], [/Ban Tuyên Giáo/g, 'Ban Tuyên giáo'],
    [/Ban Chỉ Đạo/g, 'Ban Chỉ đạo'], [/Ban Quản Lý/g, 'Ban Quản lý'], [/Ban Thẩm Tra/g, 'Ban Thẩm tra'],
    [/Văn Phòng/g, 'Văn phòng'], [/Tổ Giúp Việc/g, 'Tổ Giúp việc'], [/Tổ Kiểm Tra/g, 'Tổ Kiểm tra'],
    [/Tổ Thẩm Tra/g, 'Tổ Thẩm tra'], [/Tiểu Ban/g, 'Tiểu ban'],
    [/Tổng Công Ty/g, 'Tổng Công ty'], [/Công Ty/g, 'Công ty'], [/(?<![A-Za-zÀ-ỹ])Cty(?![A-Za-zÀ-ỹ])/g, 'Công ty'],
    [/Cổ Phần/g, 'Cổ phần'], [/Doanh Nghiệp/g, 'Doanh nghiệp'], [/Công Nghiệp/g, 'Công nghiệp'],
    [/Thực Phẩm/g, 'Thực phẩm'], [/Điện Lực/g, 'Điện lực'], [/Viễn Thông/g, 'Viễn thông'],
    [/Xăng Dầu/g, 'Xăng dầu'], [/Phát Triển/g, 'Phát triển'], [/Đô Thị/g, 'Đô thị'],
    [/Công Đoàn/g, 'Công đoàn'], [/Đầu Tư/g, 'Đầu tư'], [/Xây Dựng/g, 'Xây dựng'],
    [/Vật Liệu/g, 'Vật liệu'], [/Chi Nhánh/g, 'Chi nhánh'], [/Bến Xe/g, 'Bến xe'],
    [/Dịch Vụ/g, 'Dịch vụ'], [/Vận Tải/g, 'Vận tải'], [/Bột Giặt/g, 'Bột giặt'],
    [/Điện Tử/g, 'Điện tử'], [/Ô Tô/g, 'Ô tô'], [/Xổ Số/g, 'Xổ số'],
    [/Kiến Thiết/g, 'Kiến thiết'], [/Tổng Hợp/g, 'Tổng hợp'], [/Một Thành Viên/g, 'Một Thành viên'],
    [/Trung Ương/g, 'Trung ương'], [/Trung Tâm/g, 'Trung tâm'], [/Tư Cách/g, 'Tư cách'],
    [/Đại Biểu/g, 'Đại biểu'], [/Xác Minh/g, 'Xác minh'], [/Giải Quyết/g, 'Giải quyết'],
    [/Khiếu Nại/g, 'Khiếu nại'], [/Bưu Chính/g, 'Bưu chính'], [/Tập Đoàn/g, 'Tập đoàn'],
  ];
  for (const [re, rep] of polish) res = res.replace(re, rep);
  return res;
}

function normalizeMlvbAuthor(rawVal) {
  let s = String(rawVal || '').normalize('NFC').trim();
  if (!s || s === '//') return s;
  s = s.replace(/\s+/g, ' ').replace(/\s*[\-–—_]\s*/g, '-').replace(/\s*\?\s*/g, '-');
  const key = s.toLocaleLowerCase('vi-VN');
  if (_MLVB_AUTHOR_EXACT_MAP[key]) return _MLVB_AUTHOR_EXACT_MAP[key];
  let out = smartTitleCaseAuthorOrg(s)
    .replace(/(?<![A-Za-zÀ-ỹ])tỉnh\s+[uủ][yỷ](?![A-Za-zÀ-ỹ])/gi, 'Tỉnh Ủy')
    .replace(/(?<![A-Za-zÀ-ỹ])ban\s+tuyên\s+giáo(?![A-Za-zÀ-ỹ])/gi, 'Ban Tuyên giáo')
    .replace(/(?<![A-Za-zÀ-ỹ])ban\s+tổ\s+chức(?![A-Za-zÀ-ỹ])/gi, 'Ban Tổ chức')
    .replace(/(?<![A-Za-zÀ-ỹ])văn\s+phòng(?=-|\s+Tỉnh Ủy(?![A-Za-zÀ-ỹ]))/gi, 'Văn phòng')
    .replace(/(?<![A-Za-zÀ-ỹ])tổ\s+giúp\s+việc(?![A-Za-zÀ-ỹ])/gi, 'Tổ Giúp việc')
    .replace(/(?<![A-Za-zÀ-ỹ])ban\s+chỉ\s+đạo(?![A-Za-zÀ-ỹ])/gi, 'Ban Chỉ đạo')
    .replace(/(?<![A-Za-zÀ-ỹ])tiểu\s+ban\s+nhân\s+sự(?![A-Za-zÀ-ỹ])/gi, 'Tiểu ban Nhân sự')
    .replace(/Tỉnh Ủy\s+ĐỒNG\s+NAI/gi, 'Tỉnh Ủy Đồng Nai')
    .replace(/(?<![A-Za-zÀ-ỹ])(ĐUKDN|ĐBKDN|ĐUKKT)\s+t[iỉ]nh(?![A-Za-zÀ-ỹ])/gi, (_, g1) => `${g1.toUpperCase()} Tỉnh`)
    .replace(/\s*-\s*/g, '-')
    .trim();
  return out;
}

// =============================================================================
// MLVB COLUMN 4 (Tên loại và trích yếu) & META CASING NORMALIZER (1:1 with backend)
// =============================================================================
const _MLVB_DOC_TYPES = [
  'BẢNG PHỤ LỤC SỐ LIỆU', 'BẢN TỰ KIỂM ĐIỂM', 'PHIẾU LẤY Ý KIẾN', 'PHIẾU BIỂU QUYẾT',
  'PHIẾU GIỚI THIỆU', 'PHIẾU TÍN NHIỆM', 'PHỤ LỤC SỐ LIỆU', 'GỢI Ý THẢO LUẬN',
  'BẢNG TỰ CHẤM ĐIỂM', 'DANH MỤC TÀI LIỆU', 'SƠ YẾU LÝ LỊCH', 'TRÍCH BIÊN BẢN',
  'BẢN KIỂM ĐIỂM', 'BẢN KÊ KHAI', 'BẢN CAM KẾT', 'BẢN NHẬN XÉT', 'BẢN ĐÁNH GIÁ',
  'BẢN TỔNG HỢP', 'BẢN THỐNG KÊ', 'BẢN GIẢI TRÌNH', 'BẢN ĐĂNG KÝ', 'BẢNG TỔNG HỢP',
  'BẢNG THỐNG KÊ', 'BẢNG PHỤ LỤC', 'BẢNG CHẤM ĐIỂM', 'BẢNG ĐÁNH GIÁ', 'BẢNG PHÂN CÔNG',
  'BẢNG KÊ KHAI', 'PHIẾU BẦU CỬ', 'PHIẾU ĐÁNH GIÁ', 'PHIẾU NHẬN XÉT', 'PHIẾU ĐĂNG KÝ',
  'PHIẾU BÁO CÁO', 'GIẤY XÁC NHẬN', 'GIẤY GIỚI THIỆU', 'GIẤY CHỨNG NHẬN', 'GIẤY TRIỆU TẬP',
  'GIẤY ĐỀ NGHỊ', 'GIẤY ĐI ĐƯỜNG', 'BÀI PHÁT BIỂU', 'BÁO CÁO NHANH', 'THƯ CHÚC MỪNG',
  'THƯ CẢM ƠN', 'BIÊN BẢN BẦU CỬ', 'ĐƠN ĐỀ NGHỊ', 'NGHỊ QUYẾT', 'QUYẾT ĐỊNH', 'QUYẾT NGHỊ',
  'KẾT LUẬN', 'THÔNG BÁO', 'KẾ HOẠCH', 'CHƯƠNG TRÌNH', 'HƯỚNG DẪN', 'QUY CHẾ', 'QUI CHẾ',
  'QUY ĐỊNH', 'CÔNG VĂN', 'CHỈ THỊ', 'BÁO CÁO', 'TỜ TRÌNH', 'BIÊN BẢN', 'GIẤY MỜI',
  'GIẤY BÁO', 'THƯ MỜI', 'DANH SÁCH', 'DANH MỤC', 'THỐNG KÊ', 'TÀI LIỆU', 'PHỤ LỤC',
  'ĐỀ ÁN', 'PHƯƠNG ÁN', 'DIỄN VĂN', 'THAM LUẬN', 'NỘI QUY', 'HỒ SƠ', 'TÓM TẮT',
  'ĐỀ CƯƠNG', 'NHẬN XÉT', 'PHIẾU BẦU', 'BẢN SAO', 'ĐIỆN MẬT', 'CÔNG ĐIỆN', 'THÔNG TRI',
  'VĂN KIỆN', 'HỘI NGHỊ', 'LÝ LỊCH', 'ĐƠN XIN', 'PHÁT BIỂU', 'SƠ ĐỒ',
];

const _MLVB_LOWER_TO_UPPER_DOC_TYPES = [
  'BẢNG PHỤ LỤC SỐ LIỆU', 'BẢN TỰ KIỂM ĐIỂM', 'PHIẾU LẤY Ý KIẾN', 'PHIẾU BIỂU QUYẾT',
  'PHIẾU GIỚI THIỆU', 'PHỤ LỤC SỐ LIỆU', 'GỢI Ý THẢO LUẬN', 'TRÍCH BIÊN BẢN',
  'BẢN KIỂM ĐIỂM', 'BẢN KÊ KHAI', 'BẢNG TỔNG HỢP', 'BẢNG THỐNG KÊ', 'PHIẾU BẦU CỬ',
  'GIẤY XÁC NHẬN', 'GIẤY GIỚI THIỆU', 'GIẤY CHỨNG NHẬN', 'BÀI PHÁT BIỂU',
  'NGHỊ QUYẾT', 'QUYẾT ĐỊNH', 'KẾT LUẬN', 'THÔNG BÁO', 'KẾ HOẠCH', 'CHƯƠNG TRÌNH',
  'HƯỚNG DẪN', 'QUY CHẾ', 'QUY ĐỊNH', 'CHỈ THỊ', 'BÁO CÁO', 'TỜ TRÌNH', 'BIÊN BẢN',
  'GIẤY MỜI', 'THƯ MỜI', 'DANH SÁCH', 'THỐNG KÊ', 'ĐỀ ÁN', 'PHƯƠNG ÁN', 'DIỄN VĂN',
  'NỘI QUY', 'HỒ SƠ',
];

const _MLVB_KEEP_UPPER_WORDS = new Set([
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
]);

const _VI_WB_L = '(?<![A-Za-zÀ-ỹ0-9_])';
const _VI_WB_R = '(?![A-Za-zÀ-ỹ0-9_])';
const _VI_ARCHIVAL_PROPER_PHRASES = [
  ['đảng\\s+cộng\\s+sản\\s+việt\\s+nam', 'Đảng Cộng sản Việt Nam'],
  ['ban\\s+chấp\\s+hành\\s+trung\\s+ương', 'Ban Chấp hành Trung ương'],
  ['ban\\s+chấp\\s+hành', 'Ban Chấp hành'],
  ['ban\\s+thường\\s+vụ', 'Ban Thường vụ'],
  ['ban\\s+thường\\s+trực', 'Ban Thường trực'],
  ['thường\\s+vụ\\s+đảng\\s+[uủ][yỷ]', 'Thường vụ Đảng ủy'],
  ['thường\\s+trực\\s+đảng\\s+[uủ][yỷ]', 'Thường trực Đảng ủy'],
  ['thường\\s+trực\\s+tỉnh\\s+[uủ][yỷ]', 'Thường trực Tỉnh ủy'],
  ['thường\\s+trực\\s+vụ', 'Thường trực vụ'],
  ['thường\\s+trực', 'Thường trực'],
  ['ban\\s+tổ\\s+chức', 'Ban Tổ chức'],
  ['ban\\s+tuyên\\s+giáo', 'Ban Tuyên giáo'],
  ['ban\\s+dân\\s+vận', 'Ban Dân vận'],
  ['ban\\s+nội\\s+chính', 'Ban Nội chính'],
  ['ban\\s+chỉ\\s+đạo', 'Ban Chỉ đạo'],
  ['ban\\s+quản\\s+lý', 'Ban Quản lý'],
  ['ban\\s+bí\\s+thư', 'Ban Bí thư'],
  ['bộ\\s+chính\\s+trị', 'Bộ Chính trị'],
  ['[uủ][yỷ]\\s+ban\\s+kiểm\\s+tra', 'Ủy ban Kiểm tra'],
  ['[uủ][yỷ]\\s+ban\\s+nhân\\s+dân', 'Ủy ban nhân dân'],
  ['hội\\s+đồng\\s+nhân\\s+dân', 'Hội đồng nhân dân'],
  ['hội\\s+đồng\\s+lương', 'Hội đồng lương'],
  ['hội\\s+đồng\\s+thi', 'Hội đồng thi'],
  ['hội\\s+đồng', 'Hội đồng'],
  ['mặt\\s+trận\\s+tổ\\s+quốc', 'Mặt trận Tổ quốc'],
  ['đảng\\s+bộ\\s+khối\\s+doanh\\s+nghiệp', 'Đảng bộ Khối Doanh nghiệp'],
  ['đảng\\s+[uủ][yỷ]\\s+khối\\s+doanh\\s+nghiệp', 'Đảng ủy Khối Doanh nghiệp'],
  ['đảng\\s+bộ\\s+khối\\s+kinh\\s+tế', 'Đảng bộ Khối Kinh tế'],
  ['đảng\\s+[uủ][yỷ]\\s+khối\\s+kinh\\s+tế', 'Đảng ủy Khối Kinh tế'],
  ['đảng\\s+bộ\\s+khối', 'Đảng bộ Khối'],
  ['đảng\\s+[uủ][yỷ]\\s+khối', 'Đảng ủy Khối'],
  ['đảng\\s+bộ\\s+tỉnh', 'Đảng bộ tỉnh'],
  ['đảng\\s+[uủ][yỷ]', 'Đảng ủy'],
  ['đảng\\s+bộ', 'Đảng bộ'],
  ['tỉnh\\s+[uủ][yỷ]', 'Tỉnh ủy'],
  ['thành\\s+[uủ][yỷ]', 'Thành ủy'],
  ['huyện\\s+[uủ][yỷ]', 'Huyện ủy'],
  ['thị\\s+[uủ][yỷ]', 'Thị ủy'],
  ['trung\\s+ương', 'Trung ương'],
  ['văn\\s+phòng', 'Văn phòng'],
  ['chính\\s+phủ', 'Chính phủ'],
  ['quốc\\s+hội', 'Quốc hội'],
  ['nhà\\s+nước', 'Nhà nước'],
  ['chi\\s+bộ', 'Chi bộ'],
  ['đoàn\\s+kiểm\\s+tra', 'Đoàn kiểm tra'],
  ['đoàn\\s+giám\\s+sát', 'Đoàn giám sát'],
  ['đoàn\\s+chủ\\s+tịch', 'Đoàn Chủ tịch'],
  ['đoàn\\s+thư\\s+ký', 'Đoàn Thư ký'],
  ['đoàn\\s+khối', 'Đoàn Khối'],
  ['đoàn\\s+thanh\\s+niên', 'Đoàn Thanh niên'],
  ['tỉnh\\s+đoàn', 'Tỉnh đoàn'],
  ['hội\\s+cựu\\s+chiến\\s+binh', 'Hội Cựu chiến binh'],
  ['công\\s+đoàn', 'Công đoàn'],
  ['liên\\s+đoàn\\s+lao\\s+động', 'Liên đoàn Lao động'],
  ['tổ\\s+kiểm\\s+phiếu', 'Tổ kiểm phiếu'],
  ['tổ\\s+thẩm\\s+tra', 'Tổ thẩm tra'],
  ['tổ\\s+công\\s+tác', 'Tổ công tác'],
  ['tiểu\\s+ban', 'Tiểu ban'],
  ['đại\\s+hội\\s+đại\\s+biểu', 'Đại hội đại biểu'],
  ['đại\\s+hội\\s+đảng', 'Đại hội Đảng'],
  ['đại\\s+hội', 'Đại hội'],
  ['hội\\s+nghị\\s+cán\\s+bộ\\s+chủ\\s+chốt', 'Hội nghị Cán bộ chủ chốt'],
  ['hội\\s+nghị', 'Hội nghị'],
  ['nghị\\s+quyết', 'Nghị quyết'],
  ['chỉ\\s+thị', 'Chỉ thị'],
  ['điều\\s+lệ\\s+đảng', 'Điều lệ Đảng'],
  ['tờ\\s+trình', 'Tờ trình'],
  ['phó\\s+bí\\s+thư', 'Phó Bí thư'],
  ['bí\\s+thư', 'Bí thư'],
  ['phó\\s+chủ\\s+tịch', 'Phó Chủ tịch'],
  ['chủ\\s+tịch', 'Chủ tịch'],
  ['phó\\s+chủ\\s+nhiệm', 'Phó Chủ nhiệm'],
  ['chủ\\s+nhiệm', 'Chủ nhiệm'],
  ['[uủ][yỷ]\\s+viên', 'Ủy viên'],
  ['phó\\s+trưởng\\s+ban', 'Phó Trưởng ban'],
  ['trưởng\\s+ban', 'Trưởng ban'],
  ['phó\\s+chánh\\s+văn\\s+phòng', 'Phó Chánh Văn phòng'],
  ['chánh\\s+văn\\s+phòng', 'Chánh Văn phòng'],
  ['phó\\s+tổng\\s+giám\\s+đốc', 'Phó Tổng Giám đốc'],
  ['tổng\\s+giám\\s+đốc', 'Tổng Giám đốc'],
  ['phó\\s+giám\\s+đốc', 'Phó Giám đốc'],
  ['giám\\s+đốc', 'Giám đốc'],
  ['chiến\\s+sĩ\\s+thi\\s+đua', 'Chiến sĩ thi đua'],
  ['huân\\s+chương\\s+lao\\s+động', 'Huân chương Lao động'],
  ['đồng\\s+nai', 'Đồng Nai'],
  ['biên\\s+h[òo][aà]', 'Biên Hòa'],
  ['long\\s+thành', 'Long Thành'],
  ['long\\s+khánh', 'Long Khánh'],
  ['nhơn\\s+trạch', 'Nhơn Trạch'],
  ['trảng\\s+bom', 'Trảng Bom'],
  ['vĩnh\\s+cửu', 'Vĩnh Cửu'],
  ['thống\\s+nhất', 'Thống Nhất'],
  ['cẩm\\s+mỹ', 'Cẩm Mỹ'],
  ['xuân\\s+lộc', 'Xuân Lộc'],
  ['định\\s+quán', 'Định Quán'],
  ['tân\\s+phú', 'Tân Phú'],
  ['việt\\s+nam', 'Việt Nam'],
  ['hồ\\s+chí\\s+minh', 'Hồ Chí Minh'],
  ['tổng\\s+công\\s+ty', 'Tổng Công ty'],
  ['công\\s+ty', 'Công ty'],
  ['ngân\\s+hàng', 'Ngân hàng'],
  ['nhà\\s+máy', 'Nhà máy'],
  ['bưu\\s+điện', 'Bưu điện'],
  ['viễn\\s+thông', 'Viễn thông'],
  ['điện\\s+lực', 'Điện lực'],
  ['xăng\\s+dầu', 'Xăng dầu'],
  ['cấp\\s+nước', 'Cấp nước'],
  ['tín\\s+nghĩa', 'Tín Nghĩa'],
  ['đồng\\s+tiến', 'Đồng Tiến'],
  ['tân\\s+mai', 'Tân Mai'],
  ['đinh\\s+thuận', 'Đinh Thuận'],
  ['cường\\s+thuận', 'Cường Thuận'],
  ['trường\\s+hải', 'Trường Hải'],
  ['phú\\s+cường', 'Phú Cường'],
  ['hóa\\s+an', 'Hóa An'],
  ['bảo\\s+việt', 'Bảo Việt'],
  ['tiên\\s+triết', 'Tiên Triết'],
  ['việt\\s+thành', 'Việt Thành'],
  ['công\\s+thương', 'Công thương'],
  ['xây\\s+dựng\\s+đảng', 'xây dựng Đảng'],
  ['kết\\s+nạp\\s+đảng(?!\\s+viên(?![A-Za-zÀ-ỹ0-9_]))', 'kết nạp Đảng'],
  ['chuyển\\s+đảng', 'chuyển Đảng'],
  ['của\\s+đảng', 'của Đảng'],
  ['tổ\\s+chức\\s+đảng', 'tổ chức Đảng'],
  ['chi,\\s*Đảng\\s+bộ', 'chi, đảng bộ'],
  ['tổ\\s+chức\\s+cơ\\s+sở\\s+đảng', 'tổ chức cơ sở đảng'],
  ['các\\s+cấp\\s+Ủy\\s+viên', 'các cấp ủy viên'],
  ['cấp\\s+Ủy\\s+viên', 'cấp ủy viên'],
  ['Đảng\\s+bộ\\s+cơ\\s+sở', 'đảng bộ cơ sở'],
].map(([pat, rep]) => [new RegExp(`${_VI_WB_L}${pat}${_VI_WB_R}`, 'gi'), rep]);

const _MLVB_ROMAN_CTX_RE = new RegExp(
  `${_VI_WB_L}(khóa|khoá|lần\\s+thứ|quý|quí|phần|mục|chương|đợt|bước|hạng|kỳ|nhiệm\\s+kỳ|tổ|đoàn|loại)\\s+(i|ii|iii|iv|v|vi|vii|viii|ix|x|xi|xii|xiii|xiv|xv|xvi|xvii|xviii|xix|xx)${_VI_WB_R}`,
  'gi'
);
const _MLVB_EMBED_CODE_RE = new RegExp(`${_VI_WB_L}(\\d+[a-z]?-)([a-zđ]{1,4})/([a-zđ0-9\\-]{2,15})${_VI_WB_R}`, 'gi');
const _MLVB_DOC_TYPE_UPPER_RE = new RegExp(
  '^(' + [..._MLVB_DOC_TYPES].sort((a, b) => b.length - a.length).map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')(?=$|[\\s:,;(\\-–—/])'
);
const _MLVB_DOC_TYPE_ANYCASE_RE = new RegExp(
  '^(' + [..._MLVB_LOWER_TO_UPPER_DOC_TYPES].sort((a, b) => b.length - a.length).map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')(?=$|[\\s:,;(])',
  'i'
);
const _VI_SURNAME_PREFIX_RE = new RegExp(
  '(?<![A-Za-zÀ-ỹ])(đồng\\s+chí|quần\\s+chúng|đ/c|ông|bà)(\\s+)' +
  '((?:nguyễn|trần|lê|phạm|hoàng|huỳnh|phan|vũ|võ|đặng|bùi|đỗ|hồ|ngô|dương|lý|đinh|trương|đoàn|lâm|trịnh|mai|đào|vương|tăng|tô|châu|tạ|cao|lưu|thái|hà|hàn|phùng|quách|la|từ|bạch|diệp|giang|kiều|lục|mạc|ninh|thạch|thân|tiêu|tống|triệu|hứa|lương)' +
  '(?:\\s+[a-zà-ỹ]{2,}){1,3})(?![A-Za-zÀ-ỹ0-9_])',
  'g'
);
const _VI_NAME_STOP_WORDS = new Set([
  'và', 'của', 'tại', 'về', 'thuộc', 'năm', 'ngày', 'tháng', 'giữ', 'được', 'bị',
  'có', 'là', 'tham', 'đảng', 'chi', 'phó', 'bí', 'chủ', 'trưởng', 'giám', 'nhân', 'cán', 'công',
]);

function _viLetterStats(s) {
  let n = 0, u = 0;
  for (const ch of String(s || '')) {
    if (/\p{L}/u.test(ch)) {
      n++;
      if (/\p{Lu}/u.test(ch)) u++;
    }
  }
  return [n, u, n ? u / n : 0];
}

function _decapitalizeViArchivalSegment(seg) {
  if (!seg || !seg.trim()) return seg;
  const mPad = seg.match(/^(\s*)([\s\S]*?)(\s*)$/);
  const [, leadWs, core, trailWs] = mPad;
  let out = core.toLowerCase();
  for (const [re, rep] of _VI_ARCHIVAL_PROPER_PHRASES) {
    out = out.replace(re, rep);
  }
  out = out.replace(_MLVB_ROMAN_CTX_RE, (_, g1, g2) => `${g1} ${g2.toUpperCase()}`);
  out = out.replace(_MLVB_EMBED_CODE_RE, (_, g1, g2, g3) => `${g1.toUpperCase()}${g2.toUpperCase()}/${g3.toUpperCase()}`);
  out = out.replace(/[A-Za-zÀ-ỹ0-9]+(?:[\-/&][A-Za-zÀ-ỹ0-9]+)*/g, (tok) => {
    const up = tok.toUpperCase();
    if (_MLVB_KEEP_UPPER_WORDS.has(up)) return up;
    if (/[\-/&]/.test(tok)) {
      const parts = tok.split(/([\-/&])/);
      if (parts.every(p => !p || /^[\-/&]$/.test(p) || _MLVB_KEEP_UPPER_WORDS.has(p.toUpperCase()))) {
        return parts.map(p => (/^[\-/&]$/.test(p) ? p : p.toUpperCase())).join('');
      }
    }
    return tok;
  });
  out = out.replace(_VI_SURNAME_PREFIX_RE, (_, prefix, sp, nameStr) => {
    const words = nameStr.split(' ');
    let stopped = false;
    const outW = words.map((w, idx) => {
      if (idx > 0 && (stopped || _VI_NAME_STOP_WORDS.has(w.toLowerCase()))) {
        stopped = true;
        return w;
      }
      return w ? w[0].toUpperCase() + w.slice(1) : w;
    });
    return prefix + sp + outW.join(' ');
  });
  out = out
    .replace(new RegExp(`${_VI_WB_L}các\\s+chi,\\s*đảng\\s+bộ\\s+cơ\\s+sở${_VI_WB_R}`, 'gi'), 'các chi, đảng bộ cơ sở')
    .replace(new RegExp(`${_VI_WB_L}V/V${_VI_WB_R}`, 'g'), 'V/v')
    .replace(new RegExp(`${_VI_WB_L}v/v${_VI_WB_R}`, 'g'), 'v/v')
    .replace(new RegExp(`${_VI_WB_L}Đ/C${_VI_WB_R}`, 'g'), 'đ/c');
  return leadWs + out + trailWs;
}

function _splitTopParens(text) {
  const res = [];
  let pos = 0;
  const re = /\([^()]*\)/g;
  let m;
  while ((m = re.exec(text)) !== null) {
    if (m.index > pos) res.push([false, text.slice(pos, m.index)]);
    res.push([true, m[0]]);
    pos = m.index + m[0].length;
  }
  if (pos < text.length) res.push([false, text.slice(pos)]);
  return res;
}

function normalizeMlvbTrichYeu(rawVal, soKyHieu = '') {
  let s = String(rawVal || '').normalize('NFC').trim();
  if (!s) return s;
  s = stripBreakProtectChars(s);
  const isCongVan = /-CV[/\-]/i.test(stripBreakProtectChars(String(soKyHieu || '')));

  let docType = '';
  let rest = s;
  const mDt = s.match(_MLVB_DOC_TYPE_UPPER_RE);
  if (mDt) {
    docType = mDt[1];
    rest = s.slice(mDt[0].length);
  } else if (!isCongVan) {
    const mLow = s.match(_MLVB_DOC_TYPE_ANYCASE_RE);
    if (mLow && mLow[1] !== mLow[1].toUpperCase()) {
      docType = mLow[1].toUpperCase();
      rest = s.slice(mLow[0].length);
    }
  }

  if (docType) {
    if (!rest.trim()) return docType;
    const chunks = _splitTopParens(rest);
    const nonParen = chunks.filter(([isP]) => !isP).map(([, ch]) => ch).join('');
    const [npN, , npRatio] = _viLetterStats(nonParen);

    if (npN >= 4 && npRatio >= 0.72) {
      const outRest = chunks.map(([isP, ch]) => {
        if (isP) {
          const [pn, , pr] = _viLetterStats(ch);
          return (pn >= 3 && pr >= 0.85) ? '(' + _decapitalizeViArchivalSegment(ch.slice(1, -1)) + ')' : ch;
        }
        const mTailMc = ch.match(/(\s*[-–]\s*)([A-ZÀ-Ỹ][a-zà-ỹ]+(?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]+)+)\s*$/);
        if (mTailMc) {
          const headPart = ch.slice(0, mTailMc.index);
          const tailPart = ch.slice(mTailMc.index);
          return _decapitalizeViArchivalSegment(headPart) + tailPart;
        }
        return _decapitalizeViArchivalSegment(ch);
      }).join('');
      return docType + outRest;
    }

    const mLeadWs = rest.match(/^(\s*)/);
    const leadWs = mLeadWs ? mLeadWs[1] : '';
    const bodyAfterWs = rest.slice(leadWs.length);
    const tokens = bodyAfterWs.split(/(\s+)/);
    let upTokEnd = 0;
    const upWords = [];
    let nonAcronymUpWords = 0;
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      if (!tok || /^\s+$/.test(tok)) continue;
      if (tok.startsWith('(')) break;
      const coreW = tok.replace(/^[\(\[\{"'.,;:/\-–—]+|[\)\]\}"'.,;:/\-–—]+$/g, '');
      const [wn, , wr] = _viLetterStats(coreW);
      if (wn === 0) {
        if (upWords.length) {
          upTokEnd = i + 1;
          continue;
        }
        break;
      }
      if (wr === 1.0) {
        if (!upWords.length && wn === 1) break;
        upWords.push(coreW);
        if (!_MLVB_KEEP_UPPER_WORDS.has(coreW.toUpperCase())) nonAcronymUpWords++;
        upTokEnd = i + 1;
      } else {
        break;
      }
    }
    if (upWords.length >= 2 && nonAcronymUpWords >= 1) {
      const upPrefix = tokens.slice(0, upTokEnd).join('');
      let tail = tokens.slice(upTokEnd).join('');
      const normPrefix = _decapitalizeViArchivalSegment(upPrefix);
      tail = tail.replace(new RegExp(`^(\\s+)(Năm|Ngày|Từ)${_VI_WB_R}`), (_, g1, g2) => g1 + g2.toLowerCase());
      tail = tail.replace(new RegExp(`^(\\s+)Kiểm điểm${_VI_WB_R}`), '$1kiểm điểm');
      return docType + leadWs + normPrefix + tail;
    }
    return docType + rest;
  }

  const chunks = _splitTopParens(s);
  const nonParen = chunks.filter(([isP]) => !isP).map(([, ch]) => ch).join('');
  const [npN, , npRatio] = _viLetterStats(nonParen);
  if (npN >= 12 && npRatio >= 0.85) {
    const res = chunks.map(([isP, ch]) => {
      if (isP) {
        const [pn, , pr] = _viLetterStats(ch);
        return (pn >= 3 && pr >= 0.85) ? '(' + _decapitalizeViArchivalSegment(ch.slice(1, -1)) + ')' : ch;
      }
      return _decapitalizeViArchivalSegment(ch);
    }).join('');
    return res ? res[0].toUpperCase() + res.slice(1) : res;
  }

  return s;
}

function normalizeMlvbMetaCase(rawVal, colKey = '') {
  const s = String(rawVal || '').normalize('NFC').trim();
  if (!s) return s;
  if (colKey === 'do_mat') {
    const low = s.toLowerCase();
    if (low === 'mật') return 'Mật';
    if (low === 'tối mật') return 'Tối mật';
    if (low === 'tuyệt mật') return 'Tuyệt mật';
    return s;
  }
  if (colKey === 'ghi_chu') {
    const [n, , r] = _viLetterStats(s);
    if (n >= 4 && r >= 0.85) {
      const low = s.toLowerCase().replace(/\s*,\s*/g, ', ');
      return low ? low[0].toUpperCase() + low.slice(1) : low;
    }
  }
  return s;
}

function bpBuildCompactTabPayload(tabName, rawData) {
  const data = (rawData && typeof rawData === 'object') ? rawData : {};
  const incomingCols = (Array.isArray(data.columns) && data.columns.length)
    ? JSON.parse(JSON.stringify(data.columns))
    : null;
  const isOldMlvbCols = incomingCols
    && !incomingCols.some(c => c.key === 'ban_goc_chinh')
    && (incomingCols.some(c => c.key === 'ban_chinh_sao') || incomingCols.some(c => c.key === 'tong_trang'));
  const columns = (incomingCols && !isOldMlvbCols)
    ? incomingCols
    : JSON.parse(JSON.stringify(DEFAULT_COLUMNS.mlvb));

  const isLand = getMoldOrientation('mlvb') === 'landscape';
  let titles;
  if (Array.isArray(data.titles) && data.titles.length) {
    titles = data.titles
      .map(t => (typeof t === 'string' ? { text: t, bold: true, size: 14, align: 'center' } : { ...t }))
      .filter(t => String(t.text || '').trim())
      .map(t => ({ ...t, text: smartWrapMlvbTitle(t.text, isLand) }));
  } else {
    const rawSheetTitle = String(data.sheet_title || '').trim();
    const t2 = String(data.title2 || '').trim()
      || ((rawSheetTitle && !/^\d+$/.test(rawSheetTitle) && rawSheetTitle.length >= 4) ? rawSheetTitle : String(tabName || '').trim());
    titles = [
      { text: smartWrapMlvbTitle(String(data.title1 || 'MỤC LỤC TÀI LIỆU VĂN BẢN'), isLand), bold: true, size: 14, align: 'center' },
      { text: smartWrapMlvbTitle(t2, isLand), bold: true, size: 14, align: 'center' },
      { text: smartWrapMlvbTitle(String(data.title3 || ''), isLand), bold: true, size: 14, align: 'center' },
    ].filter(t => t.text);
  }

  const rawRows = (Array.isArray(data.rows) ? data.rows : []).filter(r => r && !bpIsColIdxRow(r));
  const compacted = [];
  rawRows.forEach(src => {
    const r = {};
    const rawSkh = String(src.so_ky_hieu || '').trim();
    for (const [k, v] of Object.entries(src)) {
      if (k === '_row_id' || k === '_updated_by' || k === '_updated_at' || k === '_styles') continue;
      if (v === null || v === undefined) continue;
      const sv = typeof v === 'string' ? v : String(v);
      if (sv !== '') {
        if (k === 'tac_gia') r[k] = normalizeMlvbAuthor(sv);
        else if (k === 'trich_yeu') r[k] = normalizeMlvbTrichYeu(sv, rawSkh);
        else if (k === 'do_mat' || k === 'ghi_chu') r[k] = normalizeMlvbMetaCase(sv, k);
        else r[k] = sv;
      }
    }
    if (!String(r.ban_goc_chinh || '').trim() && !String(r.ban_sao || '').trim() && src.ban_chinh_sao) {
      const bcbs = String(src.ban_chinh_sao || '').trim().toUpperCase();
      const sb = String(src.so_ban || '').trim();
      if (bcbs === 'BC') r.ban_goc_chinh = sb || 'x';
      else if (bcbs === 'BS') r.ban_sao = sb || 'x';
    }
    const cleanSt = bpCompactRowStyles(src._styles) || {};
    if (isAutoJustifyProseEnabled()) {
      const tySt = cleanSt.trich_yeu ? { ...cleanSt.trich_yeu } : {};
      if (!tySt.align) {
        tySt.align = 'justify';
        cleanSt.trich_yeu = tySt;
      }
    }
    if (Object.keys(cleanSt).length > 0) r._styles = cleanSt;
    compacted.push(r);
  });

  // Trim trailing blank rows
  while (compacted.length > 0) {
    const last = compacted[compacted.length - 1];
    const hasVal = Object.entries(last).some(([k, v]) => k !== '_styles' && k !== 'stt' && String(v || '').trim() !== '');
    if (!hasVal) compacted.pop();
    else break;
  }

  // Re-assign clean sequential STT
  compacted.forEach((r, idx) => {
    r.stt = String(idx + 1);
  });

  const out = {
    tab_name: String(tabName || '').trim(),
    titles,
    columns,
    rows: compacted,
    use_ditto: Boolean(data.use_ditto),
  };
  if (data.num_styles && typeof data.num_styles === 'object' && Object.keys(data.num_styles).length) {
    out.num_styles = data.num_styles;
  }
  return out;
}

function bpCollectEmbeddedFontsForTabs(tabs) {
  if (!customFontsMap.size) return [];
  const usedLower = new Set();
  const addFont = (f) => {
    const low = String(f || '').trim().toLowerCase();
    if (low && customFontsMap.has(low)) usedLower.add(low);
  };
  tabs.forEach(t => {
    (t.titles || []).forEach(obj => { if (obj && obj.font) addFont(obj.font); });
    (t.rows || []).forEach(r => {
      if (r && r._styles) {
        Object.values(r._styles).forEach(st => { if (st && st.font) addFont(st.font); });
      }
    });
  });
  return [...usedLower].map(low => {
    const rec = customFontsMap.get(low);
    return {
      name: rec.name,
      b64: rec.b64,
      alt_name: rec.alt_name || 'Times New Roman',
      is_sans: !!rec.is_sans,
    };
  });
}

function bpSanitizeFilenamePart(s) {
  return String(s || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, m => (m === 'đ' ? 'd' : 'D'))
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '') || 'ALL';
}

const _bpColorFilters = new Set();

function getBatchPrintBaseTabs() {
  const termVal = document.getElementById('selBatchPrintTerm')?.value || '2020-2025';
  let tStart = 0, tEnd = 9999;
  const tm = termVal.match(/^(20\d{2}|199\d)-(20\d{2})$/);
  if (tm) { tStart = parseInt(tm[1], 10); tEnd = parseInt(tm[2], 10); }

  return (gsState.sheets || []).filter(sh => {
    const nm = String(sh.name || '').trim();
    if (!nm || nm.startsWith('_META') || nm.startsWith('__') || nm.toUpperCase() === 'KHUÔN MẪU') return false;
    if (tm) {
      const hint = matchTabTermHint(nm, tStart, tEnd);
      if (hint === 'no') return false;
    }
    return true;
  });
}

function renderBatchPrintColorBar() {
  const bar = document.getElementById('bpColorBar');
  if (!bar) return;
  const baseTabs = getBatchPrintBaseTabs();
  const greenOnly = document.getElementById('chkBatchPrintGreenOnly')?.checked ?? false;
  const counts = new Map();
  let noColorCnt = 0;
  baseTabs.forEach(s => {
    const hex = gsNormHex(s.tab_color);
    if (hex) counts.set(hex, (counts.get(hex) || 0) + 1);
    else noColorCnt++;
  });
  if (!counts.size) {
    _bpColorFilters.clear();
    bar.classList.add('hidden');
    bar.innerHTML = '';
    return;
  }
  // Prune selected colors that no longer appear under the active term/category filters
  for (const key of [..._bpColorFilters]) {
    if (key === 'none' && noColorCnt === 0) _bpColorFilters.delete('none');
    else if (key !== 'none' && !counts.has(key)) _bpColorFilters.delete(key);
  }
  bar.classList.remove('hidden');
  const allActive = _bpColorFilters.size === 0 && !greenOnly;
  let html = `<button type="button" class="ds-color-pill${allActive ? ' active' : ''}" data-color="all" title="Hiện tất cả màu">Tất cả (${baseTabs.length})</button>`;
  [...counts.entries()].sort((a, b) => b[1] - a[1]).forEach(([hex, cnt]) => {
    html += `<button type="button" class="ds-color-pill${_bpColorFilters.has(hex) ? ' active' : ''}" data-color="${hex}" title="Chọn/bỏ chọn màu ${hex} (chọn được nhiều màu)"><span class="ds-c-dot" style="background:${hex}"></span>${cnt}</button>`;
  });
  if (noColorCnt > 0) {
    html += `<button type="button" class="ds-color-pill${_bpColorFilters.has('none') ? ' active' : ''}" data-color="none" title="Chọn/bỏ chọn Tab không màu">Không màu (${noColorCnt})</button>`;
  }
  bar.innerHTML = html;
}

function bpResolveTabsFromMlhs() {
  const eligible = (gsState.sheets || []).filter(sh => {
    const nm = String(sh.name || '').trim();
    return nm && !nm.startsWith('_META') && !nm.startsWith('__') && nm.toUpperCase() !== 'KHUÔN MẪU';
  });

  const stripTermSuffix = (s) => String(s || '')
    .replace(/\s*[-–,]?\s*nhi[eệ]m\s*k[yỳ]\s*\d{4}\s*[-–]\s*\d{4}\s*$/i, '')
    .trim();
  const stripParens = (s) => String(s || '')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const normLoose = (s) => normTabMatchKey(s)
    .replace(/[\u00A0]/g, ' ')
    .replace(/[,.;:–—\-_/()]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const normNumKey = (s) => {
    const m = String(s || '').trim().match(/\d+/);
    return m ? String(parseInt(m[0], 10)) : '';
  };
  const extractDatesSet = (s) => {
    const out = new Set();
    const str = String(s || '');
    let m;
    const re = /\b(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})\b/g;
    while ((m = re.exec(str)) !== null) {
      let y = parseInt(m[3], 10);
      if (y < 100) y += 2000;
      out.add(`${parseInt(m[1], 10)}/${parseInt(m[2], 10)}/${y}`);
    }
    return out;
  };
  const normDateTok = (s) => {
    const m = String(s || '').trim().match(/(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})/);
    if (!m) return '';
    let y = parseInt(m[3], 10);
    if (y < 100) y += 2000;
    return `${parseInt(m[1], 10)}/${parseInt(m[2], 10)}/${y}`;
  };
  const tokenizeForScore = (s) => new Set(
    normLoose(stripParens(s))
      .replace(/\bđukdn\b/g, 'đảng ủy khối doanh nghiệp')
      .replace(/\bđukkt\b/g, 'đảng ủy khối kinh tế')
      .replace(/\bđuk\b/g, 'đảng ủy khối')
      .replace(/\bbtv\b/g, 'ban thường vụ')
      .replace(/\bbch\b/g, 'ban chấp hành')
      .replace(/\bbtt\b/g, 'ban thường trực')
      .replace(/\bctcb\b/g, 'công tác cán bộ')
      .replace(/\bqđ\b/g, 'quyết định')
      .replace(/\bcv\b/g, 'công văn')
      .replace(/\bbc\b/g, 'báo cáo')
      .replace(/\btb\b/g, 'thông báo')
      .replace(/\bkl\b/g, 'kết luận')
      .replace(/\bkh\b/g, 'kế hoạch')
      .replace(/\bttr\b/g, 'tờ trình')
      .replace(/\bbb\b/g, 'biên bản')
      .split(' ')
      .filter(w => w.length >= 2)
  );

  const exactByName = new Map();
  const normByName = new Map();
  const normByStrippedName = new Map();
  const normBySummaryTitle = new Map();
  const byHopDvbq = new Map();
  const byDatePage = new Map(); // "minDate|maxDate|lastPage" -> [sh, ...]
  const sheetProfiles = [];

  eligible.forEach(sh => {
    const nm = String(sh.name || '').trim();
    exactByName.set(nm, sh);
    const nk = normTabMatchKey(nm);
    if (nk && !normByName.has(nk)) normByName.set(nk, sh);
    const nl = normLoose(nm);
    if (nl && !normByName.has(nl)) normByName.set(nl, sh);
    const sk = normTabMatchKey(stripParens(nm));
    if (sk && !normByStrippedName.has(sk)) normByStrippedName.set(sk, sh);
    const sl = normLoose(stripParens(nm));
    if (sl && !normByStrippedName.has(sl)) normByStrippedName.set(sl, sh);

    const cache = (typeof gsTabSummaryCache !== 'undefined' && typeof gsSummaryCacheKey === 'function')
      ? gsTabSummaryCache.get(gsSummaryCacheKey(nm))
      : null;

    let cacheTitle = '';
    if (cache) {
      if (cache.sheet_title) {
        cacheTitle = String(cache.sheet_title).trim();
        const addTitleKey = (rawT) => {
          if (!rawT) return;
          const tk = normTabMatchKey(rawT);
          if (tk && !normBySummaryTitle.has(tk)) normBySummaryTitle.set(tk, sh);
          const tl = normLoose(rawT);
          if (tl && !normBySummaryTitle.has(tl)) normBySummaryTitle.set(tl, sh);
          const tsk = normLoose(stripTermSuffix(rawT));
          if (tsk && !normBySummaryTitle.has(tsk)) normBySummaryTitle.set(tsk, sh);
        };
        addTitleKey(cacheTitle);
        try { addTitleKey(formatArchivalTitle(cacheTitle)); } catch (_) {}
      }
      const chHop = normNumKey(cache.so_hop);
      const chDvbq = normNumKey(cache.so_dvbq);
      if (chHop && chDvbq) {
        const hdKey = `${chHop}|${chDvbq}`;
        if (!byHopDvbq.has(hdKey)) byHopDvbq.set(hdKey, sh);
      }
      const d1 = normDateTok(cache.min_date);
      const d2 = normDateTok(cache.max_date || cache.min_date);
      const pg = normNumKey(cache.last_page);
      if (d1 && pg) {
        const dpKey = `${d1}|${d2}|${pg}`;
        if (!byDatePage.has(dpKey)) byDatePage.set(dpKey, []);
        byDatePage.get(dpKey).push(sh);
      }
    }

    sheetProfiles.push({
      sh,
      tokens: tokenizeForScore(`${nm} ${cacheTitle}`),
      dates: extractDatesSet(`${nm} ${cacheTitle}`),
      page: cache ? normNumKey(cache.last_page) : '',
    });
  });

  const matchedTabs = [];
  const seenNames = new Set();
  const unmatchedRows = [];
  let totalRows = 0;
  let linkedBackCount = 0;

  document.querySelectorAll('#mlhsBody tr:not(.group-row)').forEach(tr => {
    const soHop = String(tr.querySelector('[data-k="hop"]')?.value || tr.querySelector('[data-k="so_hop"]')?.value || '').trim();
    const soDvbq = String(tr.querySelector('[data-k="so_hoso"]')?.value || tr.querySelector('[data-k="so_dvbq"]')?.value || '').trim();
    const tieuDe = String(tr.querySelector('[data-k="tieu_de"]')?.value || '').trim();
    const thoiGian = String(tr.querySelector('[data-k="thoi_gian"]')?.value || '').trim();
    const soTrang = String(tr.querySelector('[data-k="so_trang"]')?.value || '').trim();
    const srcTab = String(tr.dataset.srcTab || '').trim();
    if (!tieuDe && !srcTab) return;
    totalRows++;

    let hit = null;
    // a) Exact or normalized match on saved srcTab vs sh.name
    if (srcTab) {
      hit = exactByName.get(srcTab)
        || normByName.get(normTabMatchKey(srcTab))
        || normByName.get(normLoose(srcTab))
        || normByStrippedName.get(normLoose(stripParens(srcTab)))
        || null;
    }
    // b) Exact match by (Số hộp, Số ĐVBQ) from Sheet K3/L3
    if (!hit) {
      const rh = normNumKey(soHop);
      const rd = normNumKey(soDvbq);
      if (rh && rd) hit = byHopDvbq.get(`${rh}|${rd}`) || null;
    }
    // c) Exact / normalized match on tieu_de vs tab name or cached A1 sheet_title
    if (!hit && tieuDe) {
      const tdNorm = normTabMatchKey(tieuDe);
      const tdLoose = normLoose(tieuDe);
      const tdStrip = normLoose(stripTermSuffix(tieuDe));
      hit = normByName.get(tdNorm)
        || normByName.get(tdLoose)
        || normByName.get(tdStrip)
        || normByStrippedName.get(tdNorm)
        || normByStrippedName.get(tdLoose)
        || normByStrippedName.get(tdStrip)
        || normBySummaryTitle.get(tdNorm)
        || normBySummaryTitle.get(tdLoose)
        || normBySummaryTitle.get(tdStrip)
        || null;
    }
    // d) Match by (min_date, max_date, so_trang) fingerprint
    if (!hit && thoiGian && soTrang) {
      const parts = thoiGian.split(/\s*(?:\n|[-–—\u2011])\s*/).map(normDateTok).filter(Boolean);
      const d1 = parts[0] || '';
      const d2 = parts[parts.length - 1] || d1;
      const pg = normNumKey(soTrang);
      if (d1 && pg) {
        const cands = byDatePage.get(`${d1}|${d2}|${pg}`) || [];
        if (cands.length === 1) {
          hit = cands[0];
        } else if (cands.length > 1) {
          const rowToks = tokenizeForScore(tieuDe);
          let bestS = -1, bestSh = null;
          cands.forEach(csh => {
            const prof = sheetProfiles.find(p => p.sh === csh);
            if (!prof) return;
            let inter = 0;
            rowToks.forEach(w => { if (prof.tokens.has(w)) inter++; });
            if (inter > bestS) { bestS = inter; bestSh = csh; }
          });
          if (bestSh) hit = bestSh;
        }
      }
    }
    // e) Smart fuzzy token + date overlap match (handles abbreviated tab names like "HỌP BTV 16/6/2023 (TƯỜNG)")
    if (!hit && tieuDe) {
      const rowToks = tokenizeForScore(tieuDe);
      const rowDates = extractDatesSet(tieuDe);
      const rowPg = normNumKey(soTrang);
      let bestScore = 0;
      let bestSh = null;
      for (const prof of sheetProfiles) {
        if (seenNames.has(prof.sh.name)) continue;
        let inter = 0;
        rowToks.forEach(w => { if (prof.tokens.has(w)) inter++; });
        if (inter < 2) continue;
        const union = rowToks.size + prof.tokens.size - inter;
        let score = union > 0 ? (inter / union) : 0;
        // Strong bonus if explicit meeting date in title matches tab date
        let dateHit = false;
        rowDates.forEach(d => { if (prof.dates.has(d)) dateHit = true; });
        if (dateHit) score += 0.45;
        if (rowPg && prof.page && rowPg === prof.page) score += 0.25;
        if (score > bestScore) {
          bestScore = score;
          bestSh = prof.sh;
        }
      }
      if (bestSh && bestScore >= 0.62) {
        hit = bestSh;
      }
    }

    if (hit) {
      // Persist resolved srcTab back onto the row so future opens match instantly in 0ms
      if (tr.dataset.srcTab !== hit.name) {
        tr.dataset.srcTab = hit.name;
        linkedBackCount++;
      }
      if (!seenNames.has(hit.name)) {
        seenNames.add(hit.name);
        matchedTabs.push(hit);
      }
    } else {
      unmatchedRows.push({
        stt: soDvbq || soHop,
        title: tieuDe || srcTab,
      });
    }
  });

  if (linkedBackCount > 0) {
    try { saveLocal(); } catch (_) {}
  }

  return { matchedTabs, unmatchedRows, totalRows };
}

function bpRenderMlhsUnmatchedBox() {
  const box = document.getElementById('bpMlhsUnmatchedBox');
  if (!box) return;
  if (!bpState.mlhsMode || !bpState.mlhsUnmatched.length) {
    box.classList.add('hidden');
    box.innerHTML = '';
    return;
  }
  const cnt = bpState.mlhsUnmatched.length;
  const items = bpState.mlhsUnmatched.map(u => {
    const label = u.stt ? `[${esc(u.stt)}] ${esc(u.title)}` : esc(u.title);
    return `<div>• ${label}</div>`;
  }).join('');
  box.innerHTML = `
    <div class="bp-failed-head">
      <span>⚠️ Có <b>${cnt}</b> hồ sơ chưa khớp Tab</span>
      <div class="bp-failed-head-actions">
        <button type="button" class="btn btn-outline btn-xs" id="btnBpScanMlhsTitles" title="Quét nhanh tiêu đề các Tab trên Google Sheets để tự khớp thêm">Quét tiêu đề Sheets</button>
        <button type="button" class="btn btn-ghost btn-xs" id="btnBpToggleUnmatched">Xem (${cnt}) ▾</button>
      </div>
    </div>
    <div class="bp-failed-list hidden" id="bpUnmatchedList">${items}</div>
  `;
  box.classList.remove('hidden');

  document.getElementById('btnBpToggleUnmatched')?.addEventListener('click', (e) => {
    const list = document.getElementById('bpUnmatchedList');
    if (!list) return;
    const isHidden = list.classList.toggle('hidden');
    e.currentTarget.textContent = isHidden ? `Xem (${cnt}) ▾` : 'Thu gọn ▴';
  });
  document.getElementById('btnBpScanMlhsTitles')?.addEventListener('click', bpScanSheetsForMlhsMatch);
}

async function bpScanSheetsForMlhsMatch() {
  if (typeof gsFetchTabsSummaryBatch !== 'function') return;
  const btn = document.getElementById('btnBpScanMlhsTitles');
  const uncached = (gsState.sheets || []).filter(sh => {
    const nm = String(sh.name || '').trim();
    if (!nm || nm.startsWith('_META') || nm.startsWith('__') || nm.toUpperCase() === 'KHUÔN MẪU') return false;
    if (typeof gsTabSummaryCache !== 'undefined' && typeof gsSummaryCacheKey === 'function') {
      return !gsTabSummaryCache.has(gsSummaryCacheKey(nm));
    }
    return true;
  });
  if (!uncached.length) {
    bpApplyMlhsMode(true);
    return;
  }
  if (btn) { btn.disabled = true; btn.textContent = `Đang quét 0/${uncached.length}...`; }
  try {
    await gsFetchTabsSummaryBatch(uncached, {
      onProgress: (done, total) => {
        if (btn) btn.textContent = `Đang quét ${done}/${total}...`;
      },
    });
    bpApplyMlhsMode(true);
  } catch (err) {
    toast('Lỗi quét tiêu đề Sheets: ' + (err.message || err));
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = 'Quét tiêu đề Sheets'; }
  }
}

function bpClearMlhsMode() {
  bpState.mlhsMode = false;
  bpState.mlhsMatchedTabs = [];
  bpState.mlhsUnmatched = [];
  bpRenderMlhsUnmatchedBox();
}

function bpApplyMlhsMode(showToast = true) {
  const { matchedTabs, unmatchedRows, totalRows } = bpResolveTabsFromMlhs();
  if (!totalRows) {
    bpClearMlhsMode();
    if (showToast) toast('Mục lục HS hiện chưa có hồ sơ nào!');
    return false;
  }
  bpState.mlhsMode = true;
  bpState.mlhsMatchedTabs = matchedTabs;
  bpState.mlhsUnmatched = unmatchedRows;
  _bpColorFilters.clear();
  const chkGreen = document.getElementById('chkBatchPrintGreenOnly');
  if (chkGreen) chkGreen.checked = false;
  renderBatchPrintTabList();
  if (showToast) {
    const msg = unmatchedRows.length
      ? `Đã khớp ${matchedTabs.length}/${totalRows} hồ sơ từ Mục lục HS (${unmatchedRows.length} chưa khớp)`
      : `Đã khớp ${matchedTabs.length}/${totalRows} hồ sơ từ Mục lục HS`;
    toast(msg);
  }
  return true;
}

function getBatchPrintFilteredTabs() {
  if (bpState.mlhsMode) return bpState.mlhsMatchedTabs.slice();
  const greenOnly = document.getElementById('chkBatchPrintGreenOnly')?.checked ?? true;
  const list = getBatchPrintBaseTabs().filter(sh => {
    const hex = gsNormHex(sh.tab_color);
    if (_bpColorFilters.size > 0) {
      const matchNone = _bpColorFilters.has('none') && !hex;
      const matchHex = hex && _bpColorFilters.has(hex);
      if (!matchNone && !matchHex) return false;
    }
    if (greenOnly && !isGreenTabHex(sh.tab_color)) return false;
    return true;
  });
  list.sort((a, b) => extractTabSortTs(a.name) - extractTabSortTs(b.name));
  return list;
}

function renderBatchPrintTabList() {
  bpRenderMlhsUnmatchedBox();
  const listEl = document.getElementById('batchPrintTabList');
  const badge = document.getElementById('batchPrintCountBadge');
  const hintEl = document.getElementById('batchPrintStatusHint');
  if (!listEl) return;
  const tabs = getBatchPrintFilteredTabs();
  if (badge) badge.textContent = `${tabs.length} hồ sơ`;
  const rFrom = document.getElementById('inpBpRangeFrom');
  const rTo = document.getElementById('inpBpRangeTo');
  if (rFrom) rFrom.max = String(Math.max(1, tabs.length));
  if (rTo) {
    rTo.max = String(Math.max(1, tabs.length));
    if (tabs.length && Number(rTo.value) > tabs.length) rTo.value = String(tabs.length);
  }
  if (!tabs.length) {
    listEl.innerHTML = '<div style="padding:24px;text-align:center;color:#64748b;font-size:13px">Chưa khớp được hồ sơ nào từ Mục lục HS. Hãy bấm "Quét tiêu đề Sheets" ở trên hoặc kiểm tra lại bảng Mục lục HS.</div>';
    if (hintEl) hintEl.textContent = 'Chưa có hồ sơ khớp với tab trên Google Sheets';
    return;
  }
  listEl.innerHTML = tabs.map((sh, i) => {
    const col = gsNormHex(sh.tab_color) || '#e2e8f0';
    return `<label class="bp-tab-row">
      <input type="checkbox" class="bp-tab-chk" data-idx="${i}" checked />
      <span class="bp-tab-dot" style="background:${esc(col)}"></span>
      <span class="bp-tab-name"><b>#${i + 1}</b> · ${esc(sh.name)}</span>
    </label>`;
  }).join('');
  const syncCnt = () => {
    const checked = listEl.querySelectorAll('.bp-tab-chk:checked').length;
    if (hintEl) {
      hintEl.textContent = `Đã chọn ${checked}/${tabs.length} hồ sơ theo đúng thứ tự Mục lục HS`;
    }
  };
  listEl.querySelectorAll('.bp-tab-chk').forEach(c => c.addEventListener('change', syncCnt));
  syncCnt();
}

function openBatchPrintMlvbModal() {
  if (currentMold !== 'mlhs') return;
  if (!gsState.connected) {
    toast('Vui lòng kết nối Google Sheets trước!');
    openModal('modalGSheets');
    return;
  }
  bpSetBuildProgress(false);
  bpState.layoutDirty = false;
  _bpColorFilters.clear();
  bpSyncPageSetupUI();

  // Nếu đã chạy "Chia lô & In" trước đó và dữ liệu Mục lục HS / cài đặt trang in bên ngoài KHÔNG đổi -> mở thẳng lại Bước 2!
  const curMlhsSig = bpComputeMlhsSig();
  if (
    bpState.cachedMlhsSig
    && curMlhsSig === bpState.cachedMlhsSig
    && Array.isArray(bpState.fetchedTabs) && bpState.fetchedTabs.length > 0
    && Array.isArray(bpState.tabItems) && bpState.tabItems.length > 0
    && Array.isArray(bpState.chunks) && bpState.chunks.length > 0
  ) {
    bpSetStep(2);
    bpRenderChunkList();
    bpUpdateStep2HeaderUI();
    bpRenderFailedTabsBanner();
    bpSyncDownloadDocxBtn();
    const onlineBox = document.getElementById('bpBridgeOnlineBox');
    if (onlineBox) onlineBox.classList.remove('hidden');
    const hint = document.getElementById('bpStep2StatusHint');
    if (hint) {
      hint.textContent = `⚡ Đã khôi phục bản chia lô trước đó (${bpState.chunks.length} lô · ~${bpState.totalPages} trang). Dữ liệu không đổi nên không cần tải lại.`;
    }
    openModal('modalBatchPrintMlvb');
    return;
  }

  bpSetStep(1);
  const hasMlhsRows = bpApplyMlhsMode(false);
  if (!hasMlhsRows) {
    toast('Mục lục HS hiện chưa có hồ sơ nào để in Mục lục VB!');
    return;
  }
  openModal('modalBatchPrintMlvb');
  // Nếu vẫn còn hồ sơ chưa khớp Tab và bộ nhớ đệm tiêu đề Sheets chưa quét -> tự động quét ngay để khớp 100%
  if (bpState.mlhsUnmatched.length > 0 && typeof bpScanSheetsForMlhsMatch === 'function') {
    const hasUncached = (gsState.sheets || []).some(sh => {
      const nm = String(sh.name || '').trim();
      if (!nm || nm.startsWith('_META') || nm.startsWith('__') || nm.toUpperCase() === 'KHUÔN MẪU') return false;
      return typeof gsTabSummaryCache !== 'undefined' && typeof gsSummaryCacheKey === 'function'
        && !gsTabSummaryCache.has(gsSummaryCacheKey(nm));
    });
    if (hasUncached) {
      bpScanSheetsForMlhsMatch();
    }
  }
}

function bpGetCheckedTabs() {
  const tabs = getBatchPrintFilteredTabs();
  const listEl = document.getElementById('batchPrintTabList');
  if (!listEl) return [];
  const selected = [];
  listEl.querySelectorAll('.bp-tab-chk').forEach(chk => {
    if (chk.checked) {
      const sh = tabs[Number(chk.dataset.idx)];
      if (sh) selected.push(sh);
    }
  });
  return selected;
}

async function bpFetchSelectedTabsChrono(selected, onProgress, preserveOrder = false, forceRefresh = false) {
  const fetched = [];
  const failed = [];
  const toFetch = [];
  const total = selected.length;
  const urlPrefix = `${gsState.spreadsheetId || gsState.url || ''}::`;
  let doneCount = 0;

  selected.forEach(sh => {
    const cacheKey = `${urlPrefix}${sh.name}`;
    if (forceRefresh) {
      bpTabDataCache.delete(cacheKey);
      toFetch.push(sh);
    } else if (bpTabDataCache.has(cacheKey)) {
      fetched.push({ sh, data: bpTabDataCache.get(cacheKey).data });
      doneCount++;
    } else {
      toFetch.push(sh);
    }
  });

  if (doneCount > 0 && typeof onProgress === 'function') {
    onProgress(doneCount, total, fetched.length, 0, 0, 0, 'từ bộ nhớ đệm');
  }

  let retryCount = 0;
  const fallbackQueue = [];

  // Gói 1 (v3.16 Fast Path): Đọc gộp 16 tab/lượt bằng Sheets.Spreadsheets.Values.batchGet (0 lần gọi SpreadsheetApp!)
  // Tự chia nhỏ cỡ lô (16 -> 8 -> 4 -> 1) nếu gặp lô quá lớn (>4.5MB Vercel) hoặc quá thời gian (55s)
  if (toFetch.length > 0 && _gasSupportsLoadBatchApi !== false) {
    const queue = [...toFetch];
    let currentBatchSize = 16;

    while (queue.length > 0) {
      const slice = queue.splice(0, Math.min(currentBatchSize, queue.length));
      try {
        const res = await gsCallApi({
          action: 'load_sheets_batch',
          spreadsheet_id: gsState.spreadsheetId || '',
          tabs: slice.map(s => ({ name: s.name, sheet_id: s.sheet_id })),
        });
        if (!res || !res.ok || !Array.isArray(res.items)) {
          throw new Error(res?.error || 'load_sheets_batch không trả về danh sách hợp lệ');
        }
        _gasSupportsLoadBatchApi = true;
        const byReqName = new Map();
        res.items.forEach(it => {
          if (!it) return;
          if (it.requested_name) byReqName.set(it.requested_name, it);
          if (it.sheet_name && !byReqName.has(it.sheet_name)) byReqName.set(it.sheet_name, it);
        });

        slice.forEach(sh => {
          const item = byReqName.get(sh.name);
          if (item && item.ok && item.payload) {
            bpTabDataCache.set(`${urlPrefix}${sh.name}`, { data: item, ts: Date.now() });
            fetched.push({ sh, data: item });
          } else {
            // Đưa riêng tab lỗi về hàng fallback thử lại lẻ (không rớt oan cả lô!)
            fallbackQueue.push(sh);
          }
          doneCount++;
        });
        const modeLabel = res.used_sheets_api
          ? `API đọc gộp ${slice.length} tab/lượt`
          : `đọc gộp ${slice.length} tab/lượt`;
        if (typeof onProgress === 'function') {
          onProgress(Math.min(total, doneCount), total, fetched.length, failed.length, slice.length, retryCount, modeLabel);
        }
      } catch (err) {
        if (isGasUnknownActionError(err)) {
          _gasSupportsLoadBatchApi = false;
          fallbackQueue.push(...slice, ...queue);
          queue.length = 0;
          break;
        }
        // Lô quá nặng (>4.5MB / HTTP 413) hoặc timeout -> chia nhỏ cỡ lô tự động (16 -> 8 -> 4 -> 1)
        const errMsg = String(err?.message || '').toLowerCase();
        const isRetryableBatch = slice.length > 1 && (
          err?.status === 413 || err?.status === 500 || err?.status === 502 || err?.status === 504
          || (typeof isGsTimeoutOrNetworkError === 'function' && isGsTimeoutOrNetworkError(err))
          || errMsg.includes('413') || errMsg.includes('too large') || errMsg.includes('timeout') || errMsg.includes('55')
        );
        if (isRetryableBatch) {
          retryCount++;
          const nextSize = slice.length > 8 ? 8 : (slice.length > 4 ? 4 : 1);
          currentBatchSize = Math.min(currentBatchSize, nextSize);
          queue.unshift(...slice);
          if (typeof onProgress === 'function') {
            onProgress(Math.min(total, doneCount), total, fetched.length, failed.length, nextSize, retryCount, `tự chia nhỏ còn ${nextSize} tab/lượt`);
          }
          await new Promise(r => setTimeout(r, 700));
          continue;
        }
        // Lỗi với 1 tab đơn lẻ hoặc lỗi không thể chia thêm -> đẩy qua fallback thử lại lẻ
        fallbackQueue.push(...slice);
      }
    }
  } else if (toFetch.length > 0) {
    fallbackQueue.push(...toFetch);
  }

  // Fallback path (chưa cập nhật GAS v3.16 hoặc retry vài tab lẻ lỗi): đa luồng tự hồi phục (3 -> 2 -> 1 -> tự tăng lại sau 3 tab OK)
  if (fallbackQueue.length > 0) {
    // Điều chỉnh lại doneCount nếu có tab bị đẩy từ batch sang fallback
    doneCount = fetched.length + failed.length;
    let nextIdx = 0;
    let maxConcurrency = fallbackQueue.length >= 6 ? 3 : (fallbackQueue.length >= 2 ? 2 : 1);
    let consecutiveOk = 0;
    let activeWorkers = 0;

    const fetchOneSmart = async (sh) => {
      const delays = [0, 700, 1800];
      for (let attempt = 0; attempt < delays.length; attempt++) {
        if (delays[attempt] > 0) {
          retryCount++;
          await new Promise(r => setTimeout(r, delays[attempt]));
        }
        try {
          const d = await gsCallApi({ action: 'load_sheet', sheet_name: sh.name, sheet_id: sh.sheet_id });
          if (d && d.ok && d.payload) {
            bpTabDataCache.set(`${urlPrefix}${sh.name}`, { data: d, ts: Date.now() });
            consecutiveOk++;
            if (consecutiveOk >= 3 && maxConcurrency < 3) {
              maxConcurrency++;
              consecutiveOk = 0;
            }
            return { ok: true, sh, data: d };
          }
          consecutiveOk = 0;
          maxConcurrency = Math.max(1, maxConcurrency - 1);
        } catch (err) {
          consecutiveOk = 0;
          maxConcurrency = Math.max(1, maxConcurrency - 1);
          if (attempt === delays.length - 1) {
            console.warn('bpFetchSelectedTabsChrono failed:', sh.name, err);
          }
        }
      }
      return { ok: false, sh };
    };

    await new Promise((resolve) => {
      const launchNext = () => {
        if (nextIdx >= fallbackQueue.length && activeWorkers === 0) {
          resolve();
          return;
        }
        while (activeWorkers < maxConcurrency && nextIdx < fallbackQueue.length) {
          const sh = fallbackQueue[nextIdx++];
          activeWorkers++;
          fetchOneSmart(sh).then((res) => {
            if (res.ok) fetched.push({ sh: res.sh, data: res.data });
            else failed.push(res.sh);
            doneCount = fetched.length + failed.length;
            if (typeof onProgress === 'function') {
              onProgress(Math.min(total, doneCount), total, fetched.length, failed.length, maxConcurrency, retryCount);
            }
          }).finally(() => {
            activeWorkers--;
            launchNext();
          });
        }
      };
      launchNext();
    });
  }

  if (preserveOrder) {
    const orderIdx = new Map(selected.map((s, i) => [s.name, i]));
    fetched.sort((a, b) => (orderIdx.get(a.sh.name) ?? 0) - (orderIdx.get(b.sh.name) ?? 0));
  } else {
    // Sort fetched tabs chronologically ascending by earliest document date inside each tab
    fetched.forEach(item => {
      const rows = (item.data.payload && Array.isArray(item.data.payload.rows)) ? item.data.payload.rows : [];
      let minTs = Number.MAX_SAFE_INTEGER;
      rows.forEach(r => {
        if (!r || r.is_group) return;
        const ds = extractDatesFromCellText(r.ngay_thang || r.ngay || r.thoi_gian || '');
        ds.forEach(d => { if (d.ts < minTs) minTs = d.ts; });
      });
      item._sortTs = (minTs < Number.MAX_SAFE_INTEGER) ? minTs : extractTabSortTs(item.sh.name);
    });
    fetched.sort((a, b) => a._sortTs - b._sortTs);
  }
  return { fetched, failed };
}

function bpRenderFailedTabsBanner() {
  const box = document.getElementById('bpFailedTabsBox');
  const titleEl = document.getElementById('bpFailedTabsTitle');
  const listEl = document.getElementById('bpFailedTabsList');
  if (!box) return;
  const failed = Array.isArray(bpState.failedTabs) ? bpState.failedTabs : [];
  if (!failed.length) {
    box.classList.add('hidden');
    return;
  }
  if (titleEl) titleEl.textContent = `Chưa tải được ${failed.length} tab (đã thử lại 3 lần)`;
  if (listEl) listEl.textContent = failed.map(s => s.name).join(' · ');
  box.classList.remove('hidden');
}

function bpSyncDownloadDocxBtn() {
  const btn = document.getElementById('btnBpDownloadDocx');
  const pBtn = document.getElementById('btnBpPreviewDocx');
  [btn, pBtn].forEach(b => {
    if (!b) return;
    if (bpState.docxBuilding) {
      b.disabled = true;
      b.textContent = 'Đang tạo Word...';
    } else if (bpState.docxBlob) {
      b.disabled = false;
      b.textContent = 'Xuất Word tổng hợp (.docx)';
    } else {
      b.disabled = false;
      b.textContent = 'Xuất Word tổng hợp (.docx)';
    }
  });
}

async function bpDownloadMergedDocx() {
  if (!Array.isArray(bpState.fetchedTabs) || !bpState.fetchedTabs.length) {
    return toast('Chưa có danh sách hồ sơ để xuất Word tổng hợp!');
  }
  if (!bpState.docxBlob) {
    if (bpState.docxBuilding) return toast('Đang tạo file Word tổng hợp, vui lòng đợi giây lát...');
    bpState.docxBuilding = true;
    bpSyncDownloadDocxBtn();
    const hint = document.getElementById('bpStep2StatusHint');
    const setStatus = (msg, btnLabel) => {
      if (hint) hint.textContent = msg;
      [document.getElementById('btnBpDownloadDocx'), document.getElementById('btnBpPreviewDocx')].forEach(b => {
        if (b && btnLabel) b.textContent = btnLabel;
      });
    };
    toast(`Đang tạo file Word tổng hợp (${bpState.fetchedTabs.length} hồ sơ theo đúng thứ tự Mục lục HS)...`);
    try {
      await bpRenderDocxFromFetched(bpState.fetchedTabs, {
        termVal: 'MLHS',
        catVal: 'TONG_HOP',
        startPage: bpState.startPage || 1,
        preserveChunks: true,
        onProgress: (partIdx, partTotal, phase) => {
          if (phase === 'merge') {
            setStatus(`Đang ghép ${partTotal} phần thành 1 file Word duy nhất...`, 'Đang ghép Word...');
          } else {
            setStatus(`Đang tạo Word tổng hợp phần ${partIdx}/${partTotal} (${bpState.fetchedTabs.length} hồ sơ)...`, `Tạo Word (${partIdx}/${partTotal})...`);
          }
        },
      });
    } catch (err) {
      bpState.docxBuilding = false;
      bpSyncDownloadDocxBtn();
      if (hint) hint.textContent = 'Lỗi xuất Word tổng hợp: ' + (err.message || err);
      return toast('Lỗi tạo file Word tổng hợp: ' + (err.message || err));
    }
    bpState.docxBuilding = false;
    bpSyncDownloadDocxBtn();
    if (hint) hint.textContent = `Đã tạo xong file Word tổng hợp (${bpState.fetchedTabs.length} hồ sơ).`;
  }
  if (!bpState.docxBlob) return toast('Không tạo được file Word tổng hợp!');
  const url = URL.createObjectURL(bpState.docxBlob);
  const a = document.createElement('a');
  a.href = url;
  a.download = bpState.filename || 'MucLucVB_TongHop_TheoMLHS.docx';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  const mb = (bpState.docxBlob.size / (1024 * 1024)).toFixed(2);
  toast(`Đã tải file Word tổng hợp (${bpState.fetchedTabs.length} hồ sơ · ${mb} MB)!`);
}

async function bpRetryFailedTabs() {
  const failed = Array.isArray(bpState.failedTabs) ? [...bpState.failedTabs] : [];
  if (!failed.length || bpState.busy) return;
  const btn = document.getElementById('btnBpRetryFailedTabs');
  const hint = document.getElementById('bpStep2StatusHint');
  bpState.busy = true;
  if (btn) { btn.disabled = true; btn.textContent = 'Đang thử lại...'; }
  try {
    const res = await bpFetchSelectedTabsChrono(failed, (done, total, okCnt) => {
      if (hint) hint.textContent = `Đang tải lại tab lỗi ${done}/${total} (thành công ${okCnt})...`;
    }, bpState.mlhsMode, true);
    if (res.fetched.length) {
      const merged = [...(bpState.fetchedTabs || []), ...res.fetched];
      if (bpState.mlhsMode && Array.isArray(bpState.selectedTabsSnapshot) && bpState.selectedTabsSnapshot.length) {
        const orderMap = new Map(bpState.selectedTabsSnapshot.map((s, i) => [s.name, i]));
        merged.sort((a, b) => (orderMap.get(a.sh.name) ?? 999999) - (orderMap.get(b.sh.name) ?? 999999));
      } else {
        merged.sort((a, b) => (a._sortTs || 0) - (b._sortTs || 0));
      }
      bpState.fetchedTabs = merged;
      bpState.tabNames = merged.map(x => x.sh.name);
      bpState.docxBlob = null;
      bpBuildBrowserTabItems(merged);
      bpRebuildChunks();
      bpUpdateStep2HeaderUI();
      bpSyncDownloadDocxBtn();
      toast(`Đã tải bổ sung thành công ${res.fetched.length} tab!`);
    } else {
      toast('Vẫn chưa tải được tab lỗi. Hãy thử lại sau vài giây.');
    }
    bpState.failedTabs = res.failed;
    bpRenderFailedTabsBanner();
  } finally {
    bpState.busy = false;
    if (btn) { btn.disabled = false; btn.textContent = 'Thử lại tab lỗi'; }
  }
}

function bpStartBackgroundDocxBuild(fetched) {
  bpState.docxBlob = null;
  bpState.docxBuilding = true;
  bpSyncDownloadDocxBtn();
  bpRenderDocxFromFetched(fetched, {
    termVal: bpState.term,
    catVal: bpState.cat,
    startPage: bpState.startPage,
  }).catch((err) => {
    console.warn('Background docx build failed:', err);
  }).finally(() => {
    bpState.docxBuilding = false;
    bpSyncDownloadDocxBtn();
  });
}

function bpBuildBrowserTabItems(fetched) {
  const useLiveLayout = Boolean(document.getElementById('chkBatchUseCurrentLayout')?.checked ?? true);
  const liveLayout = useLiveLayout ? bpCaptureLiveMlvbLayout() : null;
  const origPayload = collectPayload('mlvb');
  const isLand = getMoldOrientation('mlvb') === 'landscape';
  const pKey = getPagePaperSizeKey();
  const m = getPageMarginsCm();

  const paperMm = (pKey === 'A3') ? [297, 420] : (pKey === 'A5' ? [148, 210] : [210, 297]);
  const pageWmm = isLand ? paperMm[1] : paperMm[0];
  const pageHmm = isLand ? paperMm[0] : paperMm[1];
  const pxPerMm = 96 / 25.4;
  const usableWpx = Math.max(200, (pageWmm - (Number(m.left) || 1.4) * 10 - (Number(m.right) || 1.4) * 10) * pxPerMm);
  const usableHpx = Math.max(250, (pageHmm - (Number(m.top) || 1.5) * 10 - (Number(m.bottom) || 1.5) * 10) * pxPerMm);

  const meas = document.createElement('div');
  meas.style.cssText = `position:fixed;left:-99999px;top:0;width:${usableWpx}px;visibility:hidden;pointer-events:none;background:#fff;`;
  document.body.appendChild(meas);

  const tabItems = [];
  let totalPages = 0;
  gsState.isApplyingRemote = true;
  try {
    for (const { sh, data } of fetched) {
      const tabPayload = liveLayout
        ? bpApplyLiveLayoutToTab(bpBuildCompactTabPayload(sh.name, data.payload), liveLayout)
        : data.payload;
      applyPayload('mlvb', tabPayload);
      const clone = buildCleanPrintClone('mlvb');
      if (!clone) continue;
      meas.innerHTML = '';
      meas.appendChild(clone.cloneNode(true));
      const h = meas.scrollHeight || usableHpx;
      const pageCount = Math.max(1, Math.ceil(h / usableHpx));
      totalPages += pageCount;
      tabItems.push({ name: sh.name, pageCount, clone });
    }
  } finally {
    document.body.removeChild(meas);
    applyPayload('mlvb', origPayload);
    gsState.isApplyingRemote = false;
  }

  bpState.tabItems = tabItems;
  bpState.totalPages = totalPages;
  return tabItems;
}

function bpApplyColWidthsLive(widthsPct) {
  const cols = tableColumns.mlvb;
  if (!Array.isArray(cols) || !cols.length) return;
  cols.forEach((c, idx) => {
    if (Number.isFinite(widthsPct[idx])) {
      c.width_pct = Math.round(widthsPct[idx] * 10) / 10;
    }
  });
  // Apply to all cached tab clones so printing (chunk or all-in-one) uses the exact tuned widths
  const applyToRoot = (root) => {
    if (!root) return;
    root.querySelectorAll('table colgroup').forEach(cg => {
      const colEls = cg.querySelectorAll('col');
      cols.forEach((c, idx) => {
        if (colEls[idx]) colEls[idx].style.width = `${c.width_pct}%`;
      });
    });
    // Also update inline th widths if any
    root.querySelectorAll('table thead tr:first-child th').forEach((th, idx) => {
      if (cols[idx] && th.style.width) th.style.width = `${cols[idx].width_pct}%`;
    });
  };
  (bpState.tabItems || []).forEach(item => applyToRoot(item.clone));
  applyToRoot(document.getElementById('bpPreviewBody'));
  // Sync back to live MLVB mold header & table
  try {
    renderTableHeader('mlvb');
    applyColumnWidthsToTable('mlvb');
  } catch (_) {}
  // Invalidate cached docx so next Xuất Word tổng hợp uses the newly tuned column widths
  bpState.docxBlob = null;
  if (bpState.cachedMlhsSig) {
    bpState.cachedMlhsSig = bpComputeMlhsSig();
    if (Array.isArray(bpState.selectedTabsSnapshot) && bpState.selectedTabsSnapshot.length) {
      const useLive = Boolean(document.getElementById('chkBatchUseCurrentLayout')?.checked ?? true);
      bpState.cachedSelectionSig = bpComputeSelectionSig(bpState.selectedTabsSnapshot, bpState.startPage || 1, useLive);
    }
  }
  bpSyncDownloadDocxBtn();
}

function bpRemeasurePreviewPages() {
  if (!Array.isArray(bpState.tabItems) || !bpState.tabItems.length) return;
  const isLand = getMoldOrientation('mlvb') === 'landscape';
  const m = getPageMarginsCm();
  const p = getPagePaperSize();
  const pageWmm = isLand ? p.hCm * 10 : p.wCm * 10;
  const pageHmm = isLand ? p.wCm * 10 : p.hCm * 10;
  const pxPerMm = 96 / 25.4;
  const usableWpx = Math.max(200, (pageWmm - (Number(m.left) || 1.4) * 10 - (Number(m.right) || 1.4) * 10) * pxPerMm);
  const usableHpx = Math.max(250, (pageHmm - (Number(m.top) || 1.5) * 10 - (Number(m.bottom) || 1.5) * 10) * pxPerMm);

  const meas = document.createElement('div');
  meas.style.cssText = `position:fixed;left:-99999px;top:0;width:${usableWpx}px;visibility:hidden;pointer-events:none;background:#fff;`;
  document.body.appendChild(meas);
  let totalPages = 0;
  try {
    bpState.tabItems.forEach(item => {
      meas.innerHTML = '';
      meas.appendChild(item.clone.cloneNode(true));
      const h = meas.scrollHeight || usableHpx;
      item.pageCount = Math.max(1, Math.ceil(h / usableHpx));
      totalPages += item.pageCount;
    });
  } finally {
    document.body.removeChild(meas);
  }
  bpState.totalPages = totalPages;
  bpRebuildChunks();
  bpUpdateStep2HeaderUI();
  // Update page labels inside open preview cards
  const bodyEl = document.getElementById('bpPreviewBody');
  if (bodyEl) {
    bodyEl.querySelectorAll('.bp-preview-page[data-tidx]').forEach(card => {
      const tIdx = Number(card.dataset.tidx);
      const item = bpState.tabItems[tIdx];
      const lbl = card.querySelector('.bp-preview-page-lbl');
      if (item && lbl) {
        lbl.textContent = `Hồ sơ #${tIdx + 1}: ${item.name} (~${item.pageCount || 1} trang)`;
      }
    });
  }
}

let _bpRemeasureTimer = null;

function bpAttachPreviewColResizers() {
  const bodyEl = document.getElementById('bpPreviewBody');
  const cols = tableColumns.mlvb || [];
  if (!bodyEl || !cols.length) return;

  bodyEl.querySelectorAll('.bp-preview-page table thead tr:first-child').forEach(tr => {
    const ths = Array.from(tr.querySelectorAll('th'));
    ths.forEach((th, idx) => {
      if (idx >= cols.length - 1) return; // last column has no right neighbor
      th.style.position = 'relative';
      if (th.querySelector('.bp-col-resizer')) return;
      const handle = document.createElement('span');
      handle.className = 'bp-col-resizer';
      handle.title = 'Kéo trái/phải để chỉnh chiều rộng cột (đồng bộ tất cả hồ sơ)';
      handle.addEventListener('mousedown', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const tbl = th.closest('table');
        const tblW = tbl ? tbl.getBoundingClientRect().width : 800;
        const startX = e.clientX;
        const startWidths = cols.map(c => Number(c.width_pct) || 8);
        const wLeft0 = startWidths[idx];
        const wRight0 = startWidths[idx + 1];
        const minW = 3.0;
        handle.classList.add('is-dragging');
        document.body.style.cursor = 'col-resize';
        document.body.style.userSelect = 'none';

        const onMove = (ev) => {
          const dxPct = ((ev.clientX - startX) / Math.max(200, tblW)) * 100;
          const maxGrow = Math.max(0, wRight0 - minW);
          const maxShrink = Math.max(0, wLeft0 - minW);
          const clampedDx = Math.max(-maxShrink, Math.min(maxGrow, dxPct));
          const next = startWidths.slice();
          next[idx] = Math.round((wLeft0 + clampedDx) * 10) / 10;
          next[idx + 1] = Math.round((wRight0 - clampedDx) * 10) / 10;
          bpApplyColWidthsLive(next);
          // Sync numeric inputs if expanded
          const tuner = document.getElementById('bpPreviewColTuner');
          if (tuner) {
            tuner.querySelectorAll('.bp-col-inp').forEach(inp => {
              const ci = Number(inp.dataset.idx);
              if (Number.isFinite(next[ci])) inp.value = next[ci].toFixed(1);
            });
          }
        };

        const onUp = () => {
          handle.classList.remove('is-dragging');
          document.body.style.cursor = '';
          document.body.style.userSelect = '';
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          bpRemeasurePreviewPages();
        };

        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      });
      th.appendChild(handle);
    });
  });
}

function bpRenderPreviewColTuner() {
  const wrap = document.getElementById('bpPreviewColTuner');
  if (!wrap) return;
  const cols = tableColumns.mlvb || [];
  if (!cols.length) { wrap.innerHTML = ''; return; }
  const shortLbl = (c) => String(c.label || c.key).replace(/\n+/g, ' ').replace(/\s+/g, ' ').trim();
  const sumPct = () => Math.round(cols.reduce((s, c) => s + (Number(c.width_pct) || 0), 0) * 10) / 10;
  const wasOpen = wrap.dataset.showNums === '1';

  wrap.innerHTML = `
    <div class="bp-col-tuner-head">
      <span class="bp-col-tuner-title">↔ Kéo trực tiếp viền cột trên bảng bất kỳ bên dưới — tự đồng bộ cho tất cả hồ sơ</span>
      <div class="bp-col-tuner-tools">
        <span id="bpColSumBadge" class="bp-col-sum-badge">Tổng: ${sumPct().toFixed(1)}%</span>
        <button type="button" class="btn btn-outline btn-xs" id="btnBpColToggleNums">${wasOpen ? 'Ẩn nhập %' : 'Nhập số %'}</button>
        <button type="button" class="btn btn-outline btn-xs" id="btnBpColBalance" title="Tự động cân tổng các cột về đúng 100%">Cân 100%</button>
        <button type="button" class="btn btn-ghost btn-xs" id="btnBpColReset" title="Khôi phục chiều rộng cột mặc định">Mặc định</button>
      </div>
    </div>
    <div class="bp-col-tuner-grid${wasOpen ? '' : ' hidden'}" id="bpColTunerGrid">
      ${cols.map((c, idx) => `
        <div class="bp-col-chip">
          <span class="bp-col-chip-lbl" title="${esc(shortLbl(c))}">${esc(shortLbl(c))}</span>
          <div class="bp-col-chip-ctrl">
            <button type="button" class="bp-col-step" data-idx="${idx}" data-delta="-0.5" title="Giảm 0.5%">−</button>
            <input type="number" class="bp-col-inp" data-idx="${idx}" value="${(Number(c.width_pct) || 8).toFixed(1)}" min="2" max="60" step="0.5" />
            <button type="button" class="bp-col-step" data-idx="${idx}" data-delta="0.5" title="Tăng 0.5%">+</button>
          </div>
        </div>
      `).join('')}
    </div>
  `;

  document.getElementById('btnBpColToggleNums')?.addEventListener('click', () => {
    const nextOpen = wrap.dataset.showNums !== '1';
    wrap.dataset.showNums = nextOpen ? '1' : '0';
    document.getElementById('bpColTunerGrid')?.classList.toggle('hidden', !nextOpen);
    const btn = document.getElementById('btnBpColToggleNums');
    if (btn) btn.textContent = nextOpen ? 'Ẩn nhập %' : 'Nhập số %';
  });

  const syncInputsAndApply = (changedIdx, newVal) => {
    const widths = cols.map(c => Number(c.width_pct) || 8);
    const clamped = Math.max(2, Math.min(60, Math.round((Number(newVal) || 8) * 10) / 10));
    const delta = clamped - widths[changedIdx];
    widths[changedIdx] = clamped;
    // Auto-absorb delta into 'trich_yeu' column so total stays 100% cleanly
    const tyIdx = cols.findIndex(c => c.key === 'trich_yeu');
    if (tyIdx >= 0 && tyIdx !== changedIdx) {
      const nextTy = Math.round((widths[tyIdx] - delta) * 10) / 10;
      if (nextTy >= 12 && nextTy <= 60) widths[tyIdx] = nextTy;
    }
    bpApplyColWidthsLive(widths);
    wrap.querySelectorAll('.bp-col-inp').forEach(inp => {
      const i = Number(inp.dataset.idx);
      if (document.activeElement !== inp) inp.value = widths[i].toFixed(1);
    });
    const sumEl = document.getElementById('bpColSumBadge');
    const tot = Math.round(widths.reduce((a, b) => a + b, 0) * 10) / 10;
    if (sumEl) {
      sumEl.textContent = `Tổng: ${tot.toFixed(1)}%`;
      sumEl.classList.toggle('is-warn', Math.abs(tot - 100) > 0.2);
    }
    clearTimeout(_bpRemeasureTimer);
    _bpRemeasureTimer = setTimeout(bpRemeasurePreviewPages, 250);
  };

  wrap.querySelectorAll('.bp-col-inp').forEach(inp => {
    inp.addEventListener('input', () => syncInputsAndApply(Number(inp.dataset.idx), inp.value));
    inp.addEventListener('change', () => syncInputsAndApply(Number(inp.dataset.idx), inp.value));
  });
  wrap.querySelectorAll('.bp-col-step').forEach(btn => {
    btn.addEventListener('click', () => {
      const i = Number(btn.dataset.idx);
      const d = Number(btn.dataset.delta);
      const cur = Number(cols[i]?.width_pct) || 8;
      syncInputsAndApply(i, cur + d);
      const inp = wrap.querySelector(`.bp-col-inp[data-idx="${i}"]`);
      if (inp) inp.value = (Number(cols[i].width_pct) || 8).toFixed(1);
    });
  });
  document.getElementById('btnBpColBalance')?.addEventListener('click', () => {
    const tot = cols.reduce((s, c) => s + (Number(c.width_pct) || 0), 0);
    if (tot <= 0) return;
    const scaled = cols.map(c => Math.round(((Number(c.width_pct) || 8) * 100 / tot) * 10) / 10);
    const diff = Math.round((100 - scaled.reduce((a, b) => a + b, 0)) * 10) / 10;
    const tyIdx = cols.findIndex(c => c.key === 'trich_yeu');
    if (tyIdx >= 0) scaled[tyIdx] = Math.round((scaled[tyIdx] + diff) * 10) / 10;
    bpApplyColWidthsLive(scaled);
    bpRenderPreviewColTuner();
    bpRemeasurePreviewPages();
  });
  document.getElementById('btnBpColReset')?.addEventListener('click', () => {
    const defW = (DEFAULT_COLUMNS.mlvb || []).map(c => c.width_pct);
    if (!defW.length) return;
    bpApplyColWidthsLive(defW);
    bpRenderPreviewColTuner();
    bpRemeasurePreviewPages();
    toast('Đã khôi phục chiều rộng cột mặc định');
  });
}

function bpOpenChunkPreview(chunkIdx) {
  const isAll = chunkIdx === -1;
  const c = isAll ? null : bpState.chunks[chunkIdx];
  if (!isAll && !c) return;
  const tabIndices = isAll
    ? bpState.tabItems.map((_, i) => i)
    : (Array.isArray(c.tabIndices) && c.tabIndices.length ? c.tabIndices : bpState.tabItems.map((_, i) => i));
  const items = tabIndices.map(i => ({ idx: i, item: bpState.tabItems[i] })).filter(x => x.item);
  if (!items.length) return toast('Không có nội dung hồ sơ để xem trước!');

  let overlay = document.getElementById('bpChunkPreviewOverlay');
  if (!overlay) {
    overlay = document.createElement('div');
    overlay.id = 'bpChunkPreviewOverlay';
    overlay.className = 'bp-preview-overlay hidden';
    overlay.innerHTML = `
      <div class="bp-preview-shell">
        <div class="bp-preview-head">
          <div class="bp-preview-title" id="bpPreviewTitle">Xem trước &amp; chỉnh chiều rộng cột</div>
          <div class="bp-preview-actions">
            <button type="button" class="btn btn-outline btn-xs" id="btnBpPreviewDocx" title="Xuất file Word (.docx) tổng hợp toàn bộ hồ sơ theo đúng thứ tự Mục lục HS và chiều rộng cột vừa chỉnh">Xuất Word tổng hợp (.docx)</button>
            <button type="button" class="btn btn-primary btn-xs" id="btnBpPreviewPrint">In ngay</button>
            <button type="button" class="btn btn-outline btn-xs" id="btnBpPreviewClose">Đóng</button>
          </div>
        </div>
        <div class="bp-col-tuner" id="bpPreviewColTuner"></div>
        <div class="bp-preview-body" id="bpPreviewBody"></div>
      </div>
    `;
    document.body.appendChild(overlay);
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) overlay.classList.add('hidden');
    });
    document.getElementById('btnBpPreviewClose')?.addEventListener('click', () => {
      overlay.classList.add('hidden');
    });
  }

  const isLand = getMoldOrientation('mlvb') === 'landscape';
  const titleEl = document.getElementById('bpPreviewTitle');
  const bodyEl = document.getElementById('bpPreviewBody');
  const printBtn = document.getElementById('btnBpPreviewPrint');
  const sumPg = items.reduce((s, x) => s + Math.max(1, Number(x.item.pageCount) || 1), 0);
  if (titleEl) {
    titleEl.textContent = isAll
      ? `Xem trước toàn bộ (${items.length} hồ sơ · ~${sumPg} trang)`
      : `Xem trước Lô ${c.idx + 1}: Trang ${c.printedFrom || c.from}–${c.printedTo || c.to} (${items.length} hồ sơ · ~${sumPg} trang)`;
  }
  if (bodyEl) {
    bodyEl.innerHTML = '';
    items.forEach(({ idx: tIdx, item }) => {
      const card = document.createElement('div');
      card.className = `bp-preview-page${isLand ? ' is-landscape' : ''}`;
      card.dataset.tidx = String(tIdx);
      const lbl = document.createElement('div');
      lbl.className = 'bp-preview-page-lbl';
      lbl.textContent = `Hồ sơ #${tIdx + 1}: ${item.name} (~${item.pageCount || 1} trang)`;
      card.appendChild(lbl);
      card.appendChild(item.clone.cloneNode(true));
      bodyEl.appendChild(card);
    });
  }
  bpRenderPreviewColTuner();
  bpAttachPreviewColResizers();
  const docxBtn = document.getElementById('btnBpPreviewDocx');
  if (docxBtn) {
    docxBtn.onclick = () => bpDownloadMergedDocx();
  }
  bpSyncDownloadDocxBtn();
  if (printBtn) {
    printBtn.textContent = isAll ? 'In tất cả 1 lần' : `In Lô ${c.idx + 1}`;
    printBtn.onclick = () => {
      overlay.classList.add('hidden');
      if (isAll) bpPrintAllViaBrowser();
      else bpPrintChunkViaBrowser(chunkIdx);
    };
  }
  overlay.classList.remove('hidden');
}

let _bpAutoTimer = null;
let _bpAutoNextIdx = -1;
let _bpAutoRemaining = 0;

function bpStopAutoPrintAll(quiet = false) {
  if (_bpAutoTimer) {
    clearInterval(_bpAutoTimer);
    _bpAutoTimer = null;
  }
  _bpAutoNextIdx = -1;
  _bpAutoRemaining = 0;
  const bar = document.getElementById('bpAutoCooldownBar');
  if (bar) bar.classList.add('hidden');
  if (!quiet) toast('Đã dừng chuỗi in tự động.');
}

function bpGetRestSeconds() {
  const sel = document.getElementById('selBpRestSec');
  const v = parseInt(sel?.value ?? '90', 10);
  return Number.isFinite(v) && v >= 0 ? v : 90;
}

function bpStageAndPrintItemsViaBrowser(items, startPageNum = 1, onAfterPrintDone = null) {
  if (!Array.isArray(items) || !items.length) {
    toast('Không có nội dung tab hợp lệ để in!');
    return false;
  }

  const isLand = getMoldOrientation('mlvb') === 'landscape';
  let stage = document.getElementById('printStageRoot');
  if (!stage) {
    stage = document.createElement('div');
    stage.id = 'printStageRoot';
    document.body.appendChild(stage);
  }
  stage.innerHTML = '';

  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const tsText = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}`;

  items.forEach(item => {
    const wrap = document.createElement('div');
    wrap.className = 'batch-print-doc';
    const tsDiv = document.createElement('div');
    tsDiv.className = 'print-timestamp';
    tsDiv.textContent = tsText;
    wrap.appendChild(tsDiv);
    wrap.appendChild(item.clone.cloneNode(true));
    stage.appendChild(wrap);
  });

  setPrintPageOrientation(isLand, !getMoldPageNumbers('mlvb'), {
    moldOverride: 'mlvb',
    startPageNum: Math.max(1, parseInt(startPageNum, 10) || 1),
  });
  document.body.classList.add('printing-stage');

  const origTitle = document.title;
  document.title = ' ';
  let cleaned = false;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    document.title = origTitle;
    document.body.classList.remove('printing-stage');
    if (stage) stage.innerHTML = '';
    window.removeEventListener('afterprint', cleanup);
    if (typeof onAfterPrintDone === 'function') {
      try { onAfterPrintDone(); } catch (_) {}
    }
  };
  window.addEventListener('afterprint', cleanup);

  // Call window.print() synchronously inside the user click gesture so browsers never block it
  try {
    window.print();
  } finally {
    setTimeout(cleanup, 1200);
  }
  return true;
}

function bpScheduleNextAutoChunk(nextIdx) {
  bpStopAutoPrintAll(true);
  if (nextIdx < 0 || nextIdx >= bpState.chunks.length) {
    toast('Đã hoàn tất in toàn bộ các lô ✓');
    return;
  }
  const restSec = bpGetRestSeconds();
  const nextChunk = bpState.chunks[nextIdx];
  const bar = document.getElementById('bpAutoCooldownBar');
  const txtEl = document.getElementById('bpAutoCooldownText');
  const btnNow = document.getElementById('btnBpAutoPrintNow');
  const btnStop = document.getElementById('btnBpAutoStop');

  _bpAutoNextIdx = nextIdx;
  _bpAutoRemaining = restSec;

  const fmtTime = (s) => {
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${String(m).padStart(2, '0')}:${String(r).padStart(2, '0')}`;
  };
  const renderCountdown = () => {
    if (!txtEl) return;
    const pFrom = nextChunk.printedFrom || nextChunk.from;
    const pTo = nextChunk.printedTo || nextChunk.to;
    const hsTxt = (nextChunk.hsFrom && nextChunk.hsTo) ? `HS ${nextChunk.hsFrom}–${nextChunk.hsTo} · ` : '';
    txtEl.innerHTML = _bpAutoRemaining > 0
      ? `⏳ Đang cho máy in nghỉ <b>${fmtTime(_bpAutoRemaining)}</b> · Kế tiếp: <b>Lô ${nextIdx + 1}</b> (${hsTxt}Trang ${pFrom}–${pTo})`
      : `🔔 Đã nghỉ xong! Sẵn sàng in <b>Lô ${nextIdx + 1}</b> (${hsTxt}Trang ${pFrom}–${pTo})`;
  };

  if (bar) bar.classList.remove('hidden');
  renderCountdown();
  if (btnNow) {
    btnNow.textContent = `In ngay Lô ${nextIdx + 1}`;
    btnNow.onclick = () => {
      const idxToRun = _bpAutoNextIdx;
      bpStopAutoPrintAll(true);
      if (idxToRun >= 0) bpPrintChunkViaBrowser(idxToRun, true);
    };
  }
  if (btnStop) {
    btnStop.onclick = () => bpStopAutoPrintAll(false);
  }

  if (restSec <= 0) {
    bpPrintChunkViaBrowser(nextIdx, true);
    return;
  }

  _bpAutoTimer = setInterval(() => {
    _bpAutoRemaining--;
    renderCountdown();
    if (_bpAutoRemaining <= 0) {
      clearInterval(_bpAutoTimer);
      _bpAutoTimer = null;
      const idxToRun = _bpAutoNextIdx;
      // Try auto-opening print dialog; if browser blocks async print, button stays visible for 1-click resume
      try {
        if (idxToRun >= 0) bpPrintChunkViaBrowser(idxToRun, true);
      } catch (_) {}
    }
  }, 1000);
}

function bpPrintChunkViaBrowser(chunkIdx, continueAutoChain = false) {
  const c = bpState.chunks[chunkIdx];
  if (!c) return;
  const items = Array.isArray(c.tabIndices) && c.tabIndices.length
    ? c.tabIndices.map(i => bpState.tabItems[i]).filter(Boolean)
    : bpState.tabItems;
  if (!items.length) {
    return toast('Không có nội dung tab hợp lệ cho lô này!');
  }

  const startPg = Math.max(1, Number(c.printedFrom) || Number(bpState.startPage) || 1);
  c.status = 'done';
  bpSaveCurrentProgress();
  bpRenderChunkList();
  bpShowCooldownBanner(
    `Đã mở hộp thoại In cho Lô ${c.idx + 1} (${items.length} hồ sơ · đánh số từ trang ${startPg}). Nếu số trang thực tế lệch ±1, sửa ô "Từ tr." ở Lô kế tiếp rồi bấm in.`
  );
  const hint = document.getElementById('bpStep2StatusHint');
  if (hint) hint.textContent = `Đã mở In cho Lô ${c.idx + 1} (từ trang ${startPg}).`;

  bpStageAndPrintItemsViaBrowser(items, startPg, () => {
    if (continueAutoChain) {
      const nextPending = bpState.chunks.findIndex((ch, i) => i > chunkIdx && ch.status !== 'done');
      if (nextPending >= 0) {
        bpScheduleNextAutoChunk(nextPending);
      } else {
        bpStopAutoPrintAll(true);
        toast('Đã hoàn tất in toàn bộ các lô ✓');
      }
    }
  });
}

function bpPrintAllViaBrowser() {
  if (!Array.isArray(bpState.tabItems) || !bpState.tabItems.length) {
    return toast('Chưa có danh sách Mục lục VB để in!');
  }
  const restSec = bpGetRestSeconds();
  // Nếu chọn nghỉ 0 giây (xuất 1 file PDF tổng liền mạch) -> in gộp toàn bộ 1 lần duy nhất
  if (restSec <= 0 || bpState.chunks.length <= 1) {
    bpStopAutoPrintAll(true);
    const startPg = Math.max(1, Number(bpState.startPage) || 1);
    bpState.chunks.forEach(c => { c.status = 'done'; });
    bpSaveCurrentProgress();
    bpRenderChunkList();
    bpShowCooldownBanner(
      `Đã mở hộp thoại In toàn bộ ${bpState.tabItems.length} hồ sơ trong 1 lần (đánh số trang nối tiếp từ trang ${startPg}).`
    );
    bpStageAndPrintItemsViaBrowser(bpState.tabItems, startPg);
    return;
  }
  // Chế độ In tất cả tự động có nghỉ 1-2 phút giữa các lô trang chẵn để tránh nóng máy in
  let firstIdx = bpState.chunks.findIndex(c => c.status !== 'done');
  if (firstIdx < 0) {
    bpState.chunks.forEach(c => { c.status = 'pending'; });
    firstIdx = 0;
  }
  bpPrintChunkViaBrowser(firstIdx, true);
}

function bpRecalcChunksMeta() {
  const startPg = Math.max(1, Number(bpState.startPage) || 1);
  let cursor = startPg;
  let hsCursor = 1;
  bpState.chunks.forEach((ch, i) => {
    ch.idx = i;
    const tabs = ch.tabIndices || [];
    const pc = tabs.reduce((s, tIdx) => s + Math.max(1, Number(bpState.tabItems[tIdx]?.pageCount) || 1), 0);
    ch.pageCount = Math.max(1, pc);
    ch.hsFrom = hsCursor;
    ch.hsTo = hsCursor + tabs.length - 1;
    hsCursor += tabs.length;
    ch.from = cursor - startPg + 1;
    ch.to = ch.from + ch.pageCount - 1;
    ch.printedFrom = cursor;
    ch.printedTo = cursor + ch.pageCount - 1;
    ch.isEven = (ch.pageCount % 2 === 0);
    cursor = ch.printedTo + 1;
  });
}

function bpShiftTabBetweenChunks(chunkIdx, dir) {
  // dir = +1: gộp thêm 1 HS đầu của lô kế tiếp vào lô hiện tại
  // dir = -1: tách 1 HS cuối của lô hiện tại sang đầu lô kế tiếp
  const cur = bpState.chunks[chunkIdx];
  const nxt = bpState.chunks[chunkIdx + 1];
  if (!cur) return;
  if (dir > 0) {
    if (!nxt || !nxt.tabIndices?.length) return;
    const moved = nxt.tabIndices.shift();
    cur.tabIndices.push(moved);
    cur.tabNames = cur.tabIndices.map(i => bpState.tabItems[i]?.name || '');
    nxt.tabNames = nxt.tabIndices.map(i => bpState.tabItems[i]?.name || '');
    if (!nxt.tabIndices.length) bpState.chunks.splice(chunkIdx + 1, 1);
  } else {
    if (!cur.tabIndices || cur.tabIndices.length <= 1) return;
    const moved = cur.tabIndices.pop();
    cur.tabNames = cur.tabIndices.map(i => bpState.tabItems[i]?.name || '');
    if (nxt) {
      nxt.tabIndices.unshift(moved);
      nxt.tabNames = nxt.tabIndices.map(i => bpState.tabItems[i]?.name || '');
    } else {
      bpState.chunks.push({
        idx: chunkIdx + 1,
        tabIndices: [moved],
        tabNames: [bpState.tabItems[moved]?.name || ''],
        status: 'pending',
        errorMsg: '',
      });
    }
  }
  bpRecalcChunksMeta();
  bpRenderChunkList();
}

function bpAdjustChunkStartPage(chunkIdx, newStartVal) {
  const startPg = Math.max(1, parseInt(newStartVal, 10) || 1);
  let cursor = startPg;
  for (let i = chunkIdx; i < bpState.chunks.length; i++) {
    const ch = bpState.chunks[i];
    const pc = Math.max(1, Number(ch.pageCount) || (ch.to - ch.from + 1));
    ch.printedFrom = cursor;
    ch.printedTo = cursor + pc - 1;
    cursor = ch.printedTo + 1;
  }
  bpRenderChunkList();
}

function bpEnforceChunkSizeInput(showToast = false) {
  const inp = document.getElementById('inpBpChunkSize');
  const note = document.getElementById('bpEvenNote');
  let val = parseInt(inp?.value || '5', 10);
  if (!Number.isFinite(val)) val = 5;
  val = Math.max(1, Math.min(50, val));
  bpState.chunkSize = val;
  if (inp) {
    inp.value = String(val);
    inp.step = '1';
  }
  if (note) note.classList.add('hidden');
}

function bpRebuildChunks() {
  const size = Math.max(1, Number(bpState.chunkSize) || 5);
  const startPg = Math.max(1, Number(bpState.startPage) || 1);
  const chunks = [];

  if (!bpState.bridgeConnected && Array.isArray(bpState.tabItems) && bpState.tabItems.length > 0) {
    // Chia lô theo số hồ sơ / lô và TỰ ĐỘNG chốt dừng ở tổng TRANG CHẴN để không lọt 1 mặt trắng khi in 2 mặt
    const total = bpState.tabItems.length;
    let cursorPage = 1;
    let startIdx = 0;
    let idx = 0;
    const sumRangePages = (a, b) => {
      let s = 0;
      for (let k = a; k < b; k++) s += Math.max(1, Number(bpState.tabItems[k]?.pageCount) || 1);
      return s;
    };
    while (startIdx < total) {
      let endIdx = Math.min(total, startIdx + size);
      let curPages = sumRangePages(startIdx, endIdx);
      // Nếu chưa phải lô cuối và tổng trang bị LẺ -> tự tìm mốc dừng CHẴN gần nhất (+1..+3 HS trước, rồi -1..-2 HS)
      if (endIdx < total && curPages % 2 !== 0) {
        let foundEven = false;
        for (let k = endIdx + 1; k <= Math.min(total, endIdx + 3); k++) {
          const p = sumRangePages(startIdx, k);
          if (p % 2 === 0) { endIdx = k; curPages = p; foundEven = true; break; }
        }
        if (!foundEven) {
          for (let k = endIdx - 1; k > startIdx; k--) {
            const p = sumRangePages(startIdx, k);
            if (p % 2 === 0) { endIdx = k; curPages = p; foundEven = true; break; }
          }
        }
      }
      const curTabs = [];
      const curNames = [];
      for (let tIdx = startIdx; tIdx < endIdx; tIdx++) {
        curTabs.push(tIdx);
        curNames.push(bpState.tabItems[tIdx].name);
      }
      const from = cursorPage;
      const to = cursorPage + curPages - 1;
      chunks.push({
        idx,
        hsFrom: startIdx + 1,
        hsTo: endIdx,
        from,
        to,
        printedFrom: startPg + from - 1,
        printedTo: startPg + to - 1,
        tabIndices: curTabs,
        tabNames: curNames,
        pageCount: curPages,
        isEven: curPages % 2 === 0,
        status: 'pending',
        errorMsg: '',
      });
      cursorPage = to + 1;
      startIdx = endIdx;
      idx++;
    }
  } else {
    const total = Math.max(0, Number(bpState.totalPages) || 0);
    if (total > 0) {
      let idx = 0;
      for (let from = 1; from <= total; from += size) {
        const to = Math.min(total, from + size - 1);
        chunks.push({
          idx,
          from,
          to,
          printedFrom: startPg + from - 1,
          printedTo: startPg + to - 1,
          status: 'pending',
          errorMsg: '',
        });
        idx++;
      }
    }
  }
  bpState.chunks = chunks;

  // Restore saved progress for matching key
  const saved = bpLoadProgressMap()[bpGetProgressStorageKey()];
  if (saved && saved.chunks && typeof saved.chunks === 'object') {
    bpState.chunks.forEach(c => {
      const st = saved.chunks[c.idx];
      if (st === 'done' || st === 'odd_done') c.status = st;
    });
  }
  bpRenderChunkList();
}

function bpRenderChunkList() {
  const listEl = document.getElementById('bpChunkList');
  const statsEl = document.getElementById('bpChunkStats');
  const btnNext = document.getElementById('btnBpPrintNext');
  if (!listEl) return;

  if (!bpState.chunks.length) {
    listEl.innerHTML = '<div style="padding:18px;text-align:center;color:#64748b;font-size:12.5px">Chưa có thông tin số trang để chia lô.</div>';
    if (statsEl) statsEl.textContent = '0 lô in';
    if (btnNext) btnNext.disabled = true;
    return;
  }

  const doneCount = bpState.chunks.filter(c => c.status === 'done').length;
  const totalChunks = bpState.chunks.length;
  const nextChunk = bpState.chunks.find(c => c.status !== 'done');
  const isManual = bpState.duplexMode === 'manual_duplex';
  const isAnyPrinting = bpState.printingChunkIdx >= 0;

  if (statsEl) {
    statsEl.textContent = `Danh sách lô in: Đã in ${doneCount} / ${totalChunks} lô (${bpState.totalPages} trang)`;
  }
  if (btnNext) {
    if (!nextChunk) {
      btnNext.disabled = true;
      btnNext.textContent = 'Đã in xong toàn bộ ✓';
    } else {
      btnNext.disabled = isAnyPrinting;
      if (isManual && nextChunk.from !== nextChunk.to && nextChunk.status === 'odd_done') {
        btnNext.textContent = `In mặt chẵn Lô ${nextChunk.idx + 1}`;
      } else {
        btnNext.textContent = `In lô kế tiếp (Lô ${nextChunk.idx + 1})`;
      }
    }
  }

  const statusMeta = {
    pending: { cls: 'pending', label: 'Sẵn sàng' },
    printing: { cls: 'printing', label: 'Đang gửi...' },
    odd_done: { cls: 'odd_done', label: 'Đã in mặt lẻ' },
    done: { cls: 'done', label: 'Đã in ✓' },
    error: { cls: 'error', label: 'Lỗi' },
  };

  const btnAllOnce = document.getElementById('btnBpPrintAllOnce');
  const btnPrevAll = document.getElementById('btnBpPreviewAll');
  const canBrowserPrint = !bpState.bridgeConnected && Array.isArray(bpState.tabItems) && bpState.tabItems.length > 0;
  if (btnPrevAll) {
    btnPrevAll.classList.toggle('hidden', !canBrowserPrint);
    btnPrevAll.disabled = isAnyPrinting;
    btnPrevAll.onclick = () => bpOpenChunkPreview(-1);
  }
  if (btnAllOnce) {
    btnAllOnce.classList.toggle('hidden', !canBrowserPrint);
    btnAllOnce.disabled = isAnyPrinting;
    btnAllOnce.onclick = () => bpPrintAllViaBrowser();
  }

  listEl.innerHTML = bpState.chunks.map(c => {
    const sm = statusMeta[c.status] || statusMeta.pending;
    const rowCls = c.status === 'done' ? 'is-done' : (c.status === 'printing' ? 'is-printing' : (c.status === 'error' ? 'is-error' : ''));
    const isSinglePage = c.from === c.to;
    const pFrom = Math.max(1, Number(c.printedFrom) || c.from);
    const pTo = Math.max(pFrom, Number(c.printedTo) || c.to);
    const hsRangeTxt = (c.hsFrom && c.hsTo) ? `HS ${c.hsFrom}–${c.hsTo} · ` : '';
    const mainLabel = bpState.bridgeConnected && bpState.startPage > 1
      ? `Lô ${c.idx + 1}: Tờ Word ${c.from} – ${c.to} · Trang in ${pFrom} – ${pTo}`
      : `Lô ${c.idx + 1}: ${hsRangeTxt}Trang ${pFrom} – ${pTo}`;
    const pageCount = c.pageCount || (c.to - c.from + 1);
    const tabCntTxt = (Array.isArray(c.tabIndices) && c.tabIndices.length) ? ` · ${c.tabIndices.length} hồ sơ` : '';
    const subText = c.status === 'error' && c.errorMsg
      ? c.errorMsg
      : `~${pageCount} trang${tabCntTxt}${bpState.bridgeConnected && isManual && !isSinglePage && c.status === 'odd_done' ? ' · Hãy lật xấp giấy rồi bấm bước 2' : ''}`;

    let btnsHtml = '';
    if (bpState.bridgeConnected && isManual && !isSinglePage) {
      const oddCls = c.status === 'pending' || c.status === 'error' ? 'btn-primary' : 'btn-outline';
      const evenCls = c.status === 'odd_done' ? 'btn-primary' : 'btn-outline';
      btnsHtml = `
        <button type="button" class="btn ${oddCls} btn-xs bp-btn-chunk-odd" data-idx="${c.idx}" ${isAnyPrinting ? 'disabled' : ''}>1. In mặt lẻ</button>
        <button type="button" class="btn ${evenCls} btn-xs bp-btn-chunk-even" data-idx="${c.idx}" ${isAnyPrinting ? 'disabled' : ''}>2. In mặt chẵn (đã lật giấy)</button>
      `;
    } else {
      const btnCls = c.status === 'done' ? 'btn-outline' : 'btn-primary';
      const btnLbl = (isManual && isSinglePage)
        ? (c.status === 'done' ? 'In lại (1 trang)' : 'In lô này (1 trang)')
        : (c.status === 'done' ? 'In lại' : 'In lô này');
      btnsHtml = `<button type="button" class="btn ${btnCls} btn-xs bp-btn-chunk-run" data-idx="${c.idx}" ${isAnyPrinting ? 'disabled' : ''}>${btnLbl}</button>`;
    }

    const tabListHtml = (Array.isArray(c.tabIndices) && c.tabIndices.length)
      ? `<ul class="bp-chunk-tabs">${c.tabIndices.map(tIdx => {
          const item = bpState.tabItems[tIdx];
          if (!item) return '';
          return `<li class="bp-chunk-tab-item"><span class="bp-chunk-tab-name" title="${esc(item.name)}">• ${esc(item.name)}</span><span class="bp-chunk-tab-pg">~${item.pageCount || 1} tr</span></li>`;
        }).join('')}</ul>`
      : '';
    const startEditHtml = !bpState.bridgeConnected
      ? `<label class="bp-chunk-start-wrap" title="Số trang bắt đầu của lô này (tự nối tiếp sang các lô sau)"><span>Từ tr.</span><input type="number" min="1" class="bp-chunk-start-inp" data-idx="${c.idx}" value="${pFrom}" /></label>`
      : '';
    const isEvenChunk = (pageCount % 2 === 0);
    const isLastChunk = (c.idx === bpState.chunks.length - 1);
    const parityHtml = !bpState.bridgeConnected
      ? (isEvenChunk
        ? `<span class="bp-parity-badge is-even" title="Tổng trang chẵn — dừng ở trang chẵn, không lọt mặt trắng">✓ ${pageCount} tr (${pageCount / 2} tờ)</span>`
        : `<span class="bp-parity-badge is-odd" title="Tổng trang lẻ — mặt sau tờ cuối sẽ trống nếu in 2 mặt">${isLastChunk ? `Lô cuối · ${pageCount} tr (lẻ)` : `⚠ ${pageCount} tr (lẻ)`}</span>`)
      : '';
    const shiftBtnsHtml = !bpState.bridgeConnected
      ? `${!isLastChunk ? `<button type="button" class="btn btn-ghost btn-xs bp-btn-shift-plus" data-idx="${c.idx}" title="Gộp thêm 1 hồ sơ từ lô sau vào lô này để cân trang chẵn">+1 HS</button>` : ''}${(Array.isArray(c.tabIndices) && c.tabIndices.length > 1) ? `<button type="button" class="btn btn-ghost btn-xs bp-btn-shift-minus" data-idx="${c.idx}" title="Tách 1 hồ sơ cuối sang lô sau để cân trang chẵn">−1 HS</button>` : ''}`
      : '';
    const previewBtnHtml = !bpState.bridgeConnected
      ? `<button type="button" class="btn btn-outline btn-xs bp-btn-chunk-preview" data-idx="${c.idx}" title="Xem trước nội dung & chỉnh chiều rộng cột">Xem trước</button>`
      : '';
    return `<div class="bp-chunk-row ${rowCls}">
      <div class="bp-chunk-top">
        <div class="bp-chunk-meta">
          <div class="bp-chunk-label">${esc(mainLabel)} ${parityHtml}</div>
          <div class="bp-chunk-sub">${esc(subText)}</div>
        </div>
        <div class="bp-chunk-right">
          ${shiftBtnsHtml}
          ${startEditHtml}
          <span class="bp-status-pill ${sm.cls}">${esc(sm.label)}</span>
          ${previewBtnHtml}
          ${btnsHtml}
        </div>
      </div>
      ${tabListHtml}
    </div>`;
  }).join('');

  listEl.querySelectorAll('.bp-btn-shift-plus').forEach(btn => {
    btn.onclick = () => bpShiftTabBetweenChunks(Number(btn.dataset.idx), +1);
  });
  listEl.querySelectorAll('.bp-btn-shift-minus').forEach(btn => {
    btn.onclick = () => bpShiftTabBetweenChunks(Number(btn.dataset.idx), -1);
  });
  listEl.querySelectorAll('.bp-chunk-start-inp').forEach(inp => {
    inp.onchange = () => bpAdjustChunkStartPage(Number(inp.dataset.idx), inp.value);
  });
  listEl.querySelectorAll('.bp-btn-chunk-preview').forEach(btn => {
    btn.onclick = () => bpOpenChunkPreview(Number(btn.dataset.idx));
  });
  listEl.querySelectorAll('.bp-btn-chunk-run').forEach(btn => {
    btn.onclick = () => bpPrintChunk(Number(btn.dataset.idx), null);
  });
  listEl.querySelectorAll('.bp-btn-chunk-odd').forEach(btn => {
    btn.onclick = () => bpPrintChunk(Number(btn.dataset.idx), 'odd');
  });
  listEl.querySelectorAll('.bp-btn-chunk-even').forEach(btn => {
    btn.onclick = () => bpPrintChunk(Number(btn.dataset.idx), 'even');
  });
}

function bpPopulatePrintersSelect(prRes) {
  const sel = document.getElementById('selBpPrinter');
  if (!sel) return;
  const details = Array.isArray(prRes?.details) && prRes.details.length ? prRes.details : null;
  const printers = prRes?.printers || [];
  const kindLabels = { usb: 'USB', network: 'Mạng LAN', local: 'Cục bộ', virtual: 'Ảo' };
  if (details) {
    const defIdx = details.findIndex(d => d.is_default || d.name === prRes.default);
    const physIdx = details.findIndex(d => d.kind && d.kind !== 'virtual' && !d.offline);
    const chosenIdx = physIdx >= 0 ? physIdx : (defIdx >= 0 ? defIdx : 0);
    sel.innerHTML = details.map((d, i) => {
      const kLbl = d.kind && kindLabels[d.kind] ? kindLabels[d.kind] : (d.port || '');
      const tag = kLbl ? ` [${kLbl}]` : '';
      const defTag = d.is_default || d.name === prRes.default ? ' ★ Mặc định' : '';
      const offTag = d.offline ? ' (Offline)' : '';
      return `<option value="${esc(d.name)}" ${i === chosenIdx ? 'selected' : ''}>${esc(d.name)}${esc(tag)}${defTag}${offTag}</option>`;
    }).join('');
  } else if (printers.length) {
    sel.innerHTML = printers.map((p, i) => `<option value="${esc(p)}" ${(p === prRes.default || (!prRes.default && i === 0)) ? 'selected' : ''}>${esc(p)}${p === prRes.default ? ' (Mặc định)' : ''}</option>`).join('');
  } else {
    sel.innerHTML = '<option value="">Máy in mặc định Windows</option>';
  }
}

function bpUpdateStep2HeaderUI() {
  const sumTitle = document.getElementById('bpSummaryTitle');
  const pagesBadge = document.getElementById('bpTotalPagesBadge');
  const startPill = document.getElementById('bpStartPagePill');
  const btnPrev = document.getElementById('btnBpPreviewPdf');

  if (sumTitle) sumTitle.textContent = `Đã chia lô bản in (${bpState.tabNames.length} tab)`;
  if (pagesBadge) {
    pagesBadge.textContent = bpState.totalPages > 0
      ? `Ước tính: ${bpState.totalPages} trang`
      : 'Chưa có dữ liệu trang';
  }
  if (startPill) {
    if (bpState.startPage > 1) {
      const endNum = bpState.totalPages > 0 ? (bpState.startPage + bpState.totalPages - 1) : '?';
      startPill.textContent = `Đánh số từ trang ${bpState.startPage} → ${endNum}`;
      startPill.classList.remove('hidden');
    } else {
      startPill.classList.add('hidden');
    }
  }
  if (btnPrev) {
    btnPrev.classList.toggle('hidden', !bpState.previewUrl);
  }
}

async function bpInitBridgeAndCount() {
  const offlineBox = document.getElementById('bpBridgeOfflineBox');
  const onlineBox = document.getElementById('bpBridgeOnlineBox');
  const hint = document.getElementById('bpStep2StatusHint');
  const pagesBadge = document.getElementById('bpTotalPagesBadge');

  if (pagesBadge) pagesBadge.textContent = 'Đang kết nối cầu nối & đếm trang...';
  if (hint) hint.textContent = 'Đang kiểm tra Cầu nối máy in (127.0.0.1:8765)...';

  const prRes = await probeLocalPrintBridge();
  if (!prRes) {
    bpState.bridgeConnected = false;
    bpState.docId = '';
    bpState.totalPages = 0;
    bpState.previewUrl = '';
    if (offlineBox) offlineBox.classList.remove('hidden');
    if (onlineBox) onlineBox.classList.add('hidden');
    bpUpdateStep2HeaderUI();
    if (hint) hint.textContent = 'Chưa thấy cầu nối máy in — bạn vẫn có thể tải file .docx tổng ở trên.';
    return;
  }

  bpState.bridgeConnected = true;
  bpState.printersData = prRes;
  bpPopulatePrintersSelect(prRes);
  if (offlineBox) offlineBox.classList.add('hidden');
  if (onlineBox) onlineBox.classList.remove('hidden');

  const bridgeBase = isCloudMode ? localPrintBase : '';
  if (hint) hint.textContent = 'Đang gửi file Word cho Microsoft Word đếm chính xác tổng số trang...';
  _bridgeRequestInFlight = true;
  try {
    const res = await fetch(`${bridgeBase}/api/print_docx_raw`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        docx_base64: bpState.docxBase64,
        mode: 'count',
        generate_preview: true,
      }),
    });
    const d = await res.json();
    if (!res.ok || !d.ok) {
      throw new Error(d.error || `HTTP ${res.status}`);
    }
    bpState.docId = d.doc_id || '';
    bpState.totalPages = Number(d.total_pages || d.pages || 0) || 0;
    bpState.previewUrl = d.preview_url ? `${bridgeBase}${d.preview_url}` : '';
    bpUpdateStep2HeaderUI();
    bpEnforceChunkSizeInput(false);
    bpRebuildChunks();
    if (hint) {
      hint.textContent = `Sẵn sàng chia lô in (${bpState.totalPages} trang · ${bpState.chunks.length} lô). Tiến độ được tự lưu.`;
    }
  } catch (err) {
    console.error('bpInitBridgeAndCount error:', err);
    bpState.totalPages = 0;
    bpUpdateStep2HeaderUI();
    if (hint) hint.textContent = 'Lỗi đếm trang qua cầu nối: ' + (err.message || err);
    toast('Lỗi đếm trang trên cầu nối máy in: ' + (err.message || err));
  } finally {
    _bridgeRequestInFlight = false;
  }
}

async function bpPrintChunk(chunkIdx, subStep = null) {
  if (!bpState.bridgeConnected) {
    return bpPrintChunkViaBrowser(chunkIdx);
  }
  if (bpState.printingChunkIdx >= 0) return;
  const c = bpState.chunks[chunkIdx];
  if (!c) return;
  const bridgeBase = isCloudMode ? localPrintBase : '';
  if (isCloudMode && !bridgeBase) {
    toast('Cầu nối máy in chưa kết nối!');
    return;
  }

  const isSinglePage = c.from === c.to;
  const isManualTwoStep = bpState.duplexMode === 'manual_duplex' && !isSinglePage;
  const isManualFront = isManualTwoStep && subStep !== 'even';
  const isManualBack = isManualTwoStep && subStep === 'even';
  const evenStart = (Number(bpState.startPage) || 1) % 2 === 0;

  let apiDuplexMode = bpState.duplexMode;
  let reverseEven = false;
  if (isManualTwoStep) {
    if (isManualBack) {
      apiDuplexMode = evenStart ? 'manual_duplex_odd' : 'manual_duplex_even';
      reverseEven = true;
    } else {
      apiDuplexMode = evenStart ? 'manual_duplex_even' : 'manual_duplex_odd';
      reverseEven = false;
    }
  } else if (bpState.duplexMode === 'manual_duplex' && isSinglePage) {
    apiDuplexMode = 'simplex';
    reverseEven = false;
  }

  const printer = document.getElementById('selBpPrinter')?.value || '';
  // Word PrintOut Range=4 interprets Pages as formatted page numbers (w:pgNumType w:start)
  const pagesRange = isSinglePage ? String(c.printedFrom) : `${c.printedFrom}-${c.printedTo}`;

  const prevStatus = c.status;
  bpState.printingChunkIdx = chunkIdx;
  c.status = 'printing';
  c.errorMsg = '';
  bpRenderChunkList();

  const hint = document.getElementById('bpStep2StatusHint');
  const stepDesc = isManualFront
    ? 'mặt lẻ '
    : (isManualBack ? 'mặt chẵn ' : '');
  if (hint) hint.textContent = `Đang gửi ${stepDesc}Lô ${c.idx + 1} (trang ${pagesRange}) tới máy in...`;

  const buildReqBody = (useDocId) => {
    const body = {
      mode: 'page_range',
      printer,
      pages_range: pagesRange,
      copies: 1,
      duplex_mode: apiDuplexMode,
      reverse_even: reverseEven,
    };
    if (useDocId && bpState.docId) body.doc_id = bpState.docId;
    else body.docx_base64 = bpState.docxBase64;
    return body;
  };

  _bridgeRequestInFlight = true;
  try {
    let usedDocId = Boolean(bpState.docId);
    let res = await fetch(`${bridgeBase}/api/print_docx_raw`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(buildReqBody(usedDocId)),
    });
    // Auto-recover once if cached doc_id was pruned on bridge (404)
    if (res.status === 404 && usedDocId && bpState.docxBase64) {
      bpState.docId = '';
      res = await fetch(`${bridgeBase}/api/print_docx_raw`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(buildReqBody(false)),
      });
    }
    const d = await res.json();
    if (!res.ok || !d.ok) {
      throw new Error(d.error || `HTTP ${res.status}`);
    }
    if (d.doc_id) bpState.docId = d.doc_id;

    if (isManualFront) {
      c.status = 'odd_done';
      bpShowCooldownBanner(
        `Đã gửi mặt LẺ của Lô ${c.idx + 1} (trang in ${pagesRange}) vào máy in. Khi in xong mặt lẻ, hãy lật xấp giấy và bấm "2. In mặt chẵn (đã lật giấy)".`
      );
      toast(`Đã gửi mặt lẻ Lô ${c.idx + 1}!`);
    } else {
      c.status = 'done';
      bpShowCooldownBanner(
        `Đã gửi Lô ${c.idx + 1} (trang in ${pagesRange}) vào máy in. Hãy chờ máy in xong giấy và nghỉ 1–2 phút cho nguội lô sấy trước khi bấm in lô kế tiếp.`
      );
      toast(`Đã gửi xong Lô ${c.idx + 1}!`);
    }
    bpSaveCurrentProgress();
    if (hint) hint.textContent = `Đã gửi xong ${stepDesc}Lô ${c.idx + 1}. Chờ máy nguội rồi in lô tiếp theo.`;
  } catch (err) {
    console.error('bpPrintChunk error:', err);
    c.status = prevStatus === 'odd_done' && isManualBack ? 'odd_done' : 'error';
    c.errorMsg = err.message || String(err);
    toast(`Lỗi in Lô ${c.idx + 1}: ${c.errorMsg}`);
    if (hint) hint.textContent = `Lỗi in Lô ${c.idx + 1}: ${c.errorMsg}`;
  } finally {
    _bridgeRequestInFlight = false;
    bpState.printingChunkIdx = -1;
    bpRenderChunkList();
  }
}

function bpPrintNextChunk() {
  if (bpState.printingChunkIdx >= 0) return;
  const nextChunk = bpState.chunks.find(c => c.status !== 'done');
  if (!nextChunk) return toast('Tất cả các lô đã được in xong!');
  if (bpState.duplexMode === 'manual_duplex' && nextChunk.from !== nextChunk.to) {
    const sub = nextChunk.status === 'odd_done' ? 'even' : 'odd';
    bpPrintChunk(nextChunk.idx, sub);
  } else {
    bpPrintChunk(nextChunk.idx, null);
  }
}

// ---- Pure-JS Client-side ZIP/OOXML Merger (ghép vô hạn file .docx con vượt mọi giới hạn 4.5MB / timeout của Vercel) ----
const _BP_CRC32_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c >>> 0;
  }
  return t;
})();

function bpCrc32(u8) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < u8.length; i++) c = _BP_CRC32_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

async function bpStreamTransform(u8, ctor, fmt) {
  const ds = new ctor(fmt);
  const w = ds.writable.getWriter();
  const writePromise = w.write(u8).then(() => w.close());
  const reader = ds.readable.getReader();
  const chunks = [];
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.length;
  }
  await writePromise;
  const out = new Uint8Array(total);
  let off = 0;
  for (const ch of chunks) { out.set(ch, off); off += ch.length; }
  return out;
}

async function bpInflateRaw(u8) {
  return bpStreamTransform(u8, DecompressionStream, 'deflate-raw');
}

async function bpDeflateRaw(u8) {
  return bpStreamTransform(u8, CompressionStream, 'deflate-raw');
}

function bpZipReadEntries(arrayBuf) {
  const u8 = new Uint8Array(arrayBuf);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocdOff = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65558); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocdOff = i; break; }
  }
  if (eocdOff < 0) throw new Error('File .docx không hợp lệ (thiếu EOCD)');
  const cdCount = dv.getUint16(eocdOff + 10, true);
  let pos = dv.getUint32(eocdOff + 16, true);
  const dec = new TextDecoder('utf-8');
  const entries = [];
  for (let i = 0; i < cdCount; i++) {
    if (dv.getUint32(pos, true) !== 0x02014b50) throw new Error('File .docx hỏng Central Directory');
    const method = dv.getUint16(pos + 10, true);
    const modTime = dv.getUint16(pos + 12, true);
    const modDate = dv.getUint16(pos + 14, true);
    const crc = dv.getUint32(pos + 16, true);
    const compSize = dv.getUint32(pos + 20, true);
    const uncompSize = dv.getUint32(pos + 24, true);
    const nameLen = dv.getUint16(pos + 28, true);
    const extraLen = dv.getUint16(pos + 30, true);
    const commentLen = dv.getUint16(pos + 32, true);
    const localOff = dv.getUint32(pos + 42, true);
    const nameBytes = u8.subarray(pos + 46, pos + 46 + nameLen);
    const name = dec.decode(nameBytes);
    pos += 46 + nameLen + extraLen + commentLen;

    const lNameLen = dv.getUint16(localOff + 26, true);
    const lExtraLen = dv.getUint16(localOff + 28, true);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const compData = u8.subarray(dataStart, dataStart + compSize);
    entries.push({ name, nameBytes, method, modTime, modDate, crc, compSize, uncompSize, compData });
  }
  return entries;
}

function bpZipWriteEntries(entries) {
  const localParts = [];
  const cdParts = [];
  let localOffset = 0;
  let cdSize = 0;

  for (const e of entries) {
    const nb = e.nameBytes || new TextEncoder().encode(e.name);
    const lh = new Uint8Array(30 + nb.length);
    const ldv = new DataView(lh.buffer);
    ldv.setUint32(0, 0x04034b50, true);
    ldv.setUint16(4, 20, true);
    ldv.setUint16(6, 0, true);
    ldv.setUint16(8, e.method, true);
    ldv.setUint16(10, e.modTime || 0, true);
    ldv.setUint16(12, e.modDate || 0, true);
    ldv.setUint32(14, e.crc, true);
    ldv.setUint32(18, e.compData.length, true);
    ldv.setUint32(22, e.uncompSize, true);
    ldv.setUint16(26, nb.length, true);
    ldv.setUint16(28, 0, true);
    lh.set(nb, 30);

    const cd = new Uint8Array(46 + nb.length);
    const cdv = new DataView(cd.buffer);
    cdv.setUint32(0, 0x02014b50, true);
    cdv.setUint16(4, 20, true);
    cdv.setUint16(6, 20, true);
    cdv.setUint16(8, 0, true);
    cdv.setUint16(10, e.method, true);
    cdv.setUint16(12, e.modTime || 0, true);
    cdv.setUint16(14, e.modDate || 0, true);
    cdv.setUint32(16, e.crc, true);
    cdv.setUint32(20, e.compData.length, true);
    cdv.setUint32(24, e.uncompSize, true);
    cdv.setUint16(28, nb.length, true);
    cdv.setUint16(30, 0, true);
    cdv.setUint16(32, 0, true);
    cdv.setUint16(34, 0, true);
    cdv.setUint16(36, 0, true);
    cdv.setUint32(38, 0, true);
    cdv.setUint32(42, localOffset, true);
    cd.set(nb, 46);

    localParts.push(lh, e.compData);
    cdParts.push(cd);
    localOffset += lh.length + e.compData.length;
    cdSize += cd.length;
  }

  const eocd = new Uint8Array(22);
  const edv = new DataView(eocd.buffer);
  edv.setUint32(0, 0x06054b50, true);
  edv.setUint16(4, 0, true);
  edv.setUint16(6, 0, true);
  edv.setUint16(8, entries.length, true);
  edv.setUint16(10, entries.length, true);
  edv.setUint32(12, cdSize, true);
  edv.setUint32(16, localOffset, true);
  edv.setUint16(20, 0, true);

  return new Blob([...localParts, ...cdParts, eocd], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function bpExtractDocxXmlParts(xmlStr) {
  const bOpen = xmlStr.indexOf('<w:body');
  if (bOpen < 0) throw new Error('word/document.xml thiếu <w:body>');
  const bStart = xmlStr.indexOf('>', bOpen) + 1;
  const sectIdx = xmlStr.lastIndexOf('<w:sectPr');
  if (sectIdx < 0) throw new Error('word/document.xml thiếu <w:sectPr>');
  const head = xmlStr.slice(0, bStart);
  const rawBody = xmlStr.slice(bStart, sectIdx);
  const tail = xmlStr.slice(sectIdx);
  const cleanBody = rawBody.replace(/<w:p(?:\s[^>]*)?>(?:(?!<w:t\b|<w:br\b|<\/w:p>)[\s\S])*?<\/w:p>\s*$/, '');
  return { head, cleanBody, tail };
}

async function bpMergeDocxBuffers(buffers) {
  if (!buffers.length) throw new Error('Không có dữ liệu Word để ghép!');
  if (buffers.length === 1) {
    return new Blob([buffers[0]], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
  }
  if (typeof DecompressionStream === 'undefined' || typeof CompressionStream === 'undefined') {
    throw new Error('Trình duyệt quá cũ không hỗ trợ ghép file Word lớn (thiếu CompressionStream). Hãy cập nhật Chrome/Edge!');
  }

  const dec = new TextDecoder('utf-8');
  const enc = new TextEncoder();
  const baseEntries = bpZipReadEntries(buffers[0]);
  const docEntry = baseEntries.find(e => e.name === 'word/document.xml');
  if (!docEntry) throw new Error('File Word phần 1 thiếu word/document.xml');

  const readDocXml = async (entry) => {
    const raw = entry.method === 0 ? entry.compData : await bpInflateRaw(entry.compData);
    return dec.decode(raw);
  };

  const firstParts = bpExtractDocxXmlParts(await readDocXml(docEntry));
  const bodyChunks = [firstParts.cleanBody];

  for (let i = 1; i < buffers.length; i++) {
    const ent = bpZipReadEntries(buffers[i]).find(e => e.name === 'word/document.xml');
    if (!ent) continue;
    const parts = bpExtractDocxXmlParts(await readDocXml(ent));
    if (parts.cleanBody.trim()) bodyChunks.push(parts.cleanBody);
  }

  const pageBreakXml = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const tailEmptyP = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>';
  const mergedXmlStr = firstParts.head + bodyChunks.join(pageBreakXml) + tailEmptyP + firstParts.tail;
  const mergedBytes = enc.encode(mergedXmlStr);
  const compBytes = await bpDeflateRaw(mergedBytes);

  docEntry.method = 8;
  docEntry.crc = bpCrc32(mergedBytes);
  docEntry.uncompSize = mergedBytes.length;
  docEntry.compSize = compBytes.length;
  docEntry.compData = compBytes;

  return bpZipWriteEntries(baseEntries);
}

function bpSplitCompactTabsForApi(compactTabs, maxBytes = 1_600_000, maxTabs = 20, maxRows = 1200) {
  const batches = [];
  let cur = [];
  let curBytes = 4096;
  let curRows = 0;

  for (const tab of compactTabs) {
    const tabJsonLen = JSON.stringify(tab).length;
    const tabRows = Array.isArray(tab.rows) ? tab.rows.length : 0;
    const exceeds = cur.length > 0 && (
      cur.length >= maxTabs
      || (curBytes + tabJsonLen > maxBytes)
      || (curRows + tabRows > maxRows)
    );
    if (exceeds) {
      batches.push(cur);
      cur = [];
      curBytes = 4096;
      curRows = 0;
    }
    cur.push(tab);
    curBytes += tabJsonLen;
    curRows += tabRows;
  }
  if (cur.length) batches.push(cur);
  return batches;
}

async function bpFetchSingleDocxBatchWithRetry(payloadObj, maxAttempts = 3) {
  const jsonStr = JSON.stringify(payloadObj);
  let lastErr = null;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const res = await fetch('/api/render/mlvb_batch', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: jsonStr,
      });
      if (!res.ok) {
        let errMsg = `HTTP ${res.status}`;
        try {
          const j = await res.json();
          if (j && j.error) errMsg = j.error;
        } catch (_) {}
        if (res.status >= 500 && attempt < maxAttempts) {
          lastErr = new Error(errMsg);
          await new Promise(r => setTimeout(r, 900 * attempt));
          continue;
        }
        throw new Error(errMsg);
      }
      return await res.arrayBuffer();
    } catch (err) {
      lastErr = err;
      if (attempt < maxAttempts) {
        await new Promise(r => setTimeout(r, 900 * attempt));
      }
    }
  }
  throw lastErr || new Error('Không gọi được API xuất Word');
}

async function bpRenderDocxFromFetched(fetched, { termVal, catVal, startPage, preserveChunks = true, onProgress = null }) {
  const useLiveLayout = Boolean(document.getElementById('chkBatchUseCurrentLayout')?.checked ?? true);
  const liveLayout = useLiveLayout ? bpCaptureLiveMlvbLayout() : null;
  const compactTabs = fetched.map(({ sh, data }) => {
    const tab = bpBuildCompactTabPayload(sh.name, data.payload);
    return liveLayout ? bpApplyLiveLayoutToTab(tab, liveLayout) : tab;
  });

  const tabFonts = bpCollectEmbeddedFontsForTabs(compactTabs);
  const fontByName = new Map();
  tabFonts.forEach(f => fontByName.set(String(f.name || '').toLowerCase(), f));
  if (liveLayout && Array.isArray(liveLayout.liveFonts)) {
    liveLayout.liveFonts.forEach(f => fontByName.set(String(f.name || '').toLowerCase(), f));
  }
  const embeddedFonts = [...fontByName.values()];
  const filename = `MucLucVB_${bpSanitizeFilenamePart(termVal)}_${bpSanitizeFilenamePart(catVal)}.docx`;

  const commonOpts = {
    orientation: getMoldOrientation('mlvb'),
    paper_size: getPagePaperSizeKey(),
    margins_cm: getPageMarginsCm(),
    page_numbers: getMoldPageNumbers('mlvb'),
    start_page: startPage,
    filename,
  };

  // Tự động chia nhỏ theo giới hạn an toàn (< 1.6MB / <= 20 hồ sơ / <= 1200 dòng mỗi lượt) rồi ghép tại trình duyệt
  const batches = bpSplitCompactTabsForApi(compactTabs, 1_600_000, 20, 1200);
  const buffers = [];

  for (let i = 0; i < batches.length; i++) {
    if (typeof onProgress === 'function') onProgress(i + 1, batches.length, 'render');
    const batchPayload = {
      ...commonOpts,
      force_plain_page: compactTabs.length > 1,
      tabs: batches[i],
    };
    if (i === 0 && embeddedFonts.length) {
      batchPayload._embedded_fonts = embeddedFonts;
    }
    const buf = await bpFetchSingleDocxBatchWithRetry(batchPayload, 3);
    buffers.push(buf);
  }

  if (batches.length > 1 && typeof onProgress === 'function') {
    onProgress(batches.length, batches.length, 'merge');
  }

  const finalBlob = await bpMergeDocxBuffers(buffers);
  bpState.term = termVal;
  bpState.cat = catVal;
  bpState.startPage = startPage;
  bpState.fetchedTabs = fetched;
  bpState.layoutDirty = false;
  bpState.tabNames = fetched.map(x => String(x.sh.name || ''));
  bpState.filename = filename;
  bpState.docxBlob = finalBlob;
  if (!preserveChunks) {
    const ab = await finalBlob.arrayBuffer();
    bpState.docxBase64 = arrayBufferToBase64(ab);
    bpState.docId = '';
    bpState.totalPages = 0;
    bpState.previewUrl = '';
    bpState.chunks = [];
    bpHideCooldownBanner();
  }
  bpSyncPageSetupUI();
}

async function bpRerenderFromCachedTabs() {
  if (bpState.busy || !bpState.fetchedTabs.length) return;
  const btn = document.getElementById('btnBpRerenderDocx');
  const hint = document.getElementById('bpStep2StatusHint');
  const origText = btn ? btn.textContent : '';
  bpState.busy = true;
  if (btn) { btn.disabled = true; btn.textContent = 'Đang tạo lại file Word...'; }
  if (hint) hint.textContent = `Đang áp dụng cài đặt trang in mới cho ${bpState.fetchedTabs.length} Tab (không cần tải lại Sheets)...`;
  try {
    await bpRenderDocxFromFetched(bpState.fetchedTabs, {
      termVal: bpState.term,
      catVal: bpState.cat,
      startPage: bpState.startPage,
      preserveChunks: false,
    });
    bpUpdateStep2HeaderUI();
    await bpInitBridgeAndCount();
    toast('Đã cập nhật bản in Word theo cài đặt trang in mới!');
  } catch (err) {
    console.error('bpRerenderFromCachedTabs error:', err);
    toast('Lỗi tạo lại bản in: ' + (err.message || err));
  } finally {
    bpState.busy = false;
    if (btn) { btn.disabled = false; btn.textContent = origText || '🔄 Áp dụng cài đặt & Tạo lại bản in'; }
    bpSyncPageSetupUI();
  }
}

async function executeBatchPrintBuildDocx(forceRefreshArg = false) {
  if (bpState.busy) return;
  const forceRefresh = forceRefreshArg === true;
  const selected = (forceRefresh && bpState.step === 2 && Array.isArray(bpState.selectedTabsSnapshot) && bpState.selectedTabsSnapshot.length)
    ? bpState.selectedTabsSnapshot
    : bpGetCheckedTabs();
  if (!selected.length) return toast('Hãy tích chọn ít nhất 1 Tab để tạo bản in!');

  const btnGo = document.getElementById('btnBatchPrintGo');
  const btnFallback = document.getElementById('btnBatchPrintBrowser');
  const btnRefresh = document.getElementById('btnBpForceRefresh');
  const hintEl = document.getElementById('batchPrintStatusHint');
  const step2Hint = document.getElementById('bpStep2StatusHint');
  const startPage = Math.max(1, parseInt(document.getElementById('inpBatchStartPage')?.value || '1', 10) || 1);
  const useLiveLayout = Boolean(document.getElementById('chkBatchUseCurrentLayout')?.checked ?? true);
  const termVal = document.getElementById('selBatchPrintTerm')?.value || '2020-2025';
  const catVal = 'ALL';

  const curSelSig = bpComputeSelectionSig(selected, startPage, useLiveLayout);
  if (
    !forceRefresh
    && bpState.cachedSelectionSig
    && curSelSig === bpState.cachedSelectionSig
    && Array.isArray(bpState.fetchedTabs) && bpState.fetchedTabs.length > 0
    && Array.isArray(bpState.tabItems) && bpState.tabItems.length > 0
    && Array.isArray(bpState.chunks) && bpState.chunks.length > 0
  ) {
    bpSetStep(2);
    bpSyncPageSetupUI();
    bpRenderChunkList();
    bpUpdateStep2HeaderUI();
    bpRenderFailedTabsBanner();
    bpSyncDownloadDocxBtn();
    const onlineBox = document.getElementById('bpBridgeOnlineBox');
    if (onlineBox) onlineBox.classList.remove('hidden');
    if (step2Hint) {
      step2Hint.textContent = `⚡ Dữ liệu không đổi — đã dùng lại bản chia lô trước đó (${bpState.chunks.length} lô · ~${bpState.totalPages} trang).`;
    }
    toast('⚡ Đã dùng lại bản chia lô trước đó (không cần tải lại)!');
    return;
  }

  bpState.busy = true;
  const origBtnHtml = btnGo ? btnGo.innerHTML : '';
  const origRefreshTxt = btnRefresh ? btnRefresh.textContent : '';
  if (btnGo) { btnGo.disabled = true; btnGo.textContent = `Đang tải 0/${selected.length} Tab...`; }
  if (btnFallback) btnFallback.disabled = true;
  if (btnRefresh) { btnRefresh.disabled = true; btnRefresh.textContent = 'Đang tải lại...'; }
  bpSetBuildProgress(true, 5, `${forceRefresh ? 'Đang tải mới' : 'Đang tải'} 0/${selected.length} Tab từ Google Sheets...`);
  if (forceRefresh && step2Hint) step2Hint.textContent = `Đang tải lại mới 0/${selected.length} tab từ Google Sheets...`;

  try {
    const { fetched, failed } = await bpFetchSelectedTabsChrono(selected, (done, total, valid, failCnt, conc, retries, modeLabel) => {
      const pct = Math.round((done / Math.max(1, total)) * 88);
      if (btnGo) btnGo.textContent = `Đang tải ${done}/${total}...`;
      const extra = modeLabel
        ? `${modeLabel}${retries ? ` · thử lại ${retries}` : ''}${failCnt ? ` · lỗi ${failCnt}` : ''}`
        : (conc === 0
          ? 'từ bộ nhớ đệm'
          : `${conc} luồng${retries ? ` · thử lại ${retries}` : ''}${failCnt ? ` · lỗi ${failCnt}` : ''}`);
      const msg = `Đã tải ${done}/${total} tab (${extra})`;
      if (hintEl) hintEl.textContent = msg;
      if (forceRefresh && step2Hint) step2Hint.textContent = msg;
      bpSetBuildProgress(true, pct, msg);
    }, bpState.mlhsMode, forceRefresh);

    if (!fetched.length) {
      return toast('Không tải được dữ liệu từ các Tab đã chọn! Vui lòng thử lại.');
    }

    bpSetBuildProgress(true, 94, `Đang dựng bản in & chia lô (${fetched.length} tab)...`);
    if (btnGo) btnGo.textContent = 'Đang chia lô...';

    bpState.term = termVal;
    bpState.cat = catVal;
    bpState.startPage = startPage;
    bpState.fetchedTabs = fetched;
    bpState.failedTabs = failed;
    bpState.selectedTabsSnapshot = selected;
    bpState.tabNames = fetched.map(x => x.sh.name);
    bpState.bridgeConnected = false;
    bpState.docxBlob = null;
    bpState.docxBase64 = '';
    bpBuildBrowserTabItems(fetched);

    bpState.cachedMlhsSig = bpComputeMlhsSig();
    bpState.cachedSelectionSig = curSelSig;

    bpSetBuildProgress(false);
    bpSetStep(2);
    bpSyncPageSetupUI();
    bpEnforceChunkSizeInput(false);
    bpRebuildChunks();
    bpUpdateStep2HeaderUI();
    bpRenderFailedTabsBanner();
    bpSyncDownloadDocxBtn();

    const onlineBox = document.getElementById('bpBridgeOnlineBox');
    if (onlineBox) onlineBox.classList.remove('hidden');
    if (step2Hint) {
      step2Hint.textContent = failed.length
        ? `Sẵn sàng ${bpState.chunks.length} lô (~${bpState.totalPages} trang). Có ${failed.length} tab lỗi cần thử lại.`
        : `Sẵn sàng ${bpState.chunks.length} lô (~${bpState.totalPages} trang). Nhấp "In lô này" hoặc "Xuất Word tổng hợp (.docx)".`;
    }
    if (forceRefresh) toast(`Đã tải mới xong ${fetched.length} hồ sơ từ Google Sheets ✓`);
  } catch (err) {
    console.error('executeBatchPrintBuildDocx error:', err);
    toast('Lỗi tạo bản in chia lô: ' + (err.message || err));
    bpSetBuildProgress(false);
  } finally {
    bpState.busy = false;
    if (btnGo) { btnGo.disabled = false; btnGo.innerHTML = origBtnHtml || 'Chia lô &amp; In'; }
    if (btnFallback) btnFallback.disabled = false;
    if (btnRefresh) { btnRefresh.disabled = false; btnRefresh.textContent = origRefreshTxt || '↻ Tải lại mới'; }
  }
}

// Legacy fallback: direct browser window.print() of all selected tabs
async function executeBatchPrintMlvbBrowserFallback() {
  if (bpState.busy) return;
  const selected = bpGetCheckedTabs();
  if (!selected.length) return toast('Hãy tích chọn ít nhất 1 Tab để in!');

  const btnFallback = document.getElementById('btnBatchPrintBrowser');
  const btnGo = document.getElementById('btnBatchPrintGo');
  const hintEl = document.getElementById('batchPrintStatusHint');

  bpState.busy = true;
  const origFallbackText = btnFallback ? btnFallback.textContent : '';
  if (btnFallback) { btnFallback.disabled = true; btnFallback.textContent = `Đang tải 0/${selected.length}...`; }
  if (btnGo) btnGo.disabled = true;
  bpSetBuildProgress(true, 5, `Đang tải ${selected.length} Tab để in trình duyệt...`);

  const origPayload = collectPayload('mlvb');
  const isLand = getMoldOrientation('mlvb') === 'landscape';
  const clones = [];

  try {
    const fetched = await bpFetchSelectedTabsChrono(selected, (done, total, valid) => {
      const pct = Math.round((done / Math.max(1, total)) * 85);
      if (btnFallback) btnFallback.textContent = `Đang tải ${done}/${total}...`;
      if (hintEl) hintEl.textContent = `Đã tải ${done}/${total} Tab (${valid} hợp lệ)...`;
      bpSetBuildProgress(true, pct, `Đang tải ${done}/${total} Tab (${valid} hợp lệ)...`);
    });

    if (!fetched.length) {
      return toast('Không tải được dữ liệu từ các Tab đã chọn!');
    }

    bpSetBuildProgress(true, 92, 'Đang dựng bản in trình duyệt...');
    const useLiveLayout = Boolean(document.getElementById('chkBatchUseCurrentLayout')?.checked ?? true);
    const liveLayout = useLiveLayout ? bpCaptureLiveMlvbLayout() : null;
    gsState.isApplyingRemote = true;
    try {
      for (const { sh, data: item } of fetched) {
        const tabPayload = liveLayout
          ? bpApplyLiveLayoutToTab(bpBuildCompactTabPayload(sh.name, item.payload), liveLayout)
          : item.payload;
        applyPayload('mlvb', tabPayload);
        const clone = buildCleanPrintClone('mlvb');
        if (clone) clones.push(clone);
      }
    } finally {
      applyPayload('mlvb', origPayload);
      gsState.isApplyingRemote = false;
    }
  } catch (err) {
    console.error('executeBatchPrintMlvbBrowserFallback error:', err);
    return toast('Lỗi tải dữ liệu in hàng loạt: ' + (err.message || err));
  } finally {
    bpState.busy = false;
    bpSetBuildProgress(false);
    if (btnFallback) { btnFallback.disabled = false; btnFallback.textContent = origFallbackText || 'In nhanh trình duyệt'; }
    if (btnGo) btnGo.disabled = false;
  }

  if (!clones.length) return toast('Không có nội dung hợp lệ để in!');
  closeModal('modalBatchPrintMlvb');

  let stage = document.getElementById('printStageRoot');
  if (!stage) {
    stage = document.createElement('div');
    stage.id = 'printStageRoot';
    document.body.appendChild(stage);
  }
  stage.innerHTML = '';

  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const tsText = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}`;

  clones.forEach(clone => {
    const wrap = document.createElement('div');
    wrap.className = 'batch-print-doc';
    const tsDiv = document.createElement('div');
    tsDiv.className = 'print-timestamp';
    tsDiv.textContent = tsText;
    wrap.appendChild(tsDiv);
    wrap.appendChild(clone);
    stage.appendChild(wrap);
  });

  setPrintPageOrientation(isLand, !getMoldPageNumbers('mlvb'));
  document.body.classList.add('printing-stage');

  const origTitle = document.title;
  document.title = ' ';
  const cleanup = () => {
    document.title = origTitle;
    document.body.classList.remove('printing-stage');
    if (stage) stage.innerHTML = '';
    window.removeEventListener('afterprint', cleanup);
  };
  window.addEventListener('afterprint', cleanup);

  toast(`Đã gộp ${clones.length} Tab · Đang mở hộp thoại In...`);
  setTimeout(() => {
    window.print();
    setTimeout(cleanup, 3000);
  }, 120);
}

document.getElementById('btnBatchPrintMlvb')?.addEventListener('click', openBatchPrintMlvbModal);
document.getElementById('btnBpApplyRange')?.addEventListener('click', () => {
  const fromVal = Math.max(1, parseInt(document.getElementById('inpBpRangeFrom')?.value || '1', 10) || 1);
  const toVal = Math.max(fromVal, parseInt(document.getElementById('inpBpRangeTo')?.value || String(fromVal), 10) || fromVal);
  const chks = document.querySelectorAll('#batchPrintTabList .bp-tab-chk');
  let cnt = 0;
  chks.forEach((chk, i) => {
    const num = i + 1;
    const hit = num >= fromVal && num <= toVal;
    chk.checked = hit;
    if (hit) cnt++;
  });
  const hintEl = document.getElementById('batchPrintStatusHint');
  if (hintEl) hintEl.textContent = `Đã chọn ${cnt}/${chks.length} hồ sơ (từ #${fromVal} đến #${Math.min(toVal, chks.length)})`;
});
document.getElementById('selBatchPrintTerm')?.addEventListener('change', () => {
  bpClearMlhsMode();
  renderBatchPrintTabList();
});
document.getElementById('bpColorBar')?.addEventListener('click', (e) => {
  const pill = e.target.closest('.ds-color-pill');
  if (!pill) return;
  bpClearMlhsMode();
  const color = pill.dataset.color || 'all';
  if (color === 'all') {
    _bpColorFilters.clear();
  } else if (_bpColorFilters.has(color)) {
    _bpColorFilters.delete(color);
  } else {
    _bpColorFilters.add(color);
  }
  const chkGreen = document.getElementById('chkBatchPrintGreenOnly');
  if (chkGreen) chkGreen.checked = false;
  renderBatchPrintTabList();
});
document.getElementById('chkBatchPrintGreenOnly')?.addEventListener('change', (e) => {
  if (e.target?.checked) {
    bpClearMlhsMode();
    _bpColorFilters.clear();
  }
  renderBatchPrintTabList();
});
document.getElementById('btnBatchPrintCheckAll')?.addEventListener('click', () => {
  document.querySelectorAll('#batchPrintTabList .bp-tab-chk').forEach(c => { c.checked = true; });
  document.getElementById('batchPrintTabList')?.querySelector('.bp-tab-chk')?.dispatchEvent(new Event('change'));
});
document.getElementById('btnBatchPrintUncheckAll')?.addEventListener('click', () => {
  document.querySelectorAll('#batchPrintTabList .bp-tab-chk').forEach(c => { c.checked = false; });
  document.getElementById('batchPrintTabList')?.querySelector('.bp-tab-chk')?.dispatchEvent(new Event('change'));
});
document.getElementById('btnBatchPrintGo')?.addEventListener('click', () => executeBatchPrintBuildDocx(false));
document.getElementById('btnBatchPrintBrowser')?.addEventListener('click', executeBatchPrintMlvbBrowserFallback);
document.getElementById('btnBpBackStep1')?.addEventListener('click', () => bpSetStep(1));
document.getElementById('btnBpForceRefresh')?.addEventListener('click', () => executeBatchPrintBuildDocx(true));
document.getElementById('btnBpRetryFailedTabs')?.addEventListener('click', bpRetryFailedTabs);
document.getElementById('btnBpRetryBridge')?.addEventListener('click', bpInitBridgeAndCount);
document.getElementById('btnBpDownloadDocx')?.addEventListener('click', bpDownloadMergedDocx);
document.getElementById('btnBpPreviewPdf')?.addEventListener('click', () => {
  if (!bpState.previewUrl) return toast('Chưa có bản xem trước PDF!');
  window.open(bpState.previewUrl, '_blank', 'noopener');
});
document.getElementById('selBpDuplexMode')?.addEventListener('change', (e) => {
  bpState.duplexMode = e.target.value || 'simplex';
  bpEnforceChunkSizeInput(true);
  bpRebuildChunks();
});
document.getElementById('inpBpChunkSize')?.addEventListener('change', () => {
  bpEnforceChunkSizeInput(true);
  bpRebuildChunks();
});
document.getElementById('btnBpPrintNext')?.addEventListener('click', bpPrintNextChunk);
document.getElementById('btnBpResetProgress')?.addEventListener('click', bpClearCurrentProgress);
document.getElementById('btnBpDismissCooldown')?.addEventListener('click', bpHideCooldownBanner);
document.getElementById('btnBpRerenderDocx')?.addEventListener('click', bpRerenderFromCachedTabs);
document.getElementById('btnBpTogglePageSetup')?.addEventListener('click', () => {
  const ed = document.getElementById('bpPageSetupEditor');
  const btn = document.getElementById('btnBpTogglePageSetup');
  if (!ed) return;
  const willOpen = ed.classList.contains('hidden');
  ed.classList.toggle('hidden', !willOpen);
  if (btn) btn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
  if (willOpen) bpSyncPageSetupUI();
});
document.getElementById('selBpPaperSize')?.addEventListener('change', (e) => {
  const key = PAPER_SIZES[e.target.value] ? e.target.value : 'A4';
  try { localStorage.setItem(PAPER_SIZE_STORE_KEY, key); } catch (_) {}
  applyOrientationUI('mlvb');
  syncPageSetupPopoverUI();
  bpMarkLayoutDirtyIfStep2();
});
['btnBpOriPortrait', 'btnBpOriLandscape'].forEach(id => {
  document.getElementById(id)?.addEventListener('click', () => {
    const ori = id === 'btnBpOriLandscape' ? 'landscape' : 'portrait';
    const nat = detectNaturalMoldOrientation('mlvb');
    if (ori === nat) delete moldOrientations.mlvb;
    else moldOrientations.mlvb = ori;
    try { localStorage.setItem(ORIENT_STORE_KEY, JSON.stringify(moldOrientations)); } catch (_) {}
    applyOrientationUI('mlvb');
    syncPageSetupPopoverUI();
    bpMarkLayoutDirtyIfStep2();
  });
});
document.getElementById('chkBpPageNum')?.addEventListener('change', (e) => {
  const next = Boolean(e.target.checked);
  const def = Boolean(DEFAULT_PAGE_NUMBERS.mlvb);
  if (next === def) delete moldPageNumbers.mlvb;
  else moldPageNumbers.mlvb = next;
  try { localStorage.setItem(PAGE_NUM_STORE_KEY, JSON.stringify(moldPageNumbers)); } catch (_) {}
  setPrintPageOrientation(getMoldOrientation('mlvb') === 'landscape');
  syncPageSetupPopoverUI();
  bpMarkLayoutDirtyIfStep2();
});
['bpMarTop', 'bpMarBottom', 'bpMarLeft', 'bpMarRight'].forEach(id => {
  document.getElementById(id)?.addEventListener('change', () => {
    const g = (elId, def) => {
      const v = parseFloat(document.getElementById(elId)?.value);
      return (!isNaN(v) && v >= 0.3 && v <= 5) ? v : def;
    };
    savePageMarginsCm({
      top: g('bpMarTop', 2.0),
      bottom: g('bpMarBottom', 2.0),
      left: g('bpMarLeft', 2.0),
      right: g('bpMarRight', 1.4),
    });
    bpMarkLayoutDirtyIfStep2();
  });
});
document.getElementById('bpPsPresets')?.addEventListener('click', (e) => {
  const btn = e.target.closest('.ps-preset-btn[data-preset]');
  if (!btn) return;
  const preset = PS_MARGIN_PRESETS[btn.dataset.preset];
  if (!preset) return;
  savePageMarginsCm({ ...preset });
  bpMarkLayoutDirtyIfStep2();
});

document.getElementById('btnPrintOnePage').onclick = async () => {
  if (!hasDirectPrinterDriver()) {
    return triggerBrowserPrint('Chọn máy in cắm dây (USB) trong mục "Đích" của hộp thoại in!');
  }
  const pg = parseInt(document.getElementById('inpPageNum').value || '1', 10) || 1;
  toast(`Đang gửi in đúng 1 tờ: Trang ${pg}...`);
  const d = await sendPrintRequest('single_page', 'all', pg);
  if (d.ok) {
    toast(`Đã gửi in Trang ${pg}!`);
    if (pg < currentTotalPages) {
      document.getElementById('inpPageNum').value = pg + 1;
      updateSinglePageLabel();
    }
  } else {
    toast('Lỗi: ' + d.error);
  }
};

document.getElementById('btnPrintOdd').onclick = async () => {
  syncMlhsBoxSummaryOnPrint();
  if (!hasDirectPrinterDriver()) {
    return triggerBrowserPrint('Chọn máy in USB → mục "Trang" chọn "Chỉ các trang lẻ" để in Bước 1!');
  }
  toast('Đang gửi lệnh in mặt LẺ (1, 3, 5...)...');
  const d = await sendPrintRequest('manual_duplex', 'odd');
  toast(d.ok ? 'Đã gửi in mặt LẺ! Đợi in xong rồi lật giấy bấm Bước 2.' : 'Lỗi: ' + d.error);
};

document.getElementById('btnPrintEven').onclick = async () => {
  syncMlhsBoxSummaryOnPrint();
  if (!hasDirectPrinterDriver()) {
    return triggerBrowserPrint('Chọn máy in USB → mục "Trang" chọn "Chỉ các trang chẵn" để in Bước 2!');
  }
  toast('Đang gửi lệnh in mặt CHẴN (2, 4, 6...)...');
  const d = await sendPrintRequest('manual_duplex', 'even');
  toast(d.ok ? 'Đã gửi in mặt CHẴN thành công!' : d.error);
};

document.getElementById('btnPrintAll').onclick = async () => {
  syncMlhsBoxSummaryOnPrint();
  if (!hasDirectPrinterDriver()) {
    return triggerBrowserPrint('Chọn máy in cắm dây (USB) → bật "In trên cả hai mặt" rồi bấm In!');
  }
  const mode = getSelectedPrintMode();
  toast(mode === 'auto_duplex' ? 'Đang gửi in 2 mặt tự động...' : 'Đang gửi in 1 mặt toàn bộ...');
  const d = await sendPrintRequest(mode, 'all');
  toast(d.ok ? 'Đã gửi lệnh in thành công!' : 'Lỗi: ' + d.error);
};

document.getElementById('btnOpenInWord').onclick = async () => {
  if (!hasDirectPrinterDriver()) {
    closeModal('modalPrint');
    document.getElementById('btnExportWord').click();
    return;
  }
  const d = await sendPrintRequest('open');
  toast(d.ok ? 'Đang mở trong Microsoft Word...' : 'Lỗi: ' + d.error);
};

document.getElementById('btnPrintBrowser').onclick = () => {
  syncMlhsBoxSummaryOnPrint();
  triggerBrowserPrint();
};

// ---- Box Page Summary (Tổng kết số trang theo Hộp/Cặp số — tách theo mục La Mã I, II, III + Upsert to TONG_KET_HOP) ----
const BOX_SUMMARY_LOCAL_KEY = 'chinhly_box_summary_local_v1';
let _lastBoxSummarySyncTs = 0;
let _boxSummaryActiveSec = 'all';

function normalizeBoxSummaryKey(raw) {
  const s = String(raw ?? '').trim();
  if (!s) return '';
  const m = s.match(/\d+/);
  if (m) {
    const n = parseInt(m[0], 10);
    return n < 10 ? `0${n}` : String(n);
  }
  return s.toUpperCase();
}

function normalizeMlhsTermLabel(val) {
  let s = String(val ?? '');
  try { if (typeof s.normalize === 'function') s = s.normalize('NFC'); } catch (_) {}
  s = s.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
  s = s.replace(/^\((.+)\)$/, '$1').trim();
  s = s.replace(/\((\d{4}\s*[–—-]\s*\d{4})\)/g, '$1');
  s = s.replace(/(\d{4})\s*[–—-]\s*(\d{4})/g, '$1-$2');
  s = s.replace(/[:;]+$/, '').trim();
  return s;
}

function extractMlhsTermForSummary() {
  const titles = [...document.querySelectorAll('#sheet-mlhs .title-input')].map(el => normalizeMlhsTermLabel(el.value)).filter(Boolean);
  const nk = titles.find(t => /nhiệm\s*kỳ|nk\s*\d/i.test(t));
  if (nk) return nk;
  const yr = titles.find(t => /năm\s*\d{4}|\d{4}/i.test(t));
  if (yr) return yr;
  return titles[1] || titles[0] || '';
}

function _boxTermSortScore(term) {
  const s = normalizeMlhsTermLabel(term).toUpperCase();
  if (!s || /^NĂM\s*\.+/.test(s)) return 999999;
  const m = s.match(/(19|20)\d{2}/);
  return m ? parseInt(m[0], 10) : 500000;
}

function _fmtBoxNum(n) {
  const num = Number(n) || 0;
  return num.toLocaleString('vi-VN', { maximumFractionDigits: 1 });
}

function _extractMlhsSectionHeaderText(tr) {
  const isGroupFlag = tr.classList.contains('group-row') || tr.dataset?.group === '1';
  const visibleTds = [...tr.children].filter(td => td.tagName === 'TD' && !td.classList.contains('merged-hidden') && !td.classList.contains('col-act'));
  const wideMergedTd = visibleTds.find(td => (td.colSpan || 1) >= 2);
  if (isGroupFlag || wideMergedTd) {
    const targetTd = wideMergedTd || tr.querySelector('td [data-k="tieu_de"]')?.closest('td') || visibleTds[0];
    const inp = targetTd ? targetTd.querySelector('textarea, input') : null;
    const raw = String(inp ? inp.value : (targetTd ? targetTd.textContent : '')).replace(/\s+/g, ' ').trim();
    return { isHeader: true, text: raw };
  }
  // Also detect an unmerged Roman-numeral heading row (e.g. "I. TÀI LIỆU ĐẠI HỘI..." with empty hop/pages/docs)
  const hopVal = String(tr.querySelector('[data-k="hop"]')?.value || '').trim();
  const tdVal = String(tr.querySelector('[data-k="tieu_de"]')?.value || '').replace(/\s+/g, ' ').trim();
  const pgVal = String(tr.querySelector('[data-k="so_trang"]')?.value || '').trim();
  const tlVal = String(tr.querySelector('[data-k="so_tailieu"]')?.value || '').trim();
  const cand = tdVal || hopVal;
  if (!pgVal && !tlVal && !/\d/.test(hopVal) && /^(?:VIII|VII|III|VI|IV|IX|II|V|X|I)\s*[\.\:\-–]\s*\S/i.test(cand)) {
    return { isHeader: true, text: cand };
  }
  return { isHeader: false, text: '' };
}

function _parseRomanSectionInfo(rawText, fallbackIdx) {
  const title = String(rawText || '').replace(/\s+/g, ' ').trim();
  const m = title.match(/^(VIII|VII|III|VI|IV|IX|II|V|X|I)(?:\s*[\.\:\-–]\s*|\s+)(.*)$/i);
  if (m) {
    const roman = m[1].toUpperCase();
    const rest = (m[2] || '').trim();
    return {
      roman,
      title,
      shortLabel: `Mục ${roman}`,
      subtotalLabel: `Tổng mục ${roman}`,
      tabLabel: rest ? `${roman}. ${rest.length > 22 ? rest.slice(0, 22).trim() + '…' : rest}` : `Mục ${roman}`,
    };
  }
  return {
    roman: '',
    title: title || `Nhóm ${fallbackIdx}`,
    shortLabel: title ? (title.length > 26 ? title.slice(0, 26).trim() + '…' : title) : `Nhóm ${fallbackIdx}`,
    subtotalLabel: `Tổng nhóm ${fallbackIdx}`,
    tabLabel: title ? (title.length > 24 ? title.slice(0, 24).trim() + '…' : title) : `Nhóm ${fallbackIdx}`,
  };
}

function _sortBoxEntries(arr) {
  return arr.sort((a, b) => {
    const aUn = a.hop === 'Chưa rõ';
    const bUn = b.hop === 'Chưa rõ';
    if (aUn !== bUn) return aUn ? 1 : -1;
    const na = parseInt(a.hop, 10);
    const nb = parseInt(b.hop, 10);
    const aHas = !isNaN(na);
    const bHas = !isNaN(nb);
    if (aHas && bHas && na !== nb) return na - nb;
    return String(a.hop).localeCompare(String(b.hop), 'vi');
  });
}

function _roundStat(v) {
  return Number.isInteger(v) ? v : Math.round(v * 10) / 10;
}

function computeMlhsBoxSummary() {
  const tbody = document.getElementById('mlhsBody');
  const term = extractMlhsTermForSummary();
  if (!tbody) return { term, hasSections: false, sections: [], boxes: [], totalBoxes: 0, totalHs: 0, totalPages: 0, totalTl: 0 };

  const parseNum = (s) => {
    const m = String(s || '').replace(/,/g, '.').match(/\d+(\.\d+)?/);
    return m ? parseFloat(m[0]) : 0;
  };

  const rawSections = [];
  let curSec = null;
  let explicitHeaderCount = 0;

  const ensureSection = () => {
    if (!curSec) {
      curSec = {
        id: 'sec_0',
        isExplicit: false,
        roman: '',
        title: '',
        shortLabel: 'Tất cả',
        subtotalLabel: 'Tổng cộng',
        tabLabel: 'Chung',
        groups: new Map(),
      };
      rawSections.push(curSec);
    }
    return curSec;
  };

  let activeHopVal = '';
  let activeHopSpanRemaining = 0;
  const flatGroups = new Map();
  let totalHs = 0;
  let totalPages = 0;
  let totalTl = 0;

  [...tbody.children].forEach(tr => {
    if (tr.classList.contains('row-dup-hidden') || tr.style?.display === 'none') return;

    const hdrInfo = _extractMlhsSectionHeaderText(tr);
    if (hdrInfo.isHeader) {
      activeHopVal = '';
      activeHopSpanRemaining = 0;
      if (hdrInfo.text) {
        explicitHeaderCount++;
        const meta = _parseRomanSectionInfo(hdrInfo.text, explicitHeaderCount);
        curSec = {
          id: `sec_${explicitHeaderCount}`,
          isExplicit: true,
          ...meta,
          groups: new Map(),
        };
        rawSections.push(curSec);
      }
      return;
    }

    const hopEl = tr.querySelector('[data-k="hop"]');
    const hopTd = hopEl?.closest?.('td') || null;
    let effectiveHop = '';
    if (hopTd && !hopTd.classList.contains('merged-hidden')) {
      const val = String(hopEl?.value || '').trim();
      const rs = hopTd.rowSpan || 1;
      if (rs > 1) {
        activeHopVal = val;
        activeHopSpanRemaining = rs - 1;
      } else {
        activeHopVal = '';
        activeHopSpanRemaining = 0;
      }
      effectiveHop = val;
    } else if (activeHopSpanRemaining > 0) {
      effectiveHop = activeHopVal;
      activeHopSpanRemaining--;
    }

    const tas = [...tr.querySelectorAll('textarea[data-k]')];
    const hasData = tas.some(el => String(el.value || '').trim() !== '');
    if (!hasData) return;

    const normHop = normalizeBoxSummaryKey(effectiveHop);
    const pg = parseNum(tr.querySelector('[data-k="so_trang"]')?.value);
    const tl = parseNum(tr.querySelector('[data-k="so_tailieu"]')?.value);
    if (!/\d/.test(normHop) && pg === 0 && tl === 0) return;
    const key = normHop || 'Chưa rõ';

    const sec = ensureSection();
    if (!sec.groups.has(key)) {
      sec.groups.set(key, { hop: key, so_hs: 0, tong_trang: 0, tong_tl: 0, page_list: [] });
    }
    const sg = sec.groups.get(key);
    sg.so_hs += 1;
    sg.tong_trang += pg;
    sg.tong_tl += tl;
    sg.page_list.push(pg);

    // Also maintain flat per-box totals for Sheet TONG_KET_HOP (never loses rows if a box spans 2 sections)
    if (!flatGroups.has(key)) {
      flatGroups.set(key, { hop: key, so_hs: 0, tong_trang: 0, tong_tl: 0, page_list: [], secLabels: new Set() });
    }
    const fg = flatGroups.get(key);
    fg.so_hs += 1;
    fg.tong_trang += pg;
    fg.tong_tl += tl;
    fg.page_list.push(pg);
    if (sec.isExplicit && sec.title) fg.secLabels.add(sec.roman ? `Mục ${sec.roman}` : sec.shortLabel);

    totalHs += 1;
    totalPages += pg;
    totalTl += tl;
  });

  const sections = rawSections
    .filter(s => s.groups.size > 0)
    .map((s, idx) => {
      const secBoxes = _sortBoxEntries([...s.groups.values()].map(g => ({
        hop: g.hop,
        so_hs: g.so_hs,
        tong_trang: _roundStat(g.tong_trang),
        tong_tl: _roundStat(g.tong_tl),
        chi_tiet: g.page_list.join(' + '),
        chi_tiet_compact: g.page_list.join('+'),
        ghi_chu: g.hop === 'Chưa rõ' ? 'Chưa điền số hộp' : (s.title || ''),
      })));
      const secHs = secBoxes.reduce((a, b) => a + b.so_hs, 0);
      const secPages = _roundStat(secBoxes.reduce((a, b) => a + b.tong_trang, 0));
      const secTl = _roundStat(secBoxes.reduce((a, b) => a + b.tong_tl, 0));
      const validHops = secBoxes.filter(b => b.hop !== 'Chưa rõ').map(b => b.hop);
      const boxRange = !validHops.length
        ? ''
        : (validHops.length === 1 ? `Hộp ${validHops[0]}` : `Hộp ${validHops[0]} → ${validHops[validHops.length - 1]}`);
      return {
        id: s.id,
        isExplicit: s.isExplicit,
        roman: s.roman,
        title: s.title || (explicitHeaderCount > 0 ? 'Chưa phân mục' : ''),
        shortLabel: s.isExplicit ? s.shortLabel : (explicitHeaderCount > 0 ? 'Chưa phân mục' : 'Tất cả'),
        subtotalLabel: s.isExplicit ? s.subtotalLabel : (explicitHeaderCount > 0 ? 'Tổng chưa phân mục' : 'Tổng cộng'),
        tabLabel: s.isExplicit ? s.tabLabel : (explicitHeaderCount > 0 ? 'Chưa phân mục' : `Nhóm ${idx + 1}`),
        boxes: secBoxes,
        boxCount: secBoxes.length,
        boxRange,
        totalHs: secHs,
        totalPages: secPages,
        totalTl: secTl,
      };
    });

  const hasSections = explicitHeaderCount > 0 && sections.some(s => s.isExplicit);

  const boxes = _sortBoxEntries([...flatGroups.values()].map(g => ({
    hop: g.hop,
    so_hs: g.so_hs,
    tong_trang: _roundStat(g.tong_trang),
    tong_tl: _roundStat(g.tong_tl),
    chi_tiet: g.page_list.join('+'),
    ghi_chu: g.hop === 'Chưa rõ'
      ? 'Chưa điền số hộp'
      : ([...g.secLabels].join(', ') || ''),
  })));

  const summary = {
    term,
    hasSections,
    sections,
    boxes,
    totalBoxes: boxes.length,
    totalHs,
    totalPages: _roundStat(totalPages),
    totalTl: _roundStat(totalTl),
    updatedAt: new Date().toISOString(),
  };
  try { localStorage.setItem(BOX_SUMMARY_LOCAL_KEY, JSON.stringify(summary)); } catch (_) {}
  return summary;
}

function renderBoxSummaryModal(filterSecId) {
  const sum = computeMlhsBoxSummary();
  if (filterSecId !== undefined) _boxSummaryActiveSec = filterSecId;
  if (_boxSummaryActiveSec !== 'all' && !sum.sections.some(s => s.id === _boxSummaryActiveSec)) {
    _boxSummaryActiveSec = 'all';
  }

  const termEl = document.getElementById('boxSumTermLabel');
  if (termEl) {
    const rawTerm = String(sum.term || '').trim();
    termEl.textContent = !rawTerm
      ? 'Chưa ghi nhiệm kỳ'
      : (/^(?:nhiệm\s*kỳ|năm)(?![A-Za-zÀ-ỹ])/i.test(rawTerm) ? rawTerm : `Nhiệm kỳ ${rawTerm}`);
  }

  const visibleSections = (_boxSummaryActiveSec === 'all')
    ? sum.sections
    : sum.sections.filter(s => s.id === _boxSummaryActiveSec);

  const dispBoxes = (_boxSummaryActiveSec === 'all')
    ? sum.totalBoxes
    : visibleSections.reduce((a, s) => a + s.boxCount, 0);
  const dispHs = visibleSections.reduce((a, s) => a + s.totalHs, 0);
  const dispPages = _roundStat(visibleSections.reduce((a, s) => a + s.totalPages, 0));
  const dispTl = _roundStat(visibleSections.reduce((a, s) => a + s.totalTl, 0));

  const pillsEl = document.getElementById('boxSumPills');
  if (pillsEl) {
    pillsEl.innerHTML =
      `<div class="box-sum-kpi"><span class="box-sum-kpi-lbl">Tổng số hộp</span><span class="box-sum-kpi-val">${esc(_fmtBoxNum(dispBoxes))}</span></div>` +
      `<div class="box-sum-kpi"><span class="box-sum-kpi-lbl">Tổng hồ sơ</span><span class="box-sum-kpi-val">${esc(_fmtBoxNum(dispHs))}</span></div>` +
      `<div class="box-sum-kpi primary"><span class="box-sum-kpi-lbl">Tổng số trang</span><span class="box-sum-kpi-val">${esc(_fmtBoxNum(dispPages))}</span></div>` +
      `<div class="box-sum-kpi"><span class="box-sum-kpi-lbl">Tổng tài liệu</span><span class="box-sum-kpi-val">${esc(_fmtBoxNum(dispTl))}</span></div>`;
  }

  const tabsEl = document.getElementById('boxSumSecTabs');
  if (tabsEl) {
    if (sum.hasSections && sum.sections.length > 1) {
      tabsEl.classList.remove('hidden');
      const btns = [
        `<button type="button" class="box-sum-sec-tab${_boxSummaryActiveSec === 'all' ? ' active' : ''}" data-sec="all">` +
        `Tất cả (${sum.sections.length} mục) <span class="sec-tab-pages">${esc(_fmtBoxNum(sum.totalPages))} tr</span></button>`,
        ...sum.sections.map(s => {
          const active = _boxSummaryActiveSec === s.id ? ' active' : '';
          const lbl = s.roman ? `Mục ${s.roman}` : s.shortLabel;
          return `<button type="button" class="box-sum-sec-tab${active}" data-sec="${esc(s.id)}" title="${esc(s.title)}">` +
            `${esc(lbl)} <span class="sec-tab-pages">${esc(_fmtBoxNum(s.totalPages))} tr</span></button>`;
        }),
      ];
      tabsEl.innerHTML = btns.join('');
    } else {
      tabsEl.classList.add('hidden');
      tabsEl.innerHTML = '';
    }
  }

  const bodyEl = document.getElementById('boxSumBody');
  const footEl = document.getElementById('boxSumFoot');
  if (bodyEl) {
    if (!visibleSections.length) {
      bodyEl.innerHTML = '<tr><td colspan="5" style="color:#64748b;padding:18px">Chưa có hồ sơ nào có dữ liệu.</td></tr>';
      if (footEl) footEl.innerHTML = '';
    } else {
      const htmlRows = [];
      visibleSections.forEach(sec => {
        if (sum.hasSections) {
          htmlRows.push(
            `<tr class="box-sum-sec-row"><td colspan="5"><div class="box-sum-sec-banner">` +
            `<span class="box-sum-sec-title">${esc(sec.title)}</span>` +
            `<span class="box-sum-sec-meta">${sec.boxCount} hộp · ${esc(_fmtBoxNum(sec.totalHs))} HS · ${esc(_fmtBoxNum(sec.totalPages))} trang</span>` +
            `</div></td></tr>`
          );
        }
        sec.boxes.forEach(b => {
          const pillCls = b.hop === 'Chưa rõ' ? 'box-sum-hop-pill warn' : 'box-sum-hop-pill';
          htmlRows.push(
            `<tr class="box-sum-data-row">` +
            `<td><span class="${pillCls}">${esc(b.hop)}</span></td>` +
            `<td>${esc(_fmtBoxNum(b.so_hs))}</td>` +
            `<td class="pages-cell">${esc(_fmtBoxNum(b.tong_trang))}</td>` +
            `<td>${esc(_fmtBoxNum(b.tong_tl))}</td>` +
            `<td class="detail-cell">${esc(b.chi_tiet)}</td>` +
            `</tr>`
          );
        });
        if (sum.hasSections) {
          const noteText = sec.boxRange ? `${sec.boxCount} hộp (${sec.boxRange})` : `${sec.boxCount} hộp`;
          htmlRows.push(
            `<tr class="box-sum-sub-row">` +
            `<td class="sub-lbl">${esc(sec.subtotalLabel)}</td>` +
            `<td>${esc(_fmtBoxNum(sec.totalHs))}</td>` +
            `<td class="sub-pages">${esc(_fmtBoxNum(sec.totalPages))}</td>` +
            `<td>${esc(_fmtBoxNum(sec.totalTl))}</td>` +
            `<td class="sub-note">${esc(noteText)}</td>` +
            `</tr>`
          );
        }
      });
      bodyEl.innerHTML = htmlRows.join('');

      if (footEl) {
        const grandLbl = (_boxSummaryActiveSec === 'all') ? 'TỔNG CỘNG' : (visibleSections[0]?.subtotalLabel?.toUpperCase() || 'TỔNG CỘNG');
        const grandNote = (_boxSummaryActiveSec === 'all' && sum.hasSections)
          ? `${dispBoxes} hộp · ${sum.sections.length} mục La Mã`
          : `${dispBoxes} hộp`;
        footEl.innerHTML =
          `<tr class="box-sum-grand-row">` +
          `<td class="grand-lbl">${esc(grandLbl)}</td>` +
          `<td>${esc(_fmtBoxNum(dispHs))}</td>` +
          `<td class="grand-pages">${esc(_fmtBoxNum(dispPages))}</td>` +
          `<td>${esc(_fmtBoxNum(dispTl))}</td>` +
          `<td class="grand-note">${esc(grandNote)}</td>` +
          `</tr>`;
      }
    }
  }
  const statusEl = document.getElementById('boxSumStatus');
  if (statusEl) { statusEl.classList.add('hidden'); statusEl.classList.remove('err'); statusEl.textContent = ''; }
  return sum;
}

function openBoxSummaryModal() {
  _boxSummaryActiveSec = 'all';
  renderBoxSummaryModal('all');
  openModal('boxSummaryModal');
}

document.getElementById('boxSumSecTabs')?.addEventListener('click', (e) => {
  const btn = e.target.closest('.box-sum-sec-tab');
  if (!btn) return;
  renderBoxSummaryModal(btn.dataset.sec || 'all');
});

async function syncMlhsBoxSummaryToSheet(opts = {}) {
  const replaceTerm = Boolean(opts.replaceTerm);
  const silent = Boolean(opts.silent);
  if (!gsState.connected || !gsState.url) {
    if (!silent) toast('Vui lòng kết nối Google Sheets trước khi đồng bộ!');
    return null;
  }
  const sum = computeMlhsBoxSummary();
  const boxedOnly = sum.boxes.filter(b => b.hop !== 'Chưa rõ');
  if (!boxedOnly.length) {
    if (!silent) toast('Chưa có hộp nào có số Hộp/Cặp để đồng bộ lên Sheet!');
    return null;
  }
  const cleanTerm = normalizeMlhsTermLabel(sum.term);
  const statusEl = document.getElementById('boxSumStatus');
  if (!cleanTerm || /^NĂM\s*\.+$/i.test(cleanTerm)) {
    if (silent) return null;
    const warnMsg = 'Vui lòng điền rõ tên Nhiệm kỳ (vd: NHIỆM KỲ 2015-2020) ở dòng tiêu đề Mục lục HS trước khi đồng bộ để tránh gộp nhầm nhiệm kỳ!';
    if (statusEl) {
      statusEl.textContent = warnMsg;
      statusEl.classList.remove('hidden');
      statusEl.classList.add('err');
    }
    toast(warnMsg);
    return null;
  }
  const sectionsMeta = sum.hasSections
    ? sum.sections.filter(s => s.roman).map(s => ({ roman: s.roman, title: s.title, shortLabel: s.shortLabel }))
    : [];
  try {
    const res = await gsCallApi({
      action: 'upsert_box_summary',
      term: cleanTerm,
      source: 'Mục lục HS',
      replace_term: replaceTerm,
      boxes: boxedOnly,
      sections_meta: sectionsMeta,
    });
    const totalBoxPages = boxedOnly.reduce((s, b) => s + (Number(b.tong_trang) || 0), 0);
    const termsCnt = Number(res.terms_count) || 0;
    const totalRowsAll = Number(res.total_rows) || boxedOnly.length;
    const multiNote = termsCnt > 1
      ? ` · Hiện có ${termsCnt} nhiệm kỳ tách biệt (tổng ${totalRowsAll} hộp — các nhiệm kỳ khác giữ nguyên)`
      : '';
    const msg = `Đã lưu ${cleanTerm}: ${boxedOnly.length} hộp (${_fmtBoxNum(totalBoxPages)} trang) vào TONG_KET_HOP`;
    if (!silent && statusEl) {
      statusEl.textContent = `${msg} (mới: ${res.inserted_count ?? 0}, cập nhật: ${res.updated_count ?? 0}, xóa: ${res.deleted_count ?? 0})${multiNote}`;
      statusEl.classList.remove('hidden', 'err');
    }
    toast(msg);
    const histWrap = document.getElementById('boxSumHistoryWrap');
    if (!silent && histWrap && !histWrap.classList.contains('hidden')) {
      loadBoxSummaryHistory();
    }
    return res;
  } catch (err) {
    console.warn('upsert_box_summary failed:', err);
    if (!silent && statusEl) {
      statusEl.textContent = `Lỗi đồng bộ: ${err.message || err}`;
      statusEl.classList.remove('hidden');
      statusEl.classList.add('err');
    }
    toast(`Chưa đồng bộ được TONG_KET_HOP: ${err.message || err}`);
    return null;
  }
}

function syncMlhsBoxSummaryOnPrint() {
  if (currentMold !== 'mlhs') return;
  const now = Date.now();
  if (now - _lastBoxSummarySyncTs < 3000) return;
  _lastBoxSummarySyncTs = now;
  computeMlhsBoxSummary();
  if (!gsState.connected || !gsState.url) return;
  syncMlhsBoxSummaryToSheet({ replaceTerm: false, silent: true });
}

window.addEventListener('beforeprint', () => {
  syncMlhsBoxSummaryOnPrint();
});

document.getElementById('sheetStatsPill')?.addEventListener('click', () => {
  if (currentMold === 'mlhs') openBoxSummaryModal();
});
document.getElementById('btnBoxSummaryModal')?.addEventListener('click', openBoxSummaryModal);
document.getElementById('btnOpenBoxSummaryToolbar')?.addEventListener('click', openBoxSummaryModal);
document.getElementById('btnCopyBoxSummary')?.addEventListener('click', async () => {
  const sum = computeMlhsBoxSummary();
  if (!sum.boxes.length) return toast('Chưa có dữ liệu để copy!');
  const lines = [
    ['Hộp/Cặp số', 'Số HS', 'Tổng trang', 'Tổng TL', 'Chi tiết trang'].join('\t'),
  ];
  const visibleSections = (_boxSummaryActiveSec === 'all')
    ? sum.sections
    : sum.sections.filter(s => s.id === _boxSummaryActiveSec);

  visibleSections.forEach(sec => {
    if (sum.hasSections && sec.title) {
      lines.push(sec.title);
    }
    sec.boxes.forEach(b => {
      lines.push([b.hop, b.so_hs, b.tong_trang, b.tong_tl, b.chi_tiet_compact].join('\t'));
    });
    if (sum.hasSections) {
      lines.push([sec.subtotalLabel, sec.totalHs, sec.totalPages, sec.totalTl, `${sec.boxCount} hộp (${sec.boxRange})`].join('\t'));
    }
  });
  if (_boxSummaryActiveSec === 'all') {
    lines.push(['TỔNG CỘNG', sum.totalHs, sum.totalPages, sum.totalTl, `${sum.totalBoxes} hộp`].join('\t'));
  }

  try {
    await navigator.clipboard.writeText(lines.join('\n'));
    toast(`Đã copy bảng tổng kết (${visibleSections.length} mục, ${sum.totalBoxes} hộp)!`);
  } catch (_) {
    toast('Không copy được vào clipboard — hãy bôi đen bảng thủ công.');
  }
});
document.getElementById('btnSyncBoxSummarySheet')?.addEventListener('click', async () => {
  const replaceTerm = Boolean(document.getElementById('chkBoxReplaceTerm')?.checked);
  await syncMlhsBoxSummaryToSheet({ replaceTerm, silent: false });
});
const BOX_HIST_ACCENTS = ['#1E3A8A', '#065F46', '#3730A3', '#9A3412', '#0F766E'];

async function loadBoxSummaryHistory() {
  if (!gsState.connected || !gsState.url) return toast('Vui lòng kết nối Google Sheets trước!');
  const wrap = document.getElementById('boxSumHistoryWrap');
  const tbody = document.getElementById('boxSumHistoryBody');
  const tfoot = document.getElementById('boxSumHistoryFoot');
  const kpiEl = document.getElementById('boxSumHistoryKpi');
  if (!wrap || !tbody) return;
  try {
    const res = await gsCallApi({ action: 'get_box_summary' });
    const rows = Array.isArray(res.rows) ? res.rows : [];
    wrap.classList.remove('hidden');
    if (!rows.length) {
      if (kpiEl) kpiEl.innerHTML = '';
      tbody.innerHTML = '<tr><td colspan="8" style="color:#64748b;padding:12px">Tab TONG_KET_HOP chưa có dữ liệu.</td></tr>';
      if (tfoot) tfoot.innerHTML = '';
      return;
    }

    // Group rows by normalized Term (completely separated per Nhiệm kỳ)
    const termMap = new Map();
    rows.forEach(r => {
      const termDisp = normalizeMlhsTermLabel(r.term || r['Nhiệm kỳ'] || 'CHUNG') || 'CHUNG';
      const termKey = termDisp.toUpperCase();
      if (!termMap.has(termKey)) {
        termMap.set(termKey, { term: termDisp, items: [], so_hs: 0, tong_trang: 0, tong_tl: 0 });
      }
      const g = termMap.get(termKey);
      const soHs = Number(r.so_hs ?? r['Số HS'] ?? 0) || 0;
      const tongTrang = Number(r.tong_trang ?? r['Tổng trang'] ?? 0) || 0;
      const tongTl = Number(r.tong_tl ?? r['Tổng TL'] ?? 0) || 0;
      g.items.push({
        term: termDisp,
        hop: String(r.hop || r['Hộp/Cặp số'] || ''),
        so_hs: soHs,
        tong_trang: tongTrang,
        tong_tl: tongTl,
        chi_tiet: String(r.chi_tiet || r['Chi tiết trang'] || '').replace(/\s*\+\s*/g, ' + '),
        ghi_chu: String(r.ghi_chu || r['Ghi chú / Nguồn'] || ''),
        updated_at: String(r.updated_at || r['Cập nhật lúc'] || ''),
      });
      g.so_hs += soHs;
      g.tong_trang += tongTrang;
      g.tong_tl += tongTl;
    });

    const termGroups = [...termMap.values()].sort((a, b) => {
      const sa = _boxTermSortScore(a.term), sb = _boxTermSortScore(b.term);
      if (sa !== sb) return sa - sb;
      return a.term.localeCompare(b.term, 'vi');
    });

    let allBoxes = 0, allHs = 0, allPages = 0, allTl = 0;
    const htmlRows = [];
    termGroups.forEach((tg, idx) => {
      const accent = BOX_HIST_ACCENTS[idx % BOX_HIST_ACCENTS.length];
      tg.items = _sortBoxEntries(tg.items);
      allBoxes += tg.items.length;
      allHs += tg.so_hs;
      allPages += tg.tong_trang;
      allTl += tg.tong_tl;

      htmlRows.push(
        `<tr class="box-sum-hist-term-row"><td colspan="8" style="background:${accent}">` +
        `<div class="box-sum-hist-term-bar">` +
        `<span class="box-sum-hist-term-name">■ ${esc(tg.term)}</span>` +
        `<span class="box-sum-hist-term-meta">${tg.items.length} hộp · ${esc(_fmtBoxNum(tg.so_hs))} HS · ${esc(_fmtBoxNum(tg.tong_trang))} trang · ${esc(_fmtBoxNum(tg.tong_tl))} TL</span>` +
        `<button type="button" class="box-sum-hist-del" data-del-term="${esc(tg.term)}" title="Xóa riêng nhiệm kỳ này khỏi TONG_KET_HOP (không đụng nhiệm kỳ khác)">Xóa nhiệm kỳ</button>` +
        `</div></td></tr>`
      );
      tg.items.forEach(item => {
        htmlRows.push(
          `<tr>` +
          `<td style="color:#475569;font-size:11.5px;text-align:left">${esc(item.term)}</td>` +
          `<td><span class="box-sum-hop-pill">${esc(item.hop)}</span></td>` +
          `<td>${esc(_fmtBoxNum(item.so_hs))}</td>` +
          `<td class="pages-cell">${esc(_fmtBoxNum(item.tong_trang))}</td>` +
          `<td>${esc(_fmtBoxNum(item.tong_tl))}</td>` +
          `<td class="detail-cell">${esc(item.chi_tiet)}</td>` +
          `<td style="text-align:left;font-size:11.5px;color:#475569">${esc(item.ghi_chu)}</td>` +
          `<td style="white-space:nowrap;font-size:11.5px;color:#64748b">${esc(item.updated_at)}</td>` +
          `</tr>`
        );
      });
      htmlRows.push(
        `<tr class="box-sum-hist-sub-row">` +
        `<td style="text-align:left;color:${accent}">Tổng ${esc(tg.term)}</td>` +
        `<td>${tg.items.length} hộp</td>` +
        `<td>${esc(_fmtBoxNum(tg.so_hs))}</td>` +
        `<td class="pages-cell" style="color:${accent}">${esc(_fmtBoxNum(tg.tong_trang))}</td>` +
        `<td>${esc(_fmtBoxNum(tg.tong_tl))}</td>` +
        `<td colspan="3" style="text-align:left;font-size:11.5px;color:#475569">Tách biệt hoàn toàn trong khối riêng trên Sheet</td>` +
        `</tr>`
      );
    });

    if (kpiEl) {
      kpiEl.innerHTML =
        `<span class="box-sum-hist-chip"><b>${termGroups.length}</b> nhiệm kỳ</span>` +
        `<span class="box-sum-hist-chip"><b>${esc(_fmtBoxNum(allBoxes))}</b> hộp</span>` +
        `<span class="box-sum-hist-chip"><b>${esc(_fmtBoxNum(allHs))}</b> HS</span>` +
        `<span class="box-sum-hist-chip primary"><b>${esc(_fmtBoxNum(allPages))}</b> trang</span>` +
        `<span class="box-sum-hist-chip"><b>${esc(_fmtBoxNum(allTl))}</b> TL</span>`;
    }
    tbody.innerHTML = htmlRows.join('');
    if (tfoot) {
      tfoot.innerHTML =
        `<tr class="box-sum-hist-grand-row">` +
        `<td style="text-align:left">★ TỔNG CỘNG MỌI THỨ (${termGroups.length} NK)</td>` +
        `<td>${esc(_fmtBoxNum(allBoxes))} hộp</td>` +
        `<td>${esc(_fmtBoxNum(allHs))}</td>` +
        `<td class="grand-pages">${esc(_fmtBoxNum(allPages))}</td>` +
        `<td>${esc(_fmtBoxNum(allTl))}</td>` +
        `<td colspan="3" style="text-align:left;color:#cbd5e1;font-weight:500">${esc(termGroups.map(g => g.term).join('  +  '))}</td>` +
        `</tr>`;
    }
  } catch (err) {
    toast(`Lỗi tải lịch sử TONG_KET_HOP: ${err.message || err}`);
  }
}

document.getElementById('btnLoadBoxSummaryHistory')?.addEventListener('click', loadBoxSummaryHistory);

document.getElementById('boxSumHistoryBody')?.addEventListener('click', async (e) => {
  const btn = e.target.closest('.box-sum-hist-del');
  if (!btn) return;
  const term = btn.dataset.delTerm || '';
  if (!term) return;
  if (!confirm(`Xóa toàn bộ dữ liệu của "${term}" trên tab TONG_KET_HOP?\n\nCác nhiệm kỳ khác sẽ được giữ nguyên 100%.`)) return;
  btn.disabled = true;
  try {
    const res = await gsCallApi({ action: 'delete_box_summary_term', term });
    toast(`Đã xóa "${term}" (${res.deleted_count ?? 0} hộp) — các nhiệm kỳ khác vẫn giữ nguyên.`);
    await loadBoxSummaryHistory();
  } catch (err) {
    toast(`Lỗi xóa nhiệm kỳ: ${err.message || err}`);
    btn.disabled = false;
  }
});

// Also intercept Ctrl+P so printing directly via keyboard uses the same clean stage (no URL / no tab title)!
document.addEventListener('keydown', (e) => {
  if (e.ctrlKey && e.key.toLowerCase() === 'p') {
    e.preventDefault();
    triggerBrowserPrint();
  }
});

// ---- Import File: Word (.docx) & Excel (.xlsx) ----
let _pendingXlsxState = null;

async function fetchParsedImportFile(b64, filename, mold, sheetIdx = 0) {
  const res = await fetch('/api/import_file', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ file_base64: b64, filename, mold, sheet_index: sheetIdx }),
  });
  return res.json();
}

function applyImportedXlsx(result, mode = 'replace') {
  const incoming = result.payload || {};
  const rows = incoming.rows || [];
  const isWord = result.file_type === 'docx';
  if (!rows.length) return toast(isWord ? 'Bảng này không có dòng dữ liệu nào!' : 'Sheet này không có dòng dữ liệu nào!');
  recordSnapshot(true);
  if (mode === 'append') {
    const cur = collectPayload(currentMold);
    const dataKeys = (cur.columns || []).filter(c => !c.is_stt).map(c => c.key);
    const nonEmptyCur = (cur.rows || []).filter(r => r.is_group || !isRowBlank(r, dataKeys));
    cur.rows = [...nonEmptyCur, ...rows];
    applyPayload(currentMold, cur);
  } else {
    const cur = collectPayload(currentMold);
    const merged = { ...cur, rows };
    if (incoming.titles && incoming.titles.length) merged.titles = incoming.titles;
    applyPayload(currentMold, merged);
  }
  saveLocal(true);
  recordSnapshot(true);
  closeModal('modalImportXlsx');
  const srcLbl = isWord ? 'Word' : 'Excel';
  toast(`Đã nhập ${rows.length} dòng từ ${srcLbl} (${result.sheet_name})! (Ctrl+Z để hoàn tác)`);
}

document.getElementById('btnImportExcel').onclick = () => {
  if (!['mlvb', 'mlhs', 'hop', 'bangke'].includes(currentMold)) {
    return toast('Nhập File (Word/Excel) hỗ trợ cho Mục lục VB, Mục lục HS, Hộp số và Bảng kê ĐVBQ!');
  }
  document.getElementById('inpImportExcelFile').click();
};

document.getElementById('inpImportExcelFile').onchange = async (e) => {
  const file = e.target.files?.[0];
  e.target.value = '';
  if (!file) return;
  const lowName = file.name.toLowerCase();
  if (lowName.endsWith('.doc') || lowName.endsWith('.xls')) {
    return toast('Định dạng .doc / .xls cũ chưa hỗ trợ. Hãy lưu lại dưới dạng .docx hoặc .xlsx rồi nhập!');
  }
  if (!lowName.endsWith('.xlsx') && !lowName.endsWith('.docx')) {
    return toast('Vui lòng chọn file Word (.docx) hoặc Excel (.xlsx)!');
  }
  const isWord = lowName.endsWith('.docx');
  toast(isWord ? 'Đang đọc file Word (.docx)...' : 'Đang đọc file Excel (.xlsx)...');
  try {
    const dataUrl = await readFileAsDataURL(file);
    const res = await fetchParsedImportFile(dataUrl, file.name, currentMold, 0);
    if (!res.ok) return toast('Lỗi: ' + (res.error || 'Không đọc được file'));
    _pendingXlsxState = { fileName: file.name, b64: dataUrl, result: res };

    const isDocx = res.file_type === 'docx';
    const titleEl = document.getElementById('lblImportModalTitle');
    if (titleEl) titleEl.textContent = isDocx ? 'Nhập từ file Word (.docx)' : 'Nhập từ file Excel (.xlsx)';
    const lblSel = document.getElementById('lblXlsxSheetSelect');
    if (lblSel) lblSel.textContent = isDocx ? 'Chọn Bảng trong file Word cần nhập' : 'Chọn trang tính (Sheet) cần nhập';

    const sel = document.getElementById('selXlsxSheet');
    sel.innerHTML = (res.sheets || []).map((name, idx) =>
      `<option value="${idx}" ${idx === res.sheet_index ? 'selected' : ''}>${esc(name)}</option>`
    ).join('');
    document.getElementById('xlsxSheetWrap').style.display = (res.sheets && res.sheets.length > 1) ? 'block' : 'none';
    document.getElementById('xlsxImportMeta').textContent = isDocx
      ? `File Word: ${file.name} · ${res.sheet_name} · Tìm thấy ${res.row_count} dòng dữ liệu`
      : `File Excel: ${file.name} · Sheet "${res.sheet_name}" · Tìm thấy ${res.row_count} dòng dữ liệu`;
    openModal('modalImportXlsx');
  } catch (err) {
    toast('Lỗi đọc file: ' + err.message);
  }
};

document.getElementById('selXlsxSheet').onchange = async (e) => {
  if (!_pendingXlsxState) return;
  const idx = parseInt(e.target.value, 10) || 0;
  document.getElementById('xlsxImportMeta').textContent = 'Đang đọc dữ liệu...';
  const res = await fetchParsedImportFile(_pendingXlsxState.b64, _pendingXlsxState.fileName, currentMold, idx);
  if (!res.ok) {
    document.getElementById('xlsxImportMeta').textContent = 'Lỗi: ' + (res.error || 'Không có dữ liệu');
    _pendingXlsxState.result = null;
    return;
  }
  _pendingXlsxState.result = res;
  const isDocx = res.file_type === 'docx';
  document.getElementById('xlsxImportMeta').textContent = isDocx
    ? `File Word: ${_pendingXlsxState.fileName} · ${res.sheet_name} · Tìm thấy ${res.row_count} dòng dữ liệu`
    : `File Excel: ${_pendingXlsxState.fileName} · Sheet "${res.sheet_name}" · Tìm thấy ${res.row_count} dòng dữ liệu`;
};

document.getElementById('btnConfirmImportXlsx').onclick = () => {
  if (!_pendingXlsxState || !_pendingXlsxState.result) return toast('Không có dữ liệu hợp lệ để nhập!');
  const mode = document.querySelector('input[name="xlsxImportMode"]:checked')?.value || 'replace';
  applyImportedXlsx(_pendingXlsxState.result, mode);
};

// ---- Unified Export Menu (PDF / Word / Excel) ----
let _exportBusy = false;

function closeExportDropdown() {
  document.getElementById('exportDropdown')?.classList.add('hidden');
  document.getElementById('btnExportMenu')?.setAttribute('aria-expanded', 'false');
}

function updateExportDropdownUI() {
  const moldLbl = document.getElementById('exportDdMoldName');
  if (moldLbl) moldLbl.textContent = MOLD_LABELS[currentMold] || currentMold;
  const btnXls = document.getElementById('btnExportExcel');
  const xlsHint = document.getElementById('exportExcelHint');
  if (btnXls) {
    const unsupported = currentMold === 'biahoso';
    btnXls.disabled = unsupported;
    if (xlsHint) {
      xlsHint.textContent = unsupported
        ? 'Bìa Hồ Sơ 4 mặt chỉ hỗ trợ PDF & Word'
        : 'Bảng tính có đóng băng tiêu đề & căn cột sẵn';
    }
  }
}

document.getElementById('btnExportMenu')?.addEventListener('click', (e) => {
  e.stopPropagation();
  const dd = document.getElementById('exportDropdown');
  if (!dd) return;
  const opening = dd.classList.contains('hidden');
  if (opening) updateExportDropdownUI();
  dd.classList.toggle('hidden', !opening);
  document.getElementById('btnExportMenu')?.setAttribute('aria-expanded', opening ? 'true' : 'false');
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#exportMenuWrap')) closeExportDropdown();
});
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') closeExportDropdown();
});

function setExportBusy(busy, label = 'Xuất File') {
  _exportBusy = busy;
  const btn = document.getElementById('btnExportMenu');
  const lbl = document.getElementById('lblExportMenu');
  if (btn) btn.disabled = busy;
  if (lbl) lbl.textContent = busy ? label : 'Xuất File';
}

function resolveExportFilename(payload) {
  const base = (currentDraftName || '').trim()
    || (gsState?.connected && gsState?.activeSheet ? gsState.activeSheet : '')
    || (payload && payload.filename)
    || currentMold;
  return String(base).replace(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 90) || currentMold;
}

// ---- Export PDF (.pdf via high-fidelity A4 Print Engine) ----
document.getElementById('btnExportPdf')?.addEventListener('click', () => {
  closeExportDropdown();
  const payload = collectPayload(currentMold);
  const pdfName = resolveExportFilename(payload);
  const prevTitle = document.title;
  document.title = pdfName;
  const restoreTitle = () => {
    document.title = prevTitle;
    window.removeEventListener('afterprint', restoreTitle);
  };
  window.addEventListener('afterprint', restoreTitle);
  setTimeout(restoreTitle, 15000);
  toast(`Đang mở hộp thoại lưu PDF ("${pdfName}.pdf") — chọn "Lưu dưới dạng PDF"!`);
  triggerBrowserPrint();
});

// ---- Export Excel (.xlsx) ----
document.getElementById('btnExportExcel').onclick = async () => {
  closeExportDropdown();
  if (_exportBusy) return;
  if (currentMold === 'biahoso') {
    return toast('Bìa Hồ Sơ 4 mặt chỉ hỗ trợ Xuất Word (.docx) và Xuất PDF!');
  }
  const payload = collectPayload(currentMold);
  payload.filename = resolveExportFilename(payload);
  setExportBusy(true, 'Đang xuất Excel...');
  try {
    const res = await fetch(`/api/render_xlsx/${currentMold}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (!res.ok) throw new Error(await res.text());
    const blob = await res.blob();
    const disp = res.headers.get('Content-Disposition') || '';
    const m = disp.match(/filename\*=UTF-8''(.+)/);
    const fname = m ? decodeURIComponent(m[1]) : `${payload.filename}.xlsx`;
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fname;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    toast(`Đã xuất file Excel: ${fname}`);
  } catch (err) {
    toast('Lỗi xuất Excel: ' + err.message);
  } finally {
    setExportBusy(false);
  }
};

// ---- Export Word (.docx) ----
document.getElementById('btnExportWord').onclick = async () => {
  closeExportDropdown();
  if (_exportBusy) return;
  const payload = collectPayload(currentMold);
  payload.filename = resolveExportFilename(payload);
  payload.orientation = getMoldOrientation(currentMold);
  payload.margins_cm = getPageMarginsCm();
  payload.page_numbers = getMoldPageNumbers(currentMold);
  if (['bia', 'dangay', 'nhanhop', 'nhanhop2'].includes(currentMold)) {
    payload.compound_type = getMoldCompoundType(currentMold);
  }
  const usedEmbFonts = collectUsedEmbeddedFonts(payload, currentMold);
  if (usedEmbFonts.length) {
    payload._embedded_fonts = usedEmbFonts;
  }
  setExportBusy(true, usedEmbFonts.length ? `Đang nhúng ${usedEmbFonts.length} phông...` : 'Đang xuất Word...');
  try {
    const res = await fetch(`/api/render/${currentMold}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(applyAutoJustifyToExportPayload(payload)),
    });
    if (!res.ok) throw new Error(await res.text());
    const blob = await res.blob();
    const disp = res.headers.get('Content-Disposition') || '';
    const m = disp.match(/filename\*=UTF-8''(.+)/);
    const fname = m ? decodeURIComponent(m[1]) : `${payload.filename}.docx`;
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fname;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    toast(
      usedEmbFonts.length
        ? `Đã xuất Word: ${fname} (nhúng ${usedEmbFonts.length} phông đang dùng)`
        : `Đã xuất file Word: ${fname}`
    );
  } catch (err) {
    toast('Lỗi xuất Word: ' + err.message);
  } finally {
    setExportBusy(false);
  }
};

// ---- Save / Open Drafts (Modern Manager + Ctrl+S + Strict No-Duplicate Name) ----
let cachedDrafts = [];
let draftFilterMold = 'all';
let currentDraftName = '';
const draftByMold = {}; // mold -> { id, name } so switching tabs NEVER overwrites another mold's draft!

function setActiveMoldDraft(mold, id, name) {
  if (id) draftByMold[mold] = { id, name: name || '' };
  else delete draftByMold[mold];
  if (mold === currentMold) {
    currentDraftId = id || null;
    currentDraftName = name || '';
  }
}

function normDraftName(s) {
  return String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function findDraftByName(name, excludeId = null) {
  const target = normDraftName(name);
  if (!target) return null;
  return cachedDrafts.find(d =>
    normDraftName(d.name) === target &&
    (excludeId === null || String(d.id) !== String(excludeId))
  ) || null;
}

const MOLD_LABELS = {
  mlvb: 'Mục lục VB',
  mlhs: 'Mục lục HS',
  hop: 'Hộp số',
  bangke: 'Bảng kê ĐVBQ',
  bia: 'Bìa Mục lục',
  biahoso: 'Bìa Hồ Sơ (4 mặt)',
  dangay: 'Dán gáy',
  nhanhop: 'Nhãn hộp',
  nhanhop2: 'Nhãn cặp hộp',
};

function fmtTime(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]} · ${m[4]}:${m[5]}` : iso;
}

let isCloudMode = false;
fetch('/api/env').then(r => r.json()).then(d => {
  isCloudMode = Boolean(d.cloud);
  refreshDraftCount();
}).catch(() => {});

function getLocalDrafts() {
  try { return JSON.parse(localStorage.getItem('chinhly_cloud_drafts') || '[]'); } catch (_) { return []; }
}
function setLocalDrafts(arr) {
  try {
    localStorage.setItem('chinhly_cloud_drafts', JSON.stringify(arr));
    return true;
  } catch (err) {
    toast('Bộ nhớ trình duyệt đã đầy! Hãy xóa bớt bản lưu cũ trước khi lưu mới.');
    return false;
  }
}

async function refreshDraftCount() {
  try {
    if (isCloudMode) {
      cachedDrafts = getLocalDrafts();
    } else {
      const res = await fetch('/api/drafts');
      cachedDrafts = await res.json();
    }
    const badge = document.getElementById('draftCountBadge');
    if (badge) {
      badge.textContent = cachedDrafts.length;
      badge.classList.toggle('hidden', cachedDrafts.length === 0);
    }
  } catch (_) {}
}

function updateSaveDialogState() {
  const name = (document.getElementById('inpSaveName')?.value || '').trim();
  const warnEl = document.getElementById('saveNameWarn');
  const btnSaveNew = document.getElementById('btnSaveAsNew');
  const btnConfirm = document.getElementById('btnConfirmSave');
  const lblConfirm = document.getElementById('lblConfirmSave');
  if (!warnEl || !btnSaveNew || !btnConfirm || !lblConfirm) return;

  const exactDup = findDraftByName(name, null);
  const otherDup = findDraftByName(name, currentDraftId);

  warnEl.classList.add('hidden');
  warnEl.textContent = '';
  btnConfirm.disabled = false;
  btnSaveNew.disabled = false;

  if (currentDraftId) {
    btnSaveNew.classList.remove('hidden');
    if (otherDup) {
      // Typed name collides with a DIFFERENT saved draft!
      const dupMoldLbl = MOLD_LABELS[otherDup.mold] || otherDup.mold;
      if (otherDup.mold === currentMold) {
        warnEl.innerHTML = `⚠️ Tên <b>"${esc(otherDup.name)}"</b> đã tồn tại (${esc(dupMoldLbl)}). Đổi tên khác để <b>Lưu mới</b>, hoặc bấm <b>Lưu đè lên "${esc(otherDup.name)}"</b>.`;
        lblConfirm.textContent = 'Lưu đè bản trùng tên';
        btnSaveNew.disabled = true;
      } else {
        warnEl.innerHTML = `⛔ Tên <b>"${esc(otherDup.name)}"</b> đã dùng cho khuôn <b>${esc(dupMoldLbl)}</b>! Vui lòng đặt tên khác để tránh ghi đè nhầm khuôn.`;
        lblConfirm.textContent = 'Đổi tên khác';
        btnConfirm.disabled = true;
        btnSaveNew.disabled = true;
      }
      warnEl.classList.remove('hidden');
    } else if (exactDup && String(exactDup.id) === String(currentDraftId)) {
      lblConfirm.textContent = 'Lưu đè bản cũ';
      btnSaveNew.disabled = true; // Must change name before clicking "Lưu bản mới"
    } else {
      lblConfirm.textContent = 'Lưu đè & đổi tên';
      btnSaveNew.disabled = false;
    }
  } else {
    btnSaveNew.classList.add('hidden');
    if (exactDup) {
      const dupMoldLbl = MOLD_LABELS[exactDup.mold] || exactDup.mold;
      if (exactDup.mold === currentMold) {
        warnEl.innerHTML = `⚠️ Bản lưu tên <b>"${esc(exactDup.name)}"</b> đã tồn tại. Đổi tên khác để <b>Lưu mới</b>, hoặc bấm <b>Lưu đè bản cũ</b> để cập nhật.`;
        lblConfirm.textContent = 'Lưu đè bản cũ';
      } else {
        warnEl.innerHTML = `⛔ Tên <b>"${esc(exactDup.name)}"</b> đã dùng cho khuôn <b>${esc(dupMoldLbl)}</b>! Vui lòng đặt tên khác.`;
        lblConfirm.textContent = 'Đổi tên khác';
        btnConfirm.disabled = true;
      }
      warnEl.classList.remove('hidden');
    } else {
      lblConfirm.textContent = 'Lưu mới';
    }
  }
}

async function openSaveDialog() {
  await refreshDraftCount();
  const payload = collectPayload(currentMold);
  const suggested = currentDraftName || payload.filename || MOLD_LABELS[currentMold] || currentMold;
  const inp = document.getElementById('inpSaveName');
  inp.value = suggested;

  const rowCnt = payload.rows ? payload.rows.length : (payload.labels ? payload.labels.length : 0);
  const extra = rowCnt ? ` · ${rowCnt} dòng` : '';
  document.getElementById('saveMetaRow').innerHTML = `
    <span class="mold-tag tag-${currentMold}">${MOLD_LABELS[currentMold] || currentMold}</span>
    <span>${currentDraftId ? 'Đang mở bản: ' + esc(currentDraftName) : 'Tạo bản lưu mới'}${extra}</span>
  `;
  updateSaveDialogState();
  openModal('modalSave');
  inp.focus();
  inp.select();
}

async function executeSave(asNew = false) {
  const name = document.getElementById('inpSaveName').value.trim();
  if (!name) return toast('Vui lòng nhập tên bản lưu!');
  await refreshDraftCount();

  let targetId = asNew ? null : currentDraftId;
  if (asNew) {
    // STRICT NO-DUPLICATE GUARD for Lưu mới
    const dup = findDraftByName(name, null);
    if (dup) {
      updateSaveDialogState();
      document.getElementById('inpSaveName').focus();
      return toast(`Tên "${name}" đã tồn tại! Hãy đặt tên khác để Lưu mới.`);
    }
  } else {
    const exactDup = findDraftByName(name, null);
    if (exactDup) {
      if (exactDup.mold !== currentMold) {
        updateSaveDialogState();
        return toast(`Tên "${name}" đã thuộc khuôn "${MOLD_LABELS[exactDup.mold] || exactDup.mold}"! Hãy đặt tên khác.`);
      }
      // Overwrite the matched same-mold draft cleanly (never create a duplicate!)
      targetId = exactDup.id;
    }
  }

  const payload = collectPayload(currentMold);
  const isOverwrite = Boolean(targetId);

  if (isCloudMode) {
    const list = getLocalDrafts();
    const now = new Date().toISOString().slice(0, 16).replace('T', ' ');
    let savedId = targetId;
    if (targetId) {
      const idx = list.findIndex(x => String(x.id) === String(targetId));
      const updated = { ...(idx >= 0 ? list[idx] : {}), id: targetId, mold: currentMold, name, payload, updated_at: now };
      if (idx >= 0) list.splice(idx, 1);
      list.unshift(updated); // Move updated draft to top
    } else {
      savedId = Date.now();
      list.unshift({ id: savedId, mold: currentMold, name, payload, updated_at: now });
    }
    if (!setLocalDrafts(list)) return;
    setActiveMoldDraft(currentMold, savedId, name);
    closeModal('modalSave');
    await refreshDraftCount();
    toast(isOverwrite ? `Đã lưu đè bản: ${name}` : `Đã lưu bản mới: ${name}`);
    return;
  }

  try {
    const res = await fetch('/api/drafts', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ id: targetId, mold: currentMold, name, payload }),
    });
    const d = await res.json();
    if (!res.ok) return toast(d.error || 'Lỗi lưu bản nháp!');
    setActiveMoldDraft(currentMold, d.id, name);
    closeModal('modalSave');
    await refreshDraftCount();
    toast(isOverwrite ? `Đã lưu đè bản: ${name}` : `Đã lưu bản mới: ${name}`);
  } catch (err) {
    toast('Lỗi lưu bản nháp: ' + err.message);
  }
}

document.getElementById('btnSaveDraft').onclick = openSaveDialog;
document.getElementById('btnConfirmSave').onclick = () => executeSave(false);
document.getElementById('btnSaveAsNew').onclick = () => executeSave(true);
document.getElementById('inpSaveName').oninput = updateSaveDialogState;
document.getElementById('inpSaveName').onkeydown = (e) => {
  if (e.key === 'Enter') { e.preventDefault(); executeSave(false); }
};

// Ctrl+S opens Save dialog cleanly
document.addEventListener('keydown', (e) => {
  if (e.ctrlKey && e.key.toLowerCase() === 's') {
    e.preventDefault();
    openSaveDialog();
  }
});

function renderDraftList() {
  const q = (document.getElementById('draftSearch').value || '').toLowerCase().trim();
  const list = cachedDrafts.filter(d =>
    (draftFilterMold === 'all' || d.mold === draftFilterMold) &&
    (!q || (d.name || '').toLowerCase().includes(q))
  );
  const box = document.getElementById('draftList');
  if (!list.length) {
    box.innerHTML = `<div class="draft-empty">Không có bản lưu nào${q ? ' khớp với "' + esc(q) + '"' : ''}. Bấm <b>Lưu (Ctrl+S)</b> để lưu bản đang làm.</div>`;
    return;
  }
  box.innerHTML = list.map(d => {
    const isCur = d.id === currentDraftId;
    return `
      <div class="draft-item ${isCur ? 'is-current' : ''}">
        <div class="draft-info">
          <div class="draft-name-row">
            <span class="mold-tag tag-${esc(d.mold)}">${MOLD_LABELS[d.mold] || d.mold}</span>
            <span class="draft-name">${esc(d.name)}</span>
            ${isCur ? '<span class="mold-tag tag-open">Đang mở</span>' : ''}
          </div>
          <div class="draft-time">Cập nhật: ${esc(fmtTime(d.updated_at))}</div>
        </div>
        <div style="display:flex;gap:6px;flex-shrink:0">
          <button class="btn btn-sm btn-primary open-d" data-id="${d.id}">Mở</button>
          <button class="btn btn-sm btn-outline ren-d" data-id="${d.id}" title="Đổi tên bản lưu">
            <svg class="ic-sm" viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>
          </button>
          <button class="btn btn-sm btn-outline del-d" data-id="${d.id}" title="Xóa bản lưu">
            <svg class="ic-sm" viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>
          </button>
        </div>
      </div>
    `;
  }).join('');

  box.querySelectorAll('.ren-d').forEach(b => {
    b.onclick = () => {
      const item = b.closest('.draft-item');
      const nameEl = item?.querySelector('.draft-name');
      if (!nameEl || item.querySelector('.draft-rename-inp')) return;
      const oldName = nameEl.textContent;
      const inp = document.createElement('input');
      inp.type = 'text';
      inp.className = 'draft-rename-inp';
      inp.value = oldName;
      nameEl.replaceWith(inp);
      inp.focus();
      inp.select();

      let done = false;
      const commitRename = async (save) => {
        if (done) return;
        done = true;
        const newName = inp.value.trim();
        if (!save || !newName || newName === oldName) {
          renderDraftList();
          return;
        }
        // Prevent renaming to an already-existing draft name!
        const dup = findDraftByName(newName, b.dataset.id);
        if (dup) {
          toast(`Tên "${newName}" đã tồn tại! Vui lòng chọn tên khác.`);
          renderDraftList();
          return;
        }
        try {
          if (isCloudMode) {
            const now = new Date().toISOString().slice(0, 16).replace('T', ' ');
            const arr = getLocalDrafts().map(x =>
              String(x.id) === String(b.dataset.id) ? { ...x, name: newName, updated_at: now } : x
            );
            setLocalDrafts(arr);
          } else {
            const res = await fetch(`/api/drafts/${b.dataset.id}/rename`, {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ name: newName }),
            });
            const rj = await res.json().catch(() => ({}));
            if (!res.ok) throw new Error(rj.error || 'Không đổi tên được');
          }
          Object.keys(draftByMold).forEach(m => {
            if (String(draftByMold[m]?.id) === String(b.dataset.id)) draftByMold[m].name = newName;
          });
          if (String(b.dataset.id) === String(currentDraftId)) {
            currentDraftName = newName;
          }
          await refreshDraftCount();
          renderDraftList();
          toast(`Đã đổi tên thành: ${newName}`);
        } catch (err) {
          toast('Lỗi đổi tên: ' + err.message);
          renderDraftList();
        }
      };

      inp.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); commitRename(true); }
        else if (e.key === 'Escape') { e.preventDefault(); commitRename(false); }
      });
      inp.addEventListener('blur', () => commitRename(true));
    };
  });

  box.querySelectorAll('.open-d').forEach(b => {
    b.onclick = async () => {
      let d;
      if (isCloudMode) {
        d = getLocalDrafts().find(x => String(x.id) === String(b.dataset.id));
        if (!d) return;
      } else {
        const r = await fetch(`/api/drafts/${b.dataset.id}`);
        d = await r.json();
      }
      setActiveMoldDraft(d.mold, d.id, d.name);
      switchMold(d.mold);
      applyPayload(d.mold, d.payload);
      closeModal('modalDrafts');
      toast(`Đã mở: ${d.name}`);
    };
  });
  box.querySelectorAll('.del-d').forEach(b => {
    b.onclick = async () => {
      if (!confirm('Xóa bản lưu này?')) return;
      if (isCloudMode) {
        setLocalDrafts(getLocalDrafts().filter(x => String(x.id) !== String(b.dataset.id)));
      } else {
        await fetch(`/api/drafts/${b.dataset.id}`, { method: 'DELETE' });
      }
      if (String(b.dataset.id) === String(currentDraftId)) {
        currentDraftId = null;
        currentDraftName = '';
      }
      await refreshDraftCount();
      renderDraftList();
      toast('Đã xóa bản lưu');
    };
  });
}

document.getElementById('btnOpenDrafts').onclick = async () => {
  await refreshDraftCount();
  document.getElementById('draftSearch').value = '';
  renderDraftList();
  openModal('modalDrafts');
  document.getElementById('draftSearch').focus();
};

document.getElementById('draftSearch').oninput = renderDraftList;
document.querySelectorAll('#draftFilterPills .fpill').forEach(btn => {
  btn.onclick = () => {
    draftFilterMold = btn.dataset.f;
    document.querySelectorAll('#draftFilterPills .fpill').forEach(b => b.classList.toggle('active', b === btn));
    renderDraftList();
  };
});

refreshDraftCount();

// ---- Title inputs autosave + Word-like auto-wrap & Up/Down/Enter navigation ----
document.querySelectorAll('.title-input, .bia-input, .bia-inline').forEach(el => {
  if (el.tagName === 'TEXTAREA') autoResize(el);
  el.addEventListener('input', () => {
    if (el.tagName === 'TEXTAREA') autoResize(el);
    saveLocal();
  });
  el.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' && e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
    if (e.key === 'Enter' && e.shiftKey) return; // Shift+Enter = line break inside header
    const container = el.closest('.paper-titles, .bia-frame');
    if (!container) return;
    const fields = [...container.querySelectorAll('textarea, input')];
    const idx = fields.indexOf(el);
    if (e.key === 'ArrowUp' && idx > 0) {
      e.preventDefault();
      fields[idx - 1].focus();
    } else if (e.key === 'ArrowDown' || e.key === 'Enter') {
      e.preventDefault();
      if (idx + 1 < fields.length) {
        fields[idx + 1].focus();
      } else {
        // Jump straight into first cell of table!
        const paper = el.closest('.paper');
        paper?.querySelector('tbody .cell-area')?.focus();
      }
    }
  });
});

// ---- Word-Style Find & Replace Engine (Ctrl+F / Ctrl+H) ----
const findState = { matches: [], activeIdx: -1 };

function foldTextWithMap(str, foldAccent) {
  const src = String(str ?? '');
  if (!foldAccent) {
    const map = new Array(src.length + 1);
    for (let i = 0; i <= src.length; i++) map[i] = i;
    return { text: src, map };
  }
  let out = '';
  const map = [0];
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch === 'đ') {
      out += 'd';
      map.push(i + 1);
      continue;
    }
    if (ch === 'Đ') {
      out += 'D';
      map.push(i + 1);
      continue;
    }
    const stripped = ch.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (!stripped) {
      // Combining mark attached to previous base char: advance previous end index
      map[map.length - 1] = i + 1;
      continue;
    }
    for (let k = 0; k < stripped.length; k++) {
      out += stripped[k];
      map.push(i + 1);
    }
  }
  return { text: out, map };
}

function buildFindRegex(query, foldAccent = false) {
  if (!query) return null;
  let cleanQ = stripBreakProtectChars(query);
  if (foldAccent) {
    cleanQ = cleanQ.replace(/đ/g, 'd').replace(/Đ/g, 'D').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }
  if (!cleanQ) return null;
  const escaped = cleanQ
    .replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    .replace(/ /g, '[ \\u00A0]')
    .replace(/-/g, '[-\\u2011]')
    .replace(/\//g, '/\\u2060?');
  const wholeWord = Boolean(document.getElementById('chkFindWord')?.checked);
  const caseSens = Boolean(document.getElementById('chkFindCase')?.checked);
  const pat = wholeWord ? `(?<![\\p{L}\\p{N}_])${escaped}(?![\\p{L}\\p{N}_])` : escaped;
  const flags = (caseSens ? 'gu' : 'giu');
  try {
    return new RegExp(pat, flags);
  } catch (_) {
    return new RegExp(escaped, caseSens ? 'g' : 'gi');
  }
}

function isFieldVisibleInSheet(el) {
  if (!el || el.disabled || el.readOnly) return false;
  const tr = el.closest('tr');
  if (tr && (tr.classList.contains('hidden') || tr.style.display === 'none')) return false;
  return el.offsetParent !== null;
}

function clearFindHighlights() {
  document.querySelectorAll('.find-match, .find-match-active').forEach(el => {
    el.classList.remove('find-match', 'find-match-active');
  });
}

function updateFindCountUI(hasQuery) {
  const cntEl = document.getElementById('findCount');
  const metaEl = document.getElementById('findMetaHint');
  const clearBtn = document.getElementById('btnClearFindQuery');
  if (clearBtn) clearBtn.classList.toggle('hidden', !hasQuery);
  if (!cntEl) return;
  const total = findState.matches.length;
  cntEl.classList.remove('is-found', 'is-empty');
  if (!hasQuery) {
    cntEl.textContent = '0/0';
    if (metaEl) metaEl.textContent = '';
    return;
  }
  if (!total) {
    cntEl.textContent = '0/0';
    cntEl.classList.add('is-empty');
    if (metaEl) metaEl.textContent = 'Không tìm thấy';
    return;
  }
  cntEl.classList.add('is-found');
  cntEl.textContent = `${findState.activeIdx + 1}/${total}`;
  if (metaEl) {
    const uniqCells = new Set(findState.matches.map(m => m.el)).size;
    metaEl.textContent = `${uniqCells} ô`;
  }
}

function runFind(keepIdx = false) {
  clearFindHighlights();
  const q = document.getElementById('findInput')?.value || '';
  const foldAccent = Boolean(document.getElementById('chkFindNoAccent')?.checked);
  const rx = buildFindRegex(q, foldAccent);
  const sheet = document.getElementById(`sheet-${currentMold}`);
  findState.matches = [];
  if (!rx || !sheet) {
    findState.activeIdx = -1;
    updateFindCountUI(Boolean(q));
    return;
  }

  const fields = [...sheet.querySelectorAll('textarea, input[type="text"], input:not([type])')];
  fields.forEach(el => {
    if (!isFieldVisibleInSheet(el)) return;
    const rawVal = el.value || '';
    if (!rawVal) return;
    const folded = foldTextWithMap(rawVal, foldAccent);
    rx.lastIndex = 0;
    let m;
    while ((m = rx.exec(folded.text)) !== null) {
      const origStart = folded.map[m.index] ?? m.index;
      const origEnd = folded.map[m.index + m[0].length] ?? (m.index + m[0].length);
      findState.matches.push({ el, start: origStart, end: origEnd });
      el.classList.add('find-match');
      if (m[0].length === 0) rx.lastIndex++;
    }
  });

  if (!findState.matches.length) {
    findState.activeIdx = -1;
    updateFindCountUI(true);
    return;
  }
  if (!keepIdx || findState.activeIdx < 0 || findState.activeIdx >= findState.matches.length) {
    findState.activeIdx = 0;
  }
  focusFindMatch(findState.activeIdx, false);
}

function focusFindMatch(idx, stealFocus = false) {
  if (!findState.matches.length) {
    updateFindCountUI(Boolean(document.getElementById('findInput')?.value));
    return;
  }
  findState.activeIdx = (idx + findState.matches.length) % findState.matches.length;
  document.querySelectorAll('.find-match-active').forEach(el => el.classList.remove('find-match-active'));
  const hit = findState.matches[findState.activeIdx];
  hit.el.classList.add('find-match-active');
  hit.el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  updateFindCountUI(true);
  if (stealFocus) {
    hit.el.focus();
    try { hit.el.setSelectionRange(hit.start, hit.end); } catch (_) {}
  }
}

function openFindBar(showReplace = false) {
  const bar = document.getElementById('findBar');
  if (!bar) return;
  bar.classList.remove('hidden');
  document.getElementById('replaceRow')?.classList.toggle('hidden', !showReplace);
  document.getElementById('btnFind')?.classList.add('strip-active');
  document.getElementById('btnToggleReplace')?.classList.toggle('active', showReplace);
  const inp = document.getElementById('findInput');
  // Pre-fill with currently selected text if any
  const selTxt = stripBreakProtectChars(window.getSelection?.()?.toString?.() || '');
  if (selTxt && selTxt.length < 80 && !selTxt.includes('\n')) inp.value = selTxt;
  inp.focus();
  inp.select();
  runFind(false);
}

function closeFindBar() {
  document.getElementById('findBar')?.classList.add('hidden');
  document.getElementById('btnFind')?.classList.remove('strip-active');
  document.getElementById('btnToggleReplace')?.classList.remove('active');
  clearFindHighlights();
  findState.matches = [];
  findState.activeIdx = -1;
}

function doReplaceOne() {
  if (!findState.matches.length || findState.activeIdx < 0) {
    return toast('Không có kết quả để thay thế');
  }
  recordSnapshot(true);
  const hit = findState.matches[findState.activeIdx];
  const rep = document.getElementById('replaceInput').value;
  const v = hit.el.value;
  const replaced = v.slice(0, hit.start) + rep + v.slice(hit.end);
  hit.el.value = PROTECT_BREAK_KEYS.has(hit.el.dataset?.k) ? protectVietnameseTextBreaks(replaced) : replaced;
  if (hit.el.tagName === 'TEXTAREA') autoResize(hit.el);
  hit.el.dispatchEvent(new Event('input', { bubbles: true }));
  saveLocal(true);
  recordSnapshot(true);
  runFind(true);
}

function doReplaceAll() {
  if (!findState.matches.length) return toast('Không có kết quả để thay thế');
  recordSnapshot(true);
  const rep = document.getElementById('replaceInput').value;
  const total = findState.matches.length;
  // Group exact spans per element and replace back-to-front (safe for $, $&, $1 & Vietnamese accents!)
  const spansByEl = new Map();
  findState.matches.forEach(m => {
    if (!spansByEl.has(m.el)) spansByEl.set(m.el, []);
    spansByEl.get(m.el).push({ start: m.start, end: m.end });
  });
  spansByEl.forEach((spans, el) => {
    spans.sort((a, b) => b.start - a.start);
    let val = el.value;
    let lastStart = Infinity;
    for (const sp of spans) {
      if (sp.end > lastStart) continue; // skip overlapping safety
      val = val.slice(0, sp.start) + rep + val.slice(sp.end);
      lastStart = sp.start;
    }
    el.value = PROTECT_BREAK_KEYS.has(el.dataset?.k) ? protectVietnameseTextBreaks(val) : val;
    if (el.tagName === 'TEXTAREA') autoResize(el);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  saveLocal(true);
  recordSnapshot(true);
  runFind(false);
  toast(`Đã thay thế ${total} vị trí trong ${spansByEl.size} ô (Ctrl+Z để hoàn tác)!`);
}

document.getElementById('btnFind').onclick = () => openFindBar(false);
document.getElementById('btnCloseFind').onclick = closeFindBar;
document.getElementById('btnClearFindQuery')?.addEventListener('click', () => {
  const inp = document.getElementById('findInput');
  if (!inp) return;
  inp.value = '';
  inp.focus();
  runFind(false);
});
document.getElementById('btnToggleReplace').onclick = () => {
  const row = document.getElementById('replaceRow');
  const isNowOpen = row.classList.toggle('hidden') === false;
  document.getElementById('btnToggleReplace')?.classList.toggle('active', isNowOpen);
  if (isNowOpen) document.getElementById('replaceInput').focus();
};
document.getElementById('findInput').oninput = () => runFind(false);
document.getElementById('chkFindNoAccent')?.addEventListener('change', () => runFind(false));
document.getElementById('chkFindCase').onchange = () => runFind(false);
document.getElementById('chkFindWord').onchange = () => runFind(false);
document.getElementById('btnFindNext').onclick = () => focusFindMatch(findState.activeIdx + 1, false);
document.getElementById('btnFindPrev').onclick = () => focusFindMatch(findState.activeIdx - 1, false);

document.getElementById('findInput').onkeydown = (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    if (!findState.matches.length) runFind(false);
    else focusFindMatch(findState.activeIdx + (e.shiftKey ? -1 : 1), false);
  } else if (e.key === 'Escape') {
    closeFindBar();
  }
};
document.getElementById('replaceInput').onkeydown = (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    if (e.ctrlKey) doReplaceAll();
    else doReplaceOne();
  } else if (e.key === 'Escape') {
    closeFindBar();
  }
};

document.getElementById('btnReplaceOne').onclick = doReplaceOne;
document.getElementById('btnReplaceAll').onclick = doReplaceAll;

document.addEventListener('keydown', (e) => {
  if (e.ctrlKey && e.key.toLowerCase() === 'f') {
    const gsModal = document.getElementById('modalGSheets');
    if (gsModal && !gsModal.classList.contains('hidden')) {
      const gsSearch = document.getElementById('inpGsTabSearch');
      if (gsSearch && gsSearch.offsetParent !== null) {
        e.preventDefault();
        gsSearch.focus();
        gsSearch.select();
        return;
      }
    }
    e.preventDefault();
    openFindBar(false);
  } else if (e.ctrlKey && e.key.toLowerCase() === 'h') {
    e.preventDefault();
    openFindBar(true);
  } else if (e.key === 'Escape' && !document.getElementById('findBar').classList.contains('hidden')) {
    closeFindBar();
  }
});

function readFileAsDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// ---- Google Sheets 2-Way Multi-User Sync Engine ----
const GS_STORE_KEY = 'chinhly_gsheets_cfg_v1';
const GS_LINKS_KEY = 'chinhly_gsheets_saved_links_v1';

function gsGetSavedLinks() {
  try {
    const arr = JSON.parse(localStorage.getItem(GS_LINKS_KEY) || '[]');
    return Array.isArray(arr) ? arr : [];
  } catch (_) { return []; }
}

function gsRememberLink(url, name = '') {
  const cleanUrl = String(url || '').trim();
  if (!cleanUrl) return;
  const list = gsGetSavedLinks().filter(x => x.url !== cleanUrl);
  list.unshift({
    url: cleanUrl,
    name: (name || '').trim() || 'Google Sheets',
    savedAt: Date.now(),
  });
  if (list.length > 15) list.length = 15;
  try { localStorage.setItem(GS_LINKS_KEY, JSON.stringify(list)); } catch (_) {}
  gsRenderSavedLinks();
}

function gsRemoveSavedLink(url) {
  const list = gsGetSavedLinks().filter(x => x.url !== url);
  try { localStorage.setItem(GS_LINKS_KEY, JSON.stringify(list)); } catch (_) {}
  gsRenderSavedLinks();
}

function gsRenderSavedLinks() {
  const wrap = document.getElementById('gsSavedLinksWrap');
  const box = document.getElementById('gsSavedLinksList');
  if (!wrap || !box) return;
  const list = gsGetSavedLinks();
  wrap.classList.toggle('hidden', list.length === 0);
  if (!list.length) { box.innerHTML = ''; return; }
  // Count duplicate names so user can distinguish entries sharing the same spreadsheet title
  const nameCounts = {};
  list.forEach(item => {
    const nm = String(item.name || '').trim().toLowerCase();
    nameCounts[nm] = (nameCounts[nm] || 0) + 1;
  });

  box.innerHTML = list.map(item => {
    const isAct = gsState.connected && gsState.url === item.url;
    const isDupName = (nameCounts[String(item.name || '').trim().toLowerCase()] || 0) > 1;
    const mId = String(item.url || '').match(/\/s\/([^/]+)/);
    const shortTag = isDupName && mId ? mId[1].slice(-5) : '';
    return `
      <div class="gs-saved-chip ${isAct ? 'active' : ''}" data-url="${esc(item.url)}" title="${esc(item.name)} — ${esc(item.url)}">
        <span class="gs-saved-dot"></span>
        <span class="gs-saved-pick">${esc(item.name)}</span>
        ${shortTag ? `<span class="gs-saved-tag">${esc(shortTag)}</span>` : ''}
        <button type="button" class="gs-saved-del" data-url="${esc(item.url)}" title="Xóa khỏi danh sách đã nhớ">✕</button>
      </div>
    `;
  }).join('');

  box.querySelectorAll('.gs-saved-chip').forEach(chip => {
    chip.onclick = (e) => {
      if (e.target.closest('.gs-saved-del')) return;
      const u = chip.dataset.url;
      document.getElementById('inpGsUrl').value = u;
      gsState.url = u;
      gsSaveConfig();
      gsConnect(false);
    };
  });
  box.querySelectorAll('.gs-saved-del').forEach(btn => {
    btn.onclick = (e) => {
      e.stopPropagation();
      gsRemoveSavedLink(btn.dataset.url);
    };
  });
}
const gsState = {
  url: '',
  userName: '',
  connected: false,
  spreadsheetName: '',
  spreadsheetUrl: '',
  spreadsheetId: '',
  sheets: [],
  activeSheet: '',
  loadedSheet: '', // Safety guard: NEVER auto-sync to a tab until user explicitly loads or creates it!
  activeMold: '',
  lastVersion: 0,
  lastSyncText: '',
  autoSync: false, // Safer default: manual sync or explicitly toggled on after loading tab
  syncing: false,
  isApplyingRemote: false,
  dirtyIds: new Set(),
  deletedIds: new Set(),
  baseRowMap: new Map(), // Snapshot of last loaded/synced rowId -> JSON for 100% accurate diffing
  crossConflicts: [],
  pushTimer: null,
  pollTimer: null,
};

function gsRowSig(r) {
  const clean = {};
  Object.keys(r || {}).sort().forEach(k => {
    if (k.startsWith('_') && k !== '_row_id') return;
    if (k === 'is_group' && !r[k]) return;
    const raw = stripBreakProtectChars(r[k] ?? '').trim();
    const val = TWO_DIGIT_MLVB_KEYS.has(k) ? padTwoDigit(raw) : raw;
    if (val === '') return; // Ignore empty vs missing keys so false diffs NEVER trigger a DOM reload!
    clean[k] = val;
  });
  return JSON.stringify(clean);
}

function gsSnapshotBase(mold, payload) {
  gsState.baseRowMap.clear();
  const rows = (mold === 'dangay' || mold === 'nhanhop') ? (payload?.labels || []) : (payload?.rows || []);
  rows.forEach(r => {
    if (r && r._row_id) gsState.baseRowMap.set(r._row_id, gsRowSig(r));
  });
}

function gsComputeDiff(mold, payload) {
  const rows = (mold === 'dangay' || mold === 'nhanhop') ? (payload?.labels || []) : (payload?.rows || []);
  const dirty = new Set(gsState.dirtyIds);
  const deleted = new Set(gsState.deletedIds);
  const currentIds = new Set();

  rows.forEach(r => {
    if (!r) return;
    // Skip completely empty rows from dirty tracking
    const hasVal = r.is_group
      ? Boolean(String(r.ten_dvbq || '').trim())
      : Object.entries(r).some(([k, v]) => !k.startsWith('_') && k !== 'is_group' && String(v || '').trim() !== '');
    if (!hasVal) return;
    if (r._row_id) {
      currentIds.add(r._row_id);
      const prev = gsState.baseRowMap.get(r._row_id);
      if (prev === undefined || prev !== gsRowSig(r)) {
        dirty.add(r._row_id);
      }
    }
  });

  gsState.baseRowMap.forEach((_, id) => {
    if (!currentIds.has(id)) deleted.add(id);
  });

  return { dirtyArr: [...dirty], deletedArr: [...deleted] };
}

function gsLoadConfig() {
  try {
    const c = JSON.parse(localStorage.getItem(GS_STORE_KEY) || '{}');
    gsState.url = c.url || '';
    gsState.userName = c.userName || '';
    gsState.activeSheet = c.activeSheet || '';
    gsState.autoSync = false;
  } catch (_) {}
}

function gsSaveConfig() {
  try {
    localStorage.setItem(GS_STORE_KEY, JSON.stringify({
      url: gsState.url,
      userName: gsState.userName,
      activeSheet: gsState.activeSheet,
      autoSync: gsState.autoSync,
    }));
  } catch (_) {}
}

function gsUpdateTopbarUI() {
  const btn = document.getElementById('btnOpenGSheets');
  const lbl = document.getElementById('gsBtnLabel');
  if (!btn || !lbl) return;
  btn.classList.toggle('connected', gsState.connected && !!gsState.activeSheet);
  btn.classList.toggle('syncing', gsState.syncing);
  if (gsState.connected && gsState.activeSheet) {
    const sObj = (gsState.sheets || []).find(s => s.name === gsState.activeSheet);
    const hex = gsNormHex(sObj?.tab_color);
    const tabDot = hex ? `<span class="gs-btn-tab-dot" style="background:${hex}"></span>` : '';
    if (gsState.syncing) {
      lbl.innerHTML = `<span>Đang đồng bộ…</span>`;
    } else {
      lbl.innerHTML = `<span>Sheets</span><span class="gs-btn-sep"></span>${tabDot}<span class="gs-btn-tab">${esc(gsState.activeSheet)}</span>`;
    }
    btn.title = `Google Sheets: ${gsState.spreadsheetName || 'Đã kết nối'}\nTab đang chọn: ${gsState.activeSheet}`;
  } else if (gsState.connected) {
    lbl.innerHTML = `<span>Sheets</span><span class="gs-btn-sep"></span><span class="gs-btn-tab" style="color:#64748b">Chọn Tab</span>`;
    btn.title = `Google Sheets: ${gsState.spreadsheetName || 'Đã kết nối'} — Bấm để chọn Tab`;
  } else {
    lbl.textContent = 'Google Sheets';
    btn.title = 'Kết nối Google Sheets đồng bộ 2 chiều (Đa người nhập)';
  }
}

function gsSetConnDrawer(open) {
  const drawer = document.getElementById('gsConnDrawer');
  const btn = document.getElementById('btnGsToggleConn');
  if (drawer) drawer.classList.toggle('hidden', !open);
  if (btn) {
    btn.classList.toggle('hidden', !gsState.connected);
    btn.textContent = open ? '✕ Ẩn cài đặt' : '⚙ Đổi link';
  }
}

function gsUpdateUserPill() {
  const pill = document.getElementById('gsUserPill');
  if (!pill) return;
  const u = (gsState.userName || '').trim();
  if (u) {
    pill.textContent = '👤 ' + u;
    pill.classList.remove('hidden');
  } else {
    pill.classList.add('hidden');
  }
}

function gsSetStatus(msg, cls = '') {
  const box = document.getElementById('gsConnStatus');
  const badge = document.getElementById('gsHeaderBadge');
  const icon = cls === 'ok' ? '🟢' : (cls === 'err' ? '⚠️' : '⚪');
  if (badge) {
    badge.className = 'gs-head-badge' + (cls ? ' ' + cls : '');
    badge.textContent = cls === 'ok'
      ? `🟢 ${msg}`
      : (cls === 'err' ? '⚠️ Lỗi kết nối' : msg);
  }
  if (!box) return;
  // Hide redundant green status box when already connected & badge shows it cleanly
  box.classList.toggle('hidden', cls === 'ok' && gsState.connected);
  box.className = 'gs-status-box' + (cls ? ' ' + cls : '') + ((cls === 'ok' && gsState.connected) ? ' hidden' : '');
  box.innerHTML = `<span class="gs-st-ic">${icon}</span><span class="gs-st-text">${esc(msg)}</span>` +
    (cls === 'err' ? '<button type="button" class="gs-retry-btn" id="btnGsRetry">Thử lại</button>' : '');
  const retryBtn = document.getElementById('btnGsRetry');
  if (retryBtn) retryBtn.onclick = () => gsConnect(false);
}

function gsSetDetail(msg) {
  const el = document.getElementById('gsSyncDetail');
  if (el) el.textContent = msg || '';
}

let _gsLoadTimerId = null;
let _gsLoadManualMode = false;

function gsSetLoadingProgress(pct, stageText, subText) {
  _gsLoadManualMode = true;
  const bar = document.getElementById('gsProgressBar');
  const pctEl = document.getElementById('gsLoadingPct');
  const stageEl = document.getElementById('gsLoadingStage');
  const subEl = document.getElementById('gsLoadingSub');
  const clamped = Math.max(0, Math.min(100, Math.round(pct || 0)));
  if (bar) bar.style.width = clamped + '%';
  if (pctEl) pctEl.textContent = clamped + '%';
  if (stageEl && stageText !== undefined) stageEl.textContent = stageText;
  if (subEl && subText !== undefined) subEl.textContent = subText;
}

function gsShowLoading(show, title = 'Đang xử lý...', sub = 'Đang giao tiếp với Google Sheets...', opts = {}) {
  const ov = document.getElementById('gsLoadingOverlay');
  if (!ov) return;
  if (_gsLoadTimerId) {
    clearInterval(_gsLoadTimerId);
    _gsLoadTimerId = null;
  }
  _gsLoadManualMode = Boolean(opts.manualProgress);
  const bar = document.getElementById('gsProgressBar');
  const pctEl = document.getElementById('gsLoadingPct');
  const timerEl = document.getElementById('gsLoadingTimer');
  const stageEl = document.getElementById('gsLoadingStage');
  const safetyEl = document.getElementById('gsLoadingSafety');

  if (show) {
    const t = document.getElementById('gsLoadingTitle');
    const s = document.getElementById('gsLoadingSub');
    if (t) t.textContent = title;
    if (s) s.textContent = sub;
    if (safetyEl) safetyEl.classList.toggle('hidden', !opts.safetyNote);

    const stages = Array.isArray(opts.stages) && opts.stages.length
      ? opts.stages
      : ['Đang kết nối máy chủ Google Sheets...', 'Đang xử lý dữ liệu...', 'Đang hoàn tất...'];
    const estSec = Math.max(3, Number(opts.estimatedSec) || 8);
    const startedAt = Date.now();

    const tick = () => {
      const elapsed = (Date.now() - startedAt) / 1000;
      if (timerEl) timerEl.textContent = Math.floor(elapsed) + 's';
      if (!_gsLoadManualMode) {
        const pct = Math.min(94, Math.max(6, Math.round(94 * (1 - Math.exp(-elapsed / estSec)))));
        if (bar) bar.style.width = pct + '%';
        if (pctEl) pctEl.textContent = pct + '%';
        if (stageEl) {
          const idx = Math.min(stages.length - 1, Math.floor((pct / 95) * stages.length));
          stageEl.textContent = stages[idx];
        }
      }
    };
    tick();
    _gsLoadTimerId = setInterval(tick, 250);
    ov.classList.remove('hidden');
  } else {
    _gsLoadManualMode = false;
    if (bar) bar.style.width = '100%';
    if (pctEl) pctEl.textContent = '100%';
    ov.classList.add('hidden');
  }
}

async function gsCallDirectBrowser(body) {
  // Google Apps Script Web Apps (Anyone) support direct browser POST with text/plain (zero CORS preflight & no 25s serverless timeout!)
  const res = await fetch(gsState.url, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain; charset=utf-8' },
    body: JSON.stringify(body),
    redirect: 'follow',
  });
  const text = await res.text();
  let json;
  try { json = JSON.parse(text); } catch (_) {
    throw new Error('Apps Script trả về trang HTML thay vì JSON. Hãy kiểm tra quyền truy cập đã chọn "Bất kỳ ai (Anyone)" chưa!');
  }
  if (!json.ok) throw new Error(json.error || 'Lỗi từ Google Sheets');
  return json;
}

let _gsListSheetsInFlight = null;
let _gsListSheetsInFlightUrl = '';
let _gsRefreshSheetsInFlight = null;
let _gsRefreshSheetsInFlightUrl = '';
let _gsConnectSeq = 0;

async function gsCallProxyOnce(body) {
  const res = await fetch('/api/gsheets_proxy', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ url: gsState.url, body }),
  });
  let json = null;
  try {
    json = await res.json();
  } catch (_) {
    throw new Error(`HTTP ${res.status} từ máy chủ proxy Google Sheets`);
  }
  if (!res.ok || !json.ok) {
    const err = new Error(String(json.error || `Lỗi HTTP ${res.status} từ Google Sheets`));
    err.status = res.status;
    throw err;
  }
  return json;
}

const GS_SUMMARY_SESSION_KEY = 'chinhly_gs_summary_cache_v3';
const gsTabSummaryCache = new Map();
let _gsSummaryCacheHydrated = false;
let _gasVersion = '';
let _gasSupportsSummaryApi = null; // null = unknown, true = v3.13+, false = legacy GAS
let _gasLastUsedSheetsApi = null;  // true/false from GAS response

function gsExtractSpreadsheetId(urlOrId) {
  const s = String(urlOrId || '').trim();
  if (!s) return '';
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  const m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : '';
}

function gsSyncCapabilitiesFromResponse(res) {
  if (!res || typeof res !== 'object') return;
  const sid = gsExtractSpreadsheetId(res.spreadsheet_id) || gsExtractSpreadsheetId(res.spreadsheet_url);
  if (sid) gsState.spreadsheetId = sid;
  if (res.gas_version) {
    _gasVersion = String(res.gas_version).trim();
    const numVer = parseFloat(_gasVersion);
    if (Number.isFinite(numVer) && numVer >= 3.13) {
      _gasSupportsSummaryApi = true;
    }
  }
  if (typeof res.sheets_api_enabled === 'boolean') {
    _gasLastUsedSheetsApi = res.sheets_api_enabled;
  }
  if (typeof res.used_sheets_api === 'boolean') {
    _gasLastUsedSheetsApi = res.used_sheets_api;
  }
}

function gsHydrateSummaryCache() {
  if (_gsSummaryCacheHydrated) return;
  _gsSummaryCacheHydrated = true;
  try {
    const raw = JSON.parse(sessionStorage.getItem(GS_SUMMARY_SESSION_KEY) || '{}');
    if (raw && typeof raw === 'object') {
      Object.entries(raw).forEach(([k, v]) => {
        if (v && typeof v === 'object') gsTabSummaryCache.set(k, v);
      });
    }
  } catch (_) {}
}

function gsPersistSummaryCache() {
  try {
    const entries = [...gsTabSummaryCache.entries()];
    const sliced = entries.length > 500 ? entries.slice(entries.length - 500) : entries;
    const obj = {};
    sliced.forEach(([k, v]) => { obj[k] = v; });
    sessionStorage.setItem(GS_SUMMARY_SESSION_KEY, JSON.stringify(obj));
  } catch (_) {}
}

function gsClearTabSummaryCache() {
  gsTabSummaryCache.clear();
  _gasVersion = '';
  _gasSupportsSummaryApi = null;
  _gasSupportsLoadBatchApi = null;
  _gasLastUsedSheetsApi = null;
  try { sessionStorage.removeItem(GS_SUMMARY_SESSION_KEY); } catch (_) {}
}

function gsSummaryCacheKey(sheetName) {
  return `${gsState.url || ''}||${String(sheetName || '').trim().normalize('NFC')}`;
}

function isGasUnknownActionError(err) {
  const msg = String(err?.message || '').toLowerCase();
  return msg.includes('không rõ action') || msg.includes('unknown action') || msg.includes('invalid action');
}

function buildSummaryFromLoadSheetPayload(tabName, payload) {
  const p = (payload && typeof payload === 'object') ? payload : {};
  const rows = Array.isArray(p.rows) ? p.rows : [];
  const { dataRows, lastPage, lastStt } = extractSheetPageAndDocMetrics(rows);
  const allDates = [];
  let matCount = 0;
  dataRows.forEach(r => {
    const rawDate = r.ngay_thang || r.ngay || r.thoi_gian || '';
    extractDatesFromCellText(rawDate).forEach(d => allDates.push(d));
    const dm = String(r.do_mat || '').normalize('NFC').trim();
    const gc = String(r.ghi_chu || '').normalize('NFC').toLowerCase();
    if (dm || /(?:tối|tuyệt)?\s*mật/i.test(gc)) matCount++;
  });
  allDates.sort((a, b) => a.ts - b.ts);
  let rawSheetTitle = String(p.sheet_title || '').trim();
  if (!rawSheetTitle && Array.isArray(p.titles)) {
    const nonGeneric = p.titles
      .map(t => String(t?.text || '').trim())
      .filter(t => t && !/^MỤC LỤC TÀI LIỆU VĂN BẢN$/i.test(t));
    if (nonGeneric.length) rawSheetTitle = nonGeneric[0];
  }
  return {
    ok: true,
    sheet_name: tabName,
    sheet_title: rawSheetTitle || String(tabName || '').replace(/\s*\([^)]*\)\s*$/, '').trim(),
    min_date: allDates.length ? allDates[0].label : '',
    max_date: allDates.length ? allDates[allDates.length - 1].label : '',
    min_ts: allDates.length ? allDates[0].ts : null,
    max_ts: allDates.length ? allDates[allDates.length - 1].ts : null,
    date_count: allDates.length,
    last_page: lastPage,
    last_stt: lastStt,
    doc_count: dataRows.length,
    has_mat: /-\s*MẬT\b/i.test(tabName) || matCount > 0,
    mat_count: matCount,
    used_sheets_api: false,
    cached: false,
  };
}

async function gsFetchTabSummary(sheetName, sheetId = null, opts = {}) {
  gsHydrateSummaryCache();
  const key = gsSummaryCacheKey(sheetName);
  if (!opts.refresh && gsTabSummaryCache.has(key)) {
    return { ...gsTabSummaryCache.get(key), cached: true };
  }

  if (_gasSupportsSummaryApi !== false) {
    try {
      const res = await gsCallApi({
        action: 'get_tab_summary',
        sheet_name: sheetName,
        sheet_id: sheetId ?? gsGetSheetId(sheetName),
        spreadsheet_id: gsState.spreadsheetId || '',
        refresh: Boolean(opts.refresh),
      });
      _gasSupportsSummaryApi = true;
      gsSyncCapabilitiesFromResponse(res);
      gsTabSummaryCache.set(key, res);
      gsPersistSummaryCache();
      return res;
    } catch (err) {
      if (isGasUnknownActionError(err)) {
        _gasSupportsSummaryApi = false;
        _gasLastUsedSheetsApi = false;
      } else {
        throw err;
      }
    }
  }

  // Fallback for legacy GAS deployments (< v3.13)
  const data = await gsCallApi({
    action: 'load_sheet',
    sheet_name: sheetName,
    sheet_id: sheetId ?? gsGetSheetId(sheetName),
  });
  const summary = buildSummaryFromLoadSheetPayload(sheetName, data.payload);
  gsTabSummaryCache.set(key, summary);
  gsPersistSummaryCache();
  return summary;
}

function isGsTimeoutOrNetworkError(err) {
  const msg = String(err?.message || '').toLowerCase();
  return err?.status === 504 || err?.status === 502 || msg.includes('timed out') || msg.includes('timeout') || msg.includes('55 giây') || msg.includes('failed to fetch');
}

async function gsFetchTabsSummaryBatch(tabs, optsOrOnProgress = null, legacyOpts = {}) {
  gsHydrateSummaryCache();
  const opts = (typeof optsOrOnProgress === 'function')
    ? { ...(legacyOpts || {}), onProgress: optsOrOnProgress }
    : (optsOrOnProgress && typeof optsOrOnProgress === 'object' ? optsOrOnProgress : {});
  const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null;
  const onChunkDone = typeof opts.onChunkDone === 'function' ? opts.onChunkDone : null;
  const isCancelled = typeof opts.isCancelled === 'function' ? opts.isCancelled : () => false;

  const normalized = (tabs || []).map(t => (typeof t === 'string'
    ? { name: t, sheet_id: gsGetSheetId(t) }
    : { name: String(t.name || ''), sheet_id: t.sheet_id ?? gsGetSheetId(t.name) }));
  const total = normalized.length;
  const resultMap = new Map();
  const errorMap = new Map();
  const failed = [];
  const uncached = [];
  const cachedItems = [];

  normalized.forEach(t => {
    const key = gsSummaryCacheKey(t.name);
    if (!opts.refresh && gsTabSummaryCache.has(key)) {
      const sum = { ...gsTabSummaryCache.get(key), cached: true };
      resultMap.set(t.name, sum);
      cachedItems.push({ tab: t, summary: sum, error: null });
    } else {
      uncached.push(t);
    }
  });

  let doneCount = cachedItems.length;
  let succeededCount = cachedItems.length;
  let cancelled = false;
  if (cachedItems.length) {
    if (onChunkDone) onChunkDone(cachedItems, doneCount, total);
    if (onProgress) onProgress(doneCount, total, succeededCount, failed.length);
  }

  const fallbackQueue = [];
  if (uncached.length && _gasSupportsSummaryApi !== false) {
    let currentBatchSize = (_gasLastUsedSheetsApi === false) ? 6 : 25;
    const queue = uncached.slice();
    while (queue.length > 0) {
      if (isCancelled()) {
        cancelled = true;
        break;
      }
      const slice = queue.splice(0, currentBatchSize);
      if (_gasSupportsSummaryApi === false) {
        fallbackQueue.push(...slice, ...queue);
        queue.length = 0;
        break;
      }
      try {
        const res = await gsCallApi({
          action: 'get_tabs_summary_batch',
          sheet_names: slice.map(x => x.name),
          sheet_ids: slice.map(x => x.sheet_id ?? null),
          spreadsheet_id: gsState.spreadsheetId || '',
          refresh: Boolean(opts.refresh),
        });
        _gasSupportsSummaryApi = true;
        gsSyncCapabilitiesFromResponse(res);
        if (res.used_sheets_api === false && currentBatchSize > 6) {
          currentBatchSize = 6;
        }
        const items = Array.isArray(res.items) ? res.items : [];
        const normKey = (s) => String(s || '').replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase();
        const byReqName = new Map();
        const bySheetName = new Map();
        const byNormName = new Map();
        items.forEach(it => {
          if (!it) return;
          if (it.requested_name && !byReqName.has(it.requested_name)) byReqName.set(it.requested_name, it);
          if (it.sheet_name && !bySheetName.has(it.sheet_name)) bySheetName.set(it.sheet_name, it);
          const nk = normKey(it.requested_name || it.sheet_name);
          if (nk && !byNormName.has(nk)) byNormName.set(nk, it);
        });
        const chunkSucceeded = [];
        const rescueQueue = [];

        slice.forEach((t, pos) => {
          const item = byReqName.get(t.name)
            || bySheetName.get(t.name)
            || byNormName.get(normKey(t.name))
            || (items.length === slice.length ? items[pos] : null);
          if (item && item.ok) {
            resultMap.set(t.name, item);
            gsTabSummaryCache.set(gsSummaryCacheKey(t.name), item);
            chunkSucceeded.push({ tab: t, summary: item, error: null });
            succeededCount++;
            doneCount++;
          } else {
            const errText = (item && item.error) ? String(item.error) : 'Không nhận được dữ liệu từ Google Sheets';
            rescueQueue.push({ tab: t, batchErr: errText });
          }
        });

        // Auto-rescue failed batch tabs individually via get_tab_summary (passes sheet_id + triggers
        // SpreadsheetApp/findSheetSmart fallback even on older v3.14-v3.16 GAS deployments!)
        if (rescueQueue.length > 0) {
          if (onProgress && !isCancelled()) {
            onProgress(
              Math.min(total, doneCount),
              total,
              succeededCount,
              failed.length,
              `Đang đọc dự phòng ${rescueQueue.length} tab có ký tự/khoảng trắng đặc biệt...`
            );
          }
          for (let ri = 0; ri < rescueQueue.length; ri++) {
            const { tab: rt, batchErr } = rescueQueue[ri];
            if (isCancelled()) {
              cancelled = true;
              errorMap.set(rt.name, batchErr);
              failed.push({ tab: rt, error: batchErr });
              doneCount++;
              continue;
            }
            try {
              const singleRes = await gsCallApi({
                action: 'get_tab_summary',
                sheet_name: rt.name,
                sheet_id: rt.sheet_id ?? gsGetSheetId(rt.name),
                spreadsheet_id: gsState.spreadsheetId || '',
                refresh: Boolean(opts.refresh),
              });
              if (singleRes && singleRes.ok) {
                resultMap.set(rt.name, singleRes);
                gsTabSummaryCache.set(gsSummaryCacheKey(rt.name), singleRes);
                chunkSucceeded.push({ tab: rt, summary: singleRes, error: null });
                succeededCount++;
              } else {
                const finalErr = (singleRes && singleRes.error) ? String(singleRes.error) : batchErr;
                errorMap.set(rt.name, finalErr);
                failed.push({ tab: rt, error: finalErr });
              }
            } catch (rescueErr) {
              const finalErr = String(rescueErr?.message || batchErr);
              errorMap.set(rt.name, finalErr);
              failed.push({ tab: rt, error: finalErr });
            }
            doneCount++;
          }
        }

        gsPersistSummaryCache();
        if (chunkSucceeded.length && onChunkDone) onChunkDone(chunkSucceeded, doneCount, total);
        if (onProgress) onProgress(Math.min(total, doneCount), total, succeededCount, failed.length);
      } catch (err) {
        if (isGasUnknownActionError(err)) {
          _gasSupportsSummaryApi = false;
          _gasLastUsedSheetsApi = false;
          if (typeof updateDateSheetApiTipUI === 'function') updateDateSheetApiTipUI();
          fallbackQueue.push(...slice, ...queue);
          queue.length = 0;
          break;
        }
        if (slice.length > 1 && isGsTimeoutOrNetworkError(err)) {
          const nextSize = slice.length > 12 ? 8 : (slice.length > 4 ? 3 : 1);
          currentBatchSize = Math.min(currentBatchSize, nextSize);
          queue.unshift(...slice);
          if (onProgress) {
            onProgress(
              Math.min(total, doneCount),
              total,
              succeededCount,
              failed.length,
              `Lô ${slice.length} tab phản hồi chậm — tự động chia nhỏ còn ${nextSize} tab/lần...`
            );
          }
          continue;
        }
        // Single tab failed or non-retryable error: record explicitly (ZERO silent drops!)
        const errText = String(err?.message || 'Quá thời gian phản hồi (55s)');
        slice.forEach(t => {
          errorMap.set(t.name, errText);
          failed.push({ tab: t, error: errText });
          doneCount++;
        });
        if (onProgress) onProgress(Math.min(total, doneCount), total, succeededCount, failed.length);
      }
    }
  } else if (uncached.length) {
    fallbackQueue.push(...uncached);
  }

  // Legacy <= v3.12 fallback: load_sheet with adaptive concurrency (2 -> 1 on timeout), ZERO silent drops
  if (fallbackQueue.length && !cancelled) {
    let concurrency = 2;
    let idx = 0;
    while (idx < fallbackQueue.length) {
      if (isCancelled()) {
        cancelled = true;
        break;
      }
      const slice = fallbackQueue.slice(idx, idx + concurrency);
      idx += slice.length;
      let waveHadTimeout = false;
      const resArr = await Promise.all(slice.map(async (t) => {
        try {
          const d = await gsCallApi({ action: 'load_sheet', sheet_name: t.name, sheet_id: t.sheet_id });
          if (d && d.ok) {
            return { tab: t, summary: buildSummaryFromLoadSheetPayload(t.name, d.payload), error: null };
          }
          return { tab: t, summary: null, error: String(d?.error || 'Lỗi đọc tab') };
        } catch (err) {
          if (isGsTimeoutOrNetworkError(err)) waveHadTimeout = true;
          return { tab: t, summary: null, error: String(err?.message || 'Quá thời gian phản hồi (55s)') };
        }
      }));
      if (waveHadTimeout && concurrency > 1) concurrency = 1;
      const chunkSucceeded = [];
      resArr.forEach(({ tab: t, summary, error }) => {
        if (summary) {
          resultMap.set(t.name, summary);
          gsTabSummaryCache.set(gsSummaryCacheKey(t.name), summary);
          chunkSucceeded.push({ tab: t, summary, error: null });
          succeededCount++;
        } else {
          const errText = error || 'Lỗi đọc tab';
          errorMap.set(t.name, errText);
          failed.push({ tab: t, error: errText });
        }
        doneCount++;
      });
      gsPersistSummaryCache();
      if (chunkSucceeded.length && onChunkDone) onChunkDone(chunkSucceeded, doneCount, total);
      if (onProgress) onProgress(Math.min(total, doneCount), total, succeededCount, failed.length);
    }
  }

  const results = normalized.map(t => ({
    tab: t,
    summary: resultMap.get(t.name) || null,
    error: errorMap.get(t.name) || null,
  }));
  return { results, map: resultMap, failed, cancelled };
}

async function gsCallApi(body) {
  if (!gsState.url) throw new Error('Chưa nhập link Google Apps Script!');
  const action = body?.action || '';
  const reqUrl = gsState.url;
  const isListSheets = action === 'list_sheets' && !body.refresh;
  const isRefreshSheets = action === 'list_sheets' && Boolean(body.refresh);
  if (isListSheets && _gsListSheetsInFlight && _gsListSheetsInFlightUrl === reqUrl) {
    return _gsListSheetsInFlight;
  }
  if (isRefreshSheets && _gsRefreshSheetsInFlight && _gsRefreshSheetsInFlightUrl === reqUrl) {
    return _gsRefreshSheetsInFlight;
  }

  const run = async () => {
    // Always route through /api/gsheets_proxy (avoids browser CORS errors on Google Apps Script redirects/throttles!)
    // Restrict 55s timeout auto-retry strictly to list_sheets warmup; never double-wait 120s on load_sheet / summary calls!
    let lastErr = null;
    for (let attempt = 1; attempt <= 2; attempt++) {
      const t0 = Date.now();
      try {
        return await gsCallProxyOnce(body);
      } catch (err) {
        lastErr = err;
        const elapsedMs = Date.now() - t0;
        const msg = String(err?.message || '').toLowerCase();
        const isTimeout = err?.status === 504 || msg.includes('timed out') || msg.includes('timeout') || msg.includes('55 giây');
        const isFastNetworkErr = !isTimeout && elapsedMs < 10000 && (err?.status === 502 || msg.includes('failed to fetch'));
        const shouldRetry = attempt === 1 && ((action === 'list_sheets' && (isTimeout || isFastNetworkErr)) || isFastNetworkErr);
        if (shouldRetry) {
          await new Promise(r => setTimeout(r, 800));
          continue;
        }
        throw err;
      }
    }
    throw lastErr;
  };

  if (isListSheets) {
    _gsListSheetsInFlightUrl = reqUrl;
    _gsListSheetsInFlight = run().finally(() => {
      if (_gsListSheetsInFlightUrl === reqUrl) {
        _gsListSheetsInFlight = null;
        _gsListSheetsInFlightUrl = '';
      }
    });
    return _gsListSheetsInFlight;
  }
  if (isRefreshSheets) {
    _gsRefreshSheetsInFlightUrl = reqUrl;
    _gsRefreshSheetsInFlight = run().finally(() => {
      if (_gsRefreshSheetsInFlightUrl === reqUrl) {
        _gsRefreshSheetsInFlight = null;
        _gsRefreshSheetsInFlightUrl = '';
      }
    });
    return _gsRefreshSheetsInFlight;
  }
  return run();
}

function gsNormHex(c) {
  const s = String(c || '').trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(s)) return s;
  if (/^#[0-9a-f]{3}$/.test(s)) return '#' + s[1] + s[1] + s[2] + s[2] + s[3] + s[3];
  return '';
}

function gsNormSearch(s) {
  return String(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .trim();
}

function gsUpdateSelectedPill(tabName) {
  const pill = document.getElementById('gsSelectedTabPill');
  if (!pill) return;
  if (!tabName) {
    pill.innerHTML = `<span class="gs-sel-txt" style="color:#64748b;font-weight:500">Chưa chọn Tab</span>`;
    pill.title = 'Chưa chọn Tab';
    return;
  }
  const sheet = (gsState.sheets || []).find(s => s.name === tabName);
  const hex = gsNormHex(sheet?.tab_color);
  const dot = hex
    ? `<span class="gs-color-dot" style="background:${hex}"></span>`
    : `<span class="gs-color-dot none"></span>`;
  pill.innerHTML = `${dot}<span class="gs-sel-txt">${esc(tabName)}</span>`;
  pill.title = tabName + (hex ? ` (Màu Tab: ${hex})` : '');
}

function gsRenderColorFilters() {
  const bar = document.getElementById('gsColorFilterBar');
  if (!bar) return;
  const allSheets = gsState.sheets || [];
  const counts = new Map();
  let uncolored = 0;
  allSheets.forEach(s => {
    const hex = gsNormHex(s.tab_color);
    if (hex) counts.set(hex, (counts.get(hex) || 0) + 1);
    else uncolored++;
  });
  if (counts.size === 0) {
    bar.classList.add('hidden');
    bar.innerHTML = '';
    gsState.colorFilter = 'all';
    return;
  }
  // Keep active filter valid
  const cur = gsState.colorFilter || 'all';
  if (cur !== 'all' && cur !== 'none' && !counts.has(cur)) gsState.colorFilter = 'all';
  if (cur === 'none' && uncolored === 0) gsState.colorFilter = 'all';

  const active = gsState.colorFilter || 'all';
  const sortedColors = [...counts.entries()].sort((a, b) => b[1] - a[1]);
  let html = `<button type="button" class="gs-cf-pill ${active === 'all' ? 'active' : ''}" data-cf="all">Tất cả (${allSheets.length})</button>`;
  sortedColors.forEach(([hex, cnt]) => {
    html += `<button type="button" class="gs-cf-pill ${active === hex ? 'active' : ''}" data-cf="${hex}" title="Lọc các Tab màu ${hex}"><span class="gs-color-dot" style="background:${hex}"></span>${cnt}</button>`;
  });
  if (uncolored > 0) {
    html += `<button type="button" class="gs-cf-pill ${active === 'none' ? 'active' : ''}" data-cf="none" title="Lọc các Tab chưa tô màu"><span class="gs-color-dot none"></span>Chưa tô (${uncolored})</button>`;
  }
  bar.innerHTML = html;
  bar.classList.remove('hidden');
}

function gsRenderSheetOptions() {
  const sel = document.getElementById('selGsSheet');
  const listEl = document.getElementById('gsTabList');
  if (!sel || !listEl) return;
  gsRenderColorFilters();

  const rawQ = (document.getElementById('inpGsTabSearch')?.value || '').trim();
  const qLower = rawQ.toLowerCase();
  const qNorm = gsNormSearch(rawQ);
  const colorFilter = gsState.colorFilter || 'all';
  const allSheets = gsState.sheets || [];

  const filtered = allSheets.filter(s => {
    const hex = gsNormHex(s.tab_color);
    if (colorFilter === 'none' && hex) return false;
    if (colorFilter !== 'all' && colorFilter !== 'none' && hex !== colorFilter) return false;
    if (rawQ) {
      const name = s.name || '';
      if (!name.toLowerCase().includes(qLower) && !gsNormSearch(name).includes(qNorm)) return false;
    }
    return true;
  });

  const cntEl = document.getElementById('gsTabFilterCount');
  if (cntEl) {
    cntEl.textContent = (rawQ || colorFilter !== 'all')
      ? `Hiện ${filtered.length} / ${allSheets.length} Tab`
      : `${allSheets.length} Tab`;
  }

  if (!filtered.length) {
    sel.value = '';
    gsUpdateSelectedPill('');
    listEl.innerHTML = `<div class="gs-tab-empty">Không tìm thấy Tab phù hợp${rawQ ? ` cho "${esc(rawQ)}"` : ''}</div>`;
    return;
  }

  // Keep currently selected tab if still visible, else prefer activeSheet, else first match
  const curVal = sel.value;
  let chosen = filtered.some(s => s.name === curVal) ? curVal
    : (filtered.some(s => s.name === gsState.activeSheet) ? gsState.activeSheet : filtered[0].name);
  sel.value = chosen;
  gsUpdateSelectedPill(chosen);

  listEl.innerHTML = filtered.map(s => {
    const mName = MOLD_LABELS[s.mold] || s.mold;
    const rowTxt = (typeof s.row_count === 'number' && s.row_count >= 0) ? ` · ${s.row_count} dòng` : '';
    const hex = gsNormHex(s.tab_color);
    const isAct = s.name === chosen;
    const borderStyle = hex ? `border-left-color:${hex}` : '';
    const dotHtml = hex
      ? `<span class="gs-color-dot" style="background:${hex}" title="Màu Tab: ${hex}"></span>`
      : `<span class="gs-color-dot none" title="Chưa tô màu"></span>`;
    return `<div class="gs-tab-item ${isAct ? 'active' : ''}" role="option" aria-selected="${isAct ? 'true' : 'false'}" data-tab="${esc(s.name)}" style="${borderStyle}" title="${esc(s.name)}">
      ${dotHtml}
      <span class="gs-tab-name">${esc(s.name)}</span>
      <span class="gs-tab-meta">${esc(mName)}${rowTxt}</span>
    </div>`;
  }).join('');
}

document.getElementById('inpGsTabSearch')?.addEventListener('input', gsRenderSheetOptions);
document.getElementById('gsColorFilterBar')?.addEventListener('click', (e) => {
  const btn = e.target.closest('.gs-cf-pill');
  if (!btn) return;
  gsState.colorFilter = btn.dataset.cf || 'all';
  gsRenderSheetOptions();
});
document.getElementById('gsTabList')?.addEventListener('click', (e) => {
  const item = e.target.closest('.gs-tab-item');
  if (!item) return;
  const name = item.dataset.tab || '';
  const sel = document.getElementById('selGsSheet');
  if (sel) sel.value = name;
  document.querySelectorAll('#gsTabList .gs-tab-item.active').forEach(el => {
    el.classList.remove('active');
    el.setAttribute('aria-selected', 'false');
  });
  item.classList.add('active');
  item.setAttribute('aria-selected', 'true');
  gsUpdateSelectedPill(name);
  gsCloseRenameBar();
});

const GS_PRESET_TAB_COLORS = [
  '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff',
  '#4a86e8', '#0000ff', '#9900ff', '#ff00ff', '#999999',
];

function gsCloseColorPopover() {
  document.getElementById('gsColorPopover')?.classList.add('hidden');
}

function gsGetSheetId(name) {
  const raw = String(name || '');
  const list = gsState.sheets || [];
  let s = list.find(x => x.name === raw);
  if (!s && raw) {
    const norm = raw.replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase();
    s = list.find(x => String(x.name || '').replace(/\u00A0/g, ' ').trim().normalize('NFC').toLowerCase() === norm);
  }
  return (s && s.sheet_id !== undefined && s.sheet_id !== null) ? s.sheet_id : null;
}

async function gsApplyTabColor(sheetName, hex) {
  if (!sheetName) return toast('Hãy chọn 1 Tab trước!');
  const sheet = (gsState.sheets || []).find(s => s.name === sheetName);
  const prevHex = gsNormHex(sheet?.tab_color);
  const nextHex = gsNormHex(hex);
  gsCloseColorPopover();
  if (prevHex === nextHex) return;

  // Optimistic instant UI update (0ms)
  if (sheet) sheet.tab_color = nextHex;
  gsSaveTabsCache(gsState.url, gsState.spreadsheetName, gsState.spreadsheetUrl, gsState.sheets);
  gsRenderSheetOptions();

  try {
    const reqBody = {
      action: 'set_tab_color',
      sheet_name: sheetName,
      sheet_id: gsGetSheetId(sheetName),
      color: nextHex,
    };
    try {
      await gsCallApi(reqBody);
    } catch (firstErr) {
      // Google Apps Script edge nodes can briefly serve the previous version right after a deploy;
      // auto-retry once after 450ms before failing so 1 click always works smoothly.
      const m1 = String(firstErr?.message || '');
      if (m1.includes('Unknown action') || m1.toLowerCase().includes('fetch') || m1.includes('502') || m1.includes('503')) {
        await new Promise(r => setTimeout(r, 450));
        await gsCallApi(reqBody);
      } else {
        throw firstErr;
      }
    }
    toast(nextHex ? `Đã đổi màu Tab "${sheetName}"` : `Đã bỏ màu Tab "${sheetName}"`);
  } catch (err) {
    // Rollback on error
    if (sheet) sheet.tab_color = prevHex;
    gsSaveTabsCache(gsState.url, gsState.spreadsheetName, gsState.spreadsheetUrl, gsState.sheets);
    gsRenderSheetOptions();
    const msg = String(err.message || '');
    if (msg.includes('Unknown action')) {
      toast('Cần cập nhật Apps Script lên bản v3.5 mới (Copy mã trong Hướng dẫn → Triển khai phiên bản mới) để đổi màu Tab!');
    } else {
      toast('Không đổi được màu Tab: ' + msg);
    }
  }
}

function gsToggleColorPopover() {
  const pop = document.getElementById('gsColorPopover');
  if (!pop) return;
  if (!pop.classList.contains('hidden')) {
    pop.classList.add('hidden');
    return;
  }
  const sheetName = document.getElementById('selGsSheet')?.value || '';
  if (!sheetName) return toast('Hãy chọn 1 Tab trước!');
  const sheet = (gsState.sheets || []).find(s => s.name === sheetName);
  const curHex = gsNormHex(sheet?.tab_color);

  // Collect distinct existing colors used in this spreadsheet (sorted by frequency)
  const counts = new Map();
  (gsState.sheets || []).forEach(s => {
    const h = gsNormHex(s.tab_color);
    if (h) counts.set(h, (counts.get(h) || 0) + 1);
  });
  const usedColors = [...counts.entries()].sort((a, b) => b[1] - a[1]).map(([h]) => h);

  const usedHtml = usedColors.length
    ? `<div>
        <div class="gs-cp-lbl">Màu nhóm đang dùng (khớp chuẩn)</div>
        <div class="gs-cp-swatches">${usedColors.map(h =>
          `<button type="button" class="gs-cp-swatch ${h === curHex ? 'active' : ''}" data-hex="${h}" style="background:${h}" title="${h} (${counts.get(h)} Tab)"></button>`
        ).join('')}</div>
      </div>`
    : '';

  const presetHtml = `<div>
    <div class="gs-cp-lbl">Bảng màu Google Sheets</div>
    <div class="gs-cp-swatches">${GS_PRESET_TAB_COLORS.map(h =>
      `<button type="button" class="gs-cp-swatch ${h === curHex ? 'active' : ''}" data-hex="${h}" style="background:${h}" title="${h}"></button>`
    ).join('')}</div>
  </div>`;

  pop.innerHTML = `
    <div class="gs-cp-head" title="${esc(sheetName)}">🎨 Màu Tab: ${esc(sheetName)}</div>
    ${usedHtml}
    ${presetHtml}
    <div class="gs-cp-footer">
      <label class="gs-cp-custom" title="Chọn màu tự do">
        <input type="color" id="inpGsCustomColor" value="${curHex || '#00ff00'}" />
        <span>Màu khác</span>
      </label>
      <button type="button" class="gs-cp-clear-btn" data-hex="">Bỏ màu</button>
    </div>
  `;
  pop.classList.remove('hidden');

  pop.querySelectorAll('[data-hex]').forEach(btn => {
    btn.onclick = () => gsApplyTabColor(sheetName, btn.dataset.hex || '');
  });
  const customInp = pop.querySelector('#inpGsCustomColor');
  if (customInp) {
    customInp.onchange = () => gsApplyTabColor(sheetName, customInp.value);
  }
}

document.getElementById('btnGsTabColor')?.addEventListener('click', (e) => {
  e.stopPropagation();
  gsToggleColorPopover();
});
document.addEventListener('click', (e) => {
  const pop = document.getElementById('gsColorPopover');
  if (!pop || pop.classList.contains('hidden')) return;
  if (!e.target.closest('.gs-color-wrap')) gsCloseColorPopover();
});

let _gsRenamingOldName = '';
let _gsRenamingBusy = false;

function gsCloseRenameBar() {
  _gsRenamingOldName = '';
  document.getElementById('gsRenameBar')?.classList.add('hidden');
}

function gsOpenRenameBar() {
  const bar = document.getElementById('gsRenameBar');
  const inp = document.getElementById('inpGsRenameTab');
  if (!bar || !inp) return;
  const curName = document.getElementById('selGsSheet')?.value || '';
  if (!curName) return toast('Hãy chọn 1 Tab trước!');
  gsCloseColorPopover();
  if (!bar.classList.contains('hidden') && _gsRenamingOldName === curName) {
    gsCloseRenameBar();
    return;
  }
  _gsRenamingOldName = curName;
  inp.value = curName;
  bar.classList.remove('hidden');
  inp.focus();
  inp.select();
}

async function gsConfirmRenameTab() {
  if (_gsRenamingBusy) return;
  const inp = document.getElementById('inpGsRenameTab');
  const oldName = _gsRenamingOldName || document.getElementById('selGsSheet')?.value || '';
  const newName = (inp?.value || '').trim();
  if (!oldName) return toast('Chưa chọn Tab cần đổi tên!');
  if (!newName) return toast('Tên Tab mới không được để trống!');
  if (newName.length > 100) return toast('Tên Tab tối đa 100 ký tự!');
  if (newName === oldName) {
    gsCloseRenameBar();
    return;
  }
  const dup = (gsState.sheets || []).some(
    s => s.name !== oldName && (s.name || '').toLowerCase() === newName.toLowerCase()
  );
  if (dup) return toast(`Tên Tab "${newName}" đã tồn tại trong file!`);

  _gsRenamingBusy = true;
  const btnSave = document.getElementById('btnGsConfirmRename');
  if (btnSave) { btnSave.disabled = true; btnSave.textContent = 'Đang lưu...'; }
  try {
    const reqBody = {
      action: 'rename_sheet',
      old_name: oldName,
      new_name: newName,
      sheet_id: gsGetSheetId(oldName),
    };
    let res;
    try {
      res = await gsCallApi(reqBody);
    } catch (firstErr) {
      const m1 = String(firstErr?.message || '');
      if (m1.includes('Unknown action') || m1.toLowerCase().includes('fetch') || m1.includes('502') || m1.includes('503')) {
        await new Promise(r => setTimeout(r, 450));
        res = await gsCallApi(reqBody);
      } else {
        throw firstErr;
      }
    }

    const finalName = (res && res.new_name) ? res.new_name : newName;
    const sheet = (gsState.sheets || []).find(
      s => (res && res.sheet_id != null && s.sheet_id === res.sheet_id) || s.name === oldName
    );
    if (sheet) sheet.name = finalName;
    const sel = document.getElementById('selGsSheet');
    if (sel && sel.value === oldName) sel.value = finalName;
    if (gsState.activeSheet === oldName) {
      gsState.activeSheet = finalName;
      gsSaveConfig();
      gsUpdateTopbarUI();
    }
    if (gsState.loadedSheet === oldName) gsState.loadedSheet = finalName;

    gsSaveTabsCache(gsState.url, gsState.spreadsheetName, gsState.spreadsheetUrl, gsState.sheets);
    gsCloseRenameBar();
    gsRenderSheetOptions();
    toast(`Đã đổi tên Tab thành "${finalName}"!`);
  } catch (err) {
    const msg = String(err.message || '');
    if (msg.includes('Unknown action')) {
      toast('Cần cập nhật Apps Script lên bản v3.7 mới (Copy mã trong Hướng dẫn → Triển khai phiên bản mới) để đổi tên Tab!');
    } else {
      toast('Không đổi được tên Tab: ' + msg);
    }
  } finally {
    _gsRenamingBusy = false;
    if (btnSave) { btnSave.disabled = false; btnSave.textContent = 'Lưu tên'; }
  }
}

document.getElementById('btnGsRenameTab')?.addEventListener('click', gsOpenRenameBar);
document.getElementById('btnGsConfirmRename')?.addEventListener('click', gsConfirmRenameTab);
document.getElementById('btnGsCancelRename')?.addEventListener('click', gsCloseRenameBar);
document.getElementById('inpGsRenameTab')?.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); gsConfirmRenameTab(); }
  else if (e.key === 'Escape') { e.preventDefault(); gsCloseRenameBar(); }
});

const GS_TABS_CACHE_KEY = 'chinhly_gsheets_tabs_cache_v1';
function gsSaveTabsCache(url, name, spUrl, sheets) {
  try {
    const all = JSON.parse(localStorage.getItem(GS_TABS_CACHE_KEY) || '{}');
    all[url] = { name, spUrl, sheets: (sheets || []).slice(0, 600), ts: Date.now() };
    localStorage.setItem(GS_TABS_CACHE_KEY, JSON.stringify(all));
  } catch (_) {}
}
function gsLoadTabsCache(url) {
  try {
    const all = JSON.parse(localStorage.getItem(GS_TABS_CACHE_KEY) || '{}');
    return all[url] || null;
  } catch (_) { return null; }
}

async function gsConnect(silent = false, forceRefresh = false) {
  const urlInp = document.getElementById('inpGsUrl');
  const userInp = document.getElementById('inpGsUser');
  const url = (urlInp?.value || gsState.url || '').trim();
  const user = (userInp?.value || gsState.userName || '').trim() || 'Thành viên';
  if (!url) {
    if (!silent) toast('Vui lòng dán link Apps Script Web App!');
    return false;
  }
  const prevUrl = (gsState.url || '').trim();
  const isUrlChanged = Boolean(prevUrl && prevUrl !== url);
  const mySeq = ++_gsConnectSeq;

  if (forceRefresh || isUrlChanged) {
    gsClearTabSummaryCache();
  }
  if (isUrlChanged) {
    // Switching to a different Apps Script link: wipe all stale state from the previous file!
    clearInterval(gsState.pollTimer);
    clearTimeout(gsState.pushTimer);
    gsState.spreadsheetId = '';
    gsState.spreadsheetName = 'Google Sheets';
    gsState.spreadsheetUrl = '#';
    gsState.sheets = [];
    gsState.activeSheet = '';
    gsState.loadedSheet = '';
    gsState.colorFilter = 'all';
    gsState.crossConflicts = [];
    const selEl = document.getElementById('selGsSheet');
    if (selEl) selEl.value = '';
    const searchEl = document.getElementById('inpGsTabSearch');
    if (searchEl) searchEl.value = '';
    _gsListSheetsInFlight = null;
    _gsListSheetsInFlightUrl = '';
    _gsRefreshSheetsInFlight = null;
    _gsRefreshSheetsInFlightUrl = '';
    gsUpdateTopbarUI();
  }
  gsState.url = url;
  gsState.userName = user;
  if (urlInp) urlInp.value = url;
  if (userInp) userInp.value = user;

  // Instant 0ms render from local tab cache for THIS exact URL only
  const cached = gsLoadTabsCache(url);
  if (cached && Array.isArray(cached.sheets) && cached.sheets.length) {
    gsState.connected = true;
    gsState.spreadsheetName = cached.name || 'Google Sheets';
    gsState.spreadsheetUrl = cached.spUrl || '#';
    const cachedSid = gsExtractSpreadsheetId(gsState.spreadsheetUrl);
    if (cachedSid) gsState.spreadsheetId = cachedSid;
    gsState.sheets = cached.sheets;
    if (gsState.activeSheet && !gsState.sheets.some(s => s.name === gsState.activeSheet)) {
      gsState.activeSheet = '';
      gsState.loadedSheet = '';
      const selEl = document.getElementById('selGsSheet');
      if (selEl) selEl.value = '';
    }
    document.getElementById('gsSpreadName').textContent = gsState.spreadsheetName;
    document.getElementById('gsSpreadLink').href = gsState.spreadsheetUrl;
    gsUpdateUserPill();
    document.getElementById('gsWorkspacePanel').classList.remove('hidden');
    gsSetConnDrawer(false);
    gsRenderSheetOptions();
    gsUpdateTopbarUI();
  }

  gsSetStatus(cached ? `Đang làm mới danh sách (${cached.sheets.length} Tab)...` : 'Đang kết nối Google Sheets...', '');
  if (!silent && !cached) gsShowLoading(true, 'Đang kết nối Google Sheets...', 'Đang lấy danh sách các Tab từ file...');
  try {
    const data = await gsCallApi({
      action: 'list_sheets',
      refresh: Boolean(forceRefresh || isUrlChanged),
      spreadsheet_id: isUrlChanged ? '' : (gsState.spreadsheetId || ''),
    });
    // Guard against stale response from a previously selected link!
    if (mySeq !== _gsConnectSeq || gsState.url !== url) return false;

    gsState.connected = true;
    gsState.spreadsheetName = data.spreadsheet_name || 'Google Sheets';
    gsState.spreadsheetUrl = data.spreadsheet_url || '#';
    gsState.spreadsheetId = gsExtractSpreadsheetId(data.spreadsheet_id) || gsExtractSpreadsheetId(data.spreadsheet_url) || '';
    gsSyncCapabilitiesFromResponse(data);
    updateDateSheetApiTipUI();
    gsState.sheets = data.sheets || [];
    // If previously active tab does not exist in this spreadsheet, clear it so topbar pill never shows a ghost tab!
    if (gsState.activeSheet && !gsState.sheets.some(s => s.name === gsState.activeSheet)) {
      gsState.activeSheet = '';
      gsState.loadedSheet = '';
      const selEl = document.getElementById('selGsSheet');
      if (selEl) selEl.value = '';
    }
    gsSaveConfig();
    gsSaveTabsCache(gsState.url, gsState.spreadsheetName, gsState.spreadsheetUrl, gsState.sheets);
    gsRememberLink(gsState.url, gsState.spreadsheetName);
    gsSetStatus(`Đã kết nối (${gsState.sheets.length} Tab)`, 'ok');
    document.getElementById('gsSpreadName').textContent = gsState.spreadsheetName;
    document.getElementById('gsSpreadLink').href = gsState.spreadsheetUrl;
    gsUpdateUserPill();
    document.getElementById('gsWorkspacePanel').classList.remove('hidden');
    gsSetConnDrawer(false);
    const guide = document.getElementById('gsGuideDetails');
    if (guide) guide.open = false;
    gsRenderSheetOptions();
    gsUpdateTopbarUI();
    gsStartPolling();
    if (!silent) toast(`Đã kết nối Google Sheets: ${gsState.spreadsheetName} (${gsState.sheets.length} Tab)!`);
    return true;
  } catch (err) {
    if (mySeq !== _gsConnectSeq || gsState.url !== url) return false;
    if (cached && Array.isArray(cached.sheets) && cached.sheets.length) {
      gsState.connected = true;
      gsSetStatus(`Đang dùng danh sách lưu tạm (${cached.sheets.length} Tab) · bấm ↻ để tải lại`, '');
      gsUpdateTopbarUI();
      if (!silent) toast('Google Sheets phản hồi chậm — vẫn có thể tải/lưu Tab từ danh sách lưu tạm!');
      return true;
    }
    gsState.connected = false;
    gsSetConnDrawer(true);
    gsSetStatus('Lỗi: ' + err.message, 'err');
    gsUpdateTopbarUI();
    if (!silent) toast('Kết nối thất bại: ' + err.message);
    return false;
  } finally {
    if (!silent) gsShowLoading(false);
  }
}

function gsApplyRemotePayload(mold, payload, preserveFocus = true, allowSwitchMold = false) {
  const targetMold = mold || currentMold;
  // Background sync/poll must NEVER hijack the user's screen by switching molds!
  if (targetMold !== currentMold && !allowSwitchMold) return;

  // Remember currently focused cell so teammate updates don't disrupt typing!
  let focusedRowId = null;
  let focusedKey = null;
  let focusedVal = null;
  let selStart = 0;
  let selEnd = 0;
  const active = document.activeElement;
  if (preserveFocus && active && active.dataset && active.dataset.k) {
    const tr = active.closest('tr');
    if (tr && tr.dataset.rowId) {
      focusedRowId = tr.dataset.rowId;
      focusedKey = active.dataset.k;
      focusedVal = active.value;
      selStart = active.selectionStart || 0;
      selEnd = active.selectionEnd || 0;
    }
  }

  const savedScrollX = window.scrollX;
  const savedScrollY = window.scrollY;
  // Lock active sheet height for 1 frame so emptying tbody NEVER causes browser scroll clamping/flicker!
  const sheetEl = document.getElementById(`sheet-${targetMold}`);
  const prevMinH = sheetEl ? sheetEl.style.minHeight : '';
  if (sheetEl && preserveFocus && !allowSwitchMold) {
    sheetEl.style.minHeight = sheetEl.offsetHeight + 'px';
  }

  gsState.isApplyingRemote = true;
  try {
    if (allowSwitchMold && targetMold !== currentMold) switchMold(targetMold);
    const loadObj = payload ? { ...payload } : {};
    applyPayload(targetMold, loadObj);
    flushSaveLocal();
    if (focusedRowId && focusedKey) {
      const targetTr = document.querySelector(`#sheet-${currentMold} tr[data-row-id="${CSS.escape(focusedRowId)}"]`);
      const targetInp = targetTr?.querySelector(`[data-k="${CSS.escape(focusedKey)}"]`);
      if (targetInp) {
        if (gsState.dirtyIds.has(focusedRowId) && focusedVal !== null) {
          targetInp.value = focusedVal;
          if (targetInp.tagName === 'TEXTAREA') autoResize(targetInp);
        }
        try { targetInp.focus({ preventScroll: true }); } catch (_) { targetInp.focus(); }
        try { targetInp.setSelectionRange(selStart, selEnd); } catch (_) {}
      }
    }
    // Preserve exact viewport scroll position when background sync/poll updates the table
    if (preserveFocus && !allowSwitchMold) {
      window.scrollTo(savedScrollX, savedScrollY);
      requestAnimationFrame(() => {
        window.scrollTo(savedScrollX, savedScrollY);
        requestAnimationFrame(() => {
          if (sheetEl) sheetEl.style.minHeight = prevMinH;
          window.scrollTo(savedScrollX, savedScrollY);
        });
      });
    } else if (sheetEl) {
      sheetEl.style.minHeight = prevMinH;
    }
  } finally {
    gsState.isApplyingRemote = false;
  }
}

async function gsLoadActiveSheet(sheetName, silent = false) {
  const target = sheetName || document.getElementById('selGsSheet')?.value || gsState.activeSheet;
  if (!target) return toast('Hãy chọn 1 Tab trên Google Sheets!');
  gsState.syncing = true;
  gsUpdateTopbarUI();
  if (!silent) gsShowLoading(true, `Đang tải từ Tab "${target}"...`, 'Đang đọc dữ liệu & kiểm tra trùng liên Tab...');
  try {
    const data = await gsCallApi({ action: 'load_sheet', sheet_name: target, sheet_id: gsGetSheetId(target) });
    gsState.activeSheet = data.sheet_name;
    gsState.loadedSheet = data.sheet_name;
    gsState.activeMold = data.mold || currentMold;
    gsState.lastVersion = data.version || 0;
    gsState.lastSyncText = data.last_sync || '';
    gsState.dirtyIds.clear();
    gsState.deletedIds.clear();
    gsState.crossConflicts = data.cross_conflicts || [];
    gsSaveConfig();
    if (data.mold === 'mlvb') {
      if (Array.isArray(data.sheet_columns) && data.sheet_columns.length >= 4) {
        // Mirror exact column order & headers from Google Sheet, and normalize new 10-col MLVB keys even from older Apps Script deployments
        const normKeyFromLabel = (lbl, fallbackKey) => {
          const h = String(lbl || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').trim();
          if (h.includes('ban goc') || (h.includes('ban chinh') && !h.includes('ban sao'))) return 'ban_goc_chinh';
          if (h === 'ban sao' || (h.includes('ban sao') && !h.includes('ban chinh'))) return 'ban_sao';
          if (h.includes('do mat') || h === 'mat') return 'do_mat';
          if (h.includes('trang so') || h.includes('so trang') || h === 'trang') return 'so_trang';
          if (h.includes('ten loai') || h.includes('trich yeu')) return 'trich_yeu';
          return fallbackKey;
        };
        data.payload.columns = data.sheet_columns.map(sc => ({
          key: normKeyFromLabel(sc.label, sc.key),
          label: sc.label,
          width_pct: 10,
          align: sc.align || 'center',
          is_stt: Boolean(sc.is_stt),
        }));
      } else if (data.has_so_ban || (data.payload?.rows || []).some(r => r.so_ban)) {
        const cols = (data.payload.columns && data.payload.columns.length)
          ? data.payload.columns
          : JSON.parse(JSON.stringify(tableColumns.mlvb));
        if (!cols.some(c => c.key === 'so_ban')) {
          const idx = cols.findIndex(c => c.key === 'ghi_chu');
          const sb = { key: 'so_ban', label: 'Số\nbản', width_pct: 6.5, align: 'center' };
          if (idx >= 0) cols.splice(idx + 1, 0, sb);
          else cols.push(sb);
        }
        data.payload.columns = cols;
      }
    }
    gsApplyRemotePayload(data.mold, data.payload, false, true);
    if (data.mold === 'mlvb' && Array.isArray(data.sheet_columns) && data.sheet_columns.length >= 4) {
      autoFitColumnWidths('mlvb', true);
    }
    gsSnapshotBase(data.mold || currentMold, collectPayload(data.mold || currentMold));
    checkDuplicates(data.mold || currentMold);
    const crossCnt = gsState.crossConflicts.filter(c => c.cross_sheet).length;
    const crossMsg = crossCnt ? ` · ⚠ ${crossCnt} trùng với Tab khác!` : '';
    gsSetDetail(`Đang mở Tab "${gsState.activeSheet}" · v${gsState.lastVersion} · ${gsState.lastSyncText}${crossMsg}`);
    if (!silent) toast(`Đã tải dữ liệu từ Tab "${gsState.activeSheet}"!${crossMsg}`);
  } catch (err) {
    if (!silent) toast('Lỗi tải Sheet: ' + err.message);
  } finally {
    gsState.syncing = false;
    gsUpdateTopbarUI();
    if (!silent) gsShowLoading(false);
  }
}

let gsLocalEditGen = 0;
let gsLastEditTs = 0;

async function gsSyncNow(fullReplace = false, silent = false) {
  if (!gsState.connected || !gsState.activeSheet) {
    if (!silent) toast('Hãy kết nối và chọn 1 Tab Google Sheets trước!');
    return;
  }
  if (!fullReplace && gsState.loadedSheet !== gsState.activeSheet) {
    if (!silent) toast(`Hãy bấm "Tải từ Sheet" cho Tab "${gsState.activeSheet}" trước khi đồng bộ!`);
    return;
  }
  // CRITICAL MOLD GUARD: Never push/sync a different mold (e.g. Bìa Hồ Sơ / Mục lục HS) into an MLVB Sheet Tab!
  if (!fullReplace && gsState.activeMold && currentMold !== gsState.activeMold) {
    if (!silent) {
      const mLbl = MOLD_LABELS[gsState.activeMold] || gsState.activeMold;
      toast(`Tab "${gsState.activeSheet}" đang gắn với khuôn "${mLbl}". Hãy chuyển về "${mLbl}" trước khi đồng bộ!`);
    }
    return;
  }
  if (gsState.syncing) return;
  gsState.syncing = true;
  gsUpdateTopbarUI();
  if (!silent) gsShowLoading(true, `Đang đồng bộ Tab "${gsState.activeSheet}"...`, 'Đang gộp dòng 2 chiều & kiểm tra trùng...');
  const syncStartGen = gsLocalEditGen;
  const syncStartMold = currentMold;
  try {
    const payload = stripBreakProtectFromPayload(collectPayload(syncStartMold));
    const { dirtyArr, deletedArr } = gsComputeDiff(syncStartMold, payload);
    const data = await gsCallApi({
      action: 'sync_sheet',
      sheet_name: gsState.activeSheet,
      sheet_id: gsGetSheetId(gsState.activeSheet),
      mold: syncStartMold,
      user_name: gsState.userName || 'Thành viên',
      payload,
      dirty_ids: dirtyArr,
      deleted_ids: deletedArr,
      full_replace: fullReplace,
    });

    gsState.lastVersion = data.version || gsState.lastVersion;
    gsState.lastSyncText = data.last_sync || '';
    if (fullReplace) {
      gsState.loadedSheet = gsState.activeSheet;
      gsState.activeMold = syncStartMold;
      const sObj = (gsState.sheets || []).find(s => s.name === gsState.activeSheet);
      if (sObj) sObj.mold = syncStartMold;
      if (typeof gsRenderSheetList === 'function') gsRenderSheetList();
    }
    if (Array.isArray(data.cross_conflicts)) gsState.crossConflicts = data.cross_conflicts;

    // CRITICAL ANTI-REVERT & ANTI-HIJACK GUARD:
    // If the user kept typing OR switched to another mold while sync was in flight,
    // NEVER overwrite the DOM or yank them back to another mold!
    const userEditedDuringSync = (gsLocalEditGen !== syncStartGen);
    const userSwitchedMold = (currentMold !== syncStartMold);
    if (userEditedDuringSync || userSwitchedMold) {
      if (data.payload) gsSnapshotBase(data.mold || syncStartMold, data.payload);
      if (userEditedDuringSync && !userSwitchedMold && gsState.autoSync) {
        clearTimeout(gsState.pushTimer);
        gsState.pushTimer = setTimeout(() => gsSyncNow(false, true), 3500);
      }
    } else {
      dirtyArr.forEach(id => gsState.dirtyIds.delete(id));
      deletedArr.forEach(id => gsState.deletedIds.delete(id));
      if (data.payload) {
        const m = data.mold || syncStartMold;
        const srvRows = (m === 'dangay' || m === 'nhanhop') ? (data.payload.labels || []) : (data.payload.rows || []);
        const locRows = (m === 'dangay' || m === 'nhanhop') ? (payload.labels || []) : (payload.rows || []);
        const locNonEmpty = locRows.filter(r => r && (r.is_group ? String(r.ten_dvbq || '').trim() : Object.entries(r).some(([k, v]) => !k.startsWith('_') && k !== 'is_group' && String(v || '').trim() !== '')));
        const srvSig = JSON.stringify(srvRows.map(gsRowSig));
        const locSig = JSON.stringify(locNonEmpty.map(gsRowSig));
        if (srvSig !== locSig && (Date.now() - gsLastEditTs > 3000 || !silent)) {
          gsApplyRemotePayload(m, data.payload, true, false);
        }
        gsSnapshotBase(m, data.payload);
      }
    }
    if (currentMold === syncStartMold) scheduleDupCheck(syncStartMold);
    const crossCnt = gsState.crossConflicts.filter(c => c.cross_sheet).length;
    const crossMsg = crossCnt ? ` · ⚠ ${crossCnt} trùng với Tab khác!` : '';
    gsSetDetail(`Đã đồng bộ Tab "${gsState.activeSheet}" · v${gsState.lastVersion} · ${gsState.lastSyncText}${crossMsg}`);
    if (!silent) toast(`Đã đồng bộ 2 chiều với Google Sheets (v${gsState.lastVersion})!${crossMsg}`);
  } catch (err) {
    gsSetDetail('Lỗi đồng bộ: ' + err.message);
    if (!silent) toast('Lỗi đồng bộ Google Sheets: ' + err.message);
  } finally {
    gsState.syncing = false;
    gsUpdateTopbarUI();
    if (!silent) gsShowLoading(false);
  }
}

async function gsPollRemote() {
  if (!gsState.connected || !gsState.activeSheet || gsState.loadedSheet !== gsState.activeSheet || !gsState.autoSync || gsState.syncing || document.hidden) return;
  // Never poll or sync while the user is working on a DIFFERENT mold!
  if (gsState.activeMold && currentMold !== gsState.activeMold) return;
  // Never interrupt or overwrite while the user is actively typing!
  if (Date.now() - gsLastEditTs < 4000) return;
  const pollStartMold = currentMold;
  const payload = collectPayload(pollStartMold);
  const { dirtyArr, deletedArr } = gsComputeDiff(pollStartMold, payload);
  // If we have local unsynced changes, push-merge instead of plain pull!
  if (dirtyArr.length > 0 || deletedArr.length > 0) {
    return gsSyncNow(false, true);
  }
  const pollStartGen = gsLocalEditGen;
  try {
    const data = await gsCallApi({ action: 'load_sheet', sheet_name: gsState.activeSheet, sheet_id: gsGetSheetId(gsState.activeSheet) });
    // Abort applying if the user started typing OR switched molds while load_sheet was in flight!
    if (gsLocalEditGen !== pollStartGen || currentMold !== pollStartMold || Date.now() - gsLastEditTs < 4000) return;
    if (Array.isArray(data.cross_conflicts)) {
      gsState.crossConflicts = data.cross_conflicts;
      scheduleDupCheck(pollStartMold);
    }
    if ((data.version || 0) > gsState.lastVersion) {
      gsState.lastVersion = data.version;
      gsState.lastSyncText = data.last_sync || '';
      const m = data.mold || pollStartMold;
      const srvRows = (m === 'dangay' || m === 'nhanhop') ? (data.payload?.labels || []) : (data.payload?.rows || []);
      const locRows = (m === 'dangay' || m === 'nhanhop') ? (payload.labels || []) : (payload.rows || []);
      const locNonEmpty = locRows.filter(r => r && (r.is_group ? String(r.ten_dvbq || '').trim() : Object.entries(r).some(([k, v]) => !k.startsWith('_') && k !== 'is_group' && String(v || '').trim() !== '')));
      if (JSON.stringify(srvRows.map(gsRowSig)) !== JSON.stringify(locNonEmpty.map(gsRowSig))) {
        gsApplyRemotePayload(m, data.payload, true, false);
      }
      gsSnapshotBase(m, data.payload);
      gsSetDetail(`Cập nhật mới từ nhóm · v${gsState.lastVersion} · ${gsState.lastSyncText}`);
    }
  } catch (_) {}
}

function gsStartPolling() {
  clearInterval(gsState.pollTimer);
  gsState.pollTimer = setInterval(gsPollRemote, 10000);
}

function gsOnLocalChange() {
  if (gsState.isApplyingRemote) return;
  gsLocalEditGen++;
  gsLastEditTs = Date.now();
  if (!gsState.connected || !gsState.activeSheet || !gsState.autoSync) return;
  // Safety guard: never auto-push to a tab that hasn't been loaded first OR when editing a different mold!
  if (gsState.loadedSheet !== gsState.activeSheet) return;
  if (gsState.activeMold && currentMold !== gsState.activeMold) return;
  clearTimeout(gsState.pushTimer);
  gsState.pushTimer = setTimeout(() => gsSyncNow(false, true), 3500);
}

// Track dirty row IDs ONLY on the mold currently linked to Google Sheets
document.addEventListener('input', (e) => {
  if (gsState.isApplyingRemote) return;
  gsLocalEditGen++;
  gsLastEditTs = Date.now();
  if (gsState.activeMold && currentMold !== gsState.activeMold) return;
  const tr = e.target?.closest?.('tbody tr');
  if (tr) {
    if (!tr.dataset.rowId) tr.dataset.rowId = gsGenRowId();
    gsState.dirtyIds.add(tr.dataset.rowId);
  }
});

// Track deleted row IDs when clicking row delete button
document.addEventListener('click', (e) => {
  const delBtn = e.target?.closest?.('.btn-del-row');
  if (delBtn) {
    const tr = delBtn.closest('tr');
    if (tr && tr.dataset.rowId) gsState.deletedIds.add(tr.dataset.rowId);
  }
}, true);

// Modal & Button bindings for Google Sheets
document.getElementById('btnOpenGSheets').onclick = () => {
  document.getElementById('inpGsUrl').value = gsState.url;
  document.getElementById('inpGsUser').value = gsState.userName;
  gsUpdateUserPill();
  gsRenderSavedLinks();
  gsCloseRenameBar();
  gsCloseColorPopover();
  gsSetConnDrawer(!gsState.connected);
  openModal('modalGSheets');
};

document.getElementById('btnGsToggleConn')?.addEventListener('click', () => {
  const drawer = document.getElementById('gsConnDrawer');
  if (drawer) gsSetConnDrawer(drawer.classList.contains('hidden'));
});

// Remember pasted/typed URL immediately so refreshing never loses it
document.getElementById('inpGsUrl').addEventListener('change', (e) => {
  const u = e.target.value.trim();
  if (u) {
    gsState.url = u;
    gsSaveConfig();
  }
});

document.getElementById('btnGsConnect').onclick = () => gsConnect(false);
document.getElementById('inpGsUser').onchange = (e) => {
  gsState.userName = e.target.value.trim() || 'Thành viên';
  gsSaveConfig();
  gsUpdateUserPill();
};
function gsSetRefreshBtnLoading(isLoading) {
  const btn = document.getElementById('btnGsRefreshTabs');
  if (!btn) return;
  btn.disabled = isLoading;
  btn.classList.toggle('is-loading', isLoading);
  const lbl = btn.querySelector('.gs-refresh-lbl');
  if (lbl) lbl.textContent = isLoading ? 'Đang làm mới...' : 'Làm mới';
}

function gsDiffSheets(prevList, nextList) {
  const prev = Array.isArray(prevList) ? prevList : [];
  const next = Array.isArray(nextList) ? nextList : [];
  const prevMap = new Map();
  prev.forEach(s => prevMap.set(s.name, s));
  const nextMap = new Map();
  next.forEach(s => nextMap.set(s.name, s));

  let added = 0;
  let removed = 0;
  let changed = 0;
  let orderChanged = prev.length !== next.length;

  for (let i = 0; i < next.length; i++) {
    const n = next[i];
    const p = prevMap.get(n.name);
    if (!p) {
      added++;
      continue;
    }
    if (!orderChanged && prev[i]?.name !== n.name) orderChanged = true;
    const sameMeta =
      gsNormHex(p.tab_color) === gsNormHex(n.tab_color) &&
      (p.mold || '') === (n.mold || '') &&
      (p.row_count ?? -1) === (n.row_count ?? -1) &&
      (p.version || 0) === (n.version || 0);
    if (!sameMeta) changed++;
  }
  for (const p of prev) {
    if (!nextMap.has(p.name)) removed++;
  }
  return { added, removed, changed, orderChanged, hasAny: (added + removed + changed) > 0 || orderChanged };
}

async function gsRefreshTabsNow() {
  if (!gsState.url) {
    toast('Chưa kết nối Google Sheets!');
    return false;
  }
  if (_gsRefreshSheetsInFlight) return _gsRefreshSheetsInFlight;

  const listEl = document.getElementById('gsTabList');
  const prevScrollTop = listEl ? listEl.scrollTop : 0;
  const prevSheets = gsState.sheets || [];
  const prevName = gsState.spreadsheetName || '';
  const t0 = performance.now();

  gsSetRefreshBtnLoading(true);
  gsSetStatus(`Đang làm mới danh sách (${prevSheets.length} Tab)...`, '');

  try {
    const data = await gsCallApi({
      action: 'list_sheets',
      refresh: true,
      spreadsheet_id: gsState.spreadsheetId || '',
    });
    const nextSheets = data.sheets || [];
    const nextName = data.spreadsheet_name || prevName || 'Google Sheets';
    const nextUrl = data.spreadsheet_url || gsState.spreadsheetUrl || '#';
    const diff = gsDiffSheets(prevSheets, nextSheets);
    const elapsedSec = ((performance.now() - t0) / 1000).toFixed(1);

    gsState.connected = true;
    gsState.spreadsheetName = nextName;
    gsState.spreadsheetUrl = nextUrl;
    gsSyncCapabilitiesFromResponse(data);
    updateDateSheetApiTipUI();
    gsState.sheets = nextSheets;

    // Only clear summary cache AFTER a successful fresh response
    if (diff.hasAny) gsClearTabSummaryCache();

    gsSaveConfig();
    gsSaveTabsCache(gsState.url, nextName, nextUrl, nextSheets);
    gsRememberLink(gsState.url, nextName);

    const nameEl = document.getElementById('gsSpreadName');
    const linkEl = document.getElementById('gsSpreadLink');
    if (nameEl) nameEl.textContent = nextName;
    if (linkEl) linkEl.href = nextUrl;
    gsUpdateUserPill();

    // Skip DOM rebuild when nothing changed -> instant & flicker-free
    if (diff.hasAny || nextName !== prevName) {
      gsRenderSheetOptions();
      if (listEl) listEl.scrollTop = prevScrollTop;
    }
    gsUpdateTopbarUI();

    const parts = [];
    if (diff.added) parts.push(`+${diff.added} mới`);
    if (diff.removed) parts.push(`-${diff.removed} xóa`);
    if (diff.changed) parts.push(`${diff.changed} cập nhật`);
    if (!parts.length && diff.orderChanged) parts.push('đổi thứ tự');
    const detail = parts.length ? parts.join(', ') : 'không đổi';

    gsSetStatus(`Đã kết nối (${nextSheets.length} Tab · ${elapsedSec}s)`, 'ok');
    toast(diff.hasAny
      ? `Đã làm mới ${nextSheets.length} Tab (${detail} · ${elapsedSec}s)`
      : `Danh sách đã mới nhất (${nextSheets.length} Tab · ${elapsedSec}s)`);
    return true;
  } catch (err) {
    const elapsedSec = ((performance.now() - t0) / 1000).toFixed(1);
    gsSetStatus(`Làm mới thất bại (${elapsedSec}s) · đang giữ danh sách cũ (${prevSheets.length} Tab)`, 'err');
    toast('Làm mới thất bại: ' + (err?.message || 'Lỗi mạng'));
    return false;
  } finally {
    gsSetRefreshBtnLoading(false);
  }
}

document.getElementById('btnGsRefreshTabs').onclick = () => gsRefreshTabsNow();
document.getElementById('btnGsLoadTab').onclick = () => {
  const name = document.getElementById('selGsSheet').value;
  gsLoadActiveSheet(name, false);
};
let _pendingSyncTabName = '';
let _pendingSyncFullReplace = false;

document.getElementById('btnGsSyncNow').onclick = () => {
  const name = document.getElementById('selGsSheet').value;
  if (!name) return toast('Hãy chọn 1 Tab trên Google Sheets trước!');

  const payload = collectPayload(currentMold);
  const rows = (currentMold === 'dangay' || currentMold === 'nhanhop' || currentMold === 'nhanhop2')
    ? (payload?.labels || [])
    : (payload?.rows || []);
  const nonEmptyCount = rows.filter(r => r && (
    r.is_group
      ? String(r.ten_dvbq || '').trim() !== ''
      : Object.entries(r).some(([k, v]) => !k.startsWith('_') && k !== 'is_group' && String(v || '').trim() !== '')
  )).length;

  const sheetObj = (gsState.sheets || []).find(s => s.name === name);
  const hex = gsNormHex(sheetObj?.tab_color);
  const dotHtml = hex
    ? `<span class="gs-color-dot" style="background:${hex};vertical-align:middle;margin-right:4px"></span>`
    : '';
  const curMoldName = MOLD_LABELS[currentMold] || currentMold;
  const sheetMold = sheetObj?.mold || '';
  const sheetMoldName = sheetMold ? (MOLD_LABELS[sheetMold] || sheetMold) : 'Chưa xác định';

  const isNotLoaded = (gsState.loadedSheet !== name);
  const isDiffMold = Boolean(
    (sheetMold && sheetMold !== currentMold) ||
    (!isNotLoaded && gsState.activeMold && gsState.activeMold !== currentMold)
  );

  const boxEl = document.getElementById('gsSyncConfirmBox');
  const iconEl = document.getElementById('gsSyncConfirmIcon');
  const titleEl = document.getElementById('gsSyncConfirmTitle');
  const subEl = document.getElementById('gsSyncConfirmSub');
  const cancelBtn = document.getElementById('btnConfirmGsSyncCancel');
  const goBtn = document.getElementById('btnConfirmGsSyncGo');
  const bodyEl = document.getElementById('gsSyncConfirmBody');

  if (isNotLoaded || isDiffMold) {
    _pendingSyncTabName = name;
    _pendingSyncFullReplace = true;
    boxEl?.classList.add('is-danger');
    if (iconEl) {
      iconEl.className = 'modal-icon-circle red';
      iconEl.style.background = '#fee2e2';
      iconEl.style.color = '#dc2626';
      iconEl.innerHTML = '<svg class="ic" viewBox="0 0 24 24"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>';
    }
    if (titleEl) titleEl.textContent = 'Cảnh báo: Dữ liệu đồng bộ khác với Tab trên Sheet';
    if (subEl) subEl.textContent = 'Hãy kiểm tra kỹ trước khi ghi đè dữ liệu cũ trên Google Sheets';
    if (cancelBtn) cancelBtn.textContent = '← Quay lại';
    if (goBtn) {
      goBtn.textContent = 'Ghi đè lên Sheet';
      goBtn.className = 'gs-cf-btn-go danger';
      goBtn.style.cssText = '';
    }
    const reasons = [];
    if (isDiffMold) {
      reasons.push(`<li>Mẫu đang mở trên Web là <b>${esc(curMoldName)}</b>, khác với mẫu <b>${esc(sheetMoldName)}</b> của Tab <b>"${esc(name)}"</b> trên Sheets.</li>`);
    }
    if (isNotLoaded) {
      reasons.push(`<li>Bạn <b>chưa bấm "Tải từ Sheet"</b> cho Tab <b>"${esc(name)}"</b> nên dữ liệu trên Web chưa khớp với dữ liệu gốc đang lưu trên Sheets.</li>`);
    }
    if (bodyEl) {
      bodyEl.innerHTML = `
        <div class="gs-cf-compare">
          <div class="gs-cf-card web">
            <span class="gs-cf-card-lbl">Trên Web (Sẽ đẩy lên)</span>
            <span class="gs-cf-card-val" title="${esc(curMoldName)}">${esc(curMoldName)}</span>
            <span class="gs-cf-card-meta"><b>${nonEmptyCount} dòng</b> dữ liệu</span>
          </div>
          <div class="gs-cf-arrow" aria-hidden="true">→</div>
          <div class="gs-cf-card sheet">
            <span class="gs-cf-card-lbl">Tab đích trên Sheets</span>
            <span class="gs-cf-card-val" title="${esc(name)}">${dotHtml}${esc(name)}</span>
            <span class="gs-cf-card-meta">Mẫu hiện tại: <b>${esc(sheetMoldName)}</b></span>
          </div>
        </div>
        <ul class="gs-cf-list">${reasons.join('')}</ul>
        <div class="gs-cf-warn">⚠️ <b>Lưu ý quan trọng:</b> Nếu chọn <b>Ghi đè lên Sheet</b>, toàn bộ dữ liệu cũ trong Tab <b>"${esc(name)}"</b> sẽ bị thay thế hoàn toàn bằng <b>${nonEmptyCount} dòng</b> đang mở trên Web.<br/>Muốn giữ dữ liệu cũ? Bấm <b>Quay lại</b> rồi bấm <b>Tải từ Sheet</b> (hoặc tạo Tab mới).</div>
      `;
    }
    openModal('modalConfirmGsSync');
    return;
  }

  _pendingSyncFullReplace = false;
  boxEl?.classList.remove('is-danger');
  if (iconEl) {
    iconEl.className = 'modal-icon-circle green';
    iconEl.style.background = '';
    iconEl.style.color = '';
    iconEl.innerHTML = '<svg class="ic" viewBox="0 0 24 24"><polyline points="23 4 23 10 17 10"/><polyline points="1 20 1 14 7 14"/><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0 0 20.49 15"/></svg>';
  }
  if (titleEl) titleEl.textContent = 'Xác nhận đồng bộ lên Google Sheets';
  if (subEl) subEl.textContent = 'Chế độ gộp 2 chiều an toàn theo từng dòng';
  if (cancelBtn) cancelBtn.textContent = 'Hủy';
  if (goBtn) {
    goBtn.textContent = '✓ Xác nhận đồng bộ';
    goBtn.className = 'gs-cf-btn-go';
    goBtn.style.cssText = '';
  }

  const { dirtyArr, deletedArr } = gsComputeDiff(currentMold, payload);
  const actionsHtml = [];
  if (dirtyArr.length > 0) {
    actionsHtml.push(`<li><b>Ghi / cập nhật ${dirtyArr.length} dòng</b> bạn vừa thêm hoặc chỉnh sửa lên Tab này.</li>`);
  }
  if (deletedArr.length > 0) {
    actionsHtml.push(`<li style="color:#b91c1c"><b>Xóa ${deletedArr.length} dòng</b> bạn đã xóa trên bảng khỏi Google Sheets.</li>`);
  }
  if (dirtyArr.length === 0 && deletedArr.length === 0) {
    actionsHtml.push(`<li>Không có thay đổi mới trên máy bạn — chỉ <b>kiểm tra & kéo về cập nhật mới nhất</b> từ đồng nghiệp (nếu có).</li>`);
  }
  actionsHtml.push(`<li><b>Giữ nguyên các dòng của đồng nghiệp</b>: hệ thống gộp theo từng dòng (<code>_row_id</code>), không xóa Tab và không đụng sang các Tab khác.</li>`);

  const warnHtml = deletedArr.length > 0
    ? `<div class="gs-cf-warn">⚠️ Lưu ý: Thao tác này sẽ xóa ${deletedArr.length} dòng khỏi Tab "${esc(name)}" trên Google Sheets. Hãy kiểm tra chắc chắn trước khi xác nhận.</div>`
    : '';

  if (bodyEl) {
    bodyEl.innerHTML = `
      <div class="gs-cf-target">
        <div>Tab đích: ${dotHtml}<b>${esc(name)}</b></div>
        <div style="font-size:11.5px;color:#475569">Khuôn: <b>${esc(curMoldName)}</b> · Tổng dữ liệu đang mở: <b>${nonEmptyCount} dòng</b></div>
      </div>
      <div style="font-weight:700;color:#0f172a;margin-top:2px">Hành động sẽ thực hiện:</div>
      <ul class="gs-cf-list">${actionsHtml.join('')}</ul>
      ${warnHtml}
      <div class="gs-cf-safe">🔒 Chế độ gộp an toàn 2 chiều: dữ liệu ghi trước, tuyệt đối không làm mất Tab gốc.</div>
    `;
  }
  _pendingSyncTabName = name;
  openModal('modalConfirmGsSync');
};

document.getElementById('btnConfirmGsSyncGo')?.addEventListener('click', () => {
  const name = _pendingSyncTabName || document.getElementById('selGsSheet')?.value || '';
  const doFullReplace = !!_pendingSyncFullReplace;
  _pendingSyncFullReplace = false;
  closeModal('modalConfirmGsSync');
  if (name) {
    gsState.activeSheet = name;
    if (doFullReplace) {
      gsState.loadedSheet = name;
      gsState.activeMold = currentMold;
    }
  }
  gsSyncNow(doFullReplace, false);
});
document.getElementById('btnGsCreateTab').onclick = async () => {
  const name = document.getElementById('inpGsNewTab').value.trim();
  if (!name) return toast('Nhập tên Tab mới trước (vd: MLVB_Hop01_HS01)!');
  gsShowLoading(true, `Đang tạo Tab "${name}"...`, 'Đang khởi tạo bảng và đồng bộ dữ liệu lên Google Sheets...');
  try {
    const payload = stripBreakProtectFromPayload(collectPayload(currentMold));
    const data = await gsCallApi({
      action: 'create_sheet',
      sheet_name: name,
      mold: currentMold,
      user_name: gsState.userName || 'Thành viên',
      payload,
    });
    if (Array.isArray(data.sheets)) {
      gsState.sheets = data.sheets;
    } else if (data.new_sheet) {
      gsState.sheets = [...(gsState.sheets || []).filter(s => s.name !== data.new_sheet.name), data.new_sheet];
    }
    gsState.activeSheet = data.sheet_name;
    gsState.loadedSheet = data.sheet_name;
    gsState.lastVersion = data.version || 1;
    gsSaveConfig();
    gsRenderSheetOptions();
    document.getElementById('inpGsNewTab').value = '';
    // Only do a follow-up sync if running an older Apps Script that did not write rows inside create_sheet
    if (!data.already_synced) {
      await gsSyncNow(true, true);
    }
    toast(`Đã tạo Tab "${name}" và cập nhật dữ liệu lên Google Sheets!`);
  } catch (err) {
    toast('Lỗi tạo Tab: ' + err.message);
  } finally {
    gsShowLoading(false);
  }
};
document.getElementById('btnGsCopyInvite').onclick = async () => {
  if (!gsState.url) return toast('Chưa có link Google Sheets!');
  const base = location.origin + location.pathname;
  const params = new URLSearchParams({ gs_url: gsState.url });
  if (gsState.activeSheet) params.set('gs_sheet', gsState.activeSheet);
  const inviteUrl = `${base}?${params.toString()}`;
  try {
    await navigator.clipboard.writeText(inviteUrl);
    toast('Đã copy link mời nhóm! Gửi cho đồng nghiệp bấm vào là kết nối ngay.');
  } catch (_) {
    prompt('Copy link mời nhóm bên dưới:', inviteUrl);
  }
};
// Lightweight zero-dependency UTF-8 ZIP builder (Store method 0; .xlsx files are already deflated)
const _ZIP_CRC32_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    t[n] = c >>> 0;
  }
  return t;
})();

function zipCrc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = _ZIP_CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildZipBlob(entries) {
  const enc = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const now = new Date();
  const dosTime = ((now.getHours() & 0x1f) << 11) | ((now.getMinutes() & 0x3f) << 5) | ((now.getSeconds() >> 1) & 0x1f);
  const dosDate = (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) | (((now.getMonth() + 1) & 0x0f) << 5) | (now.getDate() & 0x1f);

  entries.forEach(entry => {
    const nameBytes = enc.encode(entry.name);
    const data = entry.data;
    const crc = zipCrc32(data);
    const size = data.length;

    const lh = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(lh.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
    lv.setUint16(8, 0, true);      // Store (no re-compression needed for .xlsx)
    lv.setUint16(10, dosTime, true);
    lv.setUint16(12, dosDate, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    lh.set(nameBytes, 30);
    localParts.push(lh, data);

    const ch = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(ch.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, dosTime, true);
    cv.setUint16(14, dosDate, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    ch.set(nameBytes, 46);
    centralParts.push(ch);

    offset += lh.length + size;
  });

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  return new Blob([...localParts, ...centralParts, eocd], { type: 'application/zip' });
}

function b64ToUint8(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function sanitizeZipFileName(name) {
  return String(name || 'Sheet')
    .replace(/[\\/:*?"<>|\x00-\x1f]/g, '_')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 90) || 'Sheet';
}

document.getElementById('btnGsCloneExcel')?.addEventListener('click', async () => {
  if (!gsState.connected) return toast('Hãy kết nối Google Sheets trước!');
  const BATCH_SIZE = 25;
  const approxTotal = (gsState.sheets || []).length;
  gsShowLoading(
    true,
    `Đang gộp & lọc trùng${approxTotal ? ' (' + approxTotal + ' Tab)' : ''} ra file Excel...`,
    'Tải thẳng file .xlsx 2 trang về máy — KHÔNG tạo thêm Tab hay làm lag Google Sheets',
    { safetyNote: true, manualProgress: true }
  );
  gsSetLoadingProgress(3, 'Đang đọc dữ liệu các Tab từ Google Sheets...');

  const mergedRows = [];
  let sourceTabsCount = 0;
  let offset = 0;
  let total = approxTotal || 1;
  let spreadTitle = gsState.spreadsheetName || 'TONG_HOP_LOC_TRUNG';

  const parseIntLead = (v) => {
    const m = String(v || '').trim().match(/^\d+/);
    return m ? parseInt(m[0], 10) : 0;
  };
  const normCodeKey = (s) => stripBreakProtectChars(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, '')
    .trim();

  try {
    while (true) {
      const reqBody = { action: 'export_tabs_batch', offset, limit: BATCH_SIZE };
      let batchRes;
      try {
        batchRes = await gsCallApi(reqBody);
      } catch (firstErr) {
        const m1 = String(firstErr?.message || '');
        if (m1.includes('Unknown action') || m1.toLowerCase().includes('fetch') || m1.includes('502') || m1.includes('503')) {
          await new Promise(r => setTimeout(r, 450));
          batchRes = await gsCallApi(reqBody);
        } else {
          throw firstErr;
        }
      }
      if (batchRes.spreadsheet_name) spreadTitle = batchRes.spreadsheet_name;
      total = Math.max(1, Number(batchRes.total) || total);
      const items = Array.isArray(batchRes.items) ? batchRes.items : [];

      items.forEach(item => {
        const sName = String(item.name || '');
        // Skip previous master tabs so we never double-count them!
        if (!sName || sName === 'TONG_HOP_LOC_TRUNG' || sName.startsWith('_META') || sName.startsWith('__')) return;
        const mold = item.mold || 'mlvb';
        if (mold === 'bia' || mold === 'dangay' || mold === 'nhanhop') return;
        const rows = (item.payload && Array.isArray(item.payload.rows)) ? item.payload.rows : [];
        let added = 0;
        rows.forEach((r, idx) => {
          if (!r || r.is_group) return;
          const skh = String(r.so_ky_hieu || r.so_hoso || r.so_dvbq || '').trim();
          const ty = String(r.trich_yeu || r.tieu_de || r.ten_dvbq || r.noi_dung || '').trim();
          const nt = String(r.ngay_thang || r.thoi_gian || r.ngay || '').trim();
          if (!skh && !ty && !nt) return;
          const stNum = parseIntLead(r.so_trang || r.so_to);
          const sbNum = parseIntLead(r.so_ban);
          const ttNum = parseIntLead(r.tong_trang);
          const calcTot = ttNum > 0 ? ttNum : (stNum > 0 && sbNum > 0 ? stNum * sbNum : stNum);
          added++;
          mergedRows.push({
            so_ky_hieu: skh,
            ngay_thang: nt,
            trich_yeu: ty,
            tac_gia: String(r.tac_gia || '').trim(),
            so_trang: stNum > 0 ? String(stNum) : String(r.so_trang || r.so_to || '').trim(),
            ban_chinh_sao: String(r.ban_chinh_sao || '').trim(),
            so_ban: sbNum > 0 ? String(sbNum) : String(r.so_ban || '').trim(),
            tong_trang: calcTot > 0 ? String(calcTot) : String(r.tong_trang || '').trim(),
            ghi_chu: String(r.ghi_chu || '').trim(),
            nguon_tab: `${sName} (dòng ${idx + 3})`,
            _stNum: stNum,
            _sbNum: sbNum,
            _totNum: calcTot,
            is_dup: false,
          });
        });
        if (added > 0) sourceTabsCount++;
      });

      const readDone = Math.min(total, Number(batchRes.next_offset) || (offset + items.length));
      const pct = Math.min(82, Math.max(5, Math.round((readDone / total) * 82)));
      gsSetLoadingProgress(pct, `Đã đọc ${readDone} / ${total} Tab (${mergedRows.length.toLocaleString('vi-VN')} dòng)...`);

      if (!batchRes.has_more || items.length === 0) break;
      offset = Number(batchRes.next_offset) || (offset + items.length);
    }

    if (!mergedRows.length) {
      throw new Error('Không tìm thấy dữ liệu văn bản nào trong các Tab!');
    }

    // Smart duplicate detection in browser (0ms network cost, with (1)/(2) part-number distinction!)
    gsSetLoadingProgress(88, `Đang lọc trùng thông minh ${mergedRows.length.toLocaleString('vi-VN')} dòng...`);
    const byCode = new Map();
    mergedRows.forEach((r, idx) => {
      const c = normCodeKey(r.so_ky_hieu);
      if (!c) return;
      if (!byCode.has(c)) byCode.set(c, []);
      byCode.get(c).push(idx);
    });
    const dupRows = [];
    byCode.forEach((idxs) => {
      if (idxs.length < 2) return;
      const marked = new Set();
      for (let a = 0; a < idxs.length; a++) {
        for (let b = a + 1; b < idxs.length; b++) {
          const ia = idxs[a];
          const ib = idxs[b];
          if (titleSimilarity(mergedRows[ia].trich_yeu, mergedRows[ib].trich_yeu) > 0.9) {
            mergedRows[ia].is_dup = true;
            mergedRows[ib].is_dup = true;
            marked.add(ia);
            marked.add(ib);
          }
        }
      }
      if (marked.size > 0) {
        [...marked].sort((x, y) => x - y).forEach(i => dupRows.push(mergedRows[i]));
      }
    });

    let sumTongTrang = 0;
    let sumSoBan = 0;
    mergedRows.forEach(r => {
      sumTongTrang += r._totNum || 0;
      sumSoBan += r._sbNum || 0;
    });

    const d = new Date();
    const tsStr = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
    const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}_${String(d.getHours()).padStart(2, '0')}${String(d.getMinutes()).padStart(2, '0')}`;
    const fmtVN = (n) => Number(n || 0).toLocaleString('vi-VN');

    const stripTemp = (r) => ({
      so_ky_hieu: r.so_ky_hieu,
      ngay_thang: r.ngay_thang,
      trich_yeu: r.trich_yeu,
      tac_gia: r.tac_gia,
      so_trang: r.so_trang,
      ban_chinh_sao: r.ban_chinh_sao,
      so_ban: r.so_ban,
      tong_trang: r.tong_trang,
      ghi_chu: r.ghi_chu,
      nguon_tab: r.nguon_tab,
      is_dup: r.is_dup,
    });

    gsSetLoadingProgress(94, 'Đang xuất file Excel (.xlsx) 2 trang...');
    const res = await fetch('/api/render_xlsx/merged_dup', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        filename: `LocTrung_${sanitizeZipFileName(spreadTitle)}_${stamp}`,
        title1: `TỔNG HỢP LỌC TRÙNG (${sourceTabsCount} TAB · ${fmtVN(mergedRows.length)} DÒNG · ${fmtVN(dupRows.length)} DÒNG TRÙNG)`,
        title2: `Tổng số trang: ${fmtVN(sumTongTrang)}  ·  Tổng số bản: ${fmtVN(sumSoBan)}  ·  Cập nhật: ${tsStr}`,
        rows: mergedRows.map(stripTemp),
        dup_rows: dupRows.map(stripTemp),
      }),
    });
    if (!res.ok) throw new Error('Không xuất được file Excel (HTTP ' + res.status + ')');
    const blob = await res.blob();
    const fname = `LocTrung_${sanitizeZipFileName(spreadTitle)}_${stamp}.xlsx`;
    const a = document.createElement('a');
    const url = URL.createObjectURL(blob);
    a.href = url;
    a.download = fname;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);

    gsShowLoading(false);
    toast(`Đã tải ${fname} (${fmtVN(mergedRows.length)} dòng · ${fmtVN(dupRows.length)} dòng trùng · ${fmtVN(sumTongTrang)} trang · ${fmtVN(sumSoBan)} bản)!`);
  } catch (err) {
    gsShowLoading(false);
    const msg = String(err?.message || '');
    if (msg.includes('Unknown action')) {
      toast('Cần cập nhật Apps Script lên bản v3.9+ mới (Copy mã trong Hướng dẫn → Triển khai phiên bản mới) để dùng tính năng này!');
    } else {
      toast('Lỗi gộp lọc trùng Excel: ' + msg);
    }
  }
});

document.getElementById('btnGsCloneAll')?.addEventListener('click', async () => {
  if (!gsState.connected) return toast('Hãy kết nối Google Sheets trước!');
  const customName = (document.getElementById('inpGsNewTab')?.value || '').trim();
  const targetName = customName || 'TONG_HOP_LOC_TRUNG';
  const tabCount = (gsState.sheets || []).length;
  gsShowLoading(
    true,
    `Đang gộp ${tabCount ? tabCount + ' ' : ''}Tab vào "${targetName}"...`,
    'Tạo Tab tổng hợp riêng & tô đỏ dòng trùng (không sửa Tab gốc)',
    {
      safetyNote: true,
      estimatedSec: Math.max(12, Math.round(tabCount * 0.14)),
      stages: [
        `Bước 1/3: Đang đọc dữ liệu từ ${tabCount || 'các'} Tab...`,
        'Bước 2/3: Đang so sánh mã & trích yếu lọc trùng...',
        `Bước 3/3: Đang ghi bảng "${targetName}" & tô đỏ dòng trùng...`,
      ],
    }
  );
  try {
    const data = await gsCallApi({
      action: 'clone_all_to_master',
      target_name: targetName,
      user_name: gsState.userName || 'Thành viên',
    });
    if (Array.isArray(data.sheets)) {
      gsState.sheets = data.sheets;
      gsRenderSheetOptions();
    }
    const sel = document.getElementById('selGsSheet');
    if (sel) sel.value = data.sheet_name || targetName;
    gsUpdateSelectedPill(data.sheet_name || targetName);
    if (customName) document.getElementById('inpGsNewTab').value = '';
    gsShowLoading(false);
    // Do NOT arm auto-sync onto the read-only clone master (prevents wiping Nguồn (Tab)!)
    const dupMsg = data.duplicate_count > 0
      ? `Phát hiện ${data.duplicate_count} dòng trùng đã TÔ ĐỎ!`
      : 'Không phát hiện dòng trùng nào!';
    const statExtra = (data.total_pages != null || data.total_copies != null)
      ? ` · Tổng ${Number(data.total_pages || 0).toLocaleString('vi-VN')} trang · ${Number(data.total_copies || 0).toLocaleString('vi-VN')} bản`
      : '';
    toast(`Đã gộp ${data.total_rows} dòng từ ${data.source_tabs_count} Tab vào "${data.sheet_name}"${statExtra} · ${dupMsg}`);
  } catch (err) {
    gsShowLoading(false);
    const msg = String(err.message || '');
    if (msg.includes('Không hiểu action') || msg.includes('clone_all_to_master')) {
      toast('Apps Script trên Google Sheets cần cập nhật bản mới! Bấm "Copy mã Google Apps Script" ở hướng dẫn bên dưới và Triển khai lại.');
    } else {
      toast('Lỗi gộp Tab: ' + msg);
    }
  }
});

const DEFAULT_REORG_CATEGORIES = [
  'BIÊN BẢN',
  'NGHỊ QUYẾT',
  'HƯỚNG DẪN',
  'QUY CHẾ',
  'QUY ĐỊNH',
  'QUYẾT ĐỊNH',
  'KẾT LUẬN',
  'THÔNG BÁO',
  'BÁO CÁO',
  'KẾ HOẠCH',
  'CHƯƠNG TRÌNH',
  'TỜ TRÌNH',
  'CÔNG VĂN',
  'ĐỀ ÁN',
  'GIẤY MỜI',
  'VĂN BẢN KHÁC',
];

function reorgGetCategory(sheetName) {
  let up = String(sheetName || '').normalize('NFC').toUpperCase().trim();
  up = up.replace(/^["'“”]+/, '').replace(/^(LAMHA|MAIANH)\s*[-–]\s*/i, '').trim();
  const cats = [
    ['BIÊN BẢN', ['BIÊN BẢN', 'BB ']],
    ['NGHỊ QUYẾT', ['NGHỊ QUYẾT', 'NQ ']],
    ['HƯỚNG DẪN', ['HƯỚNG DẪN', 'HD ']],
    ['QUY CHẾ', ['QUY CHẾ', 'BCĐ35 QUY CHẾ', 'QC ']],
    ['QUY ĐỊNH', ['QUY ĐỊNH', 'QĐỊNH ']],
    ['QUYẾT ĐỊNH', ['QUYẾT ĐỊNH', 'QĐ ', 'QD ']],
    ['KẾT LUẬN', ['KẾT LUẬN', 'KL ']],
    ['THÔNG BÁO', ['THÔNG BÁO', 'TB ']],
    ['BÁO CÁO', ['BÁO CÁO', 'BÁO KIỂM ĐIỂM', '`BÁO CÁO', 'BẢNG TỔNG HỢP VĂN BẢN BÁO CÁO', 'VĂN BẢN BÁO CÁO', 'DANH MỤC BÁO CÁO', 'BCĐ35 BÁO CÁO', 'BC ']],
    ['KẾ HOẠCH', ['KẾ HOẠCH', 'KH ']],
    ['CHƯƠNG TRÌNH', ['CHƯƠNG TRÌNH', 'CTR ']],
    ['TỜ TRÌNH', ['TỜ TRÌNH', 'TTR ']],
    ['CÔNG VĂN', ['CÔNG VĂN', 'CV ']],
    ['ĐỀ ÁN', ['ĐỀ ÁN', 'ĐA ']],
    ['GIẤY MỜI', ['GIẤY MỜI', 'GM ']],
    ['VĂN BẢN KHÁC', ['VĂN BẢN', 'KHỐI']],
  ];
  for (let i = 0; i < cats.length; i++) {
    for (const p of cats[i][1]) {
      if (up.startsWith(p)) return { idx: i, name: cats[i][0] };
    }
  }
  return { idx: cats.length - 1, name: 'VĂN BẢN KHÁC' };
}

function reorgInferDefaultTerm(sheetName) {
  const s = String(sheetName || '').normalize('NFC').toUpperCase();
  if (/1995\s*[-–]\s*2000|95\s*[-–]\s*00|97\s*[-–]\s*2000|\b199[5-9]\b/.test(s)) return '1995-2000';
  if (/2000\s*[-–]\s*2005|00\s*[-–]\s*05|\b200[1-4]\b/.test(s)) return '2000-2005';
  if (/2005\s*[-–]\s*2010|05\s*[-–]\s*10|205\s*[-–]\s*210|\b200[6-9]\b/.test(s)) return '2005-2010';
  if (/2010\s*[-–]\s*2015|2010\s*[-–]\s*2014|10\s*[-–]\s*15|\b201[1-4]\b/.test(s)) return '2010-2015';
  if (/2015\s*[-–]\s*2020|2016\s*[-–]\s*2020|15\s*[-–]\s*20|16\s*[-–]\s*20|15-16-17|19-20|\b201[6-9]\b/.test(s)) return '2015-2020';
  if (/2020\s*[-–]\s*2025|2021\s*[-–]\s*2025|2021\s*[-–]\s*2024|2022\s*[-–]\s*2024|2022\s*[-–]\s*2025|2023\s*[-–]\s*2024|2024\s*[-–]\s*2025|\b202[1-4]\b/.test(s)) return '2020-2025';
  if (/2025\s*[-–]\s*2030|25\s*[-–]\s*30|\b202[6-9]\b/.test(s)) return '2025-2030';
  return null;
}

function reorgClassifyRowTerm(dateList, skh, defaultTerm) {
  if (!dateList || !dateList.length) return defaultTerm || 'KHÔNG RÕ';
  const d = dateList[0];
  const y = d.year;
  const dt = new Date(d.ts);
  const mo = dt.getMonth() + 1;
  const day = dt.getDate();
  const numM = String(skh || '').match(/^\s*(\d+)/);
  const docNum = numM ? parseInt(numM[1], 10) : null;

  if (y < 2000) return '1995-2000';
  if (y === 2000 || y === 2005 || y === 2010 || y === 2015 || y === 2020 || y === 2025) {
    const prevTerm = `${y - 5}-${y}`;
    const nextTerm = `${y}-${y + 5}`;
    if (mo <= 7) return prevTerm;
    if (mo >= 10) return nextTerm;
    if (mo === 8) {
      if (docNum !== null) return (docNum <= 35 && day >= 5) ? nextTerm : prevTerm;
      return (day >= 10) ? nextTerm : prevTerm;
    }
    // mo === 9: high running numbers (e.g. 131-BC/ĐU on 04/09/2010) still belong to old term
    if (docNum !== null && docNum >= 50) return prevTerm;
    return nextTerm;
  }
  const base = Math.floor(y / 5) * 5;
  return `${base}-${base + 5}`;
}

function reorgCleanBaseName(name) {
  let s = String(name || '').normalize('NFC').trim().replace(/^`+/, '');
  s = s.replace(/\s*\[\d+\]\s*$/, '').trim();
  s = s.replace(/\s*\(\d+\)\s*$/, '').trim();
  s = s.replace(/\s*-\s*MẬT\s*$/i, '').trim();
  s = s.replace(/\s*\[NK\s*\d{2}\s*[-–]\s*\d{2}\]\s*$/i, '').trim();
  if (s.includes('(') && !s.includes(')')) s = s.replace(/\(/g, ' ').trim();
  return s.replace(/\s+/g, ' ');
}

function reorgMakeTabName(base, suffix = '', maxLen = 100) {
  if (!suffix) return base.slice(0, maxLen).trim();
  const allowed = Math.max(10, maxLen - suffix.length - 1);
  return `${base.slice(0, allowed).trim()} ${suffix}`.trim();
}

document.getElementById('btnGsSortTabsByTerm')?.addEventListener('click', async () => {
  if (!gsState.connected) return toast('Hãy kết nối Google Sheets trước!');
  const tabCount = (gsState.sheets || []).length;
  if (!confirm(`Công cụ sẽ quét toàn bộ ${tabCount || ''} Tab hiện tại (đọc ngày tháng & điểm reset mã số quanh tháng 8 ở các năm giao thoa 2000, 2005, 2010, 2015, 2020, 2025) rồi sắp xếp lại thứ tự các Tab trong file Google Sheets này theo nhiệm kỳ:\n\n1995-2000 → 2000-2005 → 2005-2010 → 2010-2015 → 2015-2020 → 2020-2025 → 2025-2030.\n\nDữ liệu bên trong các Tab được giữ nguyên 100%. Tiếp tục?`)) {
    return;
  }

  const TERM_ORDER = {
    'ĐẠI HỘI': -2,
    'HS HỌP': -1,
    '1995-2000': 0,
    '2000-2005': 1,
    '2005-2010': 2,
    '2010-2015': 3,
    '2015-2020': 4,
    '2020-2025': 5,
    '2025-2030': 6,
    'KHÔNG RÕ': 98,
  };

  const extractDateTsFromTabName = (tabName) => {
    const s = String(tabName || '').normalize('NFC').toUpperCase();
    // 1. Exact dd/mm/yyyy (supports 1- or 2-digit day/month, separators / - . _)
    const mDmy = s.match(/\b(\d{1,2})\s*[/\-._]\s*(\d{1,2})\s*[/\-._]\s*(199\d|20\d{2})\b/);
    if (mDmy) {
      const d = Math.min(31, Math.max(1, parseInt(mDmy[1], 10)));
      const mo = Math.min(12, Math.max(1, parseInt(mDmy[2], 10)));
      const y = parseInt(mDmy[3], 10);
      return new Date(y, mo - 1, d).getTime();
    }
    // 2. mm/yyyy or Tmm/yyyy
    const mMy = s.match(/\bT?(\d{1,2})\s*[/\-._]\s*(199\d|20\d{2})\b/);
    if (mMy) {
      const mo = Math.min(12, Math.max(1, parseInt(mMy[1], 10)));
      const y = parseInt(mMy[2], 10);
      return new Date(y, mo - 1, 1).getTime();
    }
    // 3. Tmm/yy or mm/yy (e.g. 3/23, 10/24)
    const mShort = s.match(/\bT?(\d{1,2})\s*[/\-._]\s*(2\d|1\d|0\d)\b/);
    if (mShort) {
      const mo = Math.min(12, Math.max(1, parseInt(mShort[1], 10)));
      const y = 2000 + parseInt(mShort[2], 10);
      return new Date(y, mo - 1, 1).getTime();
    }
    // 4. 4-digit year (e.g. 2021, 2022, 2023)
    const yrs = (s.match(/\b(199\d|20\d{2})\b/g) || []).map(Number);
    if (yrs.length) {
      return new Date(Math.min(...yrs), 0, 1).getTime();
    }
    return Number.MAX_SAFE_INTEGER;
  };

  const detectSpecialGroupTab = (tabName) => {
    const low = String(tabName || '').normalize('NFC').toLowerCase().trim();
    if (/đại\s*hội|\bđh\b/.test(low)) return 'ĐẠI HỘI';
    if (/hs\s*họp|hồ\s*sơ\s*họp|hồ\s*sơ\s*(?:các\s*)?hội\s*nghị|hs\s*hội\s*nghị|^(?:hs|hồ\s*sơ|hội\s*nghị|họp)\b/.test(low)) return 'HS HỌP';
    return null;
  };

  gsShowLoading(true, 'Bước 1/2: Đang quét ngày & mã số các Tab...', 'Phân loại nhiệm kỳ theo điểm giao thoa reset mã số...');
  try {
    const allItems = [];
    let offset = 0;
    const limit = 25;
    let totalTabs = 0;

    while (true) {
      const res = await gsCallApi({ action: 'export_tabs_batch', offset, limit });
      const items = Array.isArray(res.items) ? res.items : [];
      totalTabs = Number(res.total || totalTabs || items.length || 1);
      allItems.push(...items);

      const subEl = document.getElementById('gsLoadSub');
      if (subEl) subEl.textContent = `Đã đọc ${Math.min(totalTabs, allItems.length)}/${totalTabs} Tab...`;
      if (!res.has_more || !items.length) break;
      offset = Number(res.next_offset || (offset + items.length));
    }

    const classified = [];
    const termCounts = {};
    const sheetMetaByName = new Map((gsState.sheets || []).map(s => [String(s.name || ''), s]));

    for (const item of allItems) {
      const origName = String(item?.name || '').trim();
      if (!origName || origName.startsWith('_META') || origName.startsWith('__')) continue;
      const metaSh = sheetMetaByName.get(origName);
      const sheetId = item?.sheet_id ?? metaSh?.sheet_id ?? '';

      if (origName.toLowerCase() === 'khuôn mẫu') {
        classified.push({
          name: origName,
          sheet_id: sheetId,
          term: 'KHUÔN MẪU',
          termOrd: -10,
          catIdx: -1,
          minTs: 0,
          sortTs: 0,
        });
        continue;
      }

      const rawRows = (item.payload && Array.isArray(item.payload.rows)) ? item.payload.rows : [];
      const dataRows = rawRows.filter(r => r && !r.is_group && Object.values(r).some(v => String(v || '').trim() !== ''));
      const specialGroup = detectSpecialGroupTab(origName);
      const fallbackTerm = reorgInferDefaultTerm(origName);
      const votes = {};
      let minTs = Number.MAX_SAFE_INTEGER;

      for (const r of dataRows) {
        const skh = String(r.so_ky_hieu || '').trim();
        const ngay = String(r.ngay_thang || r.ngay || r.thoi_gian || '').trim();
        const dates = extractDatesFromCellText(ngay);
        if (dates.length) {
          const ts0 = Math.min(...dates.map(d => d.ts));
          if (ts0 < minTs) minTs = ts0;
        }
        if (!specialGroup) {
          const rowTerm = reorgClassifyRowTerm(dates, skh, fallbackTerm);
          if (rowTerm && rowTerm !== 'KHÔNG RÕ') {
            votes[rowTerm] = (votes[rowTerm] || 0) + 1;
          }
        }
      }

      let bestTerm = specialGroup || fallbackTerm || 'KHÔNG RÕ';
      if (!specialGroup) {
        let bestVotes = 0;
        for (const [t, c] of Object.entries(votes)) {
          if (c > bestVotes || (c === bestVotes && (TERM_ORDER[t] ?? 99) < (TERM_ORDER[bestTerm] ?? 99))) {
            bestVotes = c;
            bestTerm = t;
          }
        }
        // If tab name explicitly states a full 4-digit range (e.g. "Quyết định 2005-2010") and majority agrees or close, prefer it
        if (fallbackTerm && votes[fallbackTerm] && votes[fallbackTerm] >= bestVotes * 0.4 && /\b(199\d|20\d{2})\s*[-–]\s*(20\d{2})\b/.test(origName)) {
          bestTerm = fallbackTerm;
        }
      }

      termCounts[bestTerm] = (termCounts[bestTerm] || 0) + 1;
      const nameTs = specialGroup ? extractDateTsFromTabName(origName) : Number.MAX_SAFE_INTEGER;
      classified.push({
        name: origName,
        sheet_id: sheetId,
        term: bestTerm,
        termOrd: TERM_ORDER[bestTerm] ?? 98,
        catIdx: reorgGetCategory(origName).idx,
        minTs,
        sortTs: nameTs < Number.MAX_SAFE_INTEGER ? nameTs : minTs,
      });
    }

    classified.sort((a, b) => {
      if (a.termOrd !== b.termOrd) return a.termOrd - b.termOrd;
      if (a.term === 'HS HỌP' || a.term === 'ĐẠI HỘI') {
        return (a.sortTs - b.sortTs)
          || (a.minTs - b.minTs)
          || a.name.localeCompare(b.name, 'vi');
      }
      return (a.catIdx - b.catIdx)
        || (a.minTs - b.minTs)
        || a.name.localeCompare(b.name, 'vi');
    });

    gsShowLoading(false);
    const summaryLines = Object.keys(TERM_ORDER)
      .sort((a, b) => TERM_ORDER[a] - TERM_ORDER[b])
      .filter(t => termCounts[t])
      .map(t => `• ${t}: ${termCounts[t]} Tab`);
    if (!confirm(`Đã phân tích xong ${classified.length} Tab:\n${summaryLines.join('\n')}\n\nBấm OK để sắp xếp lại thứ tự các Tab trên Google Sheets ngay!`)) {
      return;
    }

    gsShowLoading(true, 'Bước 2/2: Đang sắp xếp lại thứ tự Tab trên Google Sheets...', `Đang cập nhật vị trí ${classified.length} Tab...`);
    const reRes = await gsCallApi({
      action: 'reorder_sheets',
      order: classified.map(t => ({ name: t.name, sheet_id: t.sheet_id })),
    });
    if (!reRes || !reRes.ok) {
      throw new Error(reRes?.error || 'Không sắp xếp được Tab');
    }

    // Reload sheet list in Web App so dropdown matches new order
    await gsConnect(true);
    gsShowLoading(false);
    toast(`Đã sắp xếp xong ${classified.length} Tab theo nhiệm kỳ (1995-2000 → 2025-2030)!`);
  } catch (err) {
    gsShowLoading(false);
    const msg = String(err?.message || err || '');
    if (msg.includes('Unknown action: reorder_sheets')) {
      toast('Cần cập nhật mã Google Apps Script mới ("📋 Copy mã Google Apps Script" → Lưu → Triển khai phiên bản mới) để dùng tính năng Xếp Tab theo Nhiệm kỳ!');
    } else {
      toast('Lỗi sắp xếp Tab: ' + msg);
    }
  }
});

document.getElementById('btnGsDisconnect').onclick = () => {
  clearInterval(gsState.pollTimer);
  clearTimeout(gsState.pushTimer);
  gsState.connected = false;
  gsState.activeSheet = '';
  gsState.loadedSheet = '';
  gsSaveConfig();
  // Keep URL in saved chips & input box so user can reconnect in 1 click!
  document.getElementById('gsWorkspacePanel').classList.add('hidden');
  gsSetConnDrawer(true);
  gsSetStatus('Đã ngắt kết nối (link vẫn được lưu ở trên để kết nối lại nhanh)', '');
  gsRenderSavedLinks();
  gsUpdateTopbarUI();
  toast('Đã ngắt kết nối Google Sheets');
};
document.querySelectorAll('#gsGuideDetails .gs-guide-tab').forEach(tabBtn => {
  tabBtn.addEventListener('click', () => {
    const key = tabBtn.dataset.guideTab;
    document.querySelectorAll('#gsGuideDetails .gs-guide-tab').forEach(b => b.classList.toggle('active', b === tabBtn));
    document.querySelectorAll('#gsGuideDetails .gs-guide-panel').forEach(p => p.classList.toggle('active', p.dataset.guidePanel === key));
  });
});

document.getElementById('btnCopyGasCode').onclick = async () => {
  try {
    const code = await fetch('/static/google_apps_script.gs').then(r => r.text());
    await navigator.clipboard.writeText(code);
    document.getElementById('gasCopyMsg').textContent = '✓ Đã copy! Dán vào Apps Script rồi bấm Triển khai.';
    toast('Đã copy toàn bộ mã Google Apps Script!');
  } catch (err) {
    toast('Không copy được: ' + err.message);
  }
};

async function initGoogleSheets() {
  gsLoadConfig();
  const params = new URLSearchParams(location.search);
  const qUrl = params.get('gs_url');
  const qSheet = params.get('gs_sheet');
  if (qUrl) {
    gsState.url = qUrl.trim();
    if (qSheet) gsState.activeSheet = qSheet.trim();
    gsState.autoSync = false;
    gsSaveConfig();
    // Clean URL bar without reloading
    try { history.replaceState({}, '', location.pathname); } catch (_) {}
  }
  if (gsState.url) {
    const ok = await gsConnect(true);
    // ONLY auto-load from Google Sheets when opening a fresh invite link (?gs_url=...).
    // On normal F5 / reload, NEVER overwrite what the user currently has open!
    if (ok && qUrl && gsState.activeSheet) {
      await gsLoadActiveSheet(gsState.activeSheet, true);
      toast(`Đã tự động kết nối Google Sheets · Tab "${gsState.activeSheet}"!`);
    }
  }
  gsUpdateTopbarUI();
}

// ================= FRAMED MOLDS: WORD-STYLE COMPOUND TYPE BORDER (Bìa, Dán gáy, Nhãn hộp, Nhãn cặp hộp) =================
const MOLD_COMPOUNDS_KEY = 'chinhly_mold_compounds_v2';
const NH2_COMPOUND_KEY = 'chinhly_nh2_compound_v1';
const DEFAULT_MOLD_COMPOUNDS = {
  bia: 'cornerFrame',
  dangay: 'single',
  nhanhop: 'single',
  nhanhop2: 'thinThick',
};
const NH2_COMPOUND_META = {
  thinThick: {
    label: 'Mảnh – Dày',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><line x1="1" y1="3" x2="27" y2="3" stroke="currentColor" stroke-width="1.3"/><line x1="1" y1="9" x2="27" y2="9" stroke="currentColor" stroke-width="3.2"/></svg>',
  },
  thickThin: {
    label: 'Dày – Mảnh',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><line x1="1" y1="5" x2="27" y2="5" stroke="currentColor" stroke-width="3.2"/><line x1="1" y1="11" x2="27" y2="11" stroke="currentColor" stroke-width="1.3"/></svg>',
  },
  double: {
    label: 'Đôi đều',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><line x1="1" y1="4.5" x2="27" y2="4.5" stroke="currentColor" stroke-width="1.8"/><line x1="1" y1="9.5" x2="27" y2="9.5" stroke="currentColor" stroke-width="1.8"/></svg>',
  },
  triple: {
    label: 'Ba nét',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><line x1="1" y1="2.5" x2="27" y2="2.5" stroke="currentColor" stroke-width="1.2"/><line x1="1" y1="7" x2="27" y2="7" stroke="currentColor" stroke-width="2.6"/><line x1="1" y1="11.5" x2="27" y2="11.5" stroke="currentColor" stroke-width="1.2"/></svg>',
  },
  cornerFrame: {
    label: 'Góc vuông',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><rect x="1.5" y="1.5" width="25" height="11" fill="none" stroke="currentColor" stroke-width="1.1"/><rect x="4" y="4" width="20" height="6" fill="none" stroke="currentColor" stroke-width="2"/><rect x="1.5" y="1.5" width="4" height="4" fill="#fff" stroke="currentColor" stroke-width="1"/><rect x="22.5" y="1.5" width="4" height="4" fill="#fff" stroke="currentColor" stroke-width="1"/><rect x="1.5" y="8.5" width="4" height="4" fill="#fff" stroke="currentColor" stroke-width="1"/><rect x="22.5" y="8.5" width="4" height="4" fill="#fff" stroke="currentColor" stroke-width="1"/></svg>',
  },
  single: {
    label: 'Đơn',
    svg: '<svg viewBox="0 0 28 14" width="24" height="12"><line x1="1" y1="7" x2="27" y2="7" stroke="currentColor" stroke-width="2.2"/></svg>',
  },
};

function getAllMoldCompounds() {
  try {
    const obj = JSON.parse(localStorage.getItem(MOLD_COMPOUNDS_KEY) || '{}');
    if (obj && typeof obj === 'object') return obj;
  } catch (_) {}
  return {};
}

function getMoldCompoundType(mold = currentMold) {
  const all = getAllMoldCompounds();
  if (all[mold] && NH2_COMPOUND_META[all[mold]]) return all[mold];
  if (mold === 'nhanhop2') {
    try {
      const legacy = localStorage.getItem(NH2_COMPOUND_KEY);
      if (legacy && NH2_COMPOUND_META[legacy]) return legacy;
    } catch (_) {}
  }
  return DEFAULT_MOLD_COMPOUNDS[mold] || 'thinThick';
}

function getNh2CompoundType() {
  return getMoldCompoundType('nhanhop2');
}

function getFrameContainerForMold(mold) {
  if (mold === 'bia') return document.querySelector('#sheet-bia .bia-frame');
  if (mold === 'dangay') return document.getElementById('dangayGrid');
  if (mold === 'nhanhop') return document.getElementById('nhanhopGrid');
  if (mold === 'nhanhop2') return document.getElementById('nhanhop2Grid');
  return null;
}

function syncCompoundRibbonUI(mold = currentMold) {
  const key = getMoldCompoundType(mold);
  const meta = NH2_COMPOUND_META[key] || NH2_COMPOUND_META.thinThick;
  const prev = document.getElementById('nh2CompoundPreview');
  if (prev) prev.innerHTML = meta.svg;
  const lbl = document.getElementById('lblNh2Compound');
  if (lbl) lbl.textContent = `Viền: ${meta.label}`;
  document.querySelectorAll('#nh2CompoundPopup .nh2-cmp-opt').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.compound === key);
  });
}

function applyMoldCompoundType(mold, type, persist = true) {
  const key = NH2_COMPOUND_META[type] ? type : (DEFAULT_MOLD_COMPOUNDS[mold] || 'thinThick');
  const el = getFrameContainerForMold(mold);
  if (el) el.dataset.compound = key;
  if (persist) {
    const all = getAllMoldCompounds();
    all[mold] = key;
    try { localStorage.setItem(MOLD_COMPOUNDS_KEY, JSON.stringify(all)); } catch (_) {}
    if (mold === 'nhanhop2') {
      try { localStorage.setItem(NH2_COMPOUND_KEY, key); } catch (_) {}
    }
    saveLocal();
  }
  if (mold === currentMold) syncCompoundRibbonUI(mold);
}

function applyNh2CompoundType(type, persist = true) {
  applyMoldCompoundType('nhanhop2', type, persist);
}

// Initialize saved compound borders on all framed molds at boot
['bia', 'dangay', 'nhanhop', 'nhanhop2'].forEach(m => {
  applyMoldCompoundType(m, getMoldCompoundType(m), false);
});

document.getElementById('btnNh2Compound')?.addEventListener('click', (e) => {
  e.stopPropagation();
  syncCompoundRibbonUI(currentMold);
  document.getElementById('nh2CompoundPopup')?.classList.toggle('hidden');
});
document.getElementById('nh2CompoundPopup')?.addEventListener('click', (e) => {
  const opt = e.target.closest('.nh2-cmp-opt[data-compound]');
  if (!opt) return;
  const key = opt.dataset.compound;
  applyMoldCompoundType(currentMold, key, true);
  document.getElementById('nh2CompoundPopup')?.classList.add('hidden');
  toast(`Đã đổi kiểu viền khung (${MOLD_LABELS[currentMold] || currentMold}): ${NH2_COMPOUND_META[key]?.label || key}`);
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#nh2CompoundWrap')) {
    document.getElementById('nh2CompoundPopup')?.classList.add('hidden');
  }
});

const NH2_SIZE_KEY = 'chinhly_nh2_size_cm_v3';
function getNh2CardSizeCm() {
  try {
    const saved = JSON.parse(localStorage.getItem(NH2_SIZE_KEY) || 'null');
    if (saved && saved.w >= 5 && saved.h >= 6) {
      return { w: Number(saved.w), h: Number(saved.h) };
    }
  } catch (_) {}
  return { w: 9, h: 11 };
}

function applyNh2CardSizeCm(rawW, rawH, persist = true) {
  const layout = getNh2PageLayout(rawW, rawH);
  const { w, h, fitCols } = layout;

  const grid = document.getElementById('nhanhop2Grid');
  if (grid) {
    grid.style.setProperty('--nh2-w', `${w}cm`);
    grid.style.setProperty('--nh2-h', `${h}cm`);
    grid.style.setProperty('--nh2-cols', String(fitCols));
  }
  const inpW = document.getElementById('inpNh2W');
  const inpH = document.getElementById('inpNh2H');
  if (inpW && document.activeElement !== inpW) inpW.value = String(w);
  if (inpH && document.activeElement !== inpH) inpH.value = String(h);
  syncNh2Pagination();
  if (persist) {
    try { localStorage.setItem(NH2_SIZE_KEY, JSON.stringify({ w, h })); } catch (_) {}
    saveLocal();
  }
}

['inpNh2W', 'inpNh2H'].forEach(id => {
  const el = document.getElementById(id);
  if (!el) return;
  const commit = () => {
    const w = document.getElementById('inpNh2W')?.value;
    const h = document.getElementById('inpNh2H')?.value;
    applyNh2CardSizeCm(w, h, true);
  };
  el.addEventListener('change', commit);
  el.addEventListener('input', commit);
});

// ---- Init ----
(function init() {
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem('chinhly_v3') || '{}'); } catch (_) {}
  ['mlvb', 'mlhs', 'hop', 'bangke', 'bia', 'biahoso', 'dangay', 'nhanhop', 'nhanhop2'].forEach(m => {
    applyPayload(m, saved[m] || {});
  });
  // Bind live auto-save for Bìa Hồ Sơ inputs
  document.querySelectorAll('#sheet-biahoso input, #sheet-biahoso textarea').forEach(el => {
    el.addEventListener('input', () => saveLocal());
  });
  switchMold(saved._active || 'mlvb');
  // Seed initial undo baseline for all molds
  ['mlvb', 'mlhs', 'hop', 'bangke', 'bia', 'biahoso', 'dangay', 'nhanhop', 'nhanhop2'].forEach(m => {
    getMoldHistory(m).lastSnap = JSON.stringify(collectPayload(m));
  });
  initGoogleSheets();
})();


// ================= APP SETTINGS MODAL UI CONTROLLER =================
const SHORTHAND_SCOPES = [
  { val: 'ban_goc_chinh', label: 'Bản gốc / Bản chính' },
  { val: 'ban_sao', label: 'Bản sao' },
  { val: 'do_mat', label: 'Độ mật' },
  { val: 'ghi_chu', label: 'Ghi chú' },
  { val: 'tac_gia', label: 'Tác giả' },
  { val: 'thoi_han', label: 'Thời hạn bảo quản' },
  { val: 'all', label: 'Mọi ô trong bảng' },
];

function createSettingsRuleRowHtml(rule = { from: '', to: '', scope: 'ban_goc_chinh' }) {
  const opts = SHORTHAND_SCOPES.map(sc =>
    `<option value="${sc.val}" ${sc.val === rule.scope ? 'selected' : ''}>${esc(sc.label)}</option>`
  ).join('');
  return `<div class="set-rule-row">
    <input type="text" class="set-rule-from" value="${esc(rule.from || '')}" placeholder="vd: bg" />
    <span class="set-rule-arrow">→</span>
    <input type="text" class="set-rule-to" value="${esc(rule.to || '')}" placeholder="vd: Bản gốc" />
    <select class="set-rule-scope">${opts}</select>
    <button type="button" class="set-rule-del" title="Xóa quy tắc này">×</button>
  </div>`;
}

function renderAppSettingsModalUI() {
  const listEl = document.getElementById('setRulesList');
  if (listEl) {
    const rules = (appSettings.shorthandRules && appSettings.shorthandRules.length)
      ? appSettings.shorthandRules
      : [{ from: '', to: '', scope: 'ban_goc_chinh' }];
    listEl.innerHTML = rules.map(createSettingsRuleRowHtml).join('');
  }
  const setV = (id, v) => { const el = document.getElementById(id); if (el) el.value = v ?? ''; };
  const setC = (id, b) => { const el = document.getElementById(id); if (el) el.checked = Boolean(b); };
  setV('setDefPhong', appSettings.defaultPhong);
  setV('setDefThoiHan', appSettings.defaultThoiHan);
  setV('setDefBanGocChinh', appSettings.defaultBanGocChinh || '');
  setV('setDefDoMat', appSettings.defaultDoMat || '');
  setV('setDefTacGia', appSettings.defaultTacGia);
  setV('setTermYears', appSettings.termYears);
  setC('setAutoZeroPad', appSettings.autoZeroPad);
  setC('setAutoFormatDate', appSettings.autoFormatDate);
  setC('setAutoNormalizeDropdown', appSettings.autoNormalizeDropdown !== false);
  setC('setAutoUpperTitle', appSettings.autoUpperTitle);
}

document.getElementById('btnOpenAppSettings')?.addEventListener('click', () => {
  renderAppSettingsModalUI();
  openModal('modalAppSettings');
});

document.getElementById('btnAddShorthandRule')?.addEventListener('click', () => {
  const listEl = document.getElementById('setRulesList');
  if (!listEl) return;
  listEl.insertAdjacentHTML('beforeend', createSettingsRuleRowHtml({ from: '', to: '', scope: 'ban_goc_chinh' }));
  listEl.lastElementChild?.querySelector('.set-rule-from')?.focus();
});

document.getElementById('setRulesList')?.addEventListener('click', (e) => {
  const del = e.target.closest('.set-rule-del');
  if (!del) return;
  del.closest('.set-rule-row')?.remove();
});

document.getElementById('btnSaveAppSettings')?.addEventListener('click', () => {
  const rules = [];
  document.querySelectorAll('#setRulesList .set-rule-row').forEach(row => {
    const from = (row.querySelector('.set-rule-from')?.value || '').trim();
    const to = (row.querySelector('.set-rule-to')?.value || '').trim();
    const scope = row.querySelector('.set-rule-scope')?.value || 'ban_goc_chinh';
    if (from && to) rules.push({ from, to, scope });
  });
  const getV = (id, def) => {
    const v = (document.getElementById(id)?.value || '').trim();
    return v !== '' ? v : def;
  };
  const getC = (id) => Boolean(document.getElementById(id)?.checked);

  appSettings = {
    shorthandRules: rules,
    defaultPhong: getV('setDefPhong', '24'),
    defaultThoiHan: getV('setDefThoiHan', 'Vĩnh viễn'),
    defaultBanGocChinh: document.getElementById('setDefBanGocChinh')?.value || '',
    defaultDoMat: document.getElementById('setDefDoMat')?.value || '',
    defaultTacGia: (document.getElementById('setDefTacGia')?.value || '').trim(),
    termYears: Math.max(1, Math.min(20, parseInt(document.getElementById('setTermYears')?.value || '5', 10) || 5)),
    autoZeroPad: getC('setAutoZeroPad'),
    autoFormatDate: getC('setAutoFormatDate'),
    autoNormalizeDropdown: getC('setAutoNormalizeDropdown'),
    autoUpperTitle: getC('setAutoUpperTitle'),
  };
  saveAppSettingsToStorage();
  closeModal('modalAppSettings');
  toast(`✓ Đã lưu cài đặt (${rules.length} quy tắc viết tắt)!`);
});

document.getElementById('btnResetAppSettings')?.addEventListener('click', () => {
  if (!confirm('Khôi phục toàn bộ quy tắc viết tắt, giá trị mặc định và tự động chuẩn hóa về cài đặt gốc ban đầu?')) return;
  appSettings = {
    ...DEFAULT_APP_SETTINGS,
    shorthandRules: DEFAULT_APP_SETTINGS.shorthandRules.map(r => ({ ...r })),
  };
  try { localStorage.removeItem(APP_SETTINGS_KEY); } catch (_) {}
  renderAppSettingsModalUI();
  toast('↺ Đã khôi phục toàn bộ cài đặt về mặc định gốc!');
});


