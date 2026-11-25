// Spreadsheet editor (Excel-like): virtualized grid, formulas, styles, multiple sheets, xlsx/csv/ods I/O.

import { h, toast, dropdown, promptText, confirmBox, modal, sanitizeFileName, clamp } from '../util.js';
import { icon } from '../icons.js';
import { editorFrame, tbBtn, tbSep, tbSelect, tbColor, tbRow, tbField, nightModeBtn } from './chrome.js';
import { evaluate, parseLiteral, formatValue, isErr, FErr, addr, parseAddr, colName, colIndex, shiftFormula, FORMATS, dateToSerial, fmtGeneral } from './formula.js';

const BASE_ROWH = 24;
const DEFAULT_W = 100;
const BASE_HEADER_W = 46;

export const create = () => ({ sheets: [{ name: 'Sheet1', cells: {}, colWidths: {} }], active: 0 });

// ---------------- model helpers (also used for import/export without the UI) ----------------

function makeEngine(data) {
  const cache = new Map();
  const evaluating = new Set();
  const bounds = new Map();
  const sheetIndex = (name) => data.sheets.findIndex((s) => s.name.toLowerCase() === String(name).toLowerCase());

  function usedBounds(si) {
    if (bounds.has(si)) return bounds.get(si);
    let maxR = -1, maxC = -1;
    for (const k of Object.keys(data.sheets[si]?.cells || {})) {
      const a = parseAddr(k);
      if (!a) continue;
      if (a.r > maxR) maxR = a.r;
      if (a.c > maxC) maxC = a.c;
    }
    const b = { maxR, maxC };
    bounds.set(si, b);
    return b;
  }

  function valueOf(si, r, c) {
    const sheet = data.sheets[si];
    if (!sheet) return undefined;
    const key = addr(r, c);
    const cell = sheet.cells[key];
    if (!cell || cell.v === '' || cell.v == null) return '';
    const raw = String(cell.v);
    if (raw[0] === "'") return raw.slice(1);
    if (raw[0] !== '=' || raw.length === 1) {
      const lit = parseLiteral(raw);
      return lit && typeof lit === 'object' ? lit.date : lit;
    }
    const ck = `${si}!${key}`;
    if (cache.has(ck)) return cache.get(ck);
    if (evaluating.has(ck)) return circErr;
    evaluating.add(ck);
    const v = evaluate(raw.slice(1), {
      getValue: (name, rr, cc) => {
        const sj = name ? sheetIndex(name) : si;
        if (sj < 0) return undefined;
        if (evaluating.has(`${sj}!${addr(rr, cc)}`)) throw circErr;
        return valueOf(sj, rr, cc);
      },
      maxRow: (name) => usedBounds(name ? Math.max(0, sheetIndex(name)) : si).maxR,
      maxCol: (name) => usedBounds(name ? Math.max(0, sheetIndex(name)) : si).maxC,
    });
    evaluating.delete(ck);
    cache.set(ck, v);
    return v;
  }

  return {
    valueOf,
    usedBounds,
    invalidate() { cache.clear(); bounds.clear(); },
  };
}
const circErr = new FErr('#CIRC!');

function autoFmt(cell) {
  if (cell?.s?.fmt) return cell.s.fmt;
  const raw = String(cell?.v ?? '');
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return 'date';
  if (/^=\s*(TODAY|DATE)\s*\(/i.test(raw)) return 'date';
  if (/^=\s*NOW\s*\(/i.test(raw)) return 'datetime';
  if (/^[-+]?\d+(\.\d+)?%$/.test(raw.trim())) return 'pct';
  return '';
}

export function displayOf(engine, data, si, r, c) {
  const cell = data.sheets[si].cells[addr(r, c)];
  if (!cell) return '';
  return formatValue(engine.valueOf(si, r, c), autoFmt(cell));
}

const FMT_TO_XLSX = { num: '#,##0.00', int: '#,##0', pct: '0.00%', date: 'yyyy-mm-dd', datetime: 'yyyy-mm-dd hh:mm', text: '@' };
function xlsxFmt(fmt) {
  if (!fmt) return undefined;
  if (fmt.startsWith('cur:')) return `"${fmt.slice(4)}"#,##0.00`;
  return FMT_TO_XLSX[fmt];
}
function fmtFromXlsx(z, XLSX) {
  if (!z || z === 'General') return '';
  if (/%/.test(z)) return 'pct';
  if (XLSX.SSF.is_date(z)) return /h/i.test(z) ? 'datetime' : 'date';
  const cur = z.match(/[$₦€£]/);
  if (cur) return `cur:${cur[0]}`;
  if (/#,##0\.0/.test(z) || /0\.00/.test(z)) return 'num';
  if (/#,##0/.test(z)) return 'int';
  return '';
}

export async function importFile(file) {
  const { readWorkbook, loadXLSX } = await import('../convert/readers.js');
  const XLSX = await loadXLSX();
  const wb = await readWorkbook(file);
  const sheets = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const cells = {};
    const colWidths = {};
    if (ws['!ref']) {
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const key = XLSX.utils.encode_cell({ r, c });
          const x = ws[key];
          if (!x) continue;
          let v;
          let fmt = fmtFromXlsx(x.z, XLSX);
          if (x.f) v = `=${x.f}`;
          else if (x.t === 'd' && x.v instanceof Date) { v = String(dateToSerial(x.v)); fmt ||= 'date'; }
          else if (x.t === 'n') v = String(x.v);
          else if (x.t === 'b') v = x.v ? 'TRUE' : 'FALSE';
          else if (x.t === 'e') v = x.w || '#N/A';
          else if (x.v != null && x.v !== '') { v = String(x.v); if (v[0] === '=' || (/^[-+\d.,%]+$/.test(v) && x.t === 's')) v = `'${v}`; }
          if (v == null || v === '') continue;
          cells[key] = fmt ? { v, s: { fmt } } : { v };
        }
      }
    }
    (ws['!cols'] || []).forEach((col, i) => { if (col && (col.wpx || col.wch || col.width)) colWidths[i] = Math.round(col.wpx || (col.wch || col.width) * 7.5 + 10); });
    return { name, cells, colWidths };
  });
  return { sheets: sheets.length ? sheets : create().sheets, active: 0 };
}

async function toWorkbook(data) {
  const { loadXLSX } = await import('../convert/readers.js');
  const XLSX = await loadXLSX();
  const engine = makeEngine(data);
  const wb = XLSX.utils.book_new();
  data.sheets.forEach((sheet, si) => {
    const ws = {};
    let maxR = 0, maxC = 0;
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const a = parseAddr(key);
      if (!a || cell.v == null || cell.v === '') continue;
      maxR = Math.max(maxR, a.r); maxC = Math.max(maxC, a.c);
      const raw = String(cell.v);
      const v = engine.valueOf(si, a.r, a.c);
      const fmt = autoFmt(cell);
      let x;
      if (raw[0] === '=' && raw.length > 1) {
        if (isErr(v)) x = { t: 'e', v: 0x0f, f: raw.slice(1), w: v.code };
        else x = { t: typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's', v, f: raw.slice(1) };
      } else if (typeof v === 'number') x = { t: 'n', v };
      else if (typeof v === 'boolean') x = { t: 'b', v };
      else x = { t: 's', v: String(v) };
      const z = xlsxFmt(fmt);
      if (z && x.t === 'n') { x.z = z; try { x.w = XLSX.SSF.format(z, x.v); } catch { /* ignore */ } }
      ws[key] = x;
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    ws['!cols'] = Array.from({ length: maxC + 1 }, (_, c) => ({ wpx: sheet.colWidths?.[c] || DEFAULT_W }));
    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31) || `Sheet${si + 1}`);
  });
  return { XLSX, wb };
}

export function sheetDataToIR(data, title) {
  const engine = makeEngine(data);
  const sections = data.sheets.map((sheet, si) => {
    const { maxR, maxC } = engine.usedBounds(si);
    const rows = [];
    for (let r = 0; r <= maxR; r++) { const row = []; for (let c = 0; c <= maxC; c++) row.push(displayOf(engine, data, si, r, c)); rows.push(row); }
    return { title: sheet.name, blocks: rows.length ? [{ type: 'table', rows, header: true }] : [] };
  });
  return { title, sections, paged: true, landscape: sections.some((s) => (s.blocks[0]?.rows[0]?.length || 0) > 7) };
}

async function exportAs(data, name, ext) {
  const fname = `${sanitizeFileName(name)}.${ext}`;
  if (ext === 'xlsx' || ext === 'ods') {
    const { XLSX, wb } = await toWorkbook(data);
    return { blob: new Blob([XLSX.write(wb, { bookType: ext, type: 'array' })]), name: fname };
  }
  if (ext === 'csv') {
    const { XLSX, wb } = await toWorkbook({ ...data, sheets: [data.sheets[data.active || 0]] });
    return { blob: new Blob(['﻿' + XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]])], { type: 'text/csv' }), name: fname };
  }
  const W = await import('../convert/writers.js');
  const ir = sheetDataToIR(data, name);
  const fn = { pdf: W.writePdf, docx: W.writeDocx, pptx: W.writePptx, html: W.writeHtml, txt: W.writeTxt, md: W.writeMd }[ext];
  return { blob: await fn(ir), name: fname };
}

export const download = (record) => exportAs(record.data, record.name, 'xlsx');

// ---------------- editor ----------------

export async function mount(root, record, app) {
  const data = record.data;
  data.sheets ||= create().sheets;
  data.active = clamp(data.active || 0, 0, data.sheets.length - 1);
  const engine = makeEngine(data);
  let si = data.active;
  const sheet = () => data.sheets[si];

  let active = { r: 0, c: 0 };
  let anchor = { r: 0, c: 0 };
  let sel = { r1: 0, c1: 0, r2: 0, c2: 0 };
  let editing = null; // { r, c, via: 'cell'|'bar' }
  let refInsert = null;
  const undoStack = [], redoStack = [];

  // ---- DOM ----
  const cellRef = h('input', { class: 'cell-ref', 'aria-label': 'Cell reference', spellcheck: false });
  const fxInput = h('input', { class: 'formula-input', 'aria-label': 'Formula bar', spellcheck: false, placeholder: 'Type a value or a formula like =SUM(A1:A10)' });
  const table = h('table', { class: 'grid', role: 'grid' });
  const colgroup = h('colgroup');
  const thead = h('thead');
  const tbody = h('tbody');
  table.append(colgroup, thead, tbody);
  const cellEditor = h('input', { class: 'cell-editor', hidden: true, spellcheck: false, 'aria-label': 'Cell editor' });
  const scroller = h('div', { class: 'grid-scroll', tabindex: 0 }, table, cellEditor);
  const tabs = h('div', { class: 'sheet-tabs' });
  const agg = h('span', { class: 'agg' });
  const zoomSlider = h('input', { type: 'range', min: '50', max: '200', step: '10', value: '100', class: 'sb-zoom', 'aria-label': 'Zoom' });
  const zoomPct = h('button', { class: 'sb-pct', title: 'Reset zoom to 100%' }, '100%');
  const zbtn = (ic, title, fn) => { const b = h('button', { class: 'sb-btn', title, 'aria-label': title, html: icon(ic, 16) }); b.addEventListener('click', fn); return b; };
  const zoomBox = h('span', { class: 'sheet-zoom' }, zbtn('zoomOut', 'Zoom out', () => setZoom(zf - 0.1)), zoomSlider, zbtn('zoomIn', 'Zoom in', () => setZoom(zf + 0.1)), zoomPct);
  const wrap = h('div', { class: 'sheet-wrap' },
    h('div', { class: 'formula-bar' }, cellRef, h('span', { class: 'muted', html: icon('fx', 18) }), fxInput),
    scroller,
    tabs);

  const frame = editorFrame(root, record, app, {
    getData: () => { data.active = si; return data; },
    exports: [
      { label: 'Excel workbook', ext: 'xlsx', run: () => exportAs(data, record.name, 'xlsx') },
      { label: 'CSV (current sheet)', ext: 'csv', run: () => exportAs(data, record.name, 'csv') },
      { label: 'OpenDocument sheet', ext: 'ods', run: () => exportAs(data, record.name, 'ods') },
      '-',
      { label: 'PDF', ext: 'pdf', run: () => exportAs(data, record.name, 'pdf') },
      { label: 'Word document', ext: 'docx', run: () => exportAs(data, record.name, 'docx') },
      { label: 'PowerPoint', ext: 'pptx', run: () => exportAs(data, record.name, 'pptx') },
      '-',
      { label: 'Web page', ext: 'html', run: () => exportAs(data, record.name, 'html') },
      { label: 'Markdown table', ext: 'md', run: () => exportAs(data, record.name, 'md') },
    ],
  });
  frame.body.append(wrap);

  // ---- geometry ----
  const nRows = () => Math.max(200, engine.usedBounds(si).maxR + 60, sel.r2 + 30);
  const nCols = () => Math.max(26, engine.usedBounds(si).maxC + 6, sel.c2 + 4);
  // ---- zoom & view options ----
  const pref = (k, d) => { try { return localStorage.getItem(k) ?? d; } catch { return d; } };
  const setPref = (k, v) => { try { localStorage.setItem(k, v); } catch { /* ignore */ } };
  let zf = 1;
  let showHeadings = pref('muze-sheet-headings', 'on') === 'on';
  let ROWH = BASE_ROWH;
  let HEADER_W = showHeadings ? BASE_HEADER_W : 0;
  const colW = (c) => Math.round((sheet().colWidths?.[c] || DEFAULT_W) * zf);

  // ---- rendering ----
  let renderedCols = 0;
  let first = 0, last = 0;

  function renderHead() {
    const nc = nCols();
    renderedCols = nc;
    colgroup.replaceChildren(h('col', { style: { width: `${HEADER_W}px` } }), ...Array.from({ length: nc }, (_, c) => h('col', { style: { width: `${colW(c)}px` } })));
    table.style.width = `${HEADER_W + Array.from({ length: nc }, (_, c) => colW(c)).reduce((a, b) => a + b, 0)}px`;
    const tr = h('tr', {}, h('th', { class: 'corner', onmousedown: (e) => { e.preventDefault(); selectRange(0, 0, nRows() - 1, nCols() - 1); } }));
    for (let c = 0; c < nc; c++) {
      const th = h('th', { dataset: { c } }, colName(c));
      th.style.position = 'sticky';
      const handle = h('div', { class: 'col-resize' });
      handle.addEventListener('mousedown', (e) => startColResize(e, c));
      th.append(handle);
      th.addEventListener('mousedown', (e) => {
        if (e.target === handle) return;
        e.preventDefault();
        if (e.shiftKey) selectRange(0, Math.min(anchor.c, c), nRows() - 1, Math.max(anchor.c, c), false);
        else { anchor = { r: 0, c }; active = { r: 0, c }; selectRange(0, c, nRows() - 1, c, false); }
        scroller.focus();
      });
      tr.append(th);
    }
    thead.replaceChildren(tr);
  }

  function cellNode(r, c) {
    const key = addr(r, c);
    const cell = sheet().cells[key];
    const td = document.createElement('td');
    td.dataset.r = r;
    td.dataset.c = c;
    if (cell) {
      const v = engine.valueOf(si, r, c);
      td.textContent = formatValue(v, autoFmt(cell));
      const s = cell.s;
      if (isErr(v)) td.classList.add('err');
      else if (typeof v === 'number' && !s?.align) td.classList.add('num');
      else if (typeof v === 'boolean' && !s?.align) td.style.textAlign = 'center';
      if (s) {
        if (s.b) td.style.fontWeight = '700';
        if (s.i) td.style.fontStyle = 'italic';
        if (s.u) td.style.textDecoration = 'underline';
        if (s.color) td.style.color = s.color;
        if (s.bg) td.style.background = s.bg;
        if (s.align) td.style.textAlign = s.align;
        if (s.size) td.style.fontSize = `${s.size * zf}px`;
      }
    }
    return td;
  }

  function renderBody(force = false) {
    const nr = nRows();
    const top = scroller.scrollTop;
    const viewH = scroller.clientHeight || 600;
    const f = Math.max(0, Math.floor(top / ROWH) - 8);
    const l = Math.min(nr, f + Math.ceil(viewH / ROWH) + 20);
    if (!force && f === first && l === last) return;
    first = f; last = l;
    const nc = renderedCols;
    const frag = document.createDocumentFragment();
    const spacer = (hgt) => { const tr = document.createElement('tr'); tr.style.height = `${hgt}px`; const td = document.createElement('td'); td.colSpan = nc + 1; td.style.cssText = 'padding:0;border:0;height:auto'; tr.append(td); return tr; };
    if (f > 0) frag.append(spacer(f * ROWH));
    for (let r = f; r < l; r++) {
      const tr = document.createElement('tr');
      tr.style.height = `${ROWH}px`;
      const th = document.createElement('th');
      th.textContent = r + 1;
      th.dataset.r = r;
      tr.append(th);
      for (let c = 0; c < nc; c++) tr.append(cellNode(r, c));
      frag.append(tr);
    }
    if (l < nr) frag.append(spacer((nr - l) * ROWH));
    tbody.replaceChildren(frag);
    paintSelection();
  }

  function render() {
    engine.invalidate();
    if (nCols() !== renderedCols) renderHead();
    renderBody(true);
    renderTabs();
  }

  function refreshCells() {
    engine.invalidate();
    for (const td of tbody.querySelectorAll('td[data-r]')) {
      const n = cellNode(+td.dataset.r, +td.dataset.c);
      td.replaceWith(n);
    }
    paintSelection();
  }

  function paintSelection() {
    const multi = sel.r1 !== sel.r2 || sel.c1 !== sel.c2;
    for (const td of tbody.querySelectorAll('td[data-r]')) {
      const r = +td.dataset.r, c = +td.dataset.c;
      const inSel = r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2;
      td.classList.toggle('sel', multi && inSel);
      td.classList.toggle('active', r === active.r && c === active.c);
    }
    for (const th of tbody.querySelectorAll('th[data-r]')) { const r = +th.dataset.r; th.classList.toggle('hl', r >= sel.r1 && r <= sel.r2); }
    for (const th of thead.querySelectorAll('th[data-c]')) { const c = +th.dataset.c; th.classList.toggle('hl', c >= sel.c1 && c <= sel.c2); }
    cellRef.value = multi ? `${addr(sel.r1, sel.c1)}:${addr(sel.r2, sel.c2)}` : addr(active.r, active.c);
    if (!editing) fxInput.value = sheet().cells[addr(active.r, active.c)]?.v ?? '';
    updateAgg();
    updateToolbarState();
  }

  function updateAgg() {
    let sum = 0, count = 0, cnt = 0;
    const r2 = Math.min(sel.r2, engine.usedBounds(si).maxR), c2 = Math.min(sel.c2, engine.usedBounds(si).maxC);
    if ((r2 - sel.r1 + 1) * (c2 - sel.c1 + 1) > 200000) { agg.textContent = ''; return; }
    for (let r = sel.r1; r <= r2; r++) for (let c = sel.c1; c <= c2; c++) {
      if (!sheet().cells[addr(r, c)]) continue;
      const v = engine.valueOf(si, r, c);
      if (v !== '' && v != null) cnt++;
      if (typeof v === 'number') { sum += v; count++; }
    }
    agg.textContent = count > 1 ? `Sum: ${fmtGeneral(sum)}   Average: ${fmtGeneral(sum / count)}   Count: ${cnt}` : cnt > 1 ? `Count: ${cnt}` : '';
  }

  // ---- selection ----
  function selectRange(r1, c1, r2, c2, setActive = false) {
    sel = { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    if (setActive) active = { r: r1, c: c1 };
    if (sel.c2 + 4 > renderedCols && nCols() !== renderedCols) { renderHead(); renderBody(true); }
    paintSelection();
  }
  function moveTo(r, c, extend = false) {
    r = Math.max(0, r); c = Math.max(0, c);
    if (extend) selectRange(anchor.r, anchor.c, r, c);
    else { active = { r, c }; anchor = { r, c }; selectRange(r, c, r, c); }
    ensureVisible(r, c);
  }
  /** The selection corner opposite the anchor (moves with Shift+Arrow). */
  const selEdge = () => ({ r: sel.r1 === anchor.r ? sel.r2 : sel.r1, c: sel.c1 === anchor.c ? sel.c2 : sel.c1 });
  function ensureVisible(r, c) {
    const top = r * ROWH, bottom = top + ROWH + ROWH;
    if (top < scroller.scrollTop) scroller.scrollTop = top;
    else if (bottom > scroller.scrollTop + scroller.clientHeight) scroller.scrollTop = bottom - scroller.clientHeight + 4;
    let left = HEADER_W;
    for (let i = 0; i < c; i++) left += colW(i);
    const right = left + colW(c);
    if (left - HEADER_W < scroller.scrollLeft) scroller.scrollLeft = left - HEADER_W;
    else if (right > scroller.scrollLeft + scroller.clientWidth) scroller.scrollLeft = right - scroller.clientWidth + 4;
    renderBody();
  }

  // ---- edits & history ----
  function setCells(changes, { record: rec = true } = {}) {
    // changes: [{ key, after }] → stored with before for undo
    const entry = { si, list: [] };
    for (const ch of changes) {
      const before = sheet().cells[ch.key];
      let after = ch.after;
      if (after && (after.v === '' || after.v == null) && !after.s) after = undefined;
      if (JSON.stringify(before) === JSON.stringify(after)) continue;
      entry.list.push({ key: ch.key, before: before && structuredClone(before), after: after && structuredClone(after) });
      if (after) sheet().cells[ch.key] = after; else delete sheet().cells[ch.key];
    }
    if (!entry.list.length) return;
    if (rec) { undoStack.push(entry); if (undoStack.length > 200) undoStack.shift(); redoStack.length = 0; }
    afterChange();
  }
  function snapshotOp(fn) {
    const before = structuredClone(sheet());
    fn();
    undoStack.push({ si, snapshot: { before, after: structuredClone(sheet()) } });
    redoStack.length = 0;
    afterChange(true);
  }
  function afterChange(full = false) {
    engine.invalidate();
    if (full || nCols() !== renderedCols) { renderHead(); renderBody(true); } else refreshCells();
    frame.changed();
  }
  function applyHistory(entry, dir) {
    si = entry.si;
    if (entry.snapshot) data.sheets[si] = structuredClone(dir === 'undo' ? entry.snapshot.before : entry.snapshot.after);
    else for (const it of entry.list) { const v = dir === 'undo' ? it.before : it.after; if (v) data.sheets[si].cells[it.key] = structuredClone(v); else delete data.sheets[si].cells[it.key]; }
    render();
    frame.changed();
  }
  const undo = () => { const e = undoStack.pop(); if (e) { applyHistory(e, 'undo'); redoStack.push(e); } };
  const redo = () => { const e = redoStack.pop(); if (e) { applyHistory(e, 'redo'); undoStack.push(e); } };

  function setValue(r, c, v) {
    const key = addr(r, c);
    const prev = sheet().cells[key];
    let val = String(v);
    if (/^=/.test(val)) val = val.replace(/^=\s*/, '=');
    setCells([{ key, after: { ...(prev || {}), v: val } }]);
  }

  function selectionKeys(limitToUsed = false) {
    const keys = [];
    const ub = engine.usedBounds(si);
    const r2 = limitToUsed ? Math.min(sel.r2, ub.maxR) : Math.min(sel.r2, nRows() - 1);
    const c2 = limitToUsed ? Math.min(sel.c2, ub.maxC) : Math.min(sel.c2, nCols() - 1);
    for (let r = sel.r1; r <= r2; r++) for (let c = sel.c1; c <= c2; c++) keys.push(addr(r, c));
    return keys;
  }

  function styleSelection(patch) {
    const keys = selectionKeys(sel.r2 - sel.r1 > 500);
    setCells(keys.map((key) => {
      const cell = sheet().cells[key] || { v: '' };
      const s = { ...(cell.s || {}) };
      for (const [k, v] of Object.entries(patch)) { if (v === undefined || v === '' || v === false) delete s[k]; else s[k] = v; }
      return { key, after: Object.keys(s).length ? { ...cell, s } : { v: cell.v } };
    }));
  }
  function toggleStyle(prop) {
    const cur = sheet().cells[addr(active.r, active.c)]?.s?.[prop];
    styleSelection({ [prop]: !cur });
  }

  // ---- editing ----
  function startEdit(initial = null, via = 'cell') {
    if (editing) return;
    const { r, c } = active;
    editing = { r, c, via };
    const raw = sheet().cells[addr(r, c)]?.v ?? '';
    const value = initial ?? String(raw);
    if (via === 'cell') {
      const td = tbody.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
      ensureVisible(r, c);
      const t = td || tbody.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
      if (t) {
        Object.assign(cellEditor.style, { left: `${t.offsetLeft}px`, top: `${t.offsetTop}px`, minWidth: `${t.offsetWidth}px`, width: `${Math.max(t.offsetWidth, 40)}px`, height: `${t.offsetHeight}px` });
        const cs = getComputedStyle(t);
        cellEditor.style.fontWeight = cs.fontWeight;
        cellEditor.style.fontStyle = cs.fontStyle;
        cellEditor.style.textAlign = 'left';
      }
      cellEditor.hidden = false;
      cellEditor.value = value;
      fxInput.value = value;
      cellEditor.focus();
      const end = value.length;
      cellEditor.setSelectionRange(end, end);
      autosizeEditor();
    } else {
      fxInput.value = value;
    }
  }
  function autosizeEditor() {
    const len = cellEditor.value.length;
    cellEditor.style.width = `${Math.max(parseFloat(cellEditor.style.minWidth) || 60, len * 8 + 16)}px`;
  }
  function commitEdit(dr = 0, dc = 0) {
    if (!editing) return;
    const { r, c, via } = editing;
    const value = via === 'cell' ? cellEditor.value : fxInput.value;
    editing = null;
    refInsert = null;
    cellEditor.hidden = true;
    setValue(r, c, value);
    scroller.focus({ preventScroll: true });
    moveTo(r + dr, c + dc);
  }
  function cancelEdit() {
    if (!editing) return;
    editing = null;
    refInsert = null;
    cellEditor.hidden = true;
    fxInput.value = sheet().cells[addr(active.r, active.c)]?.v ?? '';
    scroller.focus({ preventScroll: true });
  }
  const activeInput = () => (editing?.via === 'bar' ? fxInput : cellEditor);
  function canInsertRef() {
    if (!editing) return false;
    const inp = activeInput();
    if (!inp.value.startsWith('=')) return false;
    const before = inp.value.slice(0, inp.selectionStart ?? inp.value.length);
    return /[=+\-*/^(,:&<>]\s*$/.test(before) || !!refInsert;
  }

  cellEditor.addEventListener('input', () => { fxInput.value = cellEditor.value; autosizeEditor(); refInsert = null; });
  cellEditor.addEventListener('keydown', (e) => editorKey(e));
  fxInput.addEventListener('focus', () => { if (!editing) startEdit(null, 'bar'); });
  fxInput.addEventListener('input', () => { if (!editing) startEdit(fxInput.value, 'bar'); if (editing.via === 'cell') cellEditor.value = fxInput.value; refInsert = null; });
  fxInput.addEventListener('keydown', (e) => editorKey(e));
  fxInput.addEventListener('blur', () => { setTimeout(() => { if (editing?.via === 'bar' && document.activeElement !== fxInput) commitEdit(); }, 0); });
  cellEditor.addEventListener('blur', () => { setTimeout(() => { if (editing?.via === 'cell' && document.activeElement !== cellEditor && document.activeElement !== fxInput) commitEdit(); }, 0); });

  function editorKey(e) {
    if (e.key === 'Enter') { e.preventDefault(); commitEdit(e.shiftKey ? -1 : 1, 0); }
    else if (e.key === 'Tab') { e.preventDefault(); commitEdit(0, e.shiftKey ? -1 : 1); }
    else if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); }
    else if (editing?.via === 'cell' && !canInsertRef() && cellEditor.selectionStart === cellEditor.value.length && ['ArrowUp', 'ArrowDown'].includes(e.key) && !cellEditor.value.startsWith('=')) {
      e.preventDefault(); commitEdit(e.key === 'ArrowUp' ? -1 : 1, 0);
    }
  }

  cellRef.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const [a, b] = cellRef.value.trim().toUpperCase().split(':');
    const p = parseAddr(a), q = b ? parseAddr(b) : p;
    if (!p || !q) { toast('Enter a cell like B7 or a range like A1:C9'); return; }
    active = { r: p.r, c: p.c }; anchor = { ...active };
    selectRange(p.r, p.c, q.r, q.c);
    ensureVisible(p.r, p.c);
    scroller.focus();
  });

  // ---- mouse ----
  let dragging = false;
  scroller.addEventListener('mousedown', (e) => {
    const td = e.target.closest('td[data-r]');
    const rowTh = e.target.closest('tbody th[data-r]');
    if (rowTh) {
      e.preventDefault();
      if (editing) commitEdit();
      const r = +rowTh.dataset.r;
      if (e.shiftKey) selectRange(Math.min(anchor.r, r), 0, Math.max(anchor.r, r), nCols() - 1);
      else { active = { r, c: 0 }; anchor = { r, c: 0 }; selectRange(r, 0, r, nCols() - 1); }
      scroller.focus();
      return;
    }
    if (!td) return;
    const r = +td.dataset.r, c = +td.dataset.c;
    if (editing && canInsertRef()) {
      e.preventDefault();
      const inp = activeInput();
      const pos = inp.selectionStart ?? inp.value.length;
      const ref = addr(r, c);
      if (refInsert) {
        inp.value = inp.value.slice(0, refInsert.start) + ref + inp.value.slice(refInsert.end);
      } else {
        inp.value = inp.value.slice(0, pos) + ref + inp.value.slice(pos);
      }
      const start = refInsert ? refInsert.start : pos;
      refInsert = { start, end: start + ref.length, anchor: { r, c } };
      inp.setSelectionRange(refInsert.end, refInsert.end);
      if (inp === cellEditor) fxInput.value = inp.value; else if (editing.via === 'cell') cellEditor.value = inp.value;
      dragging = 'ref';
      inp.focus();
      return;
    }
    if (editing) commitEdit(0, 0);
    e.preventDefault();
    scroller.focus({ preventScroll: true });
    if (e.shiftKey) { selectRange(anchor.r, anchor.c, r, c); }
    else { active = { r, c }; anchor = { r, c }; selectRange(r, c, r, c); }
    dragging = 'sel';
  });
  scroller.addEventListener('mousemove', (e) => {
    if (!dragging) return;
    const td = e.target.closest('td[data-r]');
    if (!td) return;
    const r = +td.dataset.r, c = +td.dataset.c;
    if (dragging === 'ref' && refInsert) {
      const inp = activeInput();
      const a = refInsert.anchor;
      const ref = a.r === r && a.c === c ? addr(r, c) : `${addr(Math.min(a.r, r), Math.min(a.c, c))}:${addr(Math.max(a.r, r), Math.max(a.c, c))}`;
      inp.value = inp.value.slice(0, refInsert.start) + ref + inp.value.slice(refInsert.end);
      refInsert.end = refInsert.start + ref.length;
      inp.setSelectionRange(refInsert.end, refInsert.end);
      if (inp === cellEditor) fxInput.value = inp.value; else if (editing?.via === 'cell') cellEditor.value = inp.value;
    } else if (dragging === 'sel') selectRange(anchor.r, anchor.c, r, c);
  });
  const stopDrag = () => { dragging = false; };
  window.addEventListener('mouseup', stopDrag);
  scroller.addEventListener('dblclick', (e) => {
    const td = e.target.closest('td[data-r]');
    if (td && !editing) { active = { r: +td.dataset.r, c: +td.dataset.c }; startEdit(); }
  });
  let raf = 0;
  scroller.addEventListener('scroll', () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; renderBody(); }); });

  // Touch: tap selects, double-tap edits (dblclick fires on most mobile browsers).

  function startColResize(e, c) {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX, startW = colW(c);
    const col = colgroup.children[c + 1];
    const move = (ev) => { const w = Math.max(30 * zf, startW + ev.clientX - startX); col.style.width = `${w}px`; sheet().colWidths ||= {}; sheet().colWidths[c] = Math.round(w / zf); };
    const up = () => { window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up); renderHead(); renderBody(true); frame.changed(); };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  // ---- keyboard ----
  scroller.addEventListener('keydown', (e) => {
    if (editing || e.target !== scroller) return;
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    const edge = e.shiftKey ? selEdge() : active;
    const mv = (dr, dc) => { e.preventDefault(); moveTo(edge.r + dr, edge.c + dc, e.shiftKey); };
    if (k === 'ArrowUp') mv(mod ? -edge.r : -1, 0);
    else if (k === 'ArrowDown') mv(mod ? Math.max(1, engine.usedBounds(si).maxR - edge.r) : 1, 0);
    else if (k === 'ArrowLeft') mv(0, mod ? -edge.c : -1);
    else if (k === 'ArrowRight') mv(0, mod ? Math.max(1, engine.usedBounds(si).maxC - edge.c) : 1);
    else if (k === 'PageDown') mv(Math.floor(scroller.clientHeight / ROWH), 0);
    else if (k === 'PageUp') mv(-Math.floor(scroller.clientHeight / ROWH), 0);
    else if (k === 'Home') { e.preventDefault(); moveTo(mod ? 0 : active.r, 0); }
    else if (k === 'Enter') { e.preventDefault(); moveTo(active.r + (e.shiftKey ? -1 : 1), active.c); }
    else if (k === 'Tab') { e.preventDefault(); moveTo(active.r, active.c + (e.shiftKey ? -1 : 1)); }
    else if (k === 'F2') { e.preventDefault(); startEdit(); }
    else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); clearSelection(); }
    else if (mod && k.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
    else if (mod && k.toLowerCase() === 'y') { e.preventDefault(); redo(); }
    else if (mod && k.toLowerCase() === 'b') { e.preventDefault(); toggleStyle('b'); }
    else if (mod && k.toLowerCase() === 'i') { e.preventDefault(); toggleStyle('i'); }
    else if (mod && k.toLowerCase() === 'u') { e.preventDefault(); toggleStyle('u'); }
    else if (mod && k.toLowerCase() === 'a') { e.preventDefault(); selectRange(0, 0, Math.max(engine.usedBounds(si).maxR, 0), Math.max(engine.usedBounds(si).maxC, 0)); }
    else if (mod && k.toLowerCase() === 'f') { e.preventDefault(); find(); }
    else if (mod && k.toLowerCase() === 's') { e.preventDefault(); frame.flush(); toast('Saved', 'success', 1200); }
    else if (k.length === 1 && !mod && !e.altKey) { e.preventDefault(); startEdit(k); }
  });

  function clearSelection() {
    const keys = selectionKeys(true).filter((k) => sheet().cells[k]);
    setCells(keys.map((key) => { const cell = sheet().cells[key]; return { key, after: cell.s ? { v: '', s: cell.s } : undefined }; }));
  }

  // ---- clipboard ----
  let internalClip = null;
  const offsetFormula = (f, dr, dc) => f.split('"').map((seg, i) => (i % 2 ? seg : seg.replace(/(?<![A-Za-z_\d!.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, d1, col, d2, row) => {
    const c = d1 ? colIndex(col) : colIndex(col) + dc;
    const r = d2 ? +row - 1 : +row - 1 + dr;
    if (c < 0 || r < 0) return '#REF!';
    return `${d1}${colName(c)}${d2}${r + 1}`;
  }))).join('"');

  function copySelection(cut) {
    const ub = engine.usedBounds(si);
    const r2 = Math.min(sel.r2, Math.max(ub.maxR, sel.r1)), c2 = Math.min(sel.c2, Math.max(ub.maxC, sel.c1));
    const rows = [];
    const raw = [];
    for (let r = sel.r1; r <= r2; r++) {
      const row = [], rawRow = [];
      for (let c = sel.c1; c <= c2; c++) {
        row.push(displayOf(engine, data, si, r, c).replace(/[\t\n]/g, ' '));
        rawRow.push(structuredClone(sheet().cells[addr(r, c)] || null));
      }
      rows.push(row.join('\t'));
      raw.push(rawRow);
    }
    const text = rows.join('\n');
    internalClip = { text, raw, r: sel.r1, c: sel.c1, cut, si };
    return text;
  }
  function pasteText(text) {
    const r0 = active.r, c0 = active.c;
    const changes = [];
    if (internalClip && text.replace(/\r/g, '') === internalClip.text) {
      internalClip.raw.forEach((row, i) => row.forEach((cell, j) => {
        let after = cell ? structuredClone(cell) : undefined;
        if (after && typeof after.v === 'string' && after.v.startsWith('=')) after.v = offsetFormula(after.v, r0 - internalClip.r, c0 - internalClip.c);
        changes.push({ key: addr(r0 + i, c0 + j), after });
      }));
      if (internalClip.cut && internalClip.si === si) {
        internalClip.raw.forEach((row, i) => row.forEach((_, j) => {
          const key = addr(internalClip.r + i, internalClip.c + j);
          if (!changes.some((c) => c.key === key)) changes.unshift({ key, after: undefined });
        }));
        internalClip = null;
      }
      setCells(changes);
      selectRange(r0, c0, r0 + (changes.length ? Math.max(...changes.map((c) => parseAddr(c.key).r)) - r0 : 0), c0 + (changes.length ? Math.max(...changes.map((c) => parseAddr(c.key).c)) - c0 : 0));
      return;
    }
    const rows = parseTSV(text);
    rows.forEach((row, i) => row.forEach((v, j) => {
      const key = addr(r0 + i, c0 + j);
      const prev = sheet().cells[key];
      changes.push({ key, after: v === '' && !prev?.s ? undefined : { ...(prev || {}), v } });
    }));
    setCells(changes);
    selectRange(r0, c0, r0 + rows.length - 1, c0 + Math.max(1, ...rows.map((r) => r.length)) - 1);
  }
  const gridFocused = () => scroller.contains(document.activeElement) && !editing;
  const onCopy = (e) => { if (!gridFocused()) return; e.preventDefault(); e.clipboardData.setData('text/plain', copySelection(false)); };
  const onCut = (e) => { if (!gridFocused()) return; e.preventDefault(); e.clipboardData.setData('text/plain', copySelection(true)); };
  const onPaste = (e) => { if (!gridFocused()) return; e.preventDefault(); pasteText(e.clipboardData.getData('text/plain') || ''); };
  document.addEventListener('copy', onCopy);
  document.addEventListener('cut', onCut);
  document.addEventListener('paste', onPaste);

  // ---- structure ops ----
  function shiftCells(axis, at, delta) {
    snapshotOp(() => {
      const cells = {};
      for (const [key, cell] of Object.entries(sheet().cells)) {
        const a = parseAddr(key);
        let { r, c } = a;
        const pos = axis === 'row' ? r : c;
        if (delta < 0 && pos >= at && pos < at - delta) continue;
        if (pos >= at) { if (axis === 'row') r += delta; else c += delta; }
        const nc = { ...cell };
        if (typeof nc.v === 'string' && nc.v.startsWith('=')) nc.v = shiftFormula(nc.v, { axis, at, delta });
        cells[addr(r, c)] = nc;
      }
      sheet().cells = cells;
      if (axis === 'col' && sheet().colWidths) {
        const w = {};
        for (const [k, v] of Object.entries(sheet().colWidths)) { const c = +k; if (delta < 0 && c >= at && c < at - delta) continue; w[c >= at ? c + delta : c] = v; }
        sheet().colWidths = w;
      }
    });
  }

  function sortBy(desc) {
    const ub = engine.usedBounds(si);
    let r1 = sel.r1, r2 = sel.r2, c1 = sel.c1, c2 = sel.c2;
    if (r1 === r2) { r1 = 0; r2 = ub.maxR; c1 = 0; c2 = ub.maxC; }
    r2 = Math.min(r2, ub.maxR); c2 = Math.min(c2, ub.maxC);
    if (r2 <= r1) { toast('Nothing to sort'); return; }
    const key = active.c;
    // Treat a first row of text above numbers as a header.
    const firstIsHeader = typeof engine.valueOf(si, r1, key) === 'string' && engine.valueOf(si, r1, key) !== '' && [...Array(r2 - r1)].some((_, i) => typeof engine.valueOf(si, r1 + 1 + i, key) === 'number') || (sel.r1 === sel.r2 && sheet().cells[addr(r1, key)]?.s?.b);
    if (firstIsHeader) r1++;
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const cells = [];
      for (let c = c1; c <= c2; c++) cells.push(sheet().cells[addr(r, c)]);
      rows.push({ v: engine.valueOf(si, r, key), cells });
    }
    rows.sort((a, b) => {
      const x = a.v, y = b.v;
      if (x === '' && y !== '') return 1;
      if (y === '' && x !== '') return -1;
      let d = typeof x === 'number' && typeof y === 'number' ? x - y : typeof x === 'number' ? -1 : typeof y === 'number' ? 1 : String(x).localeCompare(String(y), undefined, { numeric: true, sensitivity: 'base' });
      return desc ? -d : d;
    });
    snapshotOp(() => {
      rows.forEach((row, i) => row.cells.forEach((cell, j) => {
        const k = addr(r1 + i, c1 + j);
        if (cell) sheet().cells[k] = cell; else delete sheet().cells[k];
      }));
    });
    toast(`Sorted ${rows.length} rows by column ${colName(key)}${firstIsHeader ? ' (kept header row)' : ''}`);
  }

  function autoSum() {
    if (sel.r2 > sel.r1 && sel.c1 === sel.c2) {
      const target = { r: sel.r2 + 1, c: sel.c1 };
      setValue(target.r, target.c, `=SUM(${addr(sel.r1, sel.c1)}:${addr(sel.r2, sel.c2)})`);
      moveTo(target.r, target.c);
      return;
    }
    let r = active.r - 1;
    while (r >= 0 && typeof engine.valueOf(si, r, active.c) === 'number') r--;
    if (r === active.r - 1) { startEdit('=SUM()'); cellEditor.setSelectionRange(5, 5); return; }
    setValue(active.r, active.c, `=SUM(${addr(r + 1, active.c)}:${addr(active.r - 1, active.c)})`);
    moveTo(active.r + 1, active.c);
  }

  async function find() {
    const q = await promptText('Find', 'Search this sheet for', '');
    if (!q) return;
    const needle = q.toLowerCase();
    const keys = Object.keys(sheet().cells).map((k) => ({ k, ...parseAddr(k) })).sort((a, b) => a.r - b.r || a.c - b.c);
    const after = keys.filter((x) => x.r > active.r || (x.r === active.r && x.c > active.c));
    const hit = [...after, ...keys].find((x) => displayOf(engine, data, si, x.r, x.c).toLowerCase().includes(needle) || String(sheet().cells[x.k].v).toLowerCase().includes(needle));
    if (hit) moveTo(hit.r, hit.c); else toast('No matches');
  }

  // ---- sheets ----
  function renderTabs() {
    tabs.replaceChildren(
      h('button', { class: 'icon-btn', title: 'Add sheet', 'aria-label': 'Add sheet', html: icon('plus', 16), onclick: addSheet }),
      ...data.sheets.map((s, i) => {
        const b = h('button', { class: `sheet-tab${i === si ? ' active' : ''}` }, s.name);
        b.addEventListener('click', () => switchSheet(i));
        b.addEventListener('dblclick', () => renameSheet(i));
        b.addEventListener('contextmenu', (e) => { e.preventDefault(); sheetMenu(b, i); });
        return b;
      }),
      agg,
      zoomBox,
    );
  }
  function switchSheet(i) {
    if (editing) commitEdit();
    si = i;
    data.active = i;
    active = { r: 0, c: 0 }; anchor = { r: 0, c: 0 }; sel = { r1: 0, c1: 0, r2: 0, c2: 0 };
    scroller.scrollTop = 0; scroller.scrollLeft = 0;
    render();
    frame.changed();
  }
  function uniqueName(base) {
    let n = 1, name = base;
    while (data.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) name = `${base} ${++n}`;
    return name;
  }
  function addSheet() {
    data.sheets.push({ name: uniqueName(`Sheet${data.sheets.length + 1}`), cells: {}, colWidths: {} });
    switchSheet(data.sheets.length - 1);
  }
  async function renameSheet(i) {
    const n = await promptText('Rename sheet', 'Sheet name', data.sheets[i].name);
    const name = n?.trim().replace(/[\\/?*[\]:]/g, '').slice(0, 31);
    if (!name) return;
    if (data.sheets.some((s, j) => j !== i && s.name.toLowerCase() === name.toLowerCase())) { toast('A sheet with that name already exists', 'error'); return; }
    data.sheets[i].name = name;
    renderTabs();
    frame.changed();
  }
  function sheetMenu(anchorEl, i) {
    dropdown(anchorEl, [
      { label: 'Rename', action: () => renameSheet(i) },
      { label: 'Duplicate', action: () => { const c = structuredClone(data.sheets[i]); c.name = uniqueName(`${c.name} copy`); data.sheets.splice(i + 1, 0, c); switchSheet(i + 1); } },
      { label: 'Move left', disabled: i === 0, action: () => { const [s] = data.sheets.splice(i, 1); data.sheets.splice(i - 1, 0, s); switchSheet(i - 1); } },
      { label: 'Move right', disabled: i === data.sheets.length - 1, action: () => { const [s] = data.sheets.splice(i, 1); data.sheets.splice(i + 1, 0, s); switchSheet(i + 1); } },
      '-',
      { label: 'Delete', disabled: data.sheets.length === 1, action: async () => {
        if (!(await confirmBox('Delete sheet?', `"${data.sheets[i].name}" and its data will be removed.`, 'Delete', true))) return;
        data.sheets.splice(i, 1);
        undoStack.length = 0; redoStack.length = 0;
        switchSheet(Math.min(i, data.sheets.length - 1));
      } },
    ]);
  }

  // ---- toolbar ----
  const st = {};
  const tgl = (prop, label, title, style) => {
    const b = h('button', { class: 'tb', title, 'aria-label': title, type: 'button', style }, label);
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => toggleStyle(prop));
    st[prop] = b;
    return b;
  };
  const alignBtn = (a, ic, title) => { const b = tbBtn(ic, title, () => styleSelection({ align: sheet().cells[addr(active.r, active.c)]?.s?.align === a ? undefined : a }), { noLabel: true }); st[`align-${a}`] = b; return b; };
  const fmtSel = tbSelect(FORMATS, 'Number format', (v) => { styleSelection({ fmt: v || undefined }); scroller.focus(); }, '');
  fmtSel.style.width = '130px';
  const sizeSel = tbSelect(['', '10', '11', '12', '13', '14', '16', '18', '20', '24', '28', '32'].map((v) => ({ value: v, label: v || 'Size' })), 'Font size', (v) => { styleSelection({ size: v ? +v : undefined }); scroller.focus(); }, '');
  const colorBtn = tbColor('A', 'Text color', '#1f2328', (v) => styleSelection({ color: v }));
  const fillBtn = tbColor(icon('palette', 16), 'Fill color', '#fff2cc', (v) => styleSelection({ bg: v }));

  const insertBtn = tbBtn('plus', 'Insert rows / columns', () => dropdown(insertBtn, [
    { label: 'Insert row above', action: () => shiftCells('row', sel.r1, 1) },
    { label: 'Insert row below', action: () => shiftCells('row', sel.r2 + 1, 1) },
    { label: 'Insert column left', action: () => shiftCells('col', sel.c1, 1) },
    { label: 'Insert column right', action: () => shiftCells('col', sel.c2 + 1, 1) },
  ]), { text: 'Insert', big: true });
  const deleteBtn = tbBtn('trash', 'Delete rows / columns', () => dropdown(deleteBtn, [
    { label: `Delete row${sel.r2 > sel.r1 ? 's' : ''} ${sel.r1 + 1}${sel.r2 > sel.r1 ? `–${sel.r2 + 1}` : ''}`, action: () => shiftCells('row', sel.r2 + 1, -(sel.r2 - sel.r1 + 1)) },
    { label: `Delete column${sel.c2 > sel.c1 ? 's' : ''} ${colName(sel.c1)}${sel.c2 > sel.c1 ? `–${colName(sel.c2)}` : ''}`, action: () => shiftCells('col', sel.c2 + 1, -(sel.c2 - sel.c1 + 1)) },
    { label: 'Clear contents', action: clearSelection },
    { label: 'Clear formatting', action: () => setCells(selectionKeys(true).filter((k) => sheet().cells[k]?.s).map((key) => ({ key, after: { v: sheet().cells[key].v } }))) },
  ]), { big: true, text: 'Delete' });
  const sortBtn = tbBtn('sort', 'Sort', () => dropdown(sortBtn, [
    { label: `Sort A → Z by column ${colName(active.c)}`, action: () => sortBy(false) },
    { label: `Sort Z → A by column ${colName(active.c)}`, action: () => sortBy(true) },
  ]));
    const helpBtn = tbBtn('fx', 'All functions', () => modal({
    title: 'Supported functions', wide: true,
    body: h('div', { style: { lineHeight: 1.7, fontSize: '13px' } },
      h('p', {}, 'Start a cell with = to write a formula, for example =SUM(A1:A10) or =IF(B2>100,"High","Low"). You can reference other sheets, like =Sheet2!A1. While typing a formula, click cells to insert their references.'),
      h('code', {}, 'SUM AVERAGE MIN MAX COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF PRODUCT MEDIAN STDEV SUMPRODUCT ROUND ROUNDUP ROUNDDOWN INT MOD ABS SQRT POWER CEILING FLOOR LN LOG LOG10 EXP PI RAND RANDBETWEEN IF IFERROR IFNA AND OR NOT ISBLANK ISNUMBER ISTEXT ISERROR LEN UPPER LOWER PROPER TRIM LEFT RIGHT MID CONCAT CONCATENATE TEXTJOIN SUBSTITUTE REPLACE REPT FIND SEARCH VALUE TEXT EXACT TODAY NOW DATE YEAR MONTH DAY WEEKDAY DAYS VLOOKUP HLOOKUP INDEX MATCH CHOOSE ROWS COLUMNS')),
  }));

  const quickFn = (name) => {
    if (sel.r2 > sel.r1 && sel.c1 === sel.c2) {
      const target = { r: sel.r2 + 1, c: sel.c1 };
      setValue(target.r, target.c, `=${name}(${addr(sel.r1, sel.c1)}:${addr(sel.r2, sel.c2)})`);
      moveTo(target.r, target.c);
    } else if (sel.c2 > sel.c1 && sel.r1 === sel.r2) {
      const target = { r: sel.r1, c: sel.c2 + 1 };
      setValue(target.r, target.c, `=${name}(${addr(sel.r1, sel.c1)}:${addr(sel.r2, sel.c2)})`);
      moveTo(target.r, target.c);
    } else {
      startEdit(`=${name}(`);
    }
  };
  const copyCells = async (cut) => {
    const text = copySelection(cut);
    try { await navigator.clipboard.writeText(text); toast(cut ? 'Cut. Select a cell and paste.' : 'Copied', 'info', 1200); } catch { toast('Use Ctrl+C / Ctrl+X to copy', 'info'); }
    scroller.focus();
  };
  const pasteCells = async () => {
    try { const t = await navigator.clipboard.readText(); if (t) pasteText(t); } catch { toast('Use Ctrl+V to paste'); }
    scroller.focus();
  };
  const ins = (label, fn, ic = 'plus') => tbBtn(ic, label, () => { fn(); scroller.focus(); });
  const insRowAbove = () => shiftCells('row', sel.r1, 1);
  const insRowBelow = () => shiftCells('row', sel.r2 + 1, 1);
  const insColLeft = () => shiftCells('col', sel.c1, 1);
  const insColRight = () => shiftCells('col', sel.c2 + 1, 1);
  const delRows = () => shiftCells('row', sel.r2 + 1, -(sel.r2 - sel.r1 + 1));
  const delCols = () => shiftCells('col', sel.c2 + 1, -(sel.c2 - sel.c1 + 1));
  const clearFormats = () => setCells(selectionKeys(true).filter((k) => sheet().cells[k]?.s).map((key) => ({ key, after: { v: sheet().cells[key].v } })));
  insertBtn.classList.add('tb-big'); deleteBtn.classList.add('tb-big');
  insertBtn.querySelector('.tb-label').textContent = 'Insert';
  if (!deleteBtn.querySelector('.tb-label')) deleteBtn.append(h('span', { class: 'tb-label' }, 'Delete'));
  else deleteBtn.querySelector('.tb-label').textContent = 'Delete';

  function setZoom(z) {
    zf = Math.min(2, Math.max(0.5, Math.round(z * 10) / 10));
    ROWH = Math.round(BASE_ROWH * zf);
    HEADER_W = showHeadings ? Math.round(BASE_HEADER_W * zf) : 0;
    scroller.style.setProperty('--zf', String(zf));
    zoomSlider.value = String(Math.round(zf * 100));
    zoomPct.textContent = `${Math.round(zf * 100)}%`;
    if (editing) commitEdit();
    renderHead();
    renderBody(true);
  }
  zoomSlider.addEventListener('input', () => setZoom(+zoomSlider.value / 100));
  zoomPct.addEventListener('click', () => setZoom(1));
  const viewState = {
    grid: pref('muze-sheet-grid', 'on') === 'on',
    headings: showHeadings,
    formula: pref('muze-sheet-formula', 'on') === 'on',
  };
  const viewBtns = {};
  function applyView() {
    scroller.classList.toggle('no-grid', !viewState.grid);
    scroller.classList.toggle('no-headings', !viewState.headings);
    wrap.querySelector('.formula-bar').hidden = !viewState.formula;
    for (const [k, b] of Object.entries(viewBtns)) b.classList.toggle('on', viewState[k]);
  }
  function viewToggle(key, title, ic) {
    const b = tbBtn(ic, title, () => {
      viewState[key] = !viewState[key];
      setPref(`muze-sheet-${key}`, viewState[key] ? 'on' : 'off');
      if (key === 'headings') { showHeadings = viewState.headings; setZoom(zf); }
      applyView();
    });
    viewBtns[key] = b;
    return b;
  }
  async function toggleFullscreen() {
    try { if (document.fullscreenElement) await document.exitFullscreen(); else await root.requestFullscreen(); } catch { toast('Full screen is not available here'); }
  }

  frame.ribbon([
    { name: 'Home', groups: [
      [tbBtn('undo', 'Undo (Ctrl+Z)', undo), tbBtn('redo', 'Redo (Ctrl+Y)', redo)],
      [tbBtn('copy', 'Paste (Ctrl+V)', pasteCells, { big: true, text: 'Paste' }), tbBtn('scissors', 'Cut (Ctrl+X)', () => copyCells(true)), tbBtn('copy', 'Copy (Ctrl+C)', () => copyCells(false))],
      [tbRow(tbField('Size', sizeSel)),
        tbRow(tgl('b', 'B', 'Bold (Ctrl+B)', { fontWeight: 800 }),
          tgl('i', 'I', 'Italic (Ctrl+I)', { fontStyle: 'italic', fontFamily: 'Georgia, serif' }),
          tgl('u', 'U', 'Underline (Ctrl+U)', { textDecoration: 'underline' }),
          colorBtn, fillBtn)],
      [tbRow(alignBtn('left', 'alignL', 'Align left'), alignBtn('center', 'alignC', 'Center'), alignBtn('right', 'alignR', 'Align right')),
        tbRow(tbBtn(null, 'Bold header row', () => { const keep = sel; selectRange(0, 0, 0, Math.max(0, engine.usedBounds(si).maxC)); styleSelection({ b: true, bg: '#e0e7ff' }); sel = keep; paintSelection(); }, { text: 'Header style' }))],
      [tbField('Number', fmtSel),
        tbRow(tbBtn(null, 'Currency format', () => styleSelection({ fmt: 'cur:₦' }), { text: '₦' }), tbBtn(null, 'Dollar format', () => styleSelection({ fmt: 'cur:$' }), { text: '$' }),
          tbBtn(null, 'Percent format', () => styleSelection({ fmt: 'pct' }), { text: '%' }), tbBtn(null, 'Thousands separator', () => styleSelection({ fmt: 'num' }), { text: '1,000' }))],
      [insertBtn, deleteBtn],
      [tbBtn(null, 'AutoSum', autoSum, { big: true, text: 'Σ AutoSum' }), sortBtn, tbBtn('search', 'Find (Ctrl+F)', find)],
    ] },
    { name: 'Insert', groups: [
      [ins('Row above', insRowAbove), ins('Row below', insRowBelow)],
      [ins('Column left', insColLeft), ins('Column right', insColRight)],
      [tbBtn('sheet', 'New sheet', addSheet, { big: true })],
      [tbBtn('fx', 'Function', () => startEdit('='), { big: true })],
    ] },
    { name: 'Formulas', groups: [
      [tbBtn(null, 'AutoSum', autoSum, { big: true, text: 'Σ AutoSum' })],
      [tbBtn(null, 'Sum of selection', () => quickFn('SUM'), { text: 'SUM' }), tbBtn(null, 'Average of selection', () => quickFn('AVERAGE'), { text: 'AVERAGE' })],
      [tbBtn(null, 'Count numbers', () => quickFn('COUNT'), { text: 'COUNT' }), tbBtn(null, 'Largest value', () => quickFn('MAX'), { text: 'MAX' })],
      [tbBtn(null, 'Smallest value', () => quickFn('MIN'), { text: 'MIN' }), tbBtn(null, 'If condition', () => startEdit('=IF('), { text: 'IF' })],
      [tbBtn(null, 'Look up a value', () => startEdit('=VLOOKUP('), { text: 'VLOOKUP' }), tbBtn(null, 'Today\'s date', () => startEdit('=TODAY()'), { text: 'TODAY' })],
      [helpBtn],
    ] },
    { name: 'Data', groups: [
      [tbBtn('sort', 'Sort A to Z', () => sortBy(false)), tbBtn('sort', 'Sort Z to A', () => sortBy(true))],
      [tbBtn('search', 'Find (Ctrl+F)', find, { big: true })],
      [tbBtn('eraser', 'Clear contents', clearSelection), tbBtn('eraser', 'Clear formatting', clearFormats)],
      [tbBtn('trash', 'Delete rows', delRows), tbBtn('trash', 'Delete columns', delCols)],
    ] },
    { name: 'View', groups: [
      [tbBtn('zoomIn', 'Zoom in', () => setZoom(zf + 0.1)), tbBtn('zoomOut', 'Zoom out', () => setZoom(zf - 0.1))],
      [tbBtn('pageSingle', 'Actual size', () => setZoom(1), { big: true, text: '100%' })],
      [viewToggle('grid', 'Gridlines', 'table'), viewToggle('headings', 'Headings (A, B, C / 1, 2, 3)', 'sheet')],
      [viewToggle('formula', 'Formula bar', 'fx'), tbBtn('fullscreen', 'Full screen', toggleFullscreen)],
      [nightModeBtn()],
    ] },
  ]);
  function tbText(label, title, onclick, style) {
    const b = h('button', { class: 'tb', title, 'aria-label': title, type: 'button', style }, label);
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', onclick);
    return b;
  }
  function updateToolbarState() {
    const s = sheet().cells[addr(active.r, active.c)]?.s || {};
    st.b?.classList.toggle('on', !!s.b);
    st.i?.classList.toggle('on', !!s.i);
    st.u?.classList.toggle('on', !!s.u);
    for (const a of ['left', 'center', 'right']) st[`align-${a}`]?.classList.toggle('on', s.align === a);
    fmtSel.value = s.fmt || '';
    sizeSel.value = s.size ? String(s.size) : '';
  }

  // ---- go ----
  applyView();
  render();
  setTimeout(() => { renderBody(true); scroller.focus(); }, 0);
  const ro = new ResizeObserver(() => renderBody());
  ro.observe(scroller);

  return {
    flush: () => { if (editing) commitEdit(); return frame.flush(); },
    destroy() {
      if (editing) commitEdit();
      ro.disconnect();
      window.removeEventListener('mouseup', stopDrag);
      document.removeEventListener('copy', onCopy);
      document.removeEventListener('cut', onCut);
      document.removeEventListener('paste', onPaste);
      frame.destroy();
    },
  };
}

function parseTSV(text) {
  text = text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
  const rows = [];
  let row = [], cur = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; }
      else cur += ch;
    } else if (ch === '"' && cur === '') q = true;
    else if (ch === '\t') { row.push(cur); cur = ''; }
    else if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; }
    else cur += ch;
  }
  row.push(cur);
  rows.push(row);
  return rows;
}
