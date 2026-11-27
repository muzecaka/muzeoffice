// Document editor (Word-like): rich text on a page, opens/saves .docx, exports to many formats.

import { h, $$, uid, readAs, extOf, pickFiles, blobToDataURL, modal, promptText, confirmBox, toast, dropdown, escapeHtml, sanitizeFileName } from '../util.js';
import { icon } from '../icons.js';
import { editorFrame, tbBtn, tbSep, tbSelect, tbColor, tbRow, tbField, nightModeBtn } from './chrome.js';
import { htmlToIR, mdToHtml } from '../convert/ir.js';

export const create = () => ({ html: '<p><br></p>' });

/** Strips anything active (scripts, handlers, frames) from untrusted HTML. */
export function sanitizeHtml(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,iframe,object,embed,link,meta,base,form,input,button,textarea,select,style,noscript,frame,frameset,svg').forEach((n) => n.remove());
  doc.querySelectorAll('*').forEach((el) => {
    for (const a of [...el.attributes]) {
      const n = a.name.toLowerCase();
      if (n.startsWith('on') || n === 'srcdoc' || n === 'formaction') el.removeAttribute(a.name);
      else if ((n === 'href' || n === 'src' || n === 'xlink:href') && /^\s*(javascript|vbscript|data:text\/html)/i.test(a.value)) el.removeAttribute(a.name);
    }
  });
  return doc.body.innerHTML;
}

export async function importFile(file) {
  const ext = extOf(file.name);
  let html;
  if (ext === 'docx') {
    const { docxToHtml } = await import('../convert/readers.js');
    html = await docxToHtml(await readAs(file));
  } else if (ext === 'md' || ext === 'markdown') html = mdToHtml(await readAs(file, 'text'));
  else if (ext === 'html' || ext === 'htm') html = await readAs(file, 'text');
  else html = (await readAs(file, 'text')).replace(/\r\n?/g, '\n').split(/\n\s*\n/).map((p) => `<p>${escapeHtml(p).replace(/\n/g, '<br>')}</p>`).join('');
  return { html: sanitizeHtml(html) || '<p><br></p>' };
}

async function exportAs(html, name, ext) {
  const { writeDocx, writePdf, writeHtml, writeTxt, writeMd, writeSpreadsheet, writePptx } = await import('../convert/writers.js');
  const ir = await htmlToIR(html, name);
  const fn = { docx: writeDocx, pdf: writePdf, html: writeHtml, txt: writeTxt, md: writeMd, pptx: writePptx, xlsx: (x) => writeSpreadsheet(x, 'xlsx') }[ext];
  return { blob: await fn(ir), name: `${sanitizeFileName(name)}.${ext}` };
}

/** Document tabs (like Google Docs). Older files without tabs become a single tab. */
export function docTabs(data) {
  if (Array.isArray(data?.tabs) && data.tabs.length) return data.tabs;
  return [{ id: 't1', title: 'Tab 1', html: data?.html || '<p><br></p>' }];
}

/** The whole document as one HTML: with several tabs, each starts on a new page under its title. */
export function docHtml(data) {
  const tabs = docTabs(data);
  if (tabs.length === 1) return tabs[0].html;
  return tabs.map((t, i) => `${i ? '<hr class="page-break">' : ''}<h1>${escapeHtml(t.title)}</h1>${t.html}`).join('');
}

export const download = (record) => exportAs(docHtml(record.data), record.name, 'docx');

const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Garamond', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Courier New', 'Segoe UI'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 60, 72];

export async function mount(root, record, app) {
  const page = h('div', { class: 'page', contentEditable: 'true', spellcheck: true, role: 'textbox', 'aria-multiline': 'true', 'aria-label': 'Document', 'data-placeholder': 'Start typing your document…' });
  const updateEmpty = () => page.classList.toggle('is-empty', !page.textContent.trim() && !page.querySelector('img, table, hr, li'));
  const tabs = docTabs(record.data).map((t) => ({ ...t }));
  let activeTab = tabs.find((t) => t.id === record.data.activeTab) || tabs[0];
  page.innerHTML = sanitizeHtml(activeTab.html || '<p><br></p>');
  const syncTab = () => { activeTab.html = page.innerHTML; };
  const fullHtml = () => { syncTab(); return docHtml({ tabs }); };
  const scroller = h('div', { class: 'doc-scroll' }, page);
  const stats = h('span', { class: 'ds-stats' });
  const sidebar = h('aside', { class: 'doc-tabs', 'aria-label': 'Document tabs' });
  const openTabsBtn = h('button', { class: 'doc-tabs-open', title: 'Show document tabs', 'aria-label': 'Show document tabs', html: icon('list', 18) });
  const statusBar = h('div', { class: 'doc-status' });

  const frame = editorFrame(root, record, app, {
    getData: () => { syncTab(); return { html: tabs[0].html, tabs: tabs.map(({ id, title, html }) => ({ id, title, html })), activeTab: activeTab.id }; },
    exports: [
      { label: 'Word document', ext: 'docx', run: () => exportAs(fullHtml(), record.name, 'docx') },
      { label: 'PDF', ext: 'pdf', run: () => exportAs(fullHtml(), record.name, 'pdf') },
      '-',
      { label: 'PowerPoint (slides from headings)', ext: 'pptx', run: () => exportAs(fullHtml(), record.name, 'pptx') },
      { label: 'Excel (tables & text)', ext: 'xlsx', run: () => exportAs(fullHtml(), record.name, 'xlsx') },
      '-',
      { label: 'Web page', ext: 'html', run: () => exportAs(fullHtml(), record.name, 'html') },
      { label: 'Markdown', ext: 'md', run: () => exportAs(fullHtml(), record.name, 'md') },
      { label: 'Plain text', ext: 'txt', run: () => exportAs(fullHtml(), record.name, 'txt') },
    ],
    actions: [h('button', { class: 'icon-btn', title: 'Print or save as PDF with exact layout', 'aria-label': 'Print', html: icon('print'), onclick: () => window.print() })],
  });
  frame.body.classList.add('word-body');
  frame.body.append(sidebar, openTabsBtn, scroller, statusBar);

  // ---- commands ----
  let savedRange = null;
  const saveSel = () => {
    const sel = getSelection();
    if (sel.rangeCount && page.contains(sel.anchorNode)) savedRange = sel.getRangeAt(0).cloneRange();
  };
  const restoreSel = () => {
    if (!savedRange) { page.focus(); return; }
    page.focus();
    const sel = getSelection();
    sel.removeAllRanges();
    sel.addRange(savedRange);
  };
  const exec = (cmd, val = null, css = false) => {
    restoreSel();
    document.execCommand('styleWithCSS', false, css);
    document.execCommand(cmd, false, val);
    document.execCommand('styleWithCSS', false, false);
    saveSel();
    updateState();
    frame.changed();
  };
  const insertHtml = (html) => exec('insertHTML', html);

  const setFontSize = (pt) => {
    restoreSel();
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    for (const f of $$('font[size="7"]', page)) {
      const span = h('span', { style: { fontSize: `${pt}pt` } });
      span.append(...f.childNodes);
      f.replaceWith(span);
    }
    saveSel();
    frame.changed();
  };

  const blockSel = tbSelect([
    { value: 'p', label: 'Normal text' }, { value: 'h1', label: 'Heading 1' }, { value: 'h2', label: 'Heading 2' },
    { value: 'h3', label: 'Heading 3' }, { value: 'h4', label: 'Heading 4' }, { value: 'blockquote', label: 'Quote' }, { value: 'pre', label: 'Code' },
  ], 'Paragraph style', (v) => exec('formatBlock', `<${v}>`), 'p');
  blockSel.style.width = '128px';
  const fontSel = tbSelect(FONTS, 'Font', (v) => exec('fontName', v), 'Calibri');
  fontSel.style.width = '130px';
  const sizeSel = tbSelect(SIZES.map(String), 'Font size', (v) => setFontSize(+v), '11');

  const stateBtns = {};
  const toggle = (cmd, label, title, style) => {
    const b = h('button', { class: 'tb', title, 'aria-label': title, type: 'button', style }, label);
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => exec(cmd));
    stateBtns[cmd] = b;
    return b;
  };
  const alignBtns = {
    justifyLeft: tbBtn('alignL', 'Align left', () => exec('justifyLeft'), { noLabel: true }),
    justifyCenter: tbBtn('alignC', 'Center', () => exec('justifyCenter'), { noLabel: true }),
    justifyRight: tbBtn('alignR', 'Align right', () => exec('justifyRight'), { noLabel: true }),
    justifyFull: tbBtn('alignJ', 'Justify', () => exec('justifyFull'), { noLabel: true }),
  };
  const ulBtn = tbBtn('list', 'Bulleted list', () => exec('insertUnorderedList'), { noLabel: true });
  const olBtn = tbBtn('listOl', 'Numbered list', () => exec('insertOrderedList'), { noLabel: true });

  const tableBtn = tbBtn('table', 'Table', () => {
    const cell = currentCell();
    dropdown(tableBtn, [
      { label: 'Insert table…', action: insertTable },
      '-',
      { label: 'Insert row above', disabled: !cell, action: () => tableOp('rowAbove') },
      { label: 'Insert row below', disabled: !cell, action: () => tableOp('rowBelow') },
      { label: 'Insert column left', disabled: !cell, action: () => tableOp('colLeft') },
      { label: 'Insert column right', disabled: !cell, action: () => tableOp('colRight') },
      '-',
      { label: 'Delete row', disabled: !cell, action: () => tableOp('delRow') },
      { label: 'Delete column', disabled: !cell, action: () => tableOp('delCol') },
      { label: 'Delete table', disabled: !cell, action: () => tableOp('delTable') },
    ]);
  }, { big: true });

  const linkBtn = tbBtn('link', 'Link (Ctrl+K)', async () => {
    saveSel();
    const url = await promptText('Insert link', 'Web address', 'https://');
    if (url && url !== 'https://') {
      if (savedRange?.collapsed) insertHtml(`<a href="${escapeHtml(url)}">${escapeHtml(url)}</a>`);
      else exec('createLink', url);
    }
  });
  const insertPicture = async () => {
    saveSel();
    const [f] = await pickFiles({ accept: 'image/*' });
    if (f) insertHtml(`<img src="${await blobToDataURL(f)}" style="max-width:100%">`);
  };
  const pasteText = async () => {
    try { const t = await navigator.clipboard.readText(); if (t) exec('insertText', t); }
    catch { toast('Use Ctrl+V (or long-press, then Paste) to paste'); }
  };
  let zoom = 1;
  const setZoom = (z) => { zoom = Math.min(2, Math.max(0.5, Math.round(z * 100) / 100)); page.style.zoom = String(zoom); zoomSlider.value = String(Math.round(zoom * 100)); zoomPct.textContent = `${Math.round(zoom * 100)}%`; };
  const wordCount = () => {
    const text = page.innerText || '';
    modal({
      title: 'Word count',
      body: h('table', { class: 'matrix' },
        [['Words', (text.match(/\S+/g) || []).length], ['Characters (no spaces)', text.replace(/\s/g, '').length], ['Characters (with spaces)', text.replace(/\n/g, '').length],
          ['Paragraphs', page.querySelectorAll('p, h1, h2, h3, h4, li').length], ['Tables', page.querySelectorAll('table').length], ['Images', page.querySelectorAll('img').length]]
          .map(([k, v]) => h('tr', {}, h('td', {}, k), h('td', { style: { textAlign: 'right', fontWeight: 600 } }, Number(v).toLocaleString())))),
    });
  };
  const heading = (tag, label) => tbBtn(null, label, () => exec('formatBlock', `<${tag}>`), { text: label });
  const findBtn = () => tbBtn('search', 'Find & replace (Ctrl+H)', findReplace, { big: true, text: 'Find & Replace' });

  frame.ribbon([
    { name: 'Home', groups: [
      [tbBtn('undo', 'Undo (Ctrl+Z)', () => exec('undo')), tbBtn('redo', 'Redo (Ctrl+Y)', () => exec('redo'))],
      [tbBtn('copy', 'Paste text', pasteText, { big: true, text: 'Paste' }), tbBtn('scissors', 'Cut (Ctrl+X)', () => exec('cut')), tbBtn('copy', 'Copy (Ctrl+C)', () => exec('copy'))],
      [tbRow(fontSel, sizeSel),
        tbRow(toggle('bold', 'B', 'Bold (Ctrl+B)', { fontWeight: 800 }),
          toggle('italic', 'I', 'Italic (Ctrl+I)', { fontStyle: 'italic', fontFamily: 'Georgia, serif' }),
          toggle('underline', 'U', 'Underline (Ctrl+U)', { textDecoration: 'underline' }),
          toggle('strikeThrough', 'S', 'Strikethrough', { textDecoration: 'line-through' }),
          tbColor('A', 'Font color', '#1f2328', (v) => exec('foreColor', v, true)),
          tbColor('<span style="background:#fde047;color:#111;padding:0 3px;border-radius:2px">ab</span>', 'Highlight', '#fde047', (v) => exec('hiliteColor', v, true)))],
      [tbRow(alignBtns.justifyLeft, alignBtns.justifyCenter, alignBtns.justifyRight, alignBtns.justifyFull),
        tbRow(ulBtn, olBtn, tbBtn('outdent', 'Decrease indent', () => exec('outdent'), { noLabel: true }), tbBtn('indent', 'Increase indent', () => exec('indent'), { noLabel: true }))],
      [tbField('Style', blockSel), tbRow(heading('h1', 'Heading 1'), heading('h2', 'Heading 2'), heading('p', 'Normal'))],
      [findBtn(), tbBtn('eraser', 'Clear formatting', () => { exec('removeFormat'); exec('formatBlock', '<p>'); }, { big: true, text: 'Clear Format' })],
    ] },
    { name: 'Insert', groups: [
      [tableBtn, tbBtn('image', 'Picture', insertPicture, { big: true })],
      [linkBtn, tbBtn('pagebreak', 'Page break', () => insertHtml('<hr class="page-break"><p><br></p>'))],
      [tbBtn('sign', 'Signature: draw, type or upload your signature', async () => {
        saveSel();
        const { getSignature } = await import('../lib/signature.js');
        const sig = await getSignature();
        if (sig) { insertHtml(`<img src="${sig}" alt="Signature" style="height:64px;width:auto">`); toast('Signature added. Click it to resize.', 'success'); }
      }, { big: true, text: 'Signature' })],
      [tbBtn('line', 'Horizontal line', () => exec('insertHorizontalRule')), tbBtn('text', 'Date & time', () => exec('insertText', new Date().toLocaleString()))],
      [tbBtn('list', 'Bulleted list', () => exec('insertUnorderedList')), tbBtn('listOl', 'Numbered list', () => exec('insertOrderedList'))],
    ] },
    { name: 'Review', groups: [
      [findBtn(), tbBtn('doc', 'Word count', wordCount, { big: true })],
      [tbBtn('check', 'Spell check on/off', () => { page.spellcheck = !page.spellcheck; toast(`Spell check ${page.spellcheck ? 'on' : 'off'}`); }, { big: true, text: 'Spell Check' })],
    ] },
    { name: 'View', groups: [
      [tbBtn('zoomIn', 'Zoom in', () => setZoom(zoom + 0.1)), tbBtn('zoomOut', 'Zoom out', () => setZoom(zoom - 0.1))],
      [tbBtn('fit', 'Actual size', () => setZoom(1), { big: true, text: '100%' })],
      [tbBtn('print', 'Print or save as PDF', () => window.print(), { big: true, text: 'Print' })],
      [tbBtn('doc', 'Page layout', () => setLayout('page')), tbBtn('open', 'Web layout (full width)', () => setLayout('web'), { text: 'Web layout' })],
      [tbBtn('list', 'Show or hide document tabs', () => setSidebar(!sidebarOpen), { big: true, text: 'Document Tabs' }), tbBtn('fit', 'Read mode', () => toggleRead(), { big: true, text: 'Read Mode' })],
      [nightModeBtn()],
    ] },
  ]);

  // ---- tables ----
  function currentCell() {
    const sel = getSelection();
    let n = sel.anchorNode || savedRange?.startContainer;
    while (n && n !== page) { if (n.nodeName === 'TD' || n.nodeName === 'TH') return n; n = n.parentNode; }
    return null;
  }
  async function insertTable() {
    saveSel();
    const rows = h('input', { class: 'input', type: 'number', value: '3', min: '1', max: '100' });
    const cols = h('input', { class: 'input', type: 'number', value: '3', min: '1', max: '20' });
    const header = h('input', { type: 'checkbox', checked: true });
    const ok = await modal({
      title: 'Insert table',
      body: h('div', {}, h('div', { class: 'row' }, h('label', { class: 'field', style: { flex: 1 } }, h('span', {}, 'Rows'), rows), h('label', { class: 'field', style: { flex: 1 } }, h('span', {}, 'Columns'), cols)),
        h('label', { class: 'row' }, header, 'Header row')),
      actions: [{ label: 'Cancel', value: false }, { label: 'Insert', primary: true, value: true }],
    });
    if (!ok) return;
    const r = Math.max(1, Math.min(100, +rows.value || 3)), c = Math.max(1, Math.min(20, +cols.value || 3));
    let html = '<table>';
    for (let i = 0; i < r; i++) html += '<tr>' + Array.from({ length: c }, () => (i === 0 && header.checked ? '<th><br></th>' : '<td><br></td>')).join('') + '</tr>';
    insertHtml(html + '</table><p><br></p>');
  }
  function tableOp(op) {
    const cell = currentCell();
    if (!cell) return;
    const tr = cell.parentElement;
    const table = cell.closest('table');
    const idx = cell.cellIndex;
    const mkRow = () => { const r = tr.cloneNode(false); for (let i = 0; i < tr.cells.length; i++) r.append(h('td', {}, h('br'))); return r; };
    if (op === 'rowAbove') tr.before(mkRow());
    else if (op === 'rowBelow') tr.after(mkRow());
    else if (op === 'colLeft' || op === 'colRight') for (const row of table.rows) { const ref = row.cells[Math.min(idx, row.cells.length - 1)]; const n = h(ref?.tagName === 'TH' ? 'th' : 'td', {}, h('br')); if (op === 'colLeft') ref.before(n); else ref.after(n); }
    else if (op === 'delRow') { tr.remove(); if (!table.rows.length) table.remove(); }
    else if (op === 'delCol') { for (const row of [...table.rows]) row.cells[idx]?.remove(); if (!table.rows[0]?.cells.length) table.remove(); }
    else if (op === 'delTable') table.remove();
    frame.changed();
  }

  // ---- find & replace ----
  async function findReplace() {
    saveSel();
    const find = h('input', { class: 'input' });
    const repl = h('input', { class: 'input' });
    const cs = h('input', { type: 'checkbox' });
    const info = h('p', { class: 'muted' }, '');
    const count = () => {
      if (!find.value) { info.textContent = ''; return; }
      const re = new RegExp(find.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), cs.checked ? 'g' : 'gi');
      info.textContent = `${(page.textContent.match(re) || []).length} match(es)`;
    };
    find.addEventListener('input', count);
    cs.addEventListener('change', count);
    const res = await modal({
      title: 'Find & replace',
      body: h('div', {}, h('label', { class: 'field' }, h('span', {}, 'Find'), find), h('label', { class: 'field' }, h('span', {}, 'Replace with'), repl), h('label', { class: 'row' }, cs, 'Match case'), info),
      actions: [{ label: 'Close', value: null }, { label: 'Replace all', primary: true, value: 'all' }],
      onOpen: () => find.focus(),
    });
    if (res !== 'all' || !find.value) return;
    const re = new RegExp(find.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), cs.checked ? 'g' : 'gi');
    let n = 0;
    const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    for (const t of nodes) {
      const v = t.nodeValue.replace(re, () => { n++; return repl.value; });
      if (v !== t.nodeValue) t.nodeValue = v;
    }
    toast(n ? `Replaced ${n} occurrence(s)` : 'No matches found');
    if (n) frame.changed();
  }

  // ---- image sizing popover ----
  let imgPop = null;
  const closeImgPop = () => { imgPop?.remove(); imgPop = null; };
  page.addEventListener('click', (e) => {
    closeImgPop();
    if (e.target.tagName !== 'IMG') return;
    const img = e.target;
    const r = img.getBoundingClientRect();
    imgPop = h('div', { class: 'menu', style: { display: 'flex', gap: '4px', padding: '4px', minWidth: '0', left: `${r.left}px`, top: `${Math.max(8, r.top - 46)}px` } },
      ...[25, 50, 75, 100].map((p) => h('button', { class: 'btn', style: { height: '30px', padding: '0 8px' }, onclick: () => { img.style.width = `${p}%`; img.style.height = 'auto'; img.removeAttribute('width'); img.removeAttribute('height'); closeImgPop(); frame.changed(); } }, `${p}%`)),
      h('button', { class: 'btn', style: { height: '30px', padding: '0 8px' }, onclick: () => { img.remove(); closeImgPop(); frame.changed(); }, html: icon('trash', 16) }));
    document.body.append(imgPop);
  });
  scroller.addEventListener('scroll', closeImgPop);

  // ---- state & events ----
  function updateState() {
    for (const [cmd, b] of Object.entries(stateBtns)) { try { b.classList.toggle('on', document.queryCommandState(cmd)); } catch { /* ignore */ } }
    for (const [cmd, b] of Object.entries(alignBtns)) { try { b.classList.toggle('on', document.queryCommandState(cmd)); } catch { /* ignore */ } }
    try {
      ulBtn.classList.toggle('on', document.queryCommandState('insertUnorderedList'));
      olBtn.classList.toggle('on', document.queryCommandState('insertOrderedList'));
      const block = String(document.queryCommandValue('formatBlock') || 'p').toLowerCase().replace(/[<>]/g, '');
      blockSel.value = ['h1', 'h2', 'h3', 'h4', 'blockquote', 'pre'].includes(block) ? block : 'p';
      const font = String(document.queryCommandValue('fontName') || '').split(',')[0].replace(/["']/g, '').trim();
      if (FONTS.includes(font)) fontSel.value = font;
    } catch { /* ignore */ }
    const sel = getSelection();
    const node = sel.anchorNode?.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode;
    if (node && page.contains(node)) {
      const pt = Math.round(parseFloat(getComputedStyle(node).fontSize) * 0.75);
      if (SIZES.includes(pt)) sizeSel.value = String(pt);
    }
  }
  const onSelChange = () => { if (page.contains(getSelection().anchorNode)) { saveSel(); updateState(); } };
  document.addEventListener('selectionchange', onSelChange);

  const updateStats = () => {
    const text = page.innerText || '';
    const words = (text.match(/\S+/g) || []).length;
    const tabInfo = tabs.length > 1 ? `${activeTab.title} (${tabs.indexOf(activeTab) + 1} of ${tabs.length}) · ` : '';
    stats.textContent = `${tabInfo}${words.toLocaleString()} words · ${text.replace(/\s/g, '').length.toLocaleString()} characters`;
  };

  // ---- document tabs ----
  let sidebarOpen = (() => { try { return localStorage.getItem('muze-doc-tabs') !== 'off'; } catch { return true; } })() && window.innerWidth > 760;
  function setSidebar(open) {
    sidebarOpen = open;
    try { localStorage.setItem('muze-doc-tabs', open ? 'on' : 'off'); } catch { /* ignore */ }
    frame.body.classList.toggle('tabs-open', open);
    renderSidebar();
  }
  function renderSidebar() {
    openTabsBtn.hidden = sidebarOpen;
    sidebar.hidden = !sidebarOpen;
    if (!sidebarOpen) return;
    sidebar.replaceChildren(
      h('div', { class: 'dt-head' },
        h('button', { class: 'icon-btn', title: 'Hide document tabs', 'aria-label': 'Hide document tabs', html: icon('back', 18), onclick: () => setSidebar(false) }),
        h('span', {}, 'Document tabs'),
        h('button', { class: 'icon-btn', title: 'Add tab', 'aria-label': 'Add tab', html: icon('plus', 18), onclick: addTab })),
      ...tabs.map((t, i) => {
        const more = h('button', { class: 'dt-more', title: 'Tab options', 'aria-label': `Options for ${t.title}`, html: icon('more', 16) });
        more.addEventListener('click', (e) => {
          e.stopPropagation();
          dropdown(more, [
            { label: 'Rename', icon: icon('text', 16), action: () => renameTab(t) },
            { label: 'Duplicate', icon: icon('copy', 16), action: () => duplicateTab(t) },
            { label: 'Move up', icon: icon('up', 16), disabled: i === 0, action: () => moveTab(i, -1) },
            { label: 'Move down', icon: icon('down', 16), disabled: i === tabs.length - 1, action: () => moveTab(i, 1) },
            '-',
            { label: 'Delete', icon: icon('trash', 16), disabled: tabs.length === 1, action: () => deleteTab(t) },
          ]);
        });
        const row = h('div', { class: `dt-item${t === activeTab ? ' active' : ''}`, role: 'button', tabindex: 0, title: t.title },
          h('span', { html: icon('doc', 16) }), h('span', { class: 'dt-name' }, t.title), more);
        row.addEventListener('click', () => switchTab(t));
        row.addEventListener('dblclick', () => renameTab(t));
        row.addEventListener('keydown', (e) => { if (e.key === 'Enter') switchTab(t); });
        return row;
      }));
  }
  function switchTab(t) {
    if (t === activeTab) return;
    syncTab();
    activeTab = t;
    page.innerHTML = sanitizeHtml(t.html || '<p><br></p>');
    updateEmpty();
    scroller.scrollTop = 0;
    renderSidebar();
    updateStats();
    frame.changed();
    if (window.innerWidth <= 760) setSidebar(false);
    page.focus();
  }
  function addTab() {
    syncTab();
    let n = tabs.length + 1;
    while (tabs.some((x) => x.title === `Tab ${n}`)) n++;
    const t = { id: uid(), title: `Tab ${n}`, html: '<p><br></p>' };
    tabs.splice(tabs.indexOf(activeTab) + 1, 0, t);
    switchTab(t);
  }
  async function renameTab(t) {
    const name = await promptText('Rename tab', 'Tab name', t.title, { rename: true });
    if (!name?.trim()) return;
    t.title = name.trim().slice(0, 80);
    renderSidebar(); updateStats(); frame.changed();
  }
  function duplicateTab(t) {
    syncTab();
    const c = { id: uid(), title: `${t.title} (copy)`, html: t.html };
    tabs.splice(tabs.indexOf(t) + 1, 0, c);
    switchTab(c);
  }
  function moveTab(i, d) {
    const [t] = tabs.splice(i, 1);
    tabs.splice(i + d, 0, t);
    renderSidebar(); updateStats(); frame.changed();
  }
  async function deleteTab(t) {
    if (tabs.length === 1) return;
    if (!(await confirmBox('Delete tab?', `"${t.title}" and its content will be removed from this document.`, 'Delete', true))) return;
    const i = tabs.indexOf(t);
    tabs.splice(i, 1);
    if (t === activeTab) { activeTab = null; switchTab(tabs[Math.max(0, i - 1)]); }
    else { renderSidebar(); updateStats(); frame.changed(); }
  }
  openTabsBtn.addEventListener('click', () => setSidebar(true));

  // ---- status bar: layout, read mode, zoom (like WPS) ----
  let layout = 'page';
  function setLayout(l) { layout = l; page.classList.toggle('web', l === 'web'); scroller.classList.toggle('web', l === 'web'); syncStatus(); }
  function toggleRead() { root.classList.toggle('reading'); syncStatus(); if (root.classList.contains('reading')) toast('Read mode. Click "Read" in the status bar to exit.', 'info', 2500); }
  const sbBtn = (ic, title, fn) => { const b = h('button', { class: 'sb-btn', title, 'aria-label': title, html: icon(ic, 16) }); b.addEventListener('click', fn); return b; };
  const pageBtn = sbBtn('doc', 'Page layout', () => setLayout('page'));
  const webBtn = sbBtn('open', 'Web layout', () => setLayout('web'));
  const readBtn = sbBtn('fit', 'Read mode', toggleRead);
  const zoomSlider = h('input', { type: 'range', min: '50', max: '200', step: '10', value: '100', class: 'sb-zoom', 'aria-label': 'Zoom' });
  const zoomPct = h('button', { class: 'sb-pct', title: 'Reset zoom to 100%', onclick: () => setZoom(1) }, '100%');
  zoomSlider.addEventListener('input', () => setZoom(+zoomSlider.value / 100));
  function syncStatus() {
    pageBtn.classList.toggle('on', layout === 'page');
    webBtn.classList.toggle('on', layout === 'web');
    readBtn.classList.toggle('on', root.classList.contains('reading'));
  }
  statusBar.append(stats, h('span', { class: 'sb-spacer' }), pageBtn, webBtn, readBtn, h('span', { class: 'sb-sep' }),
    sbBtn('zoomOut', 'Zoom out', () => setZoom(zoom - 0.1)), zoomSlider, sbBtn('zoomIn', 'Zoom in', () => setZoom(zoom + 0.1)), zoomPct);
  frame.body.classList.toggle('tabs-open', sidebarOpen);
  renderSidebar();
  syncStatus();
  updateStats();
  let statsT;
  page.addEventListener('input', () => { updateEmpty(); frame.changed(); clearTimeout(statsT); statsT = setTimeout(updateStats, 400); });
  updateEmpty();

  page.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); frame.save(); }
    else if (mod && e.key.toLowerCase() === 'h') { e.preventDefault(); findReplace(); }
    else if (mod && e.key.toLowerCase() === 'k') { e.preventDefault(); linkBtn.click(); }
    else if (e.key === 'Tab') {
      e.preventDefault();
      const inList = document.queryCommandState('insertUnorderedList') || document.queryCommandState('insertOrderedList');
      if (inList) exec(e.shiftKey ? 'outdent' : 'indent');
      else if (currentCell() && !e.shiftKey) {
        const cells = [...currentCell().closest('table').querySelectorAll('td,th')];
        const next = cells[cells.indexOf(currentCell()) + 1];
        if (next) { const r = document.createRange(); r.selectNodeContents(next); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); }
      } else if (!e.shiftKey) exec('insertText', '    ');
    }
  });

  page.addEventListener('paste', async (e) => {
    const files = [...(e.clipboardData?.files || [])].filter((f) => f.type.startsWith('image/'));
    if (files.length) {
      e.preventDefault();
      for (const f of files) insertHtml(`<img src="${await blobToDataURL(f)}" style="max-width:100%">`);
      return;
    }
    const html = e.clipboardData?.getData('text/html');
    if (html) {
      e.preventDefault();
      const clean = sanitizeHtml(html.replace(/<!--[\s\S]*?-->/g, '')).replace(/\sclass="?Mso[^"\s>]*"?/g, '');
      document.execCommand('insertHTML', false, clean);
    }
  });

  document.execCommand('defaultParagraphSeparator', false, 'p');
  page.focus();
  const r = document.createRange();
  r.selectNodeContents(page);
  r.collapse(false);
  getSelection().removeAllRanges();
  getSelection().addRange(r);
  saveSel();

  return {
    flush: frame.flush,
    destroy() { document.removeEventListener('selectionchange', onSelChange); closeImgPop(); frame.destroy(); },
  };
}
