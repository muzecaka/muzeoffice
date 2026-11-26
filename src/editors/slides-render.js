// Slide deck model, rendering and export (shared by the slides editor and the converter).
//
// deck    = { size: {width:960, height:540}, theme, slides: Slide[] }
// Slide   = { id, bg, elements: El[], notes }
// El      = { id, type:'text'|'image'|'shape'|'table', x, y, w, h, html?, fontSize?, color?, bold?, align?, valign?,
//             fill?, stroke?, shape?:'rect'|'ellipse'|'round', src?, rows?, font? }

import { h, uid, escapeHtml } from '../util.js';
import { blocksToHtml, runsText, inlineRuns, cleanRuns, htmlToIR, normalizeImage } from '../convert/ir.js';

export const THEMES = {
  clean: { name: 'Clean', bg: '#ffffff', title: '#1f2328', text: '#333a47', accent: '#4f46e5', font: 'Calibri' },
  indigo: { name: 'Indigo', bg: '#1e1b4b', title: '#ffffff', text: '#c7d2fe', accent: '#818cf8', font: 'Calibri' },
  sunset: { name: 'Sunset', bg: '#fff7ed', title: '#9a3412', text: '#431407', accent: '#ea580c', font: 'Georgia' },
  forest: { name: 'Forest', bg: '#f0fdf4', title: '#14532d', text: '#1f2937', accent: '#16a34a', font: 'Calibri' },
  night: { name: 'Night', bg: '#0f172a', title: '#f8fafc', text: '#cbd5e1', accent: '#38bdf8', font: 'Segoe UI' },
  rose: { name: 'Rose', bg: '#fff1f2', title: '#881337', text: '#3f3f46', accent: '#e11d48', font: 'Calibri' },
};

export function newSlide(theme = THEMES.clean, layout = 'title-content', size = { width: 960, height: 540 }) {
  const W = size.width, H = size.height;
  const els = [];
  const text = (o) => els.push({ id: uid(), type: 'text', color: theme.text, font: theme.font, valign: 'top', ...o });
  // New boxes are empty and show placeholder hints while editing (never in shows or exports).
  const LIST = '<ul><li><br></li></ul>';
  if (layout === 'title') {
    text({ x: 80, y: H * 0.3, w: W - 160, h: 110, html: '', placeholder: 'Click to add title', fontSize: 52, bold: true, color: theme.title, align: 'center', valign: 'middle' });
    text({ x: 120, y: H * 0.3 + 120, w: W - 240, h: 60, html: '', placeholder: 'Click to add subtitle', fontSize: 24, align: 'center' });
  } else if (layout === 'title-content') {
    text({ x: 60, y: 30, w: W - 120, h: 80, html: '', placeholder: 'Click to add title', fontSize: 38, bold: true, color: theme.title, valign: 'middle' });
    text({ x: 60, y: 130, w: W - 120, h: H - 170, html: LIST, placeholder: 'Click to add text', fontSize: 24 });
  } else if (layout === 'two-col') {
    text({ x: 60, y: 30, w: W - 120, h: 80, html: '', placeholder: 'Click to add title', fontSize: 38, bold: true, color: theme.title, valign: 'middle' });
    text({ x: 60, y: 130, w: (W - 150) / 2, h: H - 170, html: LIST, placeholder: 'Click to add text', fontSize: 22 });
    text({ x: 90 + (W - 150) / 2, y: 130, w: (W - 150) / 2, h: H - 170, html: LIST, placeholder: 'Click to add text', fontSize: 22 });
  } else if (layout === 'section') {
    text({ x: 80, y: H / 2 - 60, w: W - 160, h: 120, html: '', placeholder: 'Click to add section title', fontSize: 48, bold: true, color: theme.accent, valign: 'middle' });
  }
  return { id: uid(), bg: theme.bg, elements: els, notes: '' };
}

export function newDeck(themeKey = 'clean') {
  const theme = THEMES[themeKey] || THEMES.clean;
  return { size: { width: 960, height: 540 }, theme: themeKey, slides: [newSlide(theme, 'title'), newSlide(theme, 'title-content')] };
}

// ---------- rendering ----------

export function elementNode(el) {
  const base = { left: `${el.x}px`, top: `${el.y}px`, width: `${el.w}px`, height: `${el.h}px` };
  if (el.type === 'image') {
    return h('div', { class: 'el el-image', dataset: { id: el.id }, style: base }, h('img', { src: el.src, alt: '', draggable: false }));
  }
  if (el.type === 'table') {
    const node = h('div', { class: 'el el-table', dataset: { id: el.id }, style: { ...base, overflow: 'hidden', fontSize: `${el.fontSize || 14}px`, color: el.color || '#1f2328', fontFamily: el.font || undefined } });
    node.innerHTML = `<table style="width:100%;border-collapse:collapse">${(el.rows || []).map((r, i) => `<tr>${r.map((c) => `<td style="border:1px solid #c3c8d4;padding:4px 6px;${i === 0 ? 'font-weight:600;background:rgba(79,70,229,.12)' : ''}">${escapeHtml(c)}</td>`).join('')}</tr>`).join('')}</table>`;
    return node;
  }
  const isShape = el.type === 'shape';
  const style = {
    ...base,
    fontSize: `${el.fontSize || 20}px`,
    color: el.color || '#1f2328',
    fontWeight: el.bold ? '700' : '400',
    textAlign: el.align || 'left',
    fontFamily: el.font ? `'${el.font}', Calibri, Carlito, 'Segoe UI', sans-serif` : undefined,
    display: 'flex',
    flexDirection: 'column',
    justifyContent: el.valign === 'middle' ? 'center' : el.valign === 'bottom' ? 'flex-end' : 'flex-start',
    background: el.fill || undefined,
    border: el.stroke ? `2px solid ${el.stroke}` : undefined,
    borderRadius: el.shape === 'ellipse' ? '50%' : el.shape === 'round' ? '18px' : undefined,
  };
  const node = h('div', { class: `el el-text${isShape ? ' el-shape' : ''}`, dataset: { id: el.id }, style });
  const inner = h('div', { class: 'tx', html: el.html || '' });
  if (el.placeholder) { inner.dataset.placeholder = el.placeholder; inner.classList.toggle('is-empty', isEmptyBox(inner)); }
  inner.style.outline = 'none';
  inner.style.minHeight = '1em';
  if (isShape) inner.style.textAlign = el.align || 'center';
  node.append(inner);
  return node;
}

/** True when a text box has no visible text (an empty list or <br> counts as empty). */
export const isEmptyBox = (tx) => !tx.textContent.trim() && !tx.querySelector('img');

export function renderSlide(slide, deck) {
  const el = h('div', { class: 'slide', style: { width: `${deck.size.width}px`, height: `${deck.size.height}px`, background: slide.bg || '#fff' } });
  for (const e of slide.elements) el.append(elementNode(e));
  return el;
}

// ---------- export ----------

async function withOffscreen(deck, fn) {
  const host = h('div', { style: { position: 'fixed', left: '-20000px', top: '0', width: `${deck.size.width}px`, pointerEvents: 'none' } });
  document.body.append(host);
  try { return await fn(host); } finally { host.remove(); }
}

export async function slidesToCanvases(deck, { scale = 2, onProgress } = {}) {
  const html2canvas = (await import('html2canvas')).default;
  return withOffscreen(deck, async (host) => {
    const out = [];
    for (let i = 0; i < deck.slides.length; i++) {
      onProgress?.(`Rendering slide ${i + 1} of ${deck.slides.length}…`);
      const node = renderSlide(deck.slides[i], deck);
      host.replaceChildren(node);
      await Promise.all([...node.querySelectorAll('img')].map((img) => (img.complete ? null : new Promise((r) => { img.onload = img.onerror = r; }))));
      out.push(await html2canvas(node, { scale, backgroundColor: deck.slides[i].bg || '#ffffff', logging: false, useCORS: true }));
    }
    return out;
  });
}

export async function deckToPdf(deck, opts) {
  const { jsPDF } = await import('jspdf');
  const canvases = await slidesToCanvases(deck, opts);
  const w = deck.size.width * 0.75, hgt = deck.size.height * 0.75;
  const pdf = new jsPDF({ unit: 'pt', format: [w, hgt], orientation: 'landscape', compress: true });
  canvases.forEach((c, i) => {
    if (i) pdf.addPage([w, hgt], 'landscape');
    pdf.addImage(c.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, w, hgt, undefined, 'FAST');
  });
  return pdf.output('blob');
}

/** Converts a text element's HTML into pptxgenjs text runs. */
function htmlToPptxText(html, baseSize) {
  const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstChild;
  const paras = [];
  const visit = (node, bullet, level) => {
    let inline = [];
    const flush = () => { if (inline.length) { paras.push({ node: { childNodes: inline }, bullet, level }); inline = []; } };
    for (const c of [...node.childNodes]) {
      const tag = c.nodeType === 1 ? c.tagName : '';
      if (tag === 'UL' || tag === 'OL') { flush(); visitList(c, tag === 'OL' ? 'number' : 'bullet', level); }
      else if (/^(DIV|P|H[1-6]|LI|BLOCKQUOTE)$/.test(tag)) { flush(); visit(c, bullet, level); }
      else inline.push(c);
    }
    flush();
  };
  const visitList = (list, kind, level) => {
    for (const li of list.children) {
      if (li.tagName === 'LI') {
        const sub = [...li.children].filter((x) => x.tagName === 'UL' || x.tagName === 'OL');
        const clone = li.cloneNode(true);
        clone.querySelectorAll('ul,ol').forEach((x) => x.remove());
        paras.push({ node: clone, bullet: li.style.listStyle === 'none' ? null : kind, level });
        for (const s of sub) visitList(s, s.tagName === 'OL' ? 'number' : 'bullet', level + 1);
      } else if (li.tagName === 'UL' || li.tagName === 'OL') visitList(li, li.tagName === 'OL' ? 'number' : 'bullet', level + 1);
    }
  };
  visit(root, null, 0);
  const out = [];
  for (const p of paras) {
    const runs = cleanRuns(inlineRuns(p.node));
    const items = (runs.length ? runs : [{ text: ' ' }]).map((r) => ({
      text: r.text,
      options: {
        bold: r.bold, italic: r.italic, underline: r.underline ? { style: 'sng' } : undefined, strike: r.strike ? 'sngStrike' : undefined,
        color: r.color?.replace('#', ''), fontSize: r.size ? Math.round(r.size / 0.75) : baseSize, fontFace: r.font,
      },
    }));
    items[0].options.bullet = p.bullet === 'number' ? { type: 'number' } : p.bullet ? true : false;
    items[0].options.indentLevel = p.level;
    items[items.length - 1].options.breakLine = true;
    out.push(...items);
  }
  return out;
}

export async function deckToPptx(deck, title = 'Presentation') {
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();
  const inW = deck.size.width / 72, inH = deck.size.height / 72;
  pptx.defineLayout({ name: 'MUZE', width: inW, height: inH });
  pptx.layout = 'MUZE';
  pptx.title = title;
  const I = (px) => px / 72;
  const hex = (c) => (c || '').replace('#', '') || undefined;
  for (const s of deck.slides) {
    const slide = pptx.addSlide();
    slide.background = { color: hex(s.bg) || 'FFFFFF' };
    if (s.notes) slide.addNotes(s.notes);
    for (const el of s.elements) {
      // Empty placeholder boxes are not exported (like PowerPoint hides them).
      if (el.placeholder && (el.type === 'text') && !new DOMParser().parseFromString(el.html || '', 'text/html').body.textContent.trim()) continue;
      const pos = { x: I(el.x), y: I(el.y), w: I(el.w), h: I(el.h) };
      if (el.type === 'image') {
        try {
          const img = await normalizeImage(el.src);
          slide.addImage({ data: img.src, ...pos, sizing: { type: 'contain', w: pos.w, h: pos.h } });
        } catch { /* skip */ }
      } else if (el.type === 'table') {
        slide.addTable((el.rows || []).map((r, i) => r.map((c) => ({ text: String(c), options: i === 0 ? { bold: true, fill: { color: 'E8E7FB' } } : {} }))), {
          ...pos, fontSize: el.fontSize || 14, color: hex(el.color) || '1F2328', border: { type: 'solid', pt: 0.75, color: 'C3C8D4' }, autoPage: false,
        });
      } else {
        const text = htmlToPptxText(el.html || '', el.fontSize || 20);
        const shape = el.type === 'shape' ? (el.shape === 'ellipse' ? pptx.ShapeType.ellipse : el.shape === 'round' ? pptx.ShapeType.roundRect : pptx.ShapeType.rect) : undefined;
        slide.addText(text.length ? text : [{ text: '' }], {
          ...pos, shape,
          fontSize: el.fontSize || 20, color: hex(el.color) || '1F2328', bold: !!el.bold, fontFace: el.font || 'Calibri',
          align: el.align || (el.type === 'shape' ? 'center' : 'left'), valign: el.valign || 'top',
          fill: el.fill ? { color: hex(el.fill) } : undefined,
          line: el.stroke ? { color: hex(el.stroke), width: 1.5 } : undefined,
          margin: [4, 8, 4, 8], rectRadius: el.shape === 'round' ? 0.2 : undefined,
        });
      }
    }
  }
  return pptx.write({ outputType: 'blob' });
}

// ---------- conversion to/from the document model ----------

/** Builds a deck from any document model (PPTX elements are used as-is when present). */
export function irToDeck(ir, themeKey = 'clean') {
  const theme = THEMES[themeKey] || THEMES.clean;
  const size = ir.slideSize || { width: 960, height: 540 };
  const W = size.width, H = size.height;
  const slides = [];
  const textEl = (o) => ({ id: uid(), type: 'text', color: theme.text, font: theme.font, valign: 'top', ...o });
  const titleEl = (t) => textEl({ x: 60, y: 30, w: W - 120, h: 80, html: `<div>${escapeHtml(t)}</div>`, fontSize: 36, bold: true, color: theme.title, valign: 'middle' });

  for (const s of ir.sections) {
    if (s.elements?.length) {
      slides.push({ id: uid(), bg: s.bg || '#ffffff', notes: s.notes || '', elements: s.elements.map((e) => ({ ...e, id: uid() })) });
      continue;
    }
    if (s.imageOnly && s.image) {
      const k = Math.min(W / s.image.width, H / s.image.height);
      const w = s.image.width * k, hh = s.image.height * k;
      slides.push({ id: uid(), bg: '#ffffff', notes: '', elements: [{ id: uid(), type: 'image', src: s.image.src, x: (W - w) / 2, y: (H - hh) / 2, w, h: hh }] });
      continue;
    }
    // Chunk flowing content into slides.
    let cur = { title: s.title || '', blocks: [], len: 0 };
    const flush = (cont = true) => {
      if (cur.blocks.length || cur.title) slides.push(buildSlide(cur));
      cur = { title: cont && cur.title ? cur.title.replace(/( \(cont\.\))?$/, ' (cont.)') : '', blocks: [], len: 0 };
    };
    const buildSlide = (c) => {
      const els = [];
      if (c.title) els.push(titleEl(c.title));
      const top = c.title ? 130 : 40;
      const media = c.blocks.filter((b) => b.type === 'image' || b.type === 'table');
      const text = c.blocks.filter((b) => b.type !== 'image' && b.type !== 'table');
      const textW = media.length && text.length ? (W - 150) * 0.55 : W - 120;
      if (text.length) els.push(textEl({ x: 60, y: top, w: textW, h: H - top - 40, html: blocksToHtml(text), fontSize: c.len > 450 ? 16 : 20 }));
      const mx = text.length ? 90 + textW : 60, mw = text.length ? W - 150 - textW : W - 120;
      for (const m of media.slice(0, 1)) {
        if (m.type === 'image') {
          const k = Math.min(mw / (m.width || 400), (H - top - 40) / (m.height || 300));
          els.push({ id: uid(), type: 'image', src: m.src, x: mx + (mw - (m.width || 400) * k) / 2, y: top, w: (m.width || 400) * k, h: (m.height || 300) * k });
        } else {
          els.push({ id: uid(), type: 'table', rows: m.rows.slice(0, 14), x: mx, y: top, w: mw, h: H - top - 40, fontSize: m.rows[0]?.length > 6 ? 11 : 14, color: theme.text });
        }
      }
      return { id: uid(), bg: theme.bg, notes: s.notes || '', elements: els };
    };
    for (const b of s.blocks) {
      if (b.type === 'heading' && b.level <= 2) { if (cur.blocks.length || cur.fromHeading) flush(false); cur.title = runsText(b.runs); cur.fromHeading = true; continue; }
      if (b.type === 'pagebreak') { flush(); continue; }
      if (b.type === 'image' || b.type === 'table') {
        if (cur.blocks.some((x) => x.type === 'image' || x.type === 'table')) flush();
        cur.blocks.push(b);
        continue;
      }
      if (b.type === 'list') {
        let part = { ...b, items: [] };
        for (const it of b.items) {
          const t = runsText(it.runs).length;
          if (cur.len + t > 650 && (part.items.length || cur.blocks.length)) { if (part.items.length) cur.blocks.push(part); flush(); part = { ...b, items: [] }; }
          part.items.push(it);
          cur.len += t;
        }
        if (part.items.length) cur.blocks.push(part);
        continue;
      }
      const t = runsText(b.runs || []).length;
      if (cur.len + t > 650 && cur.blocks.length) flush();
      cur.blocks.push(b);
      cur.len += t;
    }
    flush();
  }
  if (!slides.length) slides.push(newSlide(theme, 'title', size));
  return { size, theme: themeKey, slides };
}

/** Deck → document model, for exporting slides to Word/Excel/PDF-text etc. */
export async function deckToIR(deck, title) {
  const sections = [];
  for (const s of deck.slides) {
    const texts = s.elements.filter((e) => e.type === 'text' || e.type === 'shape').sort((a, b) => a.y - b.y || a.x - b.x);
    let titleEl = texts.find((e) => e.bold && e.fontSize >= 28) || texts.reduce((m, e) => (!m || (e.fontSize || 0) > (m.fontSize || 0) ? e : m), null);
    const plain = (html) => new DOMParser().parseFromString(html || '', 'text/html').body.textContent.trim();
    const section = { title: titleEl ? plain(titleEl.html) : '', blocks: [], notes: s.notes };
    for (const e of [...s.elements].sort((a, b) => a.y - b.y || a.x - b.x)) {
      if (e === titleEl) continue;
      if (e.type === 'image') section.blocks.push({ type: 'image', src: e.src, width: e.w, height: e.h });
      else if (e.type === 'table') section.blocks.push({ type: 'table', rows: e.rows, header: true });
      else if (plain(e.html)) section.blocks.push(...(await htmlToIR(e.html)).sections[0].blocks);
    }
    sections.push(section);
  }
  return { title, sections, paged: true, slideSize: deck.size };
}
