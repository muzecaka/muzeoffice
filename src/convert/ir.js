// Intermediate document model shared by every converter and editor.
//
// Doc     = { title, sections: Section[], paged?, landscape? }
// Section = { title?, blocks: Block[], image?: {src,width,height}, grid?: string[][], elements?, bg? }
// Block   = { type:'heading', level, runs }
//         | { type:'paragraph', runs, align? }
//         | { type:'list', ordered, items: [{ runs, level }] }
//         | { type:'table', rows: string[][], header? }
//         | { type:'image', src, width, height }
//         | { type:'pagebreak' }
// Run     = { text, bold?, italic?, underline?, strike?, color?, size?(pt), font?, link? }

import { escapeHtml, loadImage } from '../util.js';

export const runsText = (runs = []) => runs.map((r) => r.text).join('');
export const textRuns = (text, o = {}) => [{ text: String(text ?? ''), ...o }];

export function blockText(b) {
  switch (b.type) {
    case 'heading': case 'paragraph': return runsText(b.runs);
    case 'list': return b.items.map((i) => runsText(i.runs)).join('\n');
    case 'table': return b.rows.map((r) => r.join('\t')).join('\n');
    default: return '';
  }
}

// ---------- colors ----------
let colorCtx;
export function toHex(color) {
  if (!color) return undefined;
  color = String(color).trim();
  if (/^#[0-9a-f]{6}$/i.test(color)) return color.toLowerCase();
  if (/^#[0-9a-f]{3}$/i.test(color)) return '#' + [...color.slice(1)].map((c) => c + c).join('').toLowerCase();
  if (/^[0-9a-f]{6}$/i.test(color)) return '#' + color.toLowerCase();
  colorCtx ||= document.createElement('canvas').getContext('2d');
  colorCtx.fillStyle = '#000001';
  colorCtx.fillStyle = color;
  const v = colorCtx.fillStyle;
  if (v === '#000001') return undefined;
  if (v.startsWith('#')) return v;
  const m = v.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/);
  if (!m || (m[4] !== undefined && +m[4] === 0)) return undefined;
  return '#' + [m[1], m[2], m[3]].map((n) => (+n).toString(16).padStart(2, '0')).join('');
}

const FONT_SIZE_ATTR = [0, 8, 10, 12, 14, 18, 24, 36];
const NAMED_SIZES = { 'xx-small': 7, 'x-small': 8, small: 10, medium: 12, large: 14, 'x-large': 18, 'xx-large': 24, 'xxx-large': 36 };
function parseFontSize(v) {
  if (!v) return undefined;
  if (NAMED_SIZES[v]) return NAMED_SIZES[v];
  const m = String(v).match(/([\d.]+)\s*(pt|px|em|rem)?/);
  if (!m) return undefined;
  const n = parseFloat(m[1]);
  if (m[2] === 'px') return Math.round(n * 0.75 * 2) / 2;
  if (m[2] === 'em' || m[2] === 'rem') return Math.round(n * 11);
  return n;
}

// ---------- HTML → IR ----------

const BLOCK_TAGS = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'SECTION', 'ARTICLE', 'MAIN', 'HEADER', 'FOOTER', 'NAV', 'ASIDE', 'FIGURE', 'CENTER', 'BODY', 'FORM', 'DL', 'ADDRESS', 'LI', 'FIGCAPTION']);
const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'BUTTON', 'INPUT', 'SELECT', 'TEXTAREA']);

function isPageBreak(el) {
  if (el.classList?.contains('page-break')) return true;
  const s = (el.getAttribute?.('style') || '').toLowerCase();
  return /page-break-(before|after)\s*:\s*always|break-(before|after)\s*:\s*page/.test(s);
}

function styleFor(el, base) {
  const s = { ...base };
  const tag = el.tagName;
  if (tag === 'B' || tag === 'STRONG') s.bold = true;
  if (tag === 'I' || tag === 'EM' || tag === 'CITE') s.italic = true;
  if (tag === 'U' || tag === 'INS') s.underline = true;
  if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') s.strike = true;
  if (tag === 'CODE' || tag === 'KBD' || tag === 'SAMP' || tag === 'TT') s.font = 'Courier New';
  if (tag === 'A' && el.getAttribute('href')) { s.link = el.getAttribute('href'); s.underline = true; s.color ||= '#2563eb'; }
  if (tag === 'FONT') {
    if (el.getAttribute('color')) s.color = toHex(el.getAttribute('color')) || s.color;
    if (el.getAttribute('size')) s.size = FONT_SIZE_ATTR[+el.getAttribute('size')] || s.size;
    if (el.getAttribute('face')) s.font = el.getAttribute('face').split(',')[0].replace(/['"]/g, '').trim();
  }
  const st = el.style;
  if (st) {
    if (st.fontWeight === 'bold' || +st.fontWeight >= 600) s.bold = true;
    if (st.fontWeight === 'normal' || (st.fontWeight && +st.fontWeight < 600)) s.bold = false;
    if (st.fontStyle === 'italic') s.italic = true;
    const td = st.textDecoration || st.textDecorationLine || '';
    if (td.includes('underline')) s.underline = true;
    if (td.includes('line-through')) s.strike = true;
    if (st.color) s.color = toHex(st.color) || s.color;
    if (st.fontSize) s.size = parseFontSize(st.fontSize) || s.size;
    if (st.fontFamily) s.font = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
    if (st.backgroundColor) s.highlight = toHex(st.backgroundColor) || s.highlight;
  }
  return s;
}

/** Collects styled runs from inline content. Nested block lists are skipped (handled by the caller). */
export function inlineRuns(node, base = {}, out = []) {
  for (const c of node.childNodes) {
    if (c.nodeType === 3) {
      const t = c.nodeValue.replace(/[\s ]+/g, (m) => (m.includes(' ') && !/[\t\n\r]/.test(m) ? m.replace(/[^ ]/g, ' ') : ' '));
      if (t) out.push({ text: t, ...base });
    } else if (c.nodeType === 1) {
      const tag = c.tagName;
      if (SKIP_TAGS.has(tag) || tag === 'UL' || tag === 'OL' || tag === 'IMG' || tag === 'TABLE') continue;
      if (tag === 'BR') { out.push({ text: '\n', ...base }); continue; }
      inlineRuns(c, styleFor(c, base), out);
      if (BLOCK_TAGS.has(tag) && out.length && !out[out.length - 1].text.endsWith('\n')) out.push({ text: '\n', ...base });
    }
  }
  return out;
}

export function cleanRuns(runs) {
  const out = [];
  for (const r of runs) {
    const prev = out[out.length - 1];
    if (prev && sameStyle(prev, r)) prev.text += r.text;
    else out.push({ ...r });
  }
  // collapse double spaces across run boundaries and trim
  for (let i = 1; i < out.length; i++) {
    if (out[i - 1].text.endsWith(' ') && out[i].text.startsWith(' ')) out[i].text = out[i].text.replace(/^ +/, '');
  }
  while (out.length && !out[0].text.replace(/^[ \n]+/, '')) out.shift();
  if (out.length) out[0].text = out[0].text.replace(/^[ \n]+/, '');
  while (out.length && !out[out.length - 1].text.replace(/[ \n]+$/, '')) out.pop();
  if (out.length) out[out.length - 1].text = out[out.length - 1].text.replace(/[ \n]+$/, '');
  return out.filter((r) => r.text);
}

const STYLE_KEYS = ['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font', 'link', 'highlight'];
const sameStyle = (a, b) => STYLE_KEYS.every((k) => (a[k] || undefined) === (b[k] || undefined));

function cellText(cell) {
  return cell.textContent.replace(/[\s ]+/g, ' ').trim();
}

function alignOf(el) {
  const a = (el.style?.textAlign || el.getAttribute?.('align') || '').toLowerCase();
  if (a === 'start' || a === 'left' || !a) return undefined;
  if (a === 'end') return 'right';
  return a;
}

function walkBlocks(container, out, ctx) {
  let inline = [];
  const flush = () => {
    const runs = cleanRuns(inline);
    inline = [];
    if (runs.length) out.push({ type: 'paragraph', runs });
  };
  for (const c of container.childNodes) {
    if (c.nodeType === 3) { if (c.nodeValue.trim()) inline.push(...inlineRuns({ childNodes: [c] }, ctx.style)); else if (inline.length) inline.push({ text: ' ' }); continue; }
    if (c.nodeType !== 1) continue;
    const tag = c.tagName;
    if (SKIP_TAGS.has(tag)) continue;
    if (!BLOCK_TAGS.has(tag) && tag !== 'IMG' && tag !== 'BR') {
      if (isPageBreak(c)) { flush(); out.push({ type: 'pagebreak' }); continue; }
      inline.push(...inlineRuns({ childNodes: [c] }, ctx.style));
      for (const img of c.querySelectorAll?.('img') || []) { flush(); pushImage(img, out); }
      continue;
    }
    flush();
    if (tag === 'BR') continue;
    if (tag === 'IMG') { pushImage(c, out); continue; }
    if (tag === 'HR') { if (isPageBreak(c)) out.push({ type: 'pagebreak' }); continue; }
    if (/^H[1-6]$/.test(tag)) {
      const runs = cleanRuns(inlineRuns(c, styleFor(c, ctx.style)));
      if (runs.length) out.push({ type: 'heading', level: +tag[1], runs, align: alignOf(c) });
      for (const img of c.querySelectorAll('img')) pushImage(img, out);
      continue;
    }
    if (tag === 'P' || tag === 'PRE' || tag === 'ADDRESS' || tag === 'FIGCAPTION') {
      if (isPageBreak(c) && !c.textContent.trim()) { out.push({ type: 'pagebreak' }); continue; }
      let runs;
      if (tag === 'PRE') runs = [{ text: c.textContent.replace(/\n$/, ''), font: 'Courier New' }];
      else runs = cleanRuns(inlineRuns(c, styleFor(c, ctx.style)));
      if (runs.length) out.push({ type: 'paragraph', runs, align: alignOf(c) });
      for (const img of c.querySelectorAll('img')) pushImage(img, out);
      if (c.querySelector('table')) walkBlocks(c, out, ctx);
      continue;
    }
    if (tag === 'UL' || tag === 'OL') {
      const items = [];
      collectList(c, 0, items, ctx);
      if (items.length) out.push({ type: 'list', ordered: tag === 'OL', items });
      continue;
    }
    if (tag === 'TABLE') {
      const rows = [...c.rows].map((r) => [...r.cells].map(cellText));
      if (rows.length) out.push({ type: 'table', rows, header: !!c.rows[0]?.querySelector('th') });
      continue;
    }
    if (tag === 'LI') {
      const runs = cleanRuns(inlineRuns(c, ctx.style));
      if (runs.length) out.push({ type: 'list', ordered: false, items: [{ runs, level: 0 }] });
      continue;
    }
    if (isPageBreak(c) && !c.textContent.trim()) { out.push({ type: 'pagebreak' }); continue; }
    walkBlocks(c, out, { ...ctx, style: styleFor(c, ctx.style) });
    if (isPageBreak(c)) out.push({ type: 'pagebreak' });
  }
  flush();
}

function collectList(listEl, level, items, ctx) {
  for (const li of listEl.children) {
    if (li.tagName === 'UL' || li.tagName === 'OL') { collectList(li, level + 1, items, ctx); continue; }
    if (li.tagName !== 'LI') continue;
    const runs = cleanRuns(inlineRuns(li, ctx.style));
    if (runs.length) items.push({ runs, level });
    for (const sub of li.children) if (sub.tagName === 'UL' || sub.tagName === 'OL') collectList(sub, level + 1, items, ctx);
  }
}

function pushImage(img, out) {
  const src = img.getAttribute('src');
  if (!src) return;
  out.push({
    type: 'image', src,
    width: parseFloat(img.getAttribute('width')) || parseFloat(img.style?.width) || 0,
    height: parseFloat(img.getAttribute('height')) || parseFloat(img.style?.height) || 0,
  });
}

export async function htmlToIR(html, title = 'Document') {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const blocks = [];
  walkBlocks(doc.body, blocks, { style: {} });
  const ir = { title, sections: [{ blocks }] };
  await fillImageSizes(ir);
  return ir;
}

export async function fillImageSizes(ir) {
  for (const s of ir.sections) {
    for (const b of s.blocks) {
      if (b.type !== 'image') continue;
      try {
        const img = await loadImage(b.src);
        const nw = img.naturalWidth || 1, nh = img.naturalHeight || 1;
        if (b.width && !b.height) b.height = (b.width * nh) / nw;
        else if (b.height && !b.width) b.width = (b.height * nw) / nh;
        else if (!b.width) { b.width = nw; b.height = nh; }
      } catch {
        b.broken = true;
      }
    }
    s.blocks = s.blocks.filter((b) => !b.broken);
  }
}

// ---------- IR → HTML ----------

export function runsToHtml(runs = []) {
  return runs.map((r) => {
    let t = escapeHtml(r.text).replace(/\n/g, '<br>');
    const css = [];
    if (r.color) css.push(`color:${r.color}`);
    if (r.size) css.push(`font-size:${r.size}pt`);
    if (r.font) css.push(`font-family:'${escapeHtml(r.font)}'`);
    if (r.highlight) css.push(`background-color:${r.highlight}`);
    if (css.length) t = `<span style="${css.join(';')}">${t}</span>`;
    if (r.bold) t = `<b>${t}</b>`;
    if (r.italic) t = `<i>${t}</i>`;
    if (r.underline && !r.link) t = `<u>${t}</u>`;
    if (r.strike) t = `<s>${t}</s>`;
    if (r.link) t = `<a href="${escapeHtml(r.link)}">${t}</a>`;
    return t;
  }).join('');
}

function listToHtml(b) {
  const tag = b.ordered ? 'ol' : 'ul';
  let html = '';
  let depth = -1;
  for (const it of b.items) {
    const lvl = Math.max(0, Math.min(8, it.level || 0));
    if (lvl > depth) {
      while (depth < lvl) { html += `<${tag}>`; depth++; }
    } else {
      html += '</li>';
      while (depth > lvl) { html += `</${tag}></li>`; depth--; }
    }
    html += `<li>${runsToHtml(it.runs)}`;
  }
  if (depth < 0) return '';
  html += '</li>';
  while (depth > 0) { html += `</${tag}></li>`; depth--; }
  return html + `</${tag}>`;
}

export function blocksToHtml(blocks) {
  return blocks.map((b) => {
    const al = b.align ? ` style="text-align:${b.align}"` : '';
    switch (b.type) {
      case 'heading': return `<h${b.level}${al}>${runsToHtml(b.runs)}</h${b.level}>`;
      case 'paragraph': return `<p${al}>${runsToHtml(b.runs) || '<br>'}</p>`;
      case 'list': return listToHtml(b);
      case 'table': return `<table>${b.rows.map((r, i) => `<tr>${r.map((c) => (i === 0 && b.header ? `<th>${escapeHtml(c)}</th>` : `<td>${escapeHtml(c)}</td>`)).join('')}</tr>`).join('')}</table>`;
      case 'image': return `<p><img src="${escapeHtml(b.src)}"${b.width ? ` width="${Math.round(Math.min(b.width, 624))}"` : ''}></p>`;
      case 'pagebreak': return '<hr class="page-break">';
      default: return '';
    }
  }).join('\n');
}

/** HTML body content for the whole doc (used by the Word editor and the HTML writer). */
export function irToHtmlBody(ir) {
  const parts = [];
  ir.sections.forEach((s, i) => {
    if (i > 0 && ir.paged) parts.push('<hr class="page-break">');
    if (s.title && !(s.blocks[0]?.type === 'heading')) parts.push(`<h2>${escapeHtml(s.title)}</h2>`);
    if (s.image && !s.blocks.length) parts.push(`<p><img src="${s.image.src}" width="624"></p>`);
    else if (s.image && s.imageOnly) parts.push(`<p><img src="${s.image.src}" width="624"></p>`);
    else parts.push(blocksToHtml(s.blocks));
  });
  return parts.join('\n');
}

// ---------- Markdown → HTML (small, dependency-free) ----------

function mdInline(s) {
  s = escapeHtml(s);
  return s
    .replace(/!\[([^\]]*)\]\(([^)\s]+)[^)]*\)/g, '<img alt="$1" src="$2">')
    .replace(/\[([^\]]+)\]\(([^)\s]+)[^)]*\)/g, '<a href="$2">$1</a>')
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*|__([^_]+)__/g, (_, a, b) => `<b>${a || b}</b>`)
    .replace(/(^|[^*])\*([^*\s][^*]*)\*/g, '$1<i>$2</i>')
    .replace(/(^|\W)_([^_\s][^_]*)_(?=\W|$)/g, '$1<i>$2</i>')
    .replace(/~~([^~]+)~~/g, '<s>$1</s>');
}

export function mdToHtml(md) {
  const lines = md.replace(/\r\n?/g, '\n').split('\n');
  const out = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (/^```/.test(line)) {
      const buf = [];
      i++;
      while (i < lines.length && !/^```/.test(lines[i])) buf.push(lines[i++]);
      i++;
      out.push(`<pre>${escapeHtml(buf.join('\n'))}</pre>`);
      continue;
    }
    let m;
    if ((m = line.match(/^(#{1,6})\s+(.*)$/))) { out.push(`<h${m[1].length}>${mdInline(m[2].replace(/\s#+\s*$/, ''))}</h${m[1].length}>`); i++; continue; }
    if (/^\s*([-*_])\s*\1\s*\1[\s\-*_]*$/.test(line)) { out.push('<hr>'); i++; continue; }
    if (/^\s*\|.*\|\s*$/.test(line) && /^\s*\|?\s*:?-{2,}/.test(lines[i + 1] || '')) {
      const rows = [];
      const split = (l) => l.trim().replace(/^\||\|$/g, '').split('|').map((c) => mdInline(c.trim()));
      rows.push(split(line));
      i += 2;
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) rows.push(split(lines[i++]));
      out.push(`<table><tr>${rows[0].map((c) => `<th>${c}</th>`).join('')}</tr>${rows.slice(1).map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('')}</table>`);
      continue;
    }
    if (/^\s*([-*+]|\d+[.)])\s+/.test(line)) {
      const ordered = /^\s*\d/.test(line);
      const stack = [];
      let html = '';
      while (i < lines.length && /^\s*([-*+]|\d+[.)])\s+/.test(lines[i])) {
        const l = lines[i];
        const indent = l.match(/^\s*/)[0].replace(/\t/g, '    ').length;
        const level = Math.floor(indent / 2);
        const tag = /^\s*\d/.test(l) ? 'ol' : 'ul';
        while (stack.length - 1 < level) { html += `<${tag}>`; stack.push(tag); }
        while (stack.length - 1 > level) html += `</${stack.pop()}>`;
        html += `<li>${mdInline(l.replace(/^\s*([-*+]|\d+[.)])\s+/, ''))}</li>`;
        i++;
      }
      while (stack.length) html += `</${stack.pop()}>`;
      if (!html.startsWith('<')) html = `<${ordered ? 'ol' : 'ul'}>${html}`;
      out.push(html);
      continue;
    }
    if (/^>\s?/.test(line)) {
      const buf = [];
      while (i < lines.length && /^>\s?/.test(lines[i])) buf.push(lines[i++].replace(/^>\s?/, ''));
      out.push(`<blockquote>${mdToHtml(buf.join('\n'))}</blockquote>`);
      continue;
    }
    if (!line.trim()) { i++; continue; }
    const buf = [];
    while (i < lines.length && lines[i].trim() && !/^(#{1,6}\s|```|>|\s*([-*+]|\d+[.)])\s+|\s*\|.*\|\s*$)/.test(lines[i])) buf.push(lines[i++]);
    if (!buf.length) { buf.push(lines[i++]); }
    out.push(`<p>${buf.map(mdInline).join('<br>')}</p>`);
  }
  return out.join('\n');
}

/** Normalizes any image data URL to PNG/JPEG bytes that every writer understands. */
export async function normalizeImage(src, maxDim = 2400, force = false) {
  const img = await loadImage(src);
  let w = img.naturalWidth || 1, h = img.naturalHeight || 1;
  const isJpeg = /^data:image\/jpe?g/i.test(src);
  const isPng = /^data:image\/png/i.test(src);
  if (!force && (isJpeg || isPng) && Math.max(w, h) <= maxDim) return { src, type: isJpeg ? 'jpg' : 'png', width: w, height: h };
  const k = Math.min(1, maxDim / Math.max(w, h));
  const c = document.createElement('canvas');
  c.width = Math.round(w * k);
  c.height = Math.round(h * k);
  const ctx = c.getContext('2d');
  if (isJpeg) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); }
  ctx.drawImage(img, 0, 0, c.width, c.height);
  return isJpeg
    ? { src: c.toDataURL('image/jpeg', 0.9), type: 'jpg', width: w, height: h }
    : { src: c.toDataURL('image/png'), type: 'png', width: w, height: h };
}
