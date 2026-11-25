// Readers: turn any supported file into the intermediate model (see ir.js).

import { baseName, extOf, fileKind, readAs, blobToDataURL, loadImage } from '../util.js';
import { htmlToIR, mdToHtml, cleanRuns, toHex } from './ir.js';

export async function readFile(file, opts = {}) {
  const kind = fileKind(file.name);
  const ext = extOf(file.name);
  const title = baseName(file.name);
  let ir;
  if (kind === 'pdf') ir = await readPdf(await readAs(file), opts);
  else if (ext === 'docx') ir = await readDocx(await readAs(file));
  else if (ext === 'html' || ext === 'htm') ir = await htmlToIR(await readAs(file, 'text'));
  else if (ext === 'md' || ext === 'markdown') ir = await htmlToIR(mdToHtml(await readAs(file, 'text')));
  else if (ext === 'txt' || ext === 'rtf') ir = readText(await readAs(file, 'text'));
  else if (kind === 'sheet') ir = await readSheet(file);
  else if (ext === 'pptx') ir = await readPptx(await readAs(file));
  else if (kind === 'image') ir = await readImages([file]);
  else throw new Error(`Unsupported file type: .${ext || '?'}`);
  ir.title = title;
  ir.sourceKind = kind;
  return ir;
}

// ---------- plain text ----------

export function readText(text) {
  const paras = text.replace(/\r\n?/g, '\n').split(/\n\s*\n/);
  const blocks = paras.filter((p) => p.trim()).map((p) => ({ type: 'paragraph', runs: [{ text: p.replace(/\s+$/, '') }] }));
  return { sections: [{ blocks }] };
}

// ---------- images ----------

export async function readImages(files) {
  const sections = [];
  for (const f of files) {
    const src = await blobToDataURL(f);
    const img = await loadImage(src);
    sections.push({ title: '', blocks: [{ type: 'image', src, width: img.naturalWidth, height: img.naturalHeight }], image: { src, width: img.naturalWidth, height: img.naturalHeight }, imageOnly: true });
  }
  return { title: files.length === 1 ? baseName(files[0].name) : 'Images', sections, paged: true };
}

// ---------- Word (.docx) ----------

let mammothP;
async function mammoth() {
  mammothP ||= import('mammoth/mammoth.browser.min.js').then((m) => m.default || m);
  return mammothP;
}

export async function docxToHtml(arrayBuffer) {
  const m = await mammoth();
  const res = await m.convertToHtml({ arrayBuffer }, {
    styleMap: ['u => u', 'strike => s', "p[style-name='Title'] => h1:fresh", "p[style-name='Subtitle'] => h2:fresh"],
    includeDefaultStyleMap: true,
  });
  return res.value;
}

export async function readDocx(arrayBuffer) {
  return htmlToIR(await docxToHtml(arrayBuffer));
}

// ---------- Spreadsheets ----------

let xlsxP;
export function loadXLSX() {
  xlsxP ||= import('xlsx');
  return xlsxP;
}

export async function readWorkbook(file) {
  const XLSX = await loadXLSX();
  const ext = extOf(file.name);
  if (ext === 'csv' || ext === 'tsv') {
    const text = await readAs(file, 'text');
    return XLSX.read(text, { type: 'string', FS: ext === 'tsv' ? '\t' : undefined, raw: false, cellDates: true });
  }
  return XLSX.read(await readAs(file), { type: 'array', cellDates: true, cellStyles: true });
}

export function trimRows(rows) {
  const out = rows.map((r) => (r || []).map((c) => (c == null ? '' : String(c))));
  while (out.length && out[out.length - 1].every((c) => c === '')) out.pop();
  const width = Math.max(0, ...out.map((r) => {
    let n = r.length;
    while (n > 0 && r[n - 1] === '') n--;
    return n;
  }));
  return out.map((r) => { const x = r.slice(0, width); while (x.length < width) x.push(''); return x; });
}

export async function readSheet(file) {
  // Uses the spreadsheet engine so formulas are calculated even without cached results.
  const { importFile, sheetDataToIR } = await import('../editors/sheet.js');
  return sheetDataToIR(await importFile(file), baseName(file.name));
}

// ---------- PDF ----------

/**
 * Extracts text structure per page. With `snapshots`, also renders each page to an image
 * (used for "exact look" conversions). Pages without any text (scans) always get a snapshot.
 */
export async function readPdf(data, { snapshots = false, onProgress } = {}) {
  const { loadPdf, renderPage } = await import('../lib/pdfjs.js');
  const pdf = await loadPdf(data);
  const sections = [];
  let pageSize;
  for (let p = 1; p <= pdf.numPages; p++) {
    onProgress?.(`Reading page ${p} of ${pdf.numPages}…`);
    const page = await pdf.getPage(p);
    const vp = page.getViewport({ scale: 1 });
    pageSize ||= { width: vp.width, height: vp.height };
    const tc = await page.getTextContent();
    const section = pdfPageToSection(tc, vp);
    if (snapshots || !section.blocks.length) {
      const canvas = await renderPage(page, 2);
      section.image = { src: canvas.toDataURL('image/jpeg', 0.88), width: vp.width, height: vp.height };
      if (!section.blocks.length) section.imageOnly = true;
      canvas.width = canvas.height = 0;
    }
    if (snapshots) section.imageOnly = true;
    sections.push(section);
    page.cleanup();
  }
  await pdf.destroy();
  return { sections, paged: true, pageSize };
}

function pdfPageToSection(tc, vp) {
  // Convert items into positioned fragments in top-down coordinates.
  const frags = [];
  for (const it of tc.items) {
    if (!('str' in it) || !it.str.trim()) continue;
    const [a, b, c, d, e, f] = it.transform;
    const size = Math.hypot(c, d) || Math.hypot(a, b) || 10;
    const [x, y] = vp.convertToViewportPoint(e, f);
    const fontName = tc.styles?.[it.fontName]?.fontFamily || '';
    frags.push({ x, y, w: it.width * vp.scale, size, str: it.str, bold: /bold|black|heavy/i.test(it.fontName + fontName) });
  }
  frags.sort((p, q) => p.y - q.y || p.x - q.x);

  // Group into lines.
  const lines = [];
  for (const fr of frags) {
    const line = lines.find((l) => Math.abs(l.y - fr.y) < Math.max(2, Math.min(l.size, fr.size) * 0.45));
    if (line) { line.frags.push(fr); line.size = Math.max(line.size, fr.size); }
    else lines.push({ y: fr.y, size: fr.size, frags: [fr] });
  }
  lines.sort((p, q) => p.y - q.y);
  for (const l of lines) {
    l.frags.sort((p, q) => p.x - q.x);
    const cells = [];
    let text = '';
    let prevEnd = null;
    for (const fr of l.frags) {
      const gap = prevEnd == null ? 0 : fr.x - prevEnd;
      if (prevEnd == null || gap > l.size * 1.6) cells.push({ x: fr.x, text: fr.str.trim() });
      else cells[cells.length - 1].text += (gap > l.size * 0.12 && !/\s$/.test(cells[cells.length - 1].text) ? ' ' : '') + fr.str;
      if (prevEnd != null && gap > l.size * 0.12 && !/\s$/.test(text) && !/^\s/.test(fr.str)) text += gap > l.size * 1.6 ? '   ' : ' ';
      text += fr.str;
      prevEnd = fr.x + fr.w;
    }
    l.cells = cells.map((c) => ({ ...c, text: c.text.trim() })).filter((c) => c.text);
    l.text = text.replace(/\s+/g, ' ').trim();
    l.x = l.frags[0].x;
    l.bold = l.frags.every((f) => f.bold || !f.str.trim());
  }
  const textLines = lines.filter((l) => l.text);

  // Typical body size, weighted by text length.
  const sizes = [];
  for (const l of textLines) for (let i = 0; i < Math.min(l.text.length, 200); i++) sizes.push(l.size);
  sizes.sort((p, q) => p - q);
  const body = sizes[Math.floor(sizes.length / 2)] || 11;

  // Column clustering helper.
  const clusterCols = (lines) => {
    const xs = lines.flatMap((l) => l.cells.map((c) => c.x)).sort((p, q) => p - q);
    const cols = [];
    for (const x of xs) { if (!cols.length || x - cols[cols.length - 1].max > 10) cols.push({ min: x, max: x }); else cols[cols.length - 1].max = x; }
    const colOf = (x) => { let best = 0, bd = Infinity; cols.forEach((c, i) => { const d = x < c.min ? c.min - x : x > c.max ? x - c.max : 0; if (d < bd) { bd = d; best = i; } }); return best; };
    const rows = lines.map((l) => {
      const row = new Array(cols.length).fill('');
      for (const c of l.cells) { const i = colOf(c.x); row[i] = row[i] ? `${row[i]} ${c.text}` : c.text; }
      return row;
    });
    const used = cols.map((_, i) => rows.some((r) => r[i]));
    return rows.map((r) => r.filter((_, i) => used[i]));
  };

  const bulletRe = /^([•●○◦▪■□►▸‣⁃–\-*]|\(?\d{1,3}[.)]|\(?[a-z][.)])\s+/;
  // Runs of 2+ consecutive multi-column lines become tables.
  const tableAt = new Map();
  for (let i = 0; i < textLines.length;) {
    let j = i;
    while (j < textLines.length && textLines[j].cells.length >= 2 && !bulletRe.test(textLines[j].text)
      && (j === i || textLines[j].y - textLines[j - 1].y < textLines[j].size * 2.6)) j++;
    if (j - i >= 2) { tableAt.set(i, { end: j, rows: clusterCols(textLines.slice(i, j)) }); i = j; } else i = Math.max(j, i + 1);
  }

  // Lines → blocks.
  const blocks = [];
  let para = null;
  let prev = null;
  for (let li = 0; li < textLines.length; li++) {
    const l = textLines[li];
    const tbl = tableAt.get(li);
    if (tbl) {
      blocks.push({ type: 'table', rows: tbl.rows, header: true });
      para = null;
      prev = textLines[tbl.end - 1];
      li = tbl.end - 1;
      continue;
    }
    const ratio = l.size / body;
    const isHeading = ratio >= 1.18 && l.text.length < 140;
    const bullet = l.text.match(bulletRe);
    const gap = prev ? l.y - prev.y : 0;
    const sameBlock = para && prev && !isHeading && !bullet && Math.abs(l.size - prev.size) < body * 0.15 && gap < l.size * 1.75 && gap > 0;
    if (isHeading) {
      para = null;
      const last = blocks[blocks.length - 1];
      // Merge multi-line headings of the same size.
      if (last?.type === 'heading' && prev && Math.abs(prev.size - l.size) < 0.5 && gap < l.size * 1.6) last.runs[0].text += ' ' + l.text;
      else blocks.push({ type: 'heading', level: ratio >= 1.7 ? 1 : ratio >= 1.4 ? 2 : 3, runs: [{ text: l.text }] });
    } else if (bullet) {
      para = null;
      const ordered = /\d|[a-z][.)]/.test(bullet[1]);
      const last = blocks[blocks.length - 1];
      const item = { runs: [{ text: l.text.slice(bullet[0].length) }], level: 0, x: l.x };
      if (last?.type === 'list' && last.ordered === ordered) {
        const first = last.items[0];
        item.level = Math.max(0, Math.round((l.x - first.x) / 18));
        last.items.push(item);
        last._open = true;
      } else blocks.push({ type: 'list', ordered, items: [item], _open: true });
    } else if (sameBlock && para.type === 'paragraph') {
      const r = para.runs[0];
      r.text = r.text.endsWith('-') && /[a-z]$/i.test(r.text.slice(-2, -1)) ? r.text.slice(0, -1) + l.text : r.text + ' ' + l.text;
    } else if (!para && blocks[blocks.length - 1]?._open && prev && gap < l.size * 1.75 && l.x > (blocks[blocks.length - 1].items.at(-1).x + 4)) {
      // continuation line of a list item
      const it = blocks[blocks.length - 1].items.at(-1);
      it.runs[0].text += ' ' + l.text;
    } else {
      para = { type: 'paragraph', runs: [{ text: l.text, bold: l.bold || undefined }] };
      blocks.push(para);
    }
    prev = l;
  }
  for (const b of blocks) { delete b._open; if (b.type === 'list') for (const it of b.items) delete it.x; }

  // Column-aligned grid for spreadsheet output: single-cell lines stay in column A.
  const multi = textLines.filter((l) => l.cells.length >= 2);
  const multiRows = multi.length ? clusterCols(multi) : [];
  let mi = 0;
  const width = Math.max(1, ...multiRows.map((r) => r.length));
  const cleanGrid = textLines.map((l) => (l.cells.length >= 2 ? multiRows[mi++] : [l.text]).concat(new Array(width).fill('')).slice(0, width));

  return { blocks, grid: cleanGrid };
}

// ---------- PowerPoint (.pptx) ----------

const kids = (el, name) => (el ? [...el.children].filter((c) => c.nodeName === name) : []);
const kid = (el, name) => kids(el, name)[0] || null;
const desc = (el, name) => (el ? el.getElementsByTagName(name)[0] || null : null);

function resolvePath(baseDir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir + '/' + target).split('/');
  const out = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
  return out.join('/');
}

function relsMap(doc, baseDir) {
  const map = {};
  if (!doc) return map;
  for (const r of doc.getElementsByTagName('Relationship')) {
    map[r.getAttribute('Id')] = r.getAttribute('TargetMode') === 'External' ? r.getAttribute('Target') : resolvePath(baseDir, r.getAttribute('Target'));
  }
  return map;
}

const IMG_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' };

function solidColor(el) {
  const fill = kid(el, 'a:solidFill');
  if (!fill) return undefined;
  const srgb = kid(fill, 'a:srgbClr');
  if (srgb) return '#' + srgb.getAttribute('val').toLowerCase();
  const sys = kid(fill, 'a:sysClr');
  if (sys) return '#' + (sys.getAttribute('lastClr') || '000000').toLowerCase();
  const scheme = kid(fill, 'a:schemeClr');
  if (scheme) return { schemeClr: scheme.getAttribute('val') };
  return undefined;
}

export async function readPptx(arrayBuffer) {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parse = async (path) => {
    const f = zip.file(path);
    return f ? new DOMParser().parseFromString(await f.async('text'), 'application/xml') : null;
  };
  const pres = await parse('ppt/presentation.xml');
  const presRels = relsMap(await parse('ppt/_rels/presentation.xml.rels'), 'ppt');
  let slidePaths = pres ? [...pres.getElementsByTagName('p:sldId')].map((s) => presRels[s.getAttribute('r:id')]).filter(Boolean) : [];
  if (!slidePaths.length) {
    slidePaths = Object.keys(zip.files).filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
      .sort((a, b) => +a.match(/(\d+)\.xml$/)[1] - +b.match(/(\d+)\.xml$/)[1]);
  }
  const sz = pres && desc(pres, 'p:sldSz');
  const cx = +(sz?.getAttribute('cx') || 12192000);
  const cy = +(sz?.getAttribute('cy') || 6858000);
  const W = 960;
  const H = Math.round((cy / cx) * W);
  const k = W / cx; // EMU → px
  const ptToPx = (W * 12700) / cx;

  // Theme colors for schemeClr references.
  const theme = {};
  const themePath = Object.keys(zip.files).find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p));
  if (themePath) {
    const tdoc = await parse(themePath);
    const scheme = desc(tdoc, 'a:clrScheme');
    for (const c of scheme ? [...scheme.children] : []) {
      const name = c.nodeName.replace('a:', '');
      const v = kid(c, 'a:srgbClr')?.getAttribute('val') || kid(c, 'a:sysClr')?.getAttribute('lastClr');
      if (v) theme[name] = '#' + v.toLowerCase();
    }
    theme.tx1 ||= theme.dk1; theme.bg1 ||= theme.lt1; theme.tx2 ||= theme.dk2; theme.bg2 ||= theme.lt2;
  }
  const color = (c) => (c && typeof c === 'object' ? theme[c.schemeClr] : c);

  const sections = [];
  for (const path of slidePaths) {
    const doc = await parse(path);
    if (!doc) continue;
    const dir = path.split('/').slice(0, -1).join('/');
    const rels = relsMap(await parse(`${dir}/_rels/${path.split('/').pop()}.rels`), dir);
    const section = { title: '', blocks: [], elements: [] };
    const bgPr = desc(doc, 'p:bgPr');
    if (bgPr) section.bg = color(solidColor(bgPr));

    const tree = desc(doc, 'p:spTree');
    const walk = async (parent) => {
      for (const node of parent ? [...parent.children] : []) {
        const name = node.nodeName;
        if (name === 'p:grpSp') { await walk(node); continue; }
        const xfrm = desc(node, 'a:xfrm') || desc(node, 'p:xfrm');
        const off = kid(xfrm, 'a:off'), ext = kid(xfrm, 'a:ext');
        const box = off && ext
          ? { x: +off.getAttribute('x') * k, y: +off.getAttribute('y') * k, w: +ext.getAttribute('cx') * k, h: +ext.getAttribute('cy') * k }
          : null;
        if (name === 'p:sp') {
          const ph = desc(node, 'p:ph');
          const phType = ph ? ph.getAttribute('type') || 'body' : null;
          const isTitle = phType === 'title' || phType === 'ctrTitle';
          const spPr = kid(node, 'p:spPr');
          const fill = color(solidColor(spPr));
          const geom = desc(spPr, 'a:prstGeom')?.getAttribute('prst');
          const txBody = kid(node, 'p:txBody');
          const paras = txBody ? kids(txBody, 'a:p').map((p) => readPptxPara(p, color, ptToPx)) : [];
          const hasText = paras.some((p) => p.runs.some((r) => r.text.trim()));
          const anchor = kid(txBody, 'a:bodyPr')?.getAttribute('anchor');
          const listy = !isTitle && phType !== 'subTitle' && paras.some((p) => p.bullet === 'bullet' || p.bullet === 'number' || (p.bullet === 'inherit' && phType === 'body'));
          const fallback = isTitle ? { x: 60, y: 28, w: W - 120, h: 90 } : phType === 'subTitle' ? { x: 120, y: H * 0.55, w: W - 240, h: 80 } : { x: 60, y: 130, w: W - 120, h: H - 170 };
          const b = box || fallback;
          if (hasText) {
            const plain = cleanRuns(paras.flatMap((p, i) => (i ? [{ text: '\n' }, ...p.runs] : p.runs)));
            if (isTitle && !section.title) section.title = plain.map((r) => r.text).join('').replace(/\n/g, ' ');
            else if (!listy) {
              for (const p of paras) if (p.runs.some((r) => r.text.trim())) section.blocks.push({ type: 'paragraph', runs: cleanRuns(p.runs) });
            } else {
              const items = paras.filter((p) => p.runs.some((r) => r.text.trim())).map((p) => ({ runs: cleanRuns(p.runs), level: p.level }));
              section.blocks.push({ type: 'list', ordered: false, items });
            }
          }
          if (hasText || fill) {
            section.elements.push({
              type: hasText ? 'text' : 'shape',
              shape: geom === 'ellipse' ? 'ellipse' : geom === 'roundRect' ? 'round' : 'rect',
              x: b.x, y: b.y, w: b.w, h: b.h,
              fill: fill || undefined,
              html: hasText ? parasToHtml(paras, { bullets: listy, inheritBullets: phType === 'body' }) : '',
              fontSize: isTitle ? 40 : phType === 'subTitle' ? 24 : 20,
              bold: isTitle,
              align: isTitle && phType === 'ctrTitle' ? 'center' : paras[0]?.align,
              valign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : anchor === 't' ? 'top' : isTitle ? 'middle' : 'top',
            });
          }
        } else if (name === 'p:pic') {
          const blip = desc(node, 'a:blip');
          const rid = blip?.getAttribute('r:embed');
          const target = rid && rels[rid];
          const f = target && zip.file(target);
          const ext = extOf(target || '');
          if (f && IMG_MIME[ext]) {
            const src = `data:${IMG_MIME[ext]};base64,${await f.async('base64')}`;
            const b = box || { x: 100, y: 100, w: 400, h: 300 };
            section.elements.push({ type: 'image', src, x: b.x, y: b.y, w: b.w, h: b.h });
            section.blocks.push({ type: 'image', src, width: b.w, height: b.h });
          }
        } else if (name === 'p:graphicFrame') {
          const tbl = desc(node, 'a:tbl');
          if (tbl) {
            const rows = [...tbl.getElementsByTagName('a:tr')].map((tr) => kids(tr, 'a:tc').map((tc) =>
              [...tc.getElementsByTagName('a:p')].map((p) => [...p.getElementsByTagName('a:t')].map((t) => t.textContent).join('')).join('\n').trim()));
            if (rows.length) {
              section.blocks.push({ type: 'table', rows, header: true });
              const b = box || { x: 60, y: 130, w: W - 120, h: 300 };
              section.elements.push({ type: 'table', rows, x: b.x, y: b.y, w: b.w, h: b.h });
            }
          }
        }
      }
    };
    await walk(tree);
    if (!section.title && section.blocks[0]?.type === 'paragraph') {
      const t = section.blocks[0].runs.map((r) => r.text).join('').trim();
      if (t && t.length <= 90 && !/\n/.test(t)) { section.title = t; section.blocks.shift(); }
    }
    // Notes
    const notesRel = Object.values(rels).find((t) => /notesSlide\d+\.xml$/.test(t));
    if (notesRel) {
      const nd = await parse(notesRel);
      if (nd) {
        const texts = [];
        for (const sp of nd.getElementsByTagName('p:sp')) {
          const ph = desc(sp, 'p:ph');
          if (ph?.getAttribute('type') !== 'body') continue;
          for (const p of sp.getElementsByTagName('a:p')) texts.push([...p.getElementsByTagName('a:t')].map((t) => t.textContent).join(''));
        }
        section.notes = texts.join('\n').trim();
      }
    }
    sections.push(section);
  }
  return { sections, paged: true, slideSize: { width: W, height: H } };
}

function readPptxPara(p, color, ptToPx) {
  const pPr = kid(p, 'a:pPr');
  const level = +(pPr?.getAttribute('lvl') || 0);
  const algn = pPr?.getAttribute('algn');
  const align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' ? 'justify' : undefined;
  const runs = [];
  for (const c of p.children) {
    if (c.nodeName === 'a:r' || c.nodeName === 'a:fld') {
      const rPr = kid(c, 'a:rPr');
      const t = kid(c, 'a:t')?.textContent || '';
      const r = { text: t };
      if (rPr) {
        if (rPr.getAttribute('b') === '1') r.bold = true;
        if (rPr.getAttribute('i') === '1') r.italic = true;
        const u = rPr.getAttribute('u');
        if (u && u !== 'none') r.underline = true;
        if (rPr.getAttribute('strike') && rPr.getAttribute('strike') !== 'noStrike') r.strike = true;
        if (rPr.getAttribute('sz')) { r.size = +rPr.getAttribute('sz') / 100; r.px = Math.round(r.size * ptToPx); }
        const col = color(solidColor(rPr));
        if (col) r.color = toHex(col);
        const latin = kid(rPr, 'a:latin')?.getAttribute('typeface');
        if (latin && !latin.startsWith('+')) r.font = latin;
      }
      runs.push(r);
    } else if (c.nodeName === 'a:br') runs.push({ text: '\n' });
  }
  const bullet = kid(pPr, 'a:buAutoNum') ? 'number' : kid(pPr, 'a:buChar') ? 'bullet' : kid(pPr, 'a:buNone') ? null : 'inherit';
  return { runs, level, align, bullet };
}

function esc(s) { return s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])); }

function runHtml(r) {
  let t = esc(r.text).replace(/\n/g, '<br>');
  const css = [];
  if (r.color) css.push(`color:${r.color}`);
  if (r.px) css.push(`font-size:${r.px}px`);
  if (r.font) css.push(`font-family:'${esc(r.font)}'`);
  if (css.length) t = `<span style="${css.join(';')}">${t}</span>`;
  if (r.bold) t = `<b>${t}</b>`;
  if (r.italic) t = `<i>${t}</i>`;
  if (r.underline) t = `<u>${t}</u>`;
  if (r.strike) t = `<s>${t}</s>`;
  return t;
}

function parasToHtml(paras, { bullets, inheritBullets }) {
  if (bullets) {
    const shown = (p) => p.bullet === 'bullet' || p.bullet === 'number' || (p.bullet === 'inherit' && inheritBullets);
    return '<ul>' + paras.map((p) => `<li style="margin-left:${p.level * 1.3}em${shown(p) ? '' : ';list-style:none'}">${p.runs.map(runHtml).join('') || '<br>'}</li>`).join('') + '</ul>';
  }
  return paras.map((p) => `<div${p.align ? ` style="text-align:${p.align}"` : ''}>${p.runs.map(runHtml).join('') || '<br>'}</div>`).join('');
}
