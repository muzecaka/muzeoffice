// Writers: turn the intermediate model (ir.js) into real files.

import { MIME, dataURLToBytes, escapeHtml } from '../util.js';
import { runsText, blockText, irToHtmlBody, normalizeImage } from './ir.js';
import { loadXLSX } from './readers.js';

// ======================= Word (.docx) =======================

export async function writeDocx(ir) {
  const D = await import('docx');
  const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType, ImageRun, PageBreak, AlignmentType, ExternalHyperlink, LevelFormat, BorderStyle, ShadingType } = D;

  const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
  const ALIGN = { center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };
  const landscape = !!ir.landscape;
  const CONTENT_W = landscape ? 900 : 600; // px at 96dpi inside 1" margins (A4)
  const CONTENT_H = landscape ? 560 : 900;
  let olInstance = 0;

  const toRuns = (runs, extra = {}) => {
    const out = [];
    for (const r of runs || []) {
      const parts = String(r.text).split('\n');
      const mk = (text, br) => new TextRun({
        text, break: br ? 1 : undefined,
        bold: r.bold || extra.bold, italics: r.italic, underline: r.underline ? {} : undefined, strike: r.strike,
        color: r.color ? r.color.replace('#', '') : undefined,
        size: r.size ? Math.round(r.size * 2) : undefined,
        font: r.font || extra.font,
        highlight: undefined,
        shading: r.highlight ? { type: ShadingType.CLEAR, color: 'auto', fill: r.highlight.replace('#', '') } : undefined,
        style: r.link ? 'Hyperlink' : undefined,
      });
      const runsForR = parts.map((p, i) => mk(p, i > 0));
      if (r.link && /^(https?:|mailto:)/i.test(r.link)) out.push(new ExternalHyperlink({ link: r.link, children: runsForR }));
      else out.push(...runsForR);
    }
    return out;
  };

  const imagePara = async (src, w, h, maxW = CONTENT_W, maxH = CONTENT_H) => {
    const img = await normalizeImage(src);
    w = w || img.width; h = h || img.height;
    const k = Math.min(1, maxW / w, maxH / h);
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new ImageRun({ type: img.type, data: dataURLToBytes(img.src), transformation: { width: Math.round(w * k), height: Math.round(h * k) } })],
    });
  };

  const tableOf = (rows, header) => {
    const width = Math.max(1, ...rows.map((r) => r.length));
    const border = { style: BorderStyle.SINGLE, size: 4, color: 'B8BFCC' };
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
      rows: rows.map((r, ri) => new TableRow({
        tableHeader: header && ri === 0,
        children: Array.from({ length: width }, (_, ci) => new TableCell({
          shading: header && ri === 0 ? { type: ShadingType.CLEAR, color: 'auto', fill: 'EEF2FF' } : undefined,
          children: [new Paragraph({ children: [new TextRun({ text: String(r[ci] ?? ''), bold: header && ri === 0 })] })],
        })),
      })),
    });
  };

  const children = [];
  for (let si = 0; si < ir.sections.length; si++) {
    const s = ir.sections[si];
    if (si > 0 && ir.paged) children.push(new Paragraph({ children: [new PageBreak()] }));
    if (s.imageOnly && s.image) { children.push(await imagePara(s.image.src, s.image.width, s.image.height)); continue; }
    if (s.title && s.blocks[0]?.type !== 'heading') children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(s.title)] }));
    for (const b of s.blocks) {
      if (b.type === 'heading') children.push(new Paragraph({ heading: HEADINGS[Math.min(5, b.level - 1)], alignment: ALIGN[b.align], children: toRuns(b.runs) }));
      else if (b.type === 'paragraph') children.push(new Paragraph({ alignment: ALIGN[b.align], children: toRuns(b.runs) }));
      else if (b.type === 'list') {
        const inst = ++olInstance;
        for (const it of b.items) {
          const level = Math.min(8, it.level || 0);
          children.push(new Paragraph({
            children: toRuns(it.runs),
            ...(b.ordered ? { numbering: { reference: 'ol', level, instance: inst } } : { bullet: { level } }),
          }));
        }
      } else if (b.type === 'table') { children.push(tableOf(b.rows, b.header)); children.push(new Paragraph({ children: [] })); }
      else if (b.type === 'image') { try { children.push(await imagePara(b.src, b.width, b.height)); } catch { /* skip unreadable image */ } }
      else if (b.type === 'pagebreak') children.push(new Paragraph({ children: [new PageBreak()] }));
    }
    if (s.notes) children.push(new Paragraph({ children: [new TextRun({ text: `Notes: ${s.notes}`, italics: true, color: '667085' })] }));
  }
  if (!children.length) children.push(new Paragraph({ children: [] }));

  const doc = new Document({
    creator: 'MuzeOffice',
    title: ir.title || 'Document',
    styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
    numbering: {
      config: [{
        reference: 'ol',
        levels: Array.from({ length: 9 }, (_, l) => ({
          level: l, format: [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][l % 3], text: `%${l + 1}.`, alignment: AlignmentType.START,
          style: { paragraph: { indent: { left: 720 * (l + 1), hanging: 360 } } },
        })),
      }],
    },
    sections: [{
      properties: { page: { size: landscape ? { orientation: 'landscape', width: 16838, height: 11906 } : { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
      children,
    }],
  });
  return Packer.toBlob(doc);
}

// ======================= Spreadsheet (.xlsx / .csv / .ods) =======================

const NUM_RE = /^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/;
function cellValue(v) {
  if (typeof v !== 'string') return v;
  const t = v.trim();
  if (NUM_RE.test(t) && !(t.length > 1 && t.startsWith('0') && !t.startsWith('0.'))) return Number(t.replace(/,/g, ''));
  return v;
}

/** Builds sheet tables from any doc: real tables first, then PDF grids, then plain text lines. */
export function irToSheets(ir) {
  const sheets = [];
  const used = new Set();
  const nameOf = (n, i) => {
    let base = String(n || `Sheet${i + 1}`).replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 28) || `Sheet${i + 1}`;
    let name = base, j = 2;
    while (used.has(name.toLowerCase())) name = `${base.slice(0, 26)} ${j++}`;
    used.add(name.toLowerCase());
    return name;
  };
  const tables = [];
  ir.sections.forEach((s, si) => s.blocks.forEach((b) => { if (b.type === 'table') tables.push({ title: s.title || (ir.paged ? `${ir.slideSize ? 'Slide' : 'Page'} ${si + 1}` : ''), rows: b.rows }); }));
  if (tables.length) {
    tables.forEach((t, i) => sheets.push({ name: nameOf(t.title || `Table ${i + 1}`, i), rows: t.rows }));
    return sheets;
  }
  if (ir.sections.some((s) => s.grid?.length)) {
    const rows = [];
    ir.sections.forEach((s, i) => { if (i > 0 && rows.length) rows.push([]); rows.push(...(s.grid || [])); });
    sheets.push({ name: nameOf(ir.title, 0), rows });
    return sheets;
  }
  const rows = [];
  for (const s of ir.sections) {
    if (s.title) rows.push([s.title]);
    for (const b of s.blocks) {
      if (b.type === 'heading' || b.type === 'paragraph') {
        for (const line of runsText(b.runs).split('\n')) rows.push(line.includes('\t') ? line.split('\t') : [line]);
      } else if (b.type === 'list') for (const it of b.items) rows.push([`${'  '.repeat(it.level || 0)}${runsText(it.runs)}`]);
    }
  }
  sheets.push({ name: nameOf(ir.title, 0), rows });
  return sheets;
}

export async function writeSpreadsheet(ir, bookType = 'xlsx') {
  const XLSX = await loadXLSX();
  const wb = XLSX.utils.book_new();
  const sheets = irToSheets(ir);
  for (const sh of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(sh.rows.map((r) => r.map(cellValue)));
    const width = Math.max(0, ...sh.rows.map((r) => r.length));
    ws['!cols'] = Array.from({ length: width }, (_, c) => ({ wch: Math.min(60, Math.max(8, ...sh.rows.map((r) => String(r[c] ?? '').length + 2))) }));
    XLSX.utils.book_append_sheet(wb, ws, sh.name);
  }
  if (!sheets.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[]]), 'Sheet1');
  if (bookType === 'csv') {
    const csv = XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]]);
    return new Blob(['﻿' + csv], { type: MIME.csv });
  }
  const out = XLSX.write(wb, { bookType, type: 'array' });
  return new Blob([out], { type: MIME[bookType] });
}

// ======================= PowerPoint (.pptx) =======================

export async function writePptx(ir) {
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5 in
  pptx.title = ir.title || 'Presentation';
  const SW = 13.333, SH = 7.5;
  const ACCENT = '4F46E5';

  const fitBox = (w, h, bx, by, bw, bh) => {
    const k = Math.min(bw / w, bh / h);
    return { x: bx + (bw - w * k) / 2, y: by + (bh - h * k) / 2, w: w * k, h: h * k };
  };
  const addTitle = (slide, title) => {
    if (!title) return;
    slide.addText(title, { x: 0.6, y: 0.35, w: SW - 1.2, h: 0.9, fontSize: 30, bold: true, color: '1F2328', fontFace: 'Calibri', fit: 'shrink', valign: 'middle' });
    slide.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.25, w: 1.2, h: 0.06, fill: { color: ACCENT }, line: { color: ACCENT } });
  };
  const toText = (runs, extra = {}) => runs.map((r) => ({
    text: r.text,
    options: { bold: r.bold, italic: r.italic, underline: r.underline ? { style: 'sng' } : undefined, strike: r.strike ? 'sngStrike' : undefined, color: r.color?.replace('#', ''), hyperlink: r.link ? { url: r.link } : undefined, ...extra },
  }));

  // Group content into slides.
  const slides = [];
  const blocksOf = ir.sections;
  for (const s of blocksOf) {
    if (s.imageOnly && s.image) { slides.push({ image: s.image, full: true, notes: s.notes }); continue; }
    let cur = { title: s.title || '', items: [], notes: s.notes };
    let size = 0;
    const push = () => {
      if (cur.items.length || (cur.title && !cur.titleUsed)) slides.push(cur);
      cur = { title: cur.title && !cur.cover ? cur.title.replace(/( \(cont\.\))?$/, ' (cont.)') : '', items: [] };
      size = 0;
    };
    for (const b of s.blocks) {
      if (b.type === 'heading' && b.level <= 2) {
        if (cur.items.length || (cur.titleFromHeading && !cur.titleUsed)) push();
        cur.titleUsed = false;
        cur.title = runsText(b.runs);
        cur.titleFromHeading = true;
        // A leading H1 in a flowing document becomes a cover slide.
        if (b.level === 1 && !slides.length && !ir.paged && !s.title) cur.cover = true;
        continue;
      }
      if (cur.cover && (b.type !== 'paragraph' || cur.items.length >= 2)) push();
      if (b.type === 'table' || b.type === 'image') {
        const title = cur.title;
        if (cur.items.length) push();
        slides.push(b.type === 'table' ? { title, table: b.rows, header: b.header } : { title, image: { src: b.src, width: b.width, height: b.height } });
        cur = { title, items: [], titleUsed: true };
        continue;
      }
      if (b.type === 'pagebreak') { push(); continue; }
      if (b.type === 'list') {
        for (const it of b.items) {
          const t = runsText(it.runs);
          if (size + t.length > 650 || cur.items.length >= 9) push();
          cur.items.push({ runs: it.runs, bullet: b.ordered ? { type: 'number' } : true, indent: it.level || 0 });
          size += t.length;
        }
        continue;
      }
      const t = blockText(b);
      if (!t.trim()) continue;
      if (cur.items.length && (size + t.length > 650 || cur.items.length >= 9)) push();
      cur.items.push({ runs: b.runs, bullet: false, sub: b.type === 'heading' });
      size += t.length;
    }
    push();
  }
  if (!slides.length) slides.push({ title: ir.title || 'Untitled', items: [] });

  for (const sd of slides) {
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };
    if (sd.notes) slide.addNotes(sd.notes);
    if (sd.full) {
      const img = await normalizeImage(sd.image.src);
      slide.addImage({ data: img.src, ...fitBox(sd.image.width, sd.image.height, 0, 0, SW, SH) });
      continue;
    }
    if (sd.cover) {
      slide.background = { color: ACCENT };
      slide.addText(sd.title, { x: 0.8, y: 2.4, w: SW - 1.6, h: 1.6, fontSize: 44, bold: true, color: 'FFFFFF', fontFace: 'Calibri', fit: 'shrink', valign: 'middle' });
      const sub = sd.items.map((i) => runsText(i.runs)).join('\n');
      if (sub) slide.addText(sub, { x: 0.8, y: 4.1, w: SW - 1.6, h: 1.4, fontSize: 20, color: 'E0E7FF', fontFace: 'Calibri', fit: 'shrink', valign: 'top' });
      continue;
    }
    addTitle(slide, sd.title);
    const top = sd.title ? 1.55 : 0.5;
    if (sd.table) {
      const cols = Math.max(1, ...sd.table.map((r) => r.length));
      const rows = sd.table.map((r, ri) => Array.from({ length: cols }, (_, ci) => ({
        text: String(r[ci] ?? ''),
        options: sd.header && ri === 0 ? { bold: true, fill: { color: 'EEF2FF' } } : {},
      })));
      slide.addTable(rows, {
        x: 0.6, y: top, w: SW - 1.2, fontSize: cols > 8 ? 9 : cols > 5 ? 11 : 13, fontFace: 'Calibri', color: '1F2328',
        border: { type: 'solid', pt: 0.75, color: 'C3C8D4' }, autoPage: true, autoPageRepeatHeader: !!sd.header, autoPageHeaderRows: sd.header ? 1 : 0,
        newSlideStartY: 0.5, margin: 0.05,
      });
      continue;
    }
    if (sd.image) {
      try {
        const img = await normalizeImage(sd.image.src);
        slide.addImage({ data: img.src, ...fitBox(sd.image.width || img.width, sd.image.height || img.height, 0.6, top, SW - 1.2, SH - top - 0.4) });
      } catch { /* skip */ }
      continue;
    }
    if (sd.items.length) {
      const text = [];
      for (const it of sd.items) {
        const parts = toText(it.runs, it.sub ? { bold: true } : {});
        if (!parts.length) continue;
        parts[0].options = { ...parts[0].options, bullet: it.bullet || false, indentLevel: it.indent || 0, paraSpaceAfter: 6 };
        parts[parts.length - 1].options = { ...parts[parts.length - 1].options, breakLine: true };
        text.push(...parts);
      }
      slide.addText(text, { x: 0.7, y: top, w: SW - 1.4, h: SH - top - 0.4, fontSize: 20, color: '333A47', fontFace: 'Calibri', valign: 'top', fit: 'shrink' });
    }
  }
  return pptx.write({ outputType: 'blob' });
}

// ======================= PDF =======================

// Standard PDF fonts only cover Western (WinAnsi) characters; map common symbols and drop the rest.
const WIN_ANSI_EXTRA = '€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ';
function pdfSafe(s) {
  return String(s)
    .replace(/[‐‑‒]/g, '-').replace(/[•●▪■]/g, '•').replace(/ /g, ' ')
    .replace(/[←-⇿]/g, '->').replace(/[✓✔]/g, 'v')
    .replace(/./gu, (ch) => (ch.charCodeAt(0) < 256 || WIN_ANSI_EXTRA.includes(ch) ? ch : '?'));
}

export async function writePdf(ir) {
  const { jsPDF } = await import('jspdf');
  const { autoTable } = await import('jspdf-autotable');
  const landscape = !!ir.landscape;
  const doc = new jsPDF({ unit: 'pt', format: 'a4', orientation: landscape ? 'landscape' : 'portrait', compress: true });
  doc.setProperties({ title: ir.title || 'Document', creator: 'MuzeOffice' });
  let W = doc.internal.pageSize.getWidth();
  let H = doc.internal.pageSize.getHeight();
  const M = 54;
  let y = M;
  let pageUsed = false;

  const newPage = (fmt) => {
    if (fmt) doc.addPage(fmt, fmt[0] > fmt[1] ? 'landscape' : 'portrait');
    else doc.addPage('a4', landscape ? 'landscape' : 'portrait');
    W = doc.internal.pageSize.getWidth();
    H = doc.internal.pageSize.getHeight();
    y = M;
    pageUsed = false;
  };
  const ensure = (h) => { if (y + h > H - M && pageUsed) newPage(); };
  const fontStyle = (r) => (r.bold && r.italic ? 'bolditalic' : r.bold ? 'bold' : r.italic ? 'italic' : 'normal');
  const fontFamily = (r) => (/courier|mono|consol/i.test(r.font || '') ? 'courier' : /times|serif|georgia|garamond|cambria/i.test(r.font || '') && !/sans/i.test(r.font || '') ? 'times' : 'helvetica');
  const rgb = (hex) => { const n = parseInt((hex || '#1f2328').slice(1), 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; };

  /** Lays out rich text runs with word wrapping. */
  const drawRuns = (runs, { size = 11, x = M, width = W - 2 * M, align, lineGap = 1.4, base = {} } = {}) => {
    const tokens = [];
    for (const r0 of runs) {
      const r = { ...base, ...r0, bold: r0.bold ?? base.bold };
      for (const part of pdfSafe(r.text).split(/(\n|\s+)/)) {
        if (!part) continue;
        tokens.push({ text: part, r, nl: part === '\n', space: /^\s+$/.test(part) && part !== '\n' });
      }
    }
    const lines = [[]];
    let lw = 0;
    const measure = (t) => { const s = t.r.size || size; doc.setFont(fontFamily(t.r), fontStyle(t.r)); doc.setFontSize(s); return doc.getTextWidth(t.text); };
    for (const t of tokens) {
      if (t.nl) { lines.push([]); lw = 0; continue; }
      const line = lines[lines.length - 1];
      if (t.space) { if (line.length) { t.text = ' '; t.w = measure(t); line.push(t); lw += t.w; } continue; }
      t.w = measure(t);
      if (lw + t.w > width && line.length) {
        while (line.length && line[line.length - 1].space) lw -= line.pop().w;
        lines.push([]);
        lw = 0;
      }
      if (t.w > width) {
        // Break very long words.
        const pieces = doc.splitTextToSize(t.text, width);
        pieces.forEach((p, i) => { if (i) { lines.push([]); lw = 0; } const tt = { ...t, text: p }; tt.w = measure(tt); lines[lines.length - 1].push(tt); lw += tt.w; });
        continue;
      }
      lines[lines.length - 1].push(t);
      lw += t.w;
    }
    for (const line of lines) {
      while (line.length && line[line.length - 1].space) line.pop();
      const lh = Math.max(size, ...line.map((t) => t.r.size || size)) * lineGap;
      ensure(lh);
      const total = line.reduce((a, t) => a + t.w, 0);
      let cx = x + (align === 'center' ? (width - total) / 2 : align === 'right' ? width - total : 0);
      const baseline = y + lh * 0.78;
      for (const t of line) {
        doc.setFont(fontFamily(t.r), fontStyle(t.r));
        doc.setFontSize(t.r.size || size);
        doc.setTextColor(...rgb(t.r.color));
        if (t.r.highlight) { doc.setFillColor(...rgb(t.r.highlight)); doc.rect(cx, y + lh * 0.12, t.w, lh * 0.8, 'F'); }
        doc.text(t.text, cx, baseline);
        if (t.r.underline || t.r.strike) {
          doc.setDrawColor(...rgb(t.r.color));
          doc.setLineWidth(0.6);
          const ly = t.r.strike ? baseline - (t.r.size || size) * 0.3 : baseline + 1.5;
          doc.line(cx, ly, cx + t.w, ly);
        }
        if (t.r.link) doc.link(cx, y, t.w, lh, { url: t.r.link });
        cx += t.w;
      }
      y += lh;
      pageUsed = true;
    }
  };

  // jsPDF's decoders are strict; re-encode through a canvas when an image is rejected.
  const addImg = async (img, ...rest) => {
    try { doc.addImage(img.src, img.type === 'jpg' ? 'JPEG' : 'PNG', ...rest, undefined, 'FAST'); }
    catch {
      const re = await normalizeImage(img.src, 2400, true);
      doc.addImage(re.src, re.type === 'jpg' ? 'JPEG' : 'PNG', ...rest, undefined, 'FAST');
    }
  };

  const drawImage = async (src, w, h) => {
    const img = await normalizeImage(src);
    w = w || img.width; h = h || img.height;
    const maxW = W - 2 * M, maxH = H - 2 * M;
    const k = Math.min(1, maxW / w, maxH / h) * (w > maxW * 0.9 ? 1 : 0.75);
    const dw = w * k, dh = h * k;
    ensure(dh);
    await addImg(img, M + (maxW - dw) / 2, y, dw, dh);
    y += dh + 10;
    pageUsed = true;
  };

  for (let si = 0; si < ir.sections.length; si++) {
    const s = ir.sections[si];
    if (s.imageOnly && s.image) {
      // Full-page snapshot at its original page size.
      const fmt = [s.image.width, s.image.height];
      if (si === 0 && !pageUsed) { doc.deletePage(1); doc.addPage(fmt, fmt[0] > fmt[1] ? 'landscape' : 'portrait'); }
      else doc.addPage(fmt, fmt[0] > fmt[1] ? 'landscape' : 'portrait');
      const pw = doc.internal.pageSize.getWidth(), ph = doc.internal.pageSize.getHeight();
      const img = await normalizeImage(s.image.src);
      await addImg(img, 0, 0, pw, ph);
      pageUsed = true;
      if (si < ir.sections.length - 1 && !ir.sections[si + 1].imageOnly) newPage();
      continue;
    }
    if (si > 0 && ir.paged && pageUsed) newPage();
    if (s.title && s.blocks[0]?.type !== 'heading') { drawRuns([{ text: s.title, bold: true }], { size: 18 }); y += 6; }
    for (const b of s.blocks) {
      if (b.type === 'heading') {
        const size = [24, 19, 15, 13, 12, 11][Math.min(5, b.level - 1)];
        y += size * 0.5;
        ensure(size * 3);
        drawRuns(b.runs, { size, align: b.align, base: { bold: true }, lineGap: 1.25 });
        y += size * 0.3;
      } else if (b.type === 'paragraph') {
        drawRuns(b.runs, { size: 11, align: b.align });
        y += 6;
      } else if (b.type === 'list') {
        b.items.forEach((it, i) => {
          const indent = 16 + (it.level || 0) * 18;
          const marker = b.ordered ? `${i + 1}.` : (it.level || 0) % 2 ? '–' : '•';
          ensure(16);
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(11);
          doc.setTextColor(31, 35, 40);
          doc.text(marker, M + indent - 12, y + 11 * 1.4 * 0.78);
          drawRuns(it.runs, { size: 11, x: M + indent, width: W - 2 * M - indent });
          y += 2;
        });
        y += 6;
      } else if (b.type === 'table') {
        const cols = Math.max(1, ...b.rows.map((r) => r.length));
        const rows = b.rows.map((r) => Array.from({ length: cols }, (_, i) => pdfSafe(r[i] ?? '')));
        autoTable(doc, {
          startY: y,
          head: b.header && rows.length > 1 ? [rows[0]] : undefined,
          body: b.header && rows.length > 1 ? rows.slice(1) : rows,
          margin: { left: M, right: M, top: M, bottom: M },
          styles: { fontSize: cols > 10 ? 6.5 : cols > 6 ? 8 : 9.5, cellPadding: 3, overflow: 'linebreak', lineColor: [200, 205, 215], lineWidth: 0.5, textColor: [31, 35, 40] },
          headStyles: { fillColor: [79, 70, 229], textColor: 255 },
          theme: 'grid',
        });
        y = (doc.lastAutoTable?.finalY ?? y) + 12;
        pageUsed = true;
      } else if (b.type === 'image') {
        try { await drawImage(b.src, b.width, b.height); } catch { /* skip */ }
      } else if (b.type === 'pagebreak') {
        if (pageUsed) newPage();
      }
    }
  }
  return doc.output('blob');
}

// ======================= HTML / text / markdown =======================

export function writeHtml(ir) {
  const body = irToHtmlBody(ir);
  const html = `<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${escapeHtml(ir.title || 'Document')}</title>
<style>
body{font-family:Calibri,'Segoe UI',Arial,sans-serif;max-width:860px;margin:40px auto;padding:0 20px;line-height:1.55;color:#1f2328}
table{border-collapse:collapse;width:100%;margin:1em 0}td,th{border:1px solid #c3c8d4;padding:4px 8px;text-align:left}th{background:#eef2ff}
img{max-width:100%;height:auto}hr.page-break{border:0;border-top:1px dashed #c3c8d4;margin:2em 0}
</style></head><body>
${body}
</body></html>`;
  return new Blob([html], { type: MIME.html });
}

export function irToText(ir) {
  const out = [];
  ir.sections.forEach((s, i) => {
    if (ir.paged && ir.sections.length > 1) out.push(`${i ? '\n' : ''}----- ${ir.slideSize ? 'Slide' : 'Page'} ${i + 1} -----`);
    if (s.title) out.push(s.title, '');
    for (const b of s.blocks) {
      if (b.type === 'heading') out.push(runsText(b.runs).toUpperCase(), '');
      else if (b.type === 'paragraph') out.push(runsText(b.runs), '');
      else if (b.type === 'list') { b.items.forEach((it, n) => out.push(`${'  '.repeat(it.level || 0)}${b.ordered ? `${n + 1}.` : '•'} ${runsText(it.runs)}`)); out.push(''); }
      else if (b.type === 'table') { out.push(...b.rows.map((r) => r.join('\t')), ''); }
    }
    if (s.notes) out.push(`Notes: ${s.notes}`, '');
  });
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}

export const writeTxt = (ir) => new Blob([irToText(ir)], { type: MIME.txt });

const mdRuns = (runs) => runs.map((r) => {
  let t = r.text.replace(/([*_`[\]])/g, '\\$1').replace(/\n/g, '  \n');
  if (!t.trim()) return t;
  if (r.bold) t = `**${t}**`;
  if (r.italic) t = `*${t}*`;
  if (r.strike) t = `~~${t}~~`;
  if (r.link) t = `[${t}](${r.link})`;
  return t;
}).join('');

export function writeMd(ir) {
  const out = [];
  for (const s of ir.sections) {
    if (s.title) out.push(`## ${s.title}`, '');
    for (const b of s.blocks) {
      if (b.type === 'heading') out.push(`${'#'.repeat(b.level)} ${mdRuns(b.runs)}`, '');
      else if (b.type === 'paragraph') out.push(mdRuns(b.runs), '');
      else if (b.type === 'list') { b.items.forEach((it, n) => out.push(`${'  '.repeat(it.level || 0)}${b.ordered ? `${n + 1}.` : '-'} ${mdRuns(it.runs)}`)); out.push(''); }
      else if (b.type === 'table' && b.rows.length) {
        const cols = Math.max(...b.rows.map((r) => r.length));
        const row = (r) => `| ${Array.from({ length: cols }, (_, i) => String(r[i] ?? '').replace(/\|/g, '\\|')).join(' | ')} |`;
        out.push(row(b.rows[0]), `|${' --- |'.repeat(cols)}`, ...b.rows.slice(1).map(row), '');
      } else if (b.type === 'image') out.push(`![image](${b.src.length > 200 ? 'embedded-image' : b.src})`, '');
    }
  }
  return new Blob([out.join('\n').replace(/\n{3,}/g, '\n\n')], { type: MIME.md });
}
