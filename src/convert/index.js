// Conversion orchestrator: decides which outputs each input supports and runs the pipeline.

import { baseName, extOf, fileKind, readAs, MIME } from '../util.js';
import { readFile, readImages } from './readers.js';
import { writeDocx, writeSpreadsheet, writePptx, writePdf, writeHtml, writeTxt, writeMd } from './writers.js';

export const FORMATS = {
  pdf: { label: 'PDF', desc: 'Portable document' },
  docx: { label: 'Word', desc: 'Editable document' },
  xlsx: { label: 'Excel', desc: 'Spreadsheet' },
  csv: { label: 'CSV', desc: 'Comma-separated values' },
  ods: { label: 'ODS', desc: 'OpenDocument sheet' },
  pptx: { label: 'PowerPoint', desc: 'Presentation' },
  html: { label: 'HTML', desc: 'Web page' },
  txt: { label: 'Text', desc: 'Plain text' },
  md: { label: 'Markdown', desc: 'Formatted text' },
  png: { label: 'PNG', desc: 'Image (keeps transparency)' },
  jpg: { label: 'JPG', desc: 'Image (small, for photos)' },
  webp: { label: 'WebP', desc: 'Small modern image' },
  mp4: { label: 'MP4', desc: 'Video (plays everywhere)' },
  webm: { label: 'WebM', desc: 'Video (web, small)' },
  mov: { label: 'MOV', desc: 'Video (Apple QuickTime)' },
  mkv: { label: 'MKV', desc: 'Video (Matroska)' },
  mp3: { label: 'MP3', desc: 'Audio (plays everywhere)' },
  wav: { label: 'WAV', desc: 'Audio (uncompressed)' },
  ogg: { label: 'OGG', desc: 'Audio (Opus/Vorbis)' },
  m4a: { label: 'M4A', desc: 'Audio (AAC)' },
  flac: { label: 'FLAC', desc: 'Audio (lossless)' },
};

const TARGETS = {
  pdf: ['docx', 'pptx', 'xlsx', 'csv', 'txt', 'html', 'md', 'png', 'jpg'],
  doc: ['pdf', 'docx', 'pptx', 'xlsx', 'csv', 'html', 'txt', 'md'],
  sheet: ['pdf', 'docx', 'pptx', 'xlsx', 'csv', 'ods', 'html', 'txt', 'md'],
  slides: ['pdf', 'docx', 'xlsx', 'html', 'txt', 'md', 'png', 'jpg'],
  image: ['png', 'jpg', 'webp', 'pdf', 'docx', 'pptx'],
  video: ['mp4', 'webm', 'mov', 'mkv', 'mp3', 'wav', 'ogg', 'm4a'],
  audio: ['mp3', 'wav', 'ogg', 'm4a'],
};

export function targetsFor(files) {
  if (!files.length) return [];
  const kinds = new Set(files.map((f) => fileKind(f.name)));
  if (kinds.has(null)) return [];
  if (kinds.size > 1) {
    // Mixed inputs: only offer outputs every input supports.
    return [...kinds].map((k) => TARGETS[k]).reduce((a, b) => a.filter((x) => b.includes(x)));
  }
  const kind = [...kinds][0];
  // PDF → PDF means "compress".
  if (kind === 'pdf') return ['pdf', ...TARGETS.pdf];
  const exts = new Set(files.map((f) => extOf(f.name)));
  // Same-format output is useful for media (compress, resize, trim) but not for documents.
  if (kind === 'video' || kind === 'audio') return TARGETS[kind];
  return TARGETS[kind].filter((t) => !(exts.size === 1 && exts.has(t)));
}

/** Options that matter for a given conversion (shown in the UI). */
export function optionsFor(files, target) {
  const kinds = new Set(files.map((f) => fileKind(f.name)));
  if (kinds.size === 1 && kinds.has('pdf') && target === 'pdf') return ['compress'];
  if (kinds.size === 1 && kinds.has('image')) return ['image'];
  if ([...kinds].every((k) => k === 'video' || k === 'audio')) return ['media'];
  if (kinds.has('pdf') && ['docx', 'pptx'].includes(target)) return ['layout'];
  return [];
}

async function pdfToImages(file, type, onProgress) {
  const { loadPdf, renderPage } = await import('../lib/pdfjs.js');
  const pdf = await loadPdf(await readAs(file));
  const blobs = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    onProgress?.(`Rendering page ${p} of ${pdf.numPages}…`);
    const canvas = await renderPage(await pdf.getPage(p), 2);
    blobs.push(await new Promise((r) => canvas.toBlob(r, type === 'png' ? 'image/png' : 'image/jpeg', 0.92)));
  }
  await pdf.destroy();
  return blobs;
}

async function zipImages(blobs, name, ext) {
  if (blobs.length === 1) return { blob: blobs[0], name: `${name}.${ext}` };
  const JSZip = (await import('jszip')).default;
  const zip = new JSZip();
  const pad = String(blobs.length).length;
  blobs.forEach((b, i) => zip.file(`${name}-${String(i + 1).padStart(pad, '0')}.${ext}`, b));
  return { blob: await zip.generateAsync({ type: 'blob' }), name: `${name}-${ext}.zip` };
}

async function writeIR(ir, target) {
  switch (target) {
    case 'docx': return writeDocx(ir);
    case 'xlsx': case 'ods': case 'csv': return writeSpreadsheet(ir, target);
    case 'pptx': return writePptx(ir);
    case 'pdf': return writePdf(ir);
    case 'html': return writeHtml(ir);
    case 'txt': return writeTxt(ir);
    case 'md': return writeMd(ir);
    default: throw new Error(`Cannot write .${target}`);
  }
}

/** Converts one file (or a set of images, combined) → [{ blob, name }]. */
export async function convertFiles(files, target, { layout = 'text', onProgress, image, media, compress = 'recommended' } = {}) {
  const results = [];
  const images = files.filter((f) => fileKind(f.name) === 'image');
  const avs = files.filter((f) => ['video', 'audio'].includes(fileKind(f.name)));
  const others = files.filter((f) => !['image', 'video', 'audio'].includes(fileKind(f.name)));
  if (avs.length) {
    const { convertMedia, parseTime } = await import('./media.js');
    const m = media || {};
    for (let i = 0; i < avs.length; i++) {
      const f = avs[i];
      const label = avs.length > 1 ? `${f.name} (${i + 1} of ${avs.length})` : f.name;
      onProgress?.(`Converting ${label}…`);
      const blob = await convertMedia(f, target, { ...m, start: parseTime(m.start), end: parseTime(m.end) }, (p) => onProgress?.(`Converting ${label}… ${Math.round(p * 100)}%`));
      results.push({ blob, name: `${baseName(f.name)}.${target}` });
    }
  }

  if (images.length) {
    const io = await import('../lib/imageops.js');
    const opt = image || {};
    const prepared = [];
    for (let i = 0; i < images.length; i++) {
      const f = images[i];
      onProgress?.(`Processing image ${i + 1} of ${images.length}…`);
      let canvas = await io.fileToCanvas(f);
      if (opt.removeBg) {
        const { removeBackground } = await import('../lib/bgremove.js');
        canvas = await removeBackground(canvas, { onProgress });
      }
      const t = io.targetSize(canvas.width, canvas.height, opt.resize);
      if (Math.round(t.w) !== canvas.width || Math.round(t.h) !== canvas.height) canvas = io.resizeCanvas(canvas, t.w, t.h);
      prepared.push({ canvas, name: baseName(f.name) });
    }
    if (['png', 'jpg', 'webp'].includes(target)) {
      const blobs = [];
      for (const p of prepared) blobs.push({ blob: await io.canvasToBlob(p.canvas, target, opt.quality ?? 0.9), name: `${p.name}.${target}` });
      if (blobs.length === 1) results.push(blobs[0]);
      else {
        const JSZip = (await import('jszip')).default;
        const zip = new JSZip();
        const used = new Set();
        for (const b of blobs) { let n = b.name, k = 2; while (used.has(n)) n = b.name.replace(/(\.\w+)$/, ` (${k++})$1`); used.add(n); zip.file(n, b.blob); }
        results.push({ blob: await zip.generateAsync({ type: 'blob' }), name: `images-${target}.zip` });
      }
    } else {
      const files2 = [];
      for (const p of prepared) files2.push(new File([await io.canvasToBlob(p.canvas, 'png')], `${p.name}.png`, { type: 'image/png' }));
      onProgress?.('Combining images…');
      const ir = await readImages(files2);
      results.push({ blob: await writeIR(ir, target), name: `${images.length === 1 ? baseName(images[0].name) : 'Images'}.${target}` });
    }
  }

  for (const file of others) {
    const kind = fileKind(file.name);
    const name = baseName(file.name);
    onProgress?.(`Converting ${file.name}…`);
    if (kind === 'pdf' && target === 'pdf') {
      const { compressPdf } = await import('../lib/pdfcompress.js');
      const res = await compressPdf(new Uint8Array(await readAs(file)), compress, onProgress);
      results.push({ blob: new Blob([res.bytes], { type: 'application/pdf' }), name: `${name}${res.changed ? ' (compressed)' : ''}.pdf`, info: res });
      continue;
    }
    if (kind === 'pdf' && (target === 'png' || target === 'jpg')) {
      results.push(await zipImages(await pdfToImages(file, target, onProgress), name, target));
      continue;
    }
    if (kind === 'slides' && ['pdf', 'png', 'jpg'].includes(target)) {
      // Render slides visually for faithful output.
      const { readPptx } = await import('./readers.js');
      const { irToDeck, deckToPdf, slidesToCanvases } = await import('../editors/slides-render.js');
      const deck = irToDeck(await readPptx(await readAs(file)));
      if (target === 'pdf') results.push({ blob: await deckToPdf(deck, { onProgress }), name: `${name}.pdf` });
      else {
        const canvases = await slidesToCanvases(deck, { onProgress });
        const blobs = await Promise.all(canvases.map((c) => new Promise((r) => c.toBlob(r, target === 'png' ? 'image/png' : 'image/jpeg', 0.92))));
        results.push(await zipImages(blobs, name, target));
      }
      continue;
    }
    const ir = await readFile(file, { snapshots: kind === 'pdf' && layout === 'exact', onProgress });
    onProgress?.(`Writing ${FORMATS[target].label}…`);
    results.push({ blob: await writeIR(ir, target), name: `${name}.${target}` });
  }
  for (const r of results) if (!r.blob.type && MIME[extOf(r.name)]) r.blob = new Blob([r.blob], { type: MIME[extOf(r.name)] });
  return results;
}
