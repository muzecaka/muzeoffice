// Copies runtime assets from node_modules into public/ so they work fully offline:
// - pdf.js font data and character maps
import { cpSync, existsSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';

const pdfjs = resolve('node_modules/pdfjs-dist');
if (existsSync(pdfjs)) {
  for (const dir of ['standard_fonts', 'cmaps']) cpSync(resolve(pdfjs, dir), resolve('public/pdfjs', dir), { recursive: true });
  console.log('Copied pdf.js assets to public/pdfjs');
}
