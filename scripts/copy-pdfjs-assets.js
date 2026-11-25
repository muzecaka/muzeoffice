// Copies pdf.js font data and character maps into public/ so PDFs render fully offline.
import { cpSync, existsSync } from 'node:fs';
import { resolve } from 'node:path';

const src = resolve('node_modules/pdfjs-dist');
const dest = resolve('public/pdfjs');
if (!existsSync(src)) process.exit(0);
for (const dir of ['standard_fonts', 'cmaps']) {
  cpSync(resolve(src, dir), resolve(dest, dir), { recursive: true });
}
console.log('Copied pdf.js assets to public/pdfjs');
