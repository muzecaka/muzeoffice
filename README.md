# MuzeOffice

A free, installable office suite that runs entirely in the browser. It has no accounts, no subscriptions and no server. Files never leave the device, and it works offline once installed.

## What's inside

| App | What it does | Opens | Saves / exports |
|---|---|---|---|
| **Document** | Rich text editor with headings, fonts, colours, lists, tables, images, links, page breaks, find & replace, word count and print | .docx .html .txt .md | .docx .pdf .pptx .xlsx .html .md .txt |
| **Spreadsheet** | Grid with ~70 Excel-style formulas, multiple sheets, number formats, styles, sort, AutoSum, copy/paste with Excel, undo/redo | .xlsx .xls .csv .tsv .ods | .xlsx .csv .ods .pdf .docx .pptx .html .md |
| **Presentation** | Slides with text, images, shapes and tables, 6 themes, layouts, speaker notes and full-screen present mode | .pptx | .pptx .pdf .png (zip) .docx .xlsx .html .txt |
| **PDF editor** | Add text, **edit existing text**, highlight, white-out, **redact**, draw, sign, add images, fill forms, rotate/delete/reorder/insert pages, merge, extract, split | .pdf, images | .pdf .docx .pptx .xlsx .png .txt .html |
| **Image editor** | Crop (with ratios), rotate, flip, resize, brightness/contrast/saturation/hue/blur, filters, pen, eraser, text, **AI background removal**, remove a plain colour, **logo / object remover**, touch-up brushes | .png .jpg .webp .gif .bmp | .png .jpg .webp .pdf .docx .pptx |
| **Converter** | Batch conversion between all of the above | everything above | see the table below |

### Conversions

| From | To |
|---|---|
| PDF | Word, PowerPoint, Excel, CSV, Text, HTML, Markdown, PNG/JPG |
| Word / HTML / Text / Markdown | PDF, PowerPoint, Excel, CSV, HTML, Text, Markdown, Word |
| Excel / CSV / ODS | PDF, Word, PowerPoint, Excel, CSV, ODS, HTML, Text, Markdown |
| PowerPoint | PDF, Word, Excel, HTML, Text, Markdown, PNG/JPG |
| Images | PDF (combined), Word, PowerPoint |

For PDF → Word and PDF → PowerPoint you choose between **Editable text** and **Exact look**. Editable text recovers headings, paragraphs, lists and tables. Exact look turns each page into a picture.

### Video & audio

The Converter converts video (MP4, MOV, WebM, MKV) and audio (MP3, WAV, OGG, M4A/AAC, FLAC) on the device with [Mediabunny](https://mediabunny.dev) (MPL-2.0) and the browser's built-in WebCodecs encoders: change format, resolution and quality, trim, remove sound, or extract the sound as MP3/WAV/OGG/M4A. MP4/MOV are written as H.264 + AAC so they play everywhere. FLAC can be read but not written (browsers have no FLAC encoder). AVI/WMV are not supported.

### Saving

- **Save (Ctrl+S)** keeps the file on the device, writes it back to the original file on the computer when it was opened from disk (desktop Chrome/Edge, after a one-time confirmation), and uploads to Google Drive when the file is in Drive.
- **Save As…** chooses a name, format and location (a folder on the computer, or Google Drive). Other browsers download the file instead.

### Image tools

- **Background removal** uses the U²-Net-p model (Apache-2.0) with ONNX Runtime Web, entirely on the device. The model (`public/models/u2netp.onnx`, ~4.6 MB) and the runtime (~15 MB) download the first time it is used and are then cached for offline use.
- **Logo / object remover** fills the marked area from its surroundings (multi-scale fill with matched grain). It works best on plain, gradient or softly textured backgrounds; detailed areas (faces, text, patterns) come out smoothed. Only use it on images you have the rights to edit.
- The Converter batch-converts images to PNG / JPG / WebP with resize (percent, max size, exact), quality and optional background removal.

## Run it

Requires Node 18+.

```bash
npm install        # also copies pdf.js fonts into public/pdfjs
npm run dev        # http://localhost:5173
npm run build      # production build in dist/
npm run preview    # serve the production build at http://localhost:4173
```

## Deploy

`dist/` is a static site. Host it on any static host over **HTTPS**, which is required for installation and offline use. Netlify, Vercel, Cloudflare Pages, GitHub Pages or your own server all work. Once a user opens it, the browser offers **Install**. The installed desktop app can also open PDF, Word, Excel and PowerPoint files directly from the file manager ("Open with").

On **Android**, the installed app appears in the system **Share** menu. Sharing one file opens it in the right editor, sharing several files opens the Converter, and sharing text or a link creates a document (`public/share-target.js`). iOS doesn't allow web apps to receive shares.

To host under a sub-path (for example `https://example.com/office/`), add `base: '/office/'` to `vite.config.js`.

## How it works

- **No backend.** Every editor and every conversion runs in the browser using open-source libraries: pdf.js (render and extract PDF text), pdf-lib (edit and write PDF), mammoth (read .docx), docx (write .docx), SheetJS (read and write spreadsheets), pptxgenjs (write .pptx), JSZip (read .pptx), jsPDF + autotable (write PDF) and html2canvas (render slides).
- **One shared model.** Each reader turns a file into a common document model of sections, headings, paragraphs with styled runs, lists, tables and images. Each writer turns that model into a format. That is how any input can become any output (`src/convert/`).
- **Storage.** Files are autosaved in the browser's IndexedDB (`src/storage.js`). Clearing site data removes them, so download anything important.
- **Offline.** A Workbox service worker precaches the app and pdf.js fonts (about 6.5 MB).

## Project layout

```
src/
  main.js              home screen, converter page, routing, file opening, PWA hooks
  templates.js         starter templates (letter, resume, notes, budget, invoice, pitch deck)
  util.js storage.js icons.js styles.css
  convert/
    ir.js              shared document model, HTML⇄model, Markdown→HTML
    readers.js         PDF, DOCX, XLSX/CSV/ODS, PPTX, text, images → model
    writers.js         model → DOCX, XLSX/CSV/ODS, PPTX, PDF, HTML, TXT, MD
    index.js           conversion matrix and pipeline
  editors/
    word.js  sheet.js  formula.js  slides.js  slides-render.js  pdf.js  chrome.js
```

## Known limitations

These are honest trade-offs of doing everything in the browser without a server:

- **PDF → Word/PowerPoint** recovers structure (headings, paragraphs, lists, tables) but not the exact layout, fonts or embedded pictures in "Editable text" mode. Use "Exact look" when appearance matters. Scanned PDFs (images only) become picture pages, because there is no OCR.
- **White-out** only hides content visually; the original text stays in the file. Use **Redact** for anything sensitive. Redacted pages are flattened into images on download, so the content is truly removed.
- **"Edit text" in PDFs** covers the original line and types the new text on top in a standard font (Helvetica, Times or Courier).
- **.docx import** keeps headings, bold/italic/underline, lists, tables, links and images. It does not keep exact fonts, colours, headers/footers or page layout. Exports use clean default styling.
- **Spreadsheet export** keeps values, formulas, number formats and column widths, but not cell colours or bold. The free SheetJS build cannot write styles.
- **PDF export of documents** uses standard PDF fonts, which cover Western European characters. For other scripts, use **Print → Save as PDF** in the document editor, which keeps the exact layout and every character.
- **PowerPoint import** keeps text, positions, images, tables, backgrounds and notes, but not animations, charts or SmartArt.
- Old binary formats (.doc, .ppt) aren't supported. Save them as .docx / .pptx first.
