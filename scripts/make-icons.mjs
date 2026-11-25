// Builds every app icon from the MuzeOffice logo (assets-src/logo.png).
// Run: npm run icons
import sharp from 'sharp';
import { mkdirSync } from 'node:fs';

const SRC = 'assets-src/logo.png';
const OUT = 'public';
const BLUE = { r: 1, g: 29, b: 143, alpha: 1 }; // logo background blue
// The rounded blue square inside the source image (white margin + shadow outside it).
const CROP = { left: 55, top: 59, width: 1144, height: 1128 };

mkdirSync(OUT, { recursive: true });

const S = 1024;
const radius = Math.round(S * 0.2);
const mask = Buffer.from(`<svg width="${S}" height="${S}"><rect x="0" y="0" width="${S}" height="${S}" rx="${radius}" ry="${radius}" fill="#fff"/></svg>`);

// Logo cut out with transparent rounded corners.
const mark = await sharp(SRC).extract(CROP).resize(S, S, { fit: 'fill' })
  .composite([{ input: mask, blend: 'dest-in' }]).png().toBuffer();

const onBlue = async (size, scale) => {
  const inner = Math.round(size * scale);
  const logo = await sharp(mark).resize(inner, inner).toBuffer();
  return sharp({ create: { width: size, height: size, channels: 4, background: BLUE } })
    .composite([{ input: logo, gravity: 'center' }]).png();
};

const jobs = [
  // "any" icons keep the rounded-square look with transparent corners
  ...[64, 192, 512].map((n) => sharp(mark).resize(n, n).png().toFile(`${OUT}/pwa-${n}x${n}.png`)),
  sharp(mark).resize(48, 48).png().toFile(`${OUT}/favicon-48.png`),
  sharp(mark).resize(160, 160).png().toFile(`${OUT}/logo-160.png`),
  // Android adaptive icon: logo inside the safe zone on matching blue
  onBlue(512, 0.82).then((img) => img.toFile(`${OUT}/maskable-icon-512x512.png`)),
  // iOS home screen: opaque, iOS rounds the corners itself
  onBlue(180, 1).then((img) => img.toFile(`${OUT}/apple-touch-icon-180x180.png`)),
];
await Promise.all(jobs);
console.log('Icons written to public/');
