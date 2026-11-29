/**
 * Generates the PNG icons the add-in manifest requires (16/32/80 px).
 * Written by hand with zlib so the project needs no image dependency.
 *
 * Usage: npm run manifest-icons
 */
import { deflateSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const outDir = join(here, '..', 'assets', 'manifest');

/* ---- PNG encoding ---- */

const CRC_TABLE = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])));
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function encodePng(width, height, rgba) {
  const raw = Buffer.alloc((width * 4 + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (width * 4 + 1)] = 0; // filter: none
    rgba.copy(raw, y * (width * 4 + 1) + 1, y * width * 4, (y + 1) * width * 4);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // colour type RGBA
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw, { level: 9 })),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

/* ---- shape helpers ---- */

function inRoundRect(x, y, left, top, w, h, r) {
  if (x < left || x > left + w || y < top || y > top + h) return false;
  const rx = Math.min(r, w / 2);
  const ry = Math.min(r, h / 2);
  const cx = Math.min(Math.max(x, left + rx), left + w - rx);
  const cy = Math.min(Math.max(y, top + ry), top + h - ry);
  const dx = x - cx;
  const dy = y - cy;
  return (dx * dx) / (rx * rx) + (dy * dy) / (ry * ry) <= 1;
}

const ACCENT = [210, 71, 38];

/**
 * A rounded accent square with two white "slide" bars: reads clearly even at
 * 16 px in the ribbon.
 */
function drawIcon(size) {
  const rgba = Buffer.alloc(size * size * 4);
  const SS = 4; // supersampling for smooth edges
  const pad = size * 0.06;
  const radius = size * 0.24;

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      let bg = 0;
      let bar = 0;
      for (let sy = 0; sy < SS; sy++) {
        for (let sx = 0; sx < SS; sx++) {
          const px = x + (sx + 0.5) / SS;
          const py = y + (sy + 0.5) / SS;
          if (inRoundRect(px, py, pad, pad, size - pad * 2, size - pad * 2, radius)) {
            bg++;
            const innerLeft = size * 0.28;
            const innerW = size * 0.44;
            const innerTop = size * 0.28;
            const innerH = size * 0.44;
            const barH = innerH * 0.26;
            const gap = innerH * 0.11;
            const r = Math.min(innerW, barH) * 0.35;
            for (let i = 0; i < 2; i++) {
              const top = innerTop + i * (barH + gap);
              if (inRoundRect(px, py, innerLeft, top, innerW, barH, r)) bar++;
            }
          }
        }
      }
      const total = SS * SS;
      const bgCov = bg / total;
      const barCov = bar / total;
      const idx = (y * size + x) * 4;
      if (bgCov === 0) {
        rgba[idx] = rgba[idx + 1] = rgba[idx + 2] = rgba[idx + 3] = 0;
        continue;
      }
      // white bars over accent background
      const mix = bgCov === 0 ? 0 : barCov / bgCov;
      rgba[idx] = Math.round(ACCENT[0] * (1 - mix) + 255 * mix);
      rgba[idx + 1] = Math.round(ACCENT[1] * (1 - mix) + 255 * mix);
      rgba[idx + 2] = Math.round(ACCENT[2] * (1 - mix) + 255 * mix);
      rgba[idx + 3] = Math.round(bgCov * 255);
    }
  }
  return rgba;
}

mkdirSync(outDir, { recursive: true });
for (const size of [16, 32, 80]) {
  const png = encodePng(size, size, drawIcon(size));
  const file = join(outDir, `icon-${size}.png`);
  writeFileSync(file, png);
  console.log(`wrote ${file} (${png.length} bytes)`);
}
