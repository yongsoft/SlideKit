/**
 * Composites the individual tab screenshots into one overview figure for the
 * README, so the top of the page can show the whole product at a glance.
 *
 * Rendering happens in headless Chrome (canvas), which keeps the project free of
 * image-processing dependencies.
 *
 * Usage: node scripts/compose-hero.mjs   (requires `npm start`)
 */
import puppeteer from 'puppeteer-core';
import { readFile } from 'node:fs/promises';

const CHROME = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const OUT = 'assets/hero.png';

const PANELS = [
  { file: 'shot-chat.png', label: 'Chat — AI generation', note: 'review, pick pages, insert' },
  { file: 'shot-template.png', label: 'Template — 24 presets', note: 'one-click re-skin' },
  { file: 'shot-icons.png', label: 'Icons — 218 offline', note: 'searchable, replaceable' },
];

const browser = await puppeteer.launch({
  executablePath: CHROME,
  headless: 'new',
  args: ['--no-sandbox', '--ignore-certificate-errors'],
});

try {
  const page = await browser.newPage();

  // A blank page is enough: everything is drawn on one canvas.
  await page.setContent('<canvas id="c"></canvas>', { waitUntil: 'domcontentloaded' });

  // Passing the images in as data URLs avoids relying on page origin or the
  // dev server still running while the figure is composed.
  const dims = [];
  const sources = [];
  for (const p of PANELS) {
    const buf = await readFile(`assets/${p.file}`);
    dims.push({ w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) });
    sources.push(`data:image/png;base64,${buf.toString('base64')}`);
  }

  await page.evaluate(
    async ({ panels, dims, sources }) => {
      const TARGET_H = 900;   // each phone-style column is scaled to this height
      const GAP = 34;
      const PAD = 44;
      const LABEL_H = 58;
      const RADIUS = 14;

      const scaled = dims.map((d) => ({
        w: Math.round((d.w / d.h) * TARGET_H),
        h: TARGET_H,
      }));

      const totalW = PAD * 2 + scaled.reduce((s, x) => s + x.w, 0) + GAP * (panels.length - 1);
      const totalH = PAD * 2 + TARGET_H + LABEL_H;

      const dpr = 1.5;
      const canvas = document.getElementById('c');
      canvas.width = totalW * dpr;
      canvas.height = totalH * dpr;
      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);

      // Flat neutral backdrop so the cards read as separate objects.
      ctx.fillStyle = '#F4F5F7';
      ctx.fillRect(0, 0, totalW, totalH);

      const bitmaps = await Promise.all(
        sources.map(
          (src) =>
            new Promise((resolve, reject) => {
              const img = new Image();
              img.onload = () => resolve(img);
              img.onerror = () => reject(new Error('failed to decode a screenshot'));
              img.src = src;
            }),
        ),
      );

      let x = PAD;
      bitmaps.forEach((img, i) => {
        const { w, h } = scaled[i];

        // card
        ctx.save();
        ctx.beginPath();
        ctx.roundRect(x, PAD, w, h, RADIUS);
        ctx.clip();
        ctx.drawImage(img, 0, 0, img.width, img.height, x, PAD, w, h);
        ctx.restore();

        ctx.strokeStyle = 'rgba(0,0,0,0.10)';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.roundRect(x + 0.5, PAD + 0.5, w - 1, h - 1, RADIUS);
        ctx.stroke();

        // labels
        ctx.fillStyle = '#1A1D23';
        ctx.font = '500 17px -apple-system, "PingFang SC", "Helvetica Neue", sans-serif';
        ctx.fillText(panels[i].label, x + 2, PAD + h + 26);

        ctx.fillStyle = '#7A8291';
        ctx.font = '13px -apple-system, "PingFang SC", "Helvetica Neue", sans-serif';
        ctx.fillText(panels[i].note, x + 2, PAD + h + 46);

        x += w + GAP;
      });
    },
    { panels: PANELS, dims, sources },
  );

  const el = await page.$('#c');
  await el.screenshot({ path: OUT, omitBackground: false });

  const buf = await readFile(OUT);
  const w = buf.readUInt32BE(16);
  const h = buf.readUInt32BE(20);
  const ok = buf.slice(1, 4).toString() === 'PNG' && w > 1000 && h > 500;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${OUT}  ${w}x${h}  ${(buf.length / 1024).toFixed(0)} KB`);
  process.exit(ok ? 0 : 1);
} finally {
  await browser.close();
}
