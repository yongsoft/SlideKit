/**
 * Layout audit — catches the problems a screenshot review would catch, but
 * deterministically: horizontal overflow, clipped text, zero-size swatches,
 * elements pushed outside the panel.
 *
 * Usage: node scripts/audit-layout.mjs   (requires `npm start`)
 */
import puppeteer from 'puppeteer-core';

const URL = 'https://localhost:3000/src/taskpane.html';
const CHROME = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';

const browser = await puppeteer.launch({
  executablePath: CHROME,
  headless: 'new',
  args: ['--no-sandbox', '--ignore-certificate-errors'],
});

const results = [];
const check = (name, ok, detail = '') => {
  results.push({ name, ok, detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? `  ${detail}` : ''}`);
};

try {
  const page = await browser.newPage();
  await page.setViewport({ width: 380, height: 900 });
  await page.goto(URL, { waitUntil: 'networkidle2' });
  await page.waitForSelector('.tpl-item');

  // the template gallery is the height-heavy panel; open its folds to stress it
  await page.click('.tab[data-tab="template"]');
  await new Promise((r) => setTimeout(r, 300));
  await page.evaluate(() => {
    document.querySelectorAll('.fold').forEach((f) => { f.open = true; });
  });
  await new Promise((r) => setTimeout(r, 300));

  for (const panel of ['chat', 'template', 'icons']) {
    await page.click(`.tab[data-tab="${panel}"]`);
    await new Promise((r) => setTimeout(r, 120));

    const report = await page.evaluate((panelName) => {
      const panelEl = document.querySelector(`.panel[data-panel="${panelName}"]`);
      const docW = document.documentElement.clientWidth;

      const overflowX = document.documentElement.scrollWidth - docW;

      // elements sticking out horizontally
      const outOfBounds = [];
      panelEl.querySelectorAll('*').forEach((el) => {
        const r = el.getBoundingClientRect();
        if (r.width === 0 && r.height === 0) return;
        if (r.right > docW + 1 || r.left < -1) {
          outOfBounds.push(`${el.tagName.toLowerCase()}.${el.className || ''}`.slice(0, 40));
        }
      });

      // clipped single-line text
      const clipped = [];
      panelEl.querySelectorAll('.tpl-item-name, .field-label, .hint').forEach((el) => {
        if (el.scrollWidth > el.clientWidth + 2 && getComputedStyle(el).textOverflow !== 'ellipsis') {
          clipped.push(el.className);
        }
      });

      // zero-size swatch bars would mean the colour preview failed
      const swatches = [...panelEl.querySelectorAll('.tpl-thumb')].map((i) => {
        const r = i.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
      });

      // textarea must not collapse
      const ta = panelEl.querySelector('textarea');
      const taHeight = ta ? ta.getBoundingClientRect().height : null;

      return {
        overflowX,
        outOfBounds: [...new Set(outOfBounds)],
        clipped,
        swatchOk: swatches.length === 0 || swatches.every(Boolean),
        swatchCount: swatches.length,
        taHeight,
      };
    }, panel);

    check(`[${panel}] 无横向溢出`, report.overflowX <= 0, `溢出 ${report.overflowX}px`);
    check(`[${panel}] 无元素越界`, report.outOfBounds.length === 0, report.outOfBounds.slice(0, 3).join(', '));
    check(`[${panel}] 文本未被截断`, report.clipped.length === 0, report.clipped.slice(0, 3).join(', '));
    if (panel === 'template') {
      check('[template] 模板缩略图已渲染', report.swatchOk && report.swatchCount > 0, `${report.swatchCount} 个色块`);
      check('[template] 大纲输入框高度正常', report.taHeight !== null && report.taHeight > 80, `${Math.round(report.taHeight || 0)}px`);
    }
  }

  // colours really applied (guards against a CSS var typo)
  const colours = await page.evaluate(() => {
    const c = document.querySelector('#preview-canvas');
    const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data;
    const seen = new Set();
    for (let i = 0; i < d.length; i += 4) {
      if (d[i + 3] > 200) seen.add(`${d[i]},${d[i + 1]},${d[i + 2]}`);
    }
    return { distinct: seen.size };
  });
  check('预览画出多种颜色', colours.distinct > 3, `${colours.distinct} 种`);
} finally {
  await browser.close();
}

const failed = results.filter((r) => !r.ok);
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
process.exit(failed.length === 0 ? 0 : 1);
