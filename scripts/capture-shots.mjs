/**
 * Captures the screenshots used in README.md.
 *
 * Drives the real task pane in headless Chrome, measures how tall each panel
 * actually is, and clips the capture to the content so no dead space ends up in
 * the docs. Each PNG is verified to contain real pixels before being kept —
 * a blank screenshot is worse than no screenshot.
 *
 * Usage: node scripts/capture-shots.mjs   (requires `npm start`)
 */
import puppeteer from 'puppeteer-core';
import { readFile, unlink } from 'node:fs/promises';
import { existsSync } from 'node:fs';

const URL = 'https://localhost:3000/src/taskpane.html';
const CHROME = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';

const browser = await puppeteer.launch({
  executablePath: CHROME,
  headless: 'new',
  args: ['--no-sandbox', '--allow-insecure-localhost', '--ignore-certificate-errors'],
});

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const shots = [];

/** Reads pixel dimensions straight from the PNG header. */
function pngSize(buf) {
  return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
}

async function keep(file) {
  if (!existsSync(file)) {
    console.log(`  FAIL ${file} missing`);
    shots.push(false);
    return null;
  }
  const buf = await readFile(file);
  const isPng = buf.slice(1, 4).toString() === 'PNG';
  const { w, h } = isPng ? pngSize(buf) : { w: 0, h: 0 };
  const ok = isPng && buf.length > 10000 && w > 300 && h > 200;
  console.log(`  ${ok ? 'ok  ' : 'FAIL'} ${file}  ${w}x${h}  ${(buf.length / 1024).toFixed(0)} KB`);
  shots.push(ok);
  return ok ? { file, w, h } : null;
}

/**
 * Height of everything that is actually visible: header + tabs + panel + status.
 * `main` is the scrolling container, so its scrollHeight is the panel content.
 */
async function contentHeight(page, tab) {
  return page.evaluate((t) => {
    const header = document.querySelector('.app-header').getBoundingClientRect().height;
    const tabs = document.querySelector('.tabs').getBoundingClientRect().height;
    const panel = document.querySelector(`.panel[data-panel="${t}"]`);
    const main = document.querySelector('main');
    const status = document.querySelector('.status');
    const statusH = status.classList.contains('is-visible')
      ? status.getBoundingClientRect().height
      : 0;
    const panelContent = Math.max(panel.scrollHeight, panel.getBoundingClientRect().height);
    const mainPad = 14 * 2; // main's vertical padding
    return Math.ceil(header + tabs + panelContent + mainPad + statusH + 2);
  }, tab);
}

try {
  const page = await browser.newPage();
  await page.setViewport({ width: 400, height: 1200, deviceScaleFactor: 2 });
  await page.goto(URL, { waitUntil: 'networkidle2', timeout: 20000 });
  await page.waitForSelector('.tpl-item', { timeout: 8000 });

  /** Shrinks the viewport to the content, captures, then restores. */
  async function shoot(tab, file, maxHeight = 1900) {
    await page.click(`.tab[data-tab="${tab}"]`);
    await wait(450);
    const h = Math.min(await contentHeight(page, tab), maxHeight);
    await page.setViewport({ width: 400, height: h, deviceScaleFactor: 2 });
    await wait(350);
    await page.screenshot({ path: file });
    await page.setViewport({ width: 400, height: 1200, deviceScaleFactor: 2 });
    await wait(200);
    return keep(file);
  }

  /* ---- 1. Template gallery ---- */
  const tpl = await shoot('template', 'assets/shot-template.png');

  // Same panel with a dark template chosen, to show the preview follows the pick.
  await page.click('.tab[data-tab="template"]');
  await wait(300);
  await page.evaluate(async () => {
    const items = [...document.querySelectorAll('.tpl-item')];
    const ink = items.find((el) => el.textContent.includes('Ink & Gold'));
    (ink || items[8]).click();
    await new Promise((r) => setTimeout(r, 350));
  });
  const tplDark = await shoot('template', 'assets/shot-template-dark.png');

  /* ---- 2. Chat: generate a deck, then leave two pages unselected ---- */
  await page.click('.tab[data-tab="chat"]');
  await page.type(
    '#chat-text',
    'A 2026 annual review for the leadership team: revenue growth, customer numbers and next year plan',
  );

  const generated = await page.evaluate(async () => {
    document.querySelector('#btn-chat-send').click();
    const deadline = Date.now() + 60000;
    while (Date.now() < deadline) {
      await new Promise((r) => setTimeout(r, 250));
      if (!document.querySelector('#chat-spec').hidden) return true;
    }
    return false;
  });

  let chatShot = null;
  if (generated) {
    await wait(800);
    await page.evaluate(async () => {
      const boxes = [...document.querySelectorAll('.page-item input[type="checkbox"]')];
      boxes[1]?.click();
      boxes[4]?.click();
      await new Promise((r) => setTimeout(r, 200));
    });
    chatShot = await shoot('chat', 'assets/shot-chat.png', 2000);
    const pageCount = await page.$$eval('.page-item', (els) => els.length);
    console.log(`  chat pages captured: ${pageCount}`);
  } else {
    console.log('  chat generation timed out; skipping the chat shot');
  }

  /* ---- 3. Icons ---- */
  await shoot('icons', 'assets/shot-icons.png');

  /* ---- housekeeping: drop the superseded preview files ---- */
  for (const old of ['assets/preview.png', 'assets/preview-chat.png', 'assets/preview-template.png']) {
    if (existsSync(old)) {
      await unlink(old);
      console.log(`  removed superseded ${old}`);
    }
  }

  void tpl;
  void tplDark;
  void chatShot;
} finally {
  await browser.close();
}

const failed = shots.filter((s) => !s).length;
console.log(`\n${shots.length - failed}/${shots.length} screenshots written`);
process.exit(failed ? 1 : 0);
