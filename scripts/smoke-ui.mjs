/**
 * UI smoke test — drives the real task pane in headless Chrome.
 *
 * The Office.js APIs cannot run outside PowerPoint, so this checks the layer
 * that *can* be checked: DOM wiring, event listeners, selectors, the template
 * gallery, the log panel, and the chat/preview flow.
 *
 * Usage: node scripts/smoke-ui.mjs   (requires `npm start` to be running)
 */
import puppeteer from 'puppeteer-core';
import { existsSync } from 'node:fs';

const URL = 'https://localhost:3000/src/taskpane.html';
const CHROME = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';

if (!existsSync(CHROME)) {
  console.error('Chrome not found; skipping the UI smoke test');
  process.exit(1);
}

const results = [];
const check = (name, ok, detail = '') => {
  results.push({ name, ok, detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? `  ${detail}` : ''}`);
};

const browser = await puppeteer.launch({
  executablePath: CHROME,
  headless: 'new',
  args: ['--no-sandbox', '--allow-insecure-localhost', '--ignore-certificate-errors'],
});

try {
  const page = await browser.newPage();
  await page.setViewport({ width: 380, height: 1000 });

  const errors = [];
  const failedRequests = [];
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => {
    if (m.type() === 'error') errors.push(m.text());
  });
  page.on('response', (r) => {
    if (r.status() >= 400) failedRequests.push(`${r.status()} ${r.url()}`);
  });

  await page.goto(URL, { waitUntil: 'networkidle2', timeout: 20000 });
  await page.waitForSelector('.tpl-item', { timeout: 6000 });

  // --- structure ---
  const tabs = await page.$$eval('.tab', (els) => els.map((e) => e.dataset.tab));
  check('3 个标签页', tabs.length === 3, tabs.join('/'));
  check('优化与排版已移除', !tabs.includes('optimize') && !tabs.includes('layout'), tabs.join('/'));
  check('标签为 Chat / Template / Icons', tabs.join(',') === 'chat,template,icons', tabs.join(','));
  check('3 个面板', (await page.$$('.panel')).length === 3);

  const defaultTab = await page.$eval('.tab.is-active', (el) => el.dataset.tab);
  check('默认显示对话页', defaultTab === 'chat', `默认=${defaultTab}`);

  check('图标已加载', (await page.$$('.icon-cell')).length > 200,
    `${(await page.$$('.icon-cell')).length} 个`);

  // --- tab switching ---
  for (const name of ['template', 'icons', 'chat']) {
    await page.click(`.tab[data-tab="${name}"]`);
    const active = await page.$eval(`.panel[data-panel="${name}"]`, (el) => el.classList.contains('is-active'));
    check(`切换到「${name}」面板`, active);
  }

  // --- template gallery ---
  await page.click('.tab[data-tab="template"]');
  await new Promise((r) => setTimeout(r, 300));

  const gallery = await page.evaluate(() => ({
    items: document.querySelectorAll('.tpl-item').length,
    thumbs: [...document.querySelectorAll('.tpl-thumb')].filter((c) => c.width > 0).length,
    activeName: document.querySelector('#tpl-active-name').textContent.trim(),
    categories: document.querySelectorAll('#tpl-categories .chip').length,
    activeItems: document.querySelectorAll('.tpl-item.is-active').length,
  }));

  check('模板画廊有 20+ 套', gallery.items >= 20, `${gallery.items} 套`);
  check('每套都有缩略图', gallery.thumbs === gallery.items, `${gallery.thumbs}/${gallery.items}`);
  check('分类筛选已渲染', gallery.categories >= 5, `${gallery.categories} 个分类`);
  check('仅一套模板被选中', gallery.activeItems === 1);
  check('选中模板名称已显示', gallery.activeName.length > 0, gallery.activeName);

  const filtered = await page.evaluate(async () => {
    const chips = [...document.querySelectorAll('#tpl-categories .chip')];
    const business = chips.find((c) => c.textContent.trim() === 'Business');
    business.click();
    await new Promise((r) => setTimeout(r, 200));
    return {
      items: document.querySelectorAll('.tpl-item').length,
      active: document.querySelector('#tpl-categories .chip.is-active').textContent.trim(),
    };
  });
  check('分类筛选生效', filtered.items > 0 && filtered.items < gallery.items,
    `${filtered.items} 套（${filtered.active}）`);

  await page.evaluate(async () => {
    [...document.querySelectorAll('#tpl-categories .chip')].find((c) => c.textContent.trim() === 'All').click();
    await new Promise((r) => setTimeout(r, 200));
  });

  const switched = await page.evaluate(async () => {
    const before = document.querySelector('#tpl-active-name').textContent.trim();
    document.querySelectorAll('.tpl-item')[3].click();
    await new Promise((r) => setTimeout(r, 250));
    const c = document.querySelector('#preview-canvas');
    const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data;
    let opaque = 0;
    for (let i = 3; i < d.length; i += 4) if (d[i] > 10) opaque++;
    return { before, after: document.querySelector('#tpl-active-name').textContent.trim(), opaque };
  });
  check('切换模板改变预览', switched.before !== switched.after, `${switched.before} → ${switched.after}`);
  check('预览画布有实际像素', switched.opaque > 1000, `${switched.opaque} px`);

  // --- planning + quality controls exist and are wired ---
  const controls = await page.evaluate(() => ({
    plan: Boolean(document.querySelector('#btn-chat-plan')),
    quality: Boolean(document.querySelector('#btn-chat-quality')),
    planBoxHidden: document.querySelector('#plan-box')?.hidden !== false,
  }));
  check('对话页有 Plan 按钮', controls.plan === true);
  check('对话页有质量检查按钮', controls.quality === true);
  check('未规划时隐藏方案面板', controls.planBoxHidden === true);

  // --- capability status is served ---
  const caps = await page.evaluate(async () => {
    const res = await fetch('/api/capabilities');
    return res.ok ? res.json() : null;
  });
  check('能力探测接口可用', Boolean(caps?.active), `engine=${caps?.active}`);
  check('默认引擎为 pptxgenjs（无需 Python）', caps?.active === 'pptxgenjs', caps?.active);

  // --- logs stay out of the add-in: they are a backend concern ---
  const logLeak = await page.evaluate(() => ({
    logView: document.querySelectorAll('#log-view, .log-row, #log-level').length,
    logFold: [...document.querySelectorAll('.fold summary')].some((s) =>
      s.textContent.includes('Backend log'),
    ),
  }));
  check('插件内不再有日志面板', logLeak.logView === 0 && logLeak.logFold === false);

  // --- chat tab ---
  await page.click('.tab[data-tab="chat"]');
  await new Promise((r) => setTimeout(r, 600));

  const chatState = await page.evaluate(() => ({
    statusShown: document.querySelector('#chat-status').classList.contains('is-shown'),
    statusText: document.querySelector('#chat-status').textContent.trim(),
    sendDisabled: document.querySelector('#btn-chat-send').disabled,
    specHidden: document.querySelector('#chat-spec').hidden,
  }));

  check('对话页显示后端状态', chatState.statusShown && chatState.statusText.length > 0,
    chatState.statusText.slice(0, 60));
  check('状态文案为英文', !/[\u4e00-\u9fff]/.test(chatState.statusText), chatState.statusText.slice(0, 40));

  if (chatState.sendDisabled) {
    check('未配置模型时发送按钮禁用', true);
    check('未生成时隐藏操作区', chatState.specHidden === true);
  } else {
    await page.type('#chat-text', 'A 2026 annual review for the leadership team');
    const before = (await page.$$('.bubble')).length;

    const res = await page.evaluate(async () => {
      document.querySelector('#btn-chat-send').click();
      const deadline = Date.now() + 40000;
      while (Date.now() < deadline) {
        await new Promise((r) => setTimeout(r, 250));
        if (!document.querySelector('#chat-spec').hidden) return { ok: true };
      }
      return { ok: false, text: document.querySelector('#chat-log').textContent.slice(-200) };
    });

    check('发送后有对话气泡', (await page.$$('.bubble')).length > before);
    check('AI 返回并展示页面规格', res.ok === true, res.ok ? '' : res.text);

    if (res.ok) {
      const specInfo = await page.evaluate(() => ({
        title: document.querySelector('#chat-spec-title').textContent,
        count: document.querySelector('#chat-spec-count').textContent,
        pageItems: document.querySelectorAll('#chat-page-list .page-item').length,
        thumbs: [...document.querySelectorAll('.page-thumb')].filter((c) => c.width > 0).length,
        insertLabel: document.querySelector('#btn-chat-insert').textContent.trim(),
        hiddenCount: document.querySelectorAll('.page-item.is-off').length,
      }));
      check('规格标题已填充', specInfo.title.length > 0, specInfo.title);
      check('规格页数已统计', /\d+\s*of\s*\d+\s*selected/.test(specInfo.count), specInfo.count);
      check('每页都有可勾选条目', specInfo.pageItems > 0, `${specInfo.pageItems} 条`);
      check('每页都有缩略图', specInfo.thumbs === specInfo.pageItems,
        `${specInfo.thumbs}/${specInfo.pageItems}`);
      check('默认全选', specInfo.hiddenCount === 0);
      check('插入按钮显示页数', /Insert\s+\d+\s+page/.test(specInfo.insertLabel), specInfo.insertLabel);

      const afterUnpick = await page.evaluate(async () => {
        document.querySelector('.page-item input[type="checkbox"]').click();
        await new Promise((r) => setTimeout(r, 150));
        return {
          label: document.querySelector('#btn-chat-insert').textContent.trim(),
          off: document.querySelectorAll('.page-item.is-off').length,
          indeterminate: document.querySelector('#chat-select-all').indeterminate,
        };
      });
      check('取消勾选后计数减少', /Insert\s+(\d+)\s+page/.test(afterUnpick.label), afterUnpick.label);
      check('取消勾选后条目置灰', afterUnpick.off === 1, `${afterUnpick.off} 个置灰`);
      check('全选框变为半选', afterUnpick.indeterminate === true);

      const afterSelectNone = await page.evaluate(async () => {
        const all = document.querySelector('#chat-select-all');
        all.checked = false;
        all.dispatchEvent(new Event('change', { bubbles: true }));
        await new Promise((r) => setTimeout(r, 150));
        return {
          insertDisabled: document.querySelector('#btn-chat-insert').disabled,
          exportDisabled: document.querySelector('#btn-chat-export').disabled,
        };
      });
      check('全不选时插入按钮禁用', afterSelectNone.insertDisabled === true);
      check('全不选时导出按钮禁用', afterSelectNone.exportDisabled === true);

      await page.evaluate(() => {
        const all = document.querySelector('#chat-select-all');
        all.checked = true;
        all.dispatchEvent(new Event('change', { bubbles: true }));
      });
    }
  }

  // --- no runtime errors ---
  check('无 JS 运行时错误', errors.length === 0, errors.slice(0, 2).join(' | '));
  const realFailures = failedRequests.filter((f) => !/favicon/.test(f));
  check('无失败的网络请求', realFailures.length === 0, realFailures.slice(0, 3).join(' | '));

  // Screenshots are owned by scripts/capture-shots.mjs, so this test only
  // asserts behaviour and leaves the assets directory alone.
} finally {
  await browser.close();
}

const failed = results.filter((r) => !r.ok);
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
process.exit(failed.length === 0 ? 0 : 1);
