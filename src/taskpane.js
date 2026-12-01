import { explainError } from './core/ppt.js';
import { insertIcon, replaceSelectedShapes } from './features/icons.js';
import { TEMPLATES, CATEGORIES, getTemplate, templatesByCategory } from './templates.js';
import { buildPageOps } from './features/paint.js';
import { drawOpsToCanvas } from './core/preview.js';
import {
  generateFromOutline,
  insertTemplatePage,
  insertPlannedPages,
} from './features/generate.js';
import { applyTemplate } from './features/applyTemplate.js';

/** Preview canvas is always 16:9 regardless of the real deck's size. */
const PREVIEW_SIZE = { width: 960, height: 540 };

const KIND_LABEL = {
  cover: 'Cover',
  section: 'Section',
  bullets: 'Bullets',
  paragraphs: 'Text',
  stats: 'Stats',
  cards: 'Cards',
  chart: 'Chart',
  table: 'Table',
  compare: 'Compare',
  timeline: 'Timeline',
  quote: 'Quote',
  ending: 'Closing',
};

const state = {
  icons: null,
  category: 'all',
  query: '',
  selectedIcon: null,
  templateId: TEMPLATES[0].id,
  tplCategory: 'all',
  busy: false,
};

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

/* ---------------- status ---------------- */

let statusTimer = null;
function setStatus(message, kind = 'info') {
  const el = $('#status');
  el.textContent = message;
  el.className = `status is-visible${kind === 'error' ? ' is-error' : kind === 'ok' ? ' is-ok' : ''}`;
  clearTimeout(statusTimer);
  statusTimer = setTimeout(() => el.classList.remove('is-visible'), kind === 'error' ? 9000 : 4000);
}

/* ---------------- action runner ---------------- */

async function run(action, label) {
  if (state.busy) return;
  state.busy = true;
  setBusy(true);
  try {
    const result = await action();
    if (result && result.message) setStatus(result.message, 'ok');
  } catch (err) {
    setStatus(`${label} failed: ${explainError(err)}`, 'error');
  } finally {
    state.busy = false;
    setBusy(false);
  }
}

function setBusy(busy) {
  $$('button.primary, button.tool').forEach((b) => {
    b.disabled = busy;
  });
}

/* ---------------- tabs ---------------- */

function initTabs() {
  $$('.tab').forEach((tab) => {
    tab.addEventListener('click', () => {
      $$('.tab').forEach((t) => t.classList.toggle('is-active', t === tab));
      $$('.panel').forEach((p) => p.classList.toggle('is-active', p.dataset.panel === tab.dataset.tab));
      if (tab.dataset.tab === 'template') renderPreview();
    });
  });
}

/* ---------------- icons ---------------- */

async function loadIcons() {
  const res = await fetch('./icons.json');
  if (!res.ok) throw new Error('Failed to load the icon library');
  state.icons = await res.json();
}

function categoryLabel(id) {
  const cat = state.icons.categories.find((c) => c.id === id);
  return cat ? cat.label : id;
}

function filteredIcons() {
  if (!state.icons) return [];
  const q = state.query.trim().toLowerCase();
  let list = state.icons.icons;

  if (state.category !== 'all') {
    list = list.filter((i) => i.category === state.category);
  }
  if (!q) return list;

  const aliasHits = new Set();
  for (const [key, names] of Object.entries(state.icons.aliases)) {
    if (key.includes(q) || q.includes(key)) {
      names.forEach((n) => aliasHits.add(n));
    }
  }

  return list.filter(
    (icon) =>
      icon.name.includes(q) ||
      aliasHits.has(icon.name) ||
      categoryLabel(icon.category).toLowerCase().includes(q),
  );
}

function renderIconCategories() {
  const wrap = $('#icon-categories');
  const cats = [{ id: 'all', label: 'All' }, ...state.icons.categories];
  wrap.innerHTML = '';
  cats.forEach((cat) => {
    const btn = document.createElement('button');
    btn.className = 'chip' + (cat.id === state.category ? ' is-active' : '');
    btn.textContent = cat.label;
    btn.addEventListener('click', () => {
      state.category = cat.id;
      renderIconCategories();
      renderIcons();
    });
    wrap.appendChild(btn);
  });
}

function renderIcons() {
  const grid = $('#icon-grid');
  const list = filteredIcons();
  grid.innerHTML = '';

  if (list.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'empty-icons';
    empty.textContent = 'No icons match that search';
    grid.appendChild(empty);
    $('#icon-count').textContent = '';
    return;
  }

  const frag = document.createDocumentFragment();
  for (const icon of list.slice(0, 400)) {
    const cell = document.createElement('button');
    cell.className = 'icon-cell' + (state.selectedIcon && state.selectedIcon.name === icon.name ? ' is-active' : '');
    cell.title = icon.name;
    cell.innerHTML = `<svg viewBox="-1 -1 26 26">${icon.body}</svg>`;
    cell.addEventListener('click', () => {
      state.selectedIcon = icon;
      renderIcons();
    });
    frag.appendChild(cell);
  }
  grid.appendChild(frag);
  $('#icon-count').textContent = `${list.length} icons`;
}

function iconOptions() {
  return {
    color: $('#icon-color').value,
    strokeWidth: 2,
    sizePt: Number($('#icon-size').value) || 80,
  };
}

function initIcons() {
  $('#icon-search').addEventListener('input', (e) => {
    state.query = e.target.value;
    renderIcons();
  });

  $('#btn-icon-insert').addEventListener('click', () =>
    run(() => {
      if (!state.selectedIcon) throw new Error('Pick an icon first');
      return insertIcon(state.selectedIcon, iconOptions());
    }, 'Insert icon'),
  );

  $('#btn-icon-replace').addEventListener('click', () =>
    run(() => {
      if (!state.selectedIcon) throw new Error('Pick an icon first');
      return replaceSelectedShapes(state.selectedIcon, iconOptions());
    }, 'Replace shapes'),
  );
}

/* ---------------- template gallery ---------------- */

/** Sample content used for every thumbnail, so only the design varies. */
const SAMPLE_COVER = {
  kind: 'cover',
  title: 'Quarterly review',
  subtitle: 'Prepared for the leadership team',
};

const SAMPLE_BULLETS = {
  kind: 'bullets',
  title: 'Key results',
  bullets: [
    { text: 'Revenue up 30% year over year', level: 1 },
    { text: 'Customers grew from 120 to 240', level: 1 },
    { text: 'NPS improved from 52 to 68', level: 1 },
  ],
};

function renderTplCategories() {
  const wrap = $('#tpl-categories');
  wrap.innerHTML = '';
  CATEGORIES.forEach((cat) => {
    const btn = document.createElement('button');
    btn.className = 'chip' + (cat.id === state.tplCategory ? ' is-active' : '');
    btn.textContent = cat.label;
    btn.addEventListener('click', () => {
      state.tplCategory = cat.id;
      renderTplCategories();
      renderGallery();
    });
    wrap.appendChild(btn);
  });
}

function renderGallery() {
  const grid = $('#tpl-gallery');
  grid.innerHTML = '';

  const list = templatesByCategory(state.tplCategory);
  const DPR = Math.min(window.devicePixelRatio || 1, 2);
  const CARD_W = 132;

  for (const tpl of list) {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'tpl-item' + (tpl.id === state.templateId ? ' is-active' : '');
    card.title = tpl.desc;

    const canvas = document.createElement('canvas');
    canvas.className = 'tpl-thumb';
    canvas.width = Math.round(CARD_W * DPR);
    canvas.height = Math.round(CARD_W * (9 / 16) * DPR);

    const ctx = canvas.getContext('2d');
    drawOpsToCanvas(
      ctx,
      buildPageOps(SAMPLE_BULLETS, tpl, PREVIEW_SIZE),
      PREVIEW_SIZE,
      (CARD_W * DPR) / PREVIEW_SIZE.width,
      canvasTheme(tpl),
    );

    const label = document.createElement('div');
    label.className = 'tpl-item-name';
    label.textContent = tpl.name;

    card.append(canvas, label);
    card.addEventListener('click', () => {
      state.templateId = tpl.id;
      renderGallery();
      renderPreview();
    });
    grid.appendChild(card);
  }
}

/** Colours handed to the fallback expanders so charts and tables match the template. */
function canvasTheme(tpl) {
  return {
    accent: tpl.palette.accent,
    body: tpl.palette.title,
    border: tpl.palette.surface,
    stripe: tpl.palette.surface,
  };
}

/** Large preview of the selected template's cover, plus its name and description. */
function renderPreview() {
  const canvas = $('#preview-canvas');
  if (!canvas) return;

  const tpl = getTemplate(state.templateId);
  $('#tpl-active-name').textContent = tpl.name;
  $('#tpl-active-desc').textContent = tpl.desc;

  const rect = canvas.getBoundingClientRect();
  const cssWidth = rect.width || 320;
  const cssHeight = cssWidth * (PREVIEW_SIZE.height / PREVIEW_SIZE.width);
  const dpr = Math.min(window.devicePixelRatio || 1, 2);

  canvas.width = Math.round(cssWidth * dpr);
  canvas.height = Math.round(cssHeight * dpr);

  const ctx = canvas.getContext('2d');
  drawOpsToCanvas(
    ctx,
    buildPageOps(SAMPLE_COVER, tpl, PREVIEW_SIZE),
    PREVIEW_SIZE,
    (cssWidth * dpr) / PREVIEW_SIZE.width,
    canvasTheme(tpl),
  );
}

function initTemplate() {
  renderTplCategories();
  renderGallery();
  renderPreview();

  if (typeof ResizeObserver === 'function') {
    const frame = document.querySelector('.preview-frame');
    if (frame) new ResizeObserver(() => renderPreview()).observe(frame);
  }

  $('#btn-apply-template').addEventListener('click', () =>
    run(() => applyTemplate(state.templateId), 'Apply template'),
  );

  $('#btn-insert-page').addEventListener('click', () =>
    run(
      () =>
        insertTemplatePage({
          templateId: state.templateId,
          kind: $('#page-kind').value,
          title: getTemplate(state.templateId).name,
        }),
      'Insert page',
    ),
  );

  $('#btn-gen-example').addEventListener('click', () => {
    $('#gen-outline').value = EXAMPLE_OUTLINE;
  });

  $('#btn-generate').addEventListener('click', () =>
    run(
      () =>
        generateFromOutline($('#gen-outline').value, {
          templateId: state.templateId,
          maxBulletsPerSlide: Number($('#gen-max').value) || 6,
          endingText: $('#gen-ending').value || 'Thank you',
        }),
      'Build deck',
    ),
  );
}

const EXAMPLE_OUTLINE = `# 2026 Annual Review
A quarterly update for the leadership team

## Results
- Revenue up 30% year over year
  - Subscriptions are 60% of the base
- Customers grew from 120 to 240

## Next year
- Expand into two new regions
- Ship the second-generation product`;

/* ---------------- chat ---------------- */

const chat = {
  history: [],
  spec: null,
  /** Communication contract from the planning stage, if one was run. */
  contract: null,
  /** Three structural directions returned alongside the roster. */
  directions: [],
  pickedDirection: 0,
  /** Which pages the user wants; index-aligned with chat.spec.pages. */
  picked: [],
  health: null,
  busy: false,
};

function addBubble(text, kind = 'ai') {
  const el = document.createElement('div');
  el.className = `bubble bubble-${kind}`;
  el.textContent = text;
  $('#chat-log').appendChild(el);
  $('#chat-log').scrollTop = $('#chat-log').scrollHeight;
  return el;
}

function showChatStatus(message, kind = 'warn') {
  const el = $('#chat-status');
  if (!message) {
    el.className = 'chat-status';
    el.textContent = '';
    return;
  }
  el.className = `chat-status is-shown is-${kind}`;
  el.textContent = message;
}

async function loadHealth() {
  try {
    const res = await fetch('/api/health', { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    chat.health = await res.json();
  } catch {
    chat.health = null;
  }

  if (!chat.health) {
    showChatStatus('Backend is not responding. Make sure npm start is still running — AI chat and .pptx export need it.', 'warn');
    return;
  }

  const { llm } = chat.health;
  if (!llm.configured) {
    showChatStatus(
      'No model configured, so AI chat is unavailable. Add AI_API_KEY to server/.env and restart the backend. The Template tab works without it.',
      'warn',
    );
    $('#btn-chat-send').disabled = true;
    return;
  }

  // Export is in-process now, so it is available whenever the backend answers.
  // Reading this from /api/health keeps the label honest if that ever changes.
  const writer = chat.health.engine?.engines?.[chat.health.engine.active];
  showChatStatus(
    `Model ${llm.model} · .pptx export ${writer?.available ? 'ready' : 'unavailable'}`,
    'info',
  );
}

/**
 * Renders a thumbnail for every generated page so the user can decide what to
 * insert. Thumbnails use the same layout code that renders into PowerPoint, so
 * the preview cannot misrepresent the result.
 */
function renderChatPages() {
  const list = $('#chat-page-list');
  list.innerHTML = '';
  if (!chat.spec) return;

  const tpl = getTemplate(state.templateId);
  const THUMB_W = 128;
  const DPR = Math.min(window.devicePixelRatio || 1, 2);

  chat.spec.pages.forEach((page, i) => {
    const on = chat.picked[i] !== false;

    const item = document.createElement('label');
    item.className = 'page-item' + (on ? '' : ' is-off');
    item.dataset.index = String(i);

    const box = document.createElement('input');
    box.type = 'checkbox';
    box.checked = on;
    box.addEventListener('change', () => {
      chat.picked[i] = box.checked;
      item.classList.toggle('is-off', !box.checked);
      syncPickState();
    });

    const canvas = document.createElement('canvas');
    canvas.className = 'page-thumb';
    canvas.width = Math.round(THUMB_W * DPR);
    canvas.height = Math.round(THUMB_W * (9 / 16) * DPR);
    const ctx = canvas.getContext('2d');
    drawOpsToCanvas(
      ctx,
      buildPageOps(page, tpl, PREVIEW_SIZE),
      PREVIEW_SIZE,
      (THUMB_W * DPR) / PREVIEW_SIZE.width,
      canvasTheme(tpl),
    );

    const meta = document.createElement('div');
    meta.className = 'page-meta';
    meta.innerHTML =
      `<div class="page-kind">${KIND_LABEL[page.kind] || page.kind}</div>` +
      `<div class="page-name">${escapeHtml(page.title || page.text || '—')}</div>`;

    item.append(box, canvas, meta);
    list.appendChild(item);
  });

  syncPickState();
}

function pickedPages() {
  if (!chat.spec) return [];
  return chat.spec.pages.filter((_, i) => chat.picked[i] !== false);
}

function syncPickState() {
  const total = chat.spec ? chat.spec.pages.length : 0;
  const picked = pickedPages().length;

  const btn = $('#btn-chat-insert');
  btn.textContent = `Insert ${picked} page${picked === 1 ? '' : 's'}`;
  btn.disabled = picked === 0;

  $('#chat-spec-count').textContent = `${picked} of ${total} selected`;

  const all = total > 0 && picked === total;
  const none = picked === 0;
  const sel = $('#chat-select-all');
  sel.checked = all;
  sel.indeterminate = !all && !none;
  $('#chat-select-label').textContent = all ? 'Select all' : none ? 'Select none' : 'Partial';

  const canExport = Boolean(chat.health?.engine?.engines?.[chat.health.engine.active]?.available);
  $('#btn-chat-export').disabled = !canExport || picked === 0;
  $('#chat-export-hint').textContent = canExport
    ? 'Exports the selected pages as a standalone .pptx with native, editable shapes.'
    : 'Export needs ppt-master, which is not available.';
}

function renderChatSpec() {
  const box = $('#chat-spec');
  if (!chat.spec) {
    box.hidden = true;
    return;
  }
  box.hidden = false;
  $('#chat-spec-title').textContent = chat.spec.title;
  renderChatPages();
}

async function sendChat() {
  const input = $('#chat-text');
  const text = input.value.trim();
  if (!text || chat.busy) return;

  input.value = '';
  addBubble(text, 'user');
  chat.history.push({ role: 'user', content: text });

  chat.busy = true;
  $('#btn-chat-send').disabled = true;
  const pending = addBubble('Generating…', 'pending');

  try {
    const res = await fetch('/api/generate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ messages: chat.history }),
    });
    const json = await res.json();
    if (!res.ok) throw new Error(json.error || `HTTP ${res.status}`);

    pending.remove();
    chat.spec = { title: json.title, pages: json.pages };
    chat.picked = json.pages.map(() => true);
    chat.history.push({ role: 'assistant', content: `Generated ${json.pages.length} pages: ${json.title}` });

    addBubble(
      `"${json.title}" — ${json.pages.length} pages ready.\nReview the previews below, then insert only the pages you need.`,
      'ai',
    );
    renderChatSpec();
    setStatus('Pages generated. Pick the ones to insert.', 'ok');
  } catch (err) {
    pending.remove();
    addBubble(explainError(err), 'err');
    setStatus('Generation failed', 'error');
  } finally {
    chat.busy = false;
    $('#btn-chat-send').disabled = false;
  }
}

/* ---------------- planning ---------------- */

function renderPlan() {
  const box = $('#plan-box');
  if (!chat.contract) {
    box.hidden = true;
    return;
  }
  box.hidden = false;

  const c = chat.contract;
  $('#plan-stage').textContent = chat.directions.length ? 'direction chosen' : 'contract';

  $('#plan-contract').innerHTML = [
    `<b>Audience</b> ${escapeHtml(c.audience || '—')}`,
    `<b>Objective</b> ${escapeHtml(c.objective || '—')}`,
    `<b>Message</b> ${escapeHtml(c.core_message || '—')}`,
    `<b>Length</b> ${escapeHtml(String(c.suggested_pages ?? '—'))} pages · ${escapeHtml(c.design_mode || '')}`,
  ].join('<br>');

  const list = $('#plan-directions');
  list.innerHTML = '';
  chat.directions.forEach((d, i) => {
    const btn = document.createElement('button');
    btn.className = 'dir-item' + (i === chat.pickedDirection ? ' is-active' : '');
    btn.innerHTML =
      `<div class="dir-name">${escapeHtml(d.name)}${
        i === chat.pickedDirection ? '<span class="dir-badge">chosen</span>' : ''
      }</div><div class="dir-premise">${escapeHtml(d.premise)}</div>`;
    btn.addEventListener('click', () => {
      chat.pickedDirection = i;
      renderPlan();
    });
    list.appendChild(btn);
  });

  $('#plan-hint').textContent = chat.directions.length
    ? 'Pick the argument you want, then press Send to generate pages for it.'
    : '';
}

/**
 * Runs ppt-master's two-stage planning as two model calls: contract first, then
 * directions plus a roster. Kept separate from sendChat because the whole point
 * of the original methodology is that the brief is agreed before a roster exists.
 */
async function runPlan() {
  const input = $('#chat-text');
  const brief = input.value.trim() || [...chat.history].reverse().find((m) => m.role === 'user')?.content;
  if (!brief || chat.busy) {
    setStatus('Write a brief first, or send a message', 'error');
    return;
  }

  chat.busy = true;
  setBusy(true);
  const pending = addBubble('Planning…', 'pending');

  try {
    // Stage 1: the communication contract.
    const r1 = await fetch('/api/plan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ brief, stage: 'stage1' }),
    });
    const s1 = await r1.json();
    if (!r1.ok) throw new Error(s1.error || `HTTP ${r1.status}`);
    chat.contract = s1;

    // Stage 2: three directions plus the roster.
    const r2 = await fetch('/api/plan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ brief, stage: 'stage2', contract: s1 }),
    });
    const s2 = await r2.json();
    if (!r2.ok) throw new Error(s2.error || `HTTP ${r2.status}`);

    chat.directions = s2.directions || [];
    chat.pickedDirection = s2.recommended ?? 0;

    // Keep the roster; it is what Send will turn into slides.
    chat.spec = { title: chat.contract.core_message?.slice(0, 60) || 'Planned deck', pages: s2.roster };
    chat.picked = s2.roster.map(() => true);

    pending.remove();
    addBubble(
      `Plan ready for "${chat.contract.audience}" — ${chat.directions.length} directions, ${s2.roster.length} pages.\nPick a direction, then Send to generate.`,
      'ai',
    );
    renderPlan();
    renderChatSpec();
    setStatus('Plan ready', 'ok');
  } catch (err) {
    pending.remove();
    addBubble(explainError(err), 'err');
    setStatus('Planning failed', 'error');
  } finally {
    chat.busy = false;
    setBusy(false);
  }
}

/* ---------------- quality ----------------
 *
 * Wraps ppt-master's SVG quality checker. Reported honestly: the checker is
 * strict about ppt-master's own authoring conventions, so convention-only
 * advisories are filtered server-side and what remains is a real finding.
 */
async function runQuality() {
  const pages = pickedPages();
  if (!pages.length) {
    setStatus('Select at least one page first', 'error');
    return;
  }

  chat.busy = true;
  setBusy(true);
  const pending = addBubble('Checking quality…', 'pending');

  try {
    const res = await fetch('/api/quality', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        title: chat.spec.title,
        pages,
        templateId: state.templateId,
        size: PREVIEW_SIZE,
        stage: 'final',
      }),
    });
    const json = await res.json();
    if (!res.ok) throw new Error(json.error || `HTTP ${res.status}`);

    pending.remove();
    renderQualityBubble(json);
    setStatus(json.ok ? 'Quality check passed' : 'Quality check found issues', json.ok ? 'ok' : 'error');
  } catch (err) {
    pending.remove();
    addBubble(explainError(err), 'err');
    setStatus('Quality check failed', 'error');
  } finally {
    chat.busy = false;
    setBusy(false);
  }
}

function renderQualityBubble(report) {
  const el = document.createElement('div');
  el.className = 'bubble bubble-ai';

  const c = report.counts || {};
  const head = document.createElement('div');
  head.className = 'qc-summary';
  head.innerHTML =
    `<span class="qc-pill ${report.ok ? 'qc-ok' : 'qc-bad'}">${report.ok ? 'PASS' : 'ISSUES'}</span>` +
    `<span>${c.blocking || 0} blocking · ${c.warnings || 0} warnings${
      c.noiseDropped ? ` · ${c.noiseDropped} convention notes hidden` : ''
    }</span>`;
  el.appendChild(head);

  const items = [...(report.blocking || []), ...(report.warnings || [])].slice(0, 8);
  for (const item of items) {
    const row = document.createElement('div');
    row.className = 'qc-item';
    row.innerHTML =
      (item.page ? `<span class="qc-page">${escapeHtml(item.page)}</span>` : '') +
      escapeHtml(item.message);
    el.appendChild(row);
  }

  if (!items.length) {
    const row = document.createElement('div');
    row.className = 'qc-item';
    row.textContent = 'No blocking issues found.';
    el.appendChild(row);
  }

  $('#chat-log').appendChild(el);
  $('#chat-log').scrollTop = $('#chat-log').scrollHeight;
}

function initChat() {
  loadHealth();

  $('#btn-chat-send').addEventListener('click', sendChat);
  $('#btn-chat-plan').addEventListener('click', runPlan);
  $('#btn-chat-quality').addEventListener('click', runQuality);

  $('#chat-text').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      sendChat();
    }
  });

  $('#chat-select-all').addEventListener('change', (e) => {
    if (!chat.spec) return;
    chat.picked = chat.spec.pages.map(() => e.target.checked);
    renderChatPages();
  });

  $('#btn-chat-insert').addEventListener('click', () =>
    run(async () => {
      const pages = pickedPages();
      if (pages.length === 0) throw new Error('Select at least one page');
      return insertPlannedPages(pages, state.templateId);
    }, 'Insert pages'),
  );

  $('#btn-chat-export').addEventListener('click', () =>
    run(async () => {
      const pages = pickedPages();
      if (pages.length === 0) throw new Error('Select at least one page');

      const btn = $('#btn-chat-export');
      const original = btn.textContent;
      btn.textContent = 'Compiling…';

      try {
        const res = await fetch('/api/compile', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            title: chat.spec.title,
            pages,
            templateId: state.templateId,
            size: PREVIEW_SIZE,
          }),
        });
        const json = await res.json();
        if (!res.ok) throw new Error(json.error || `HTTP ${res.status}`);

        // Keep this user-facing: page count and size. The compiler's per-page
        // decisions go to the backend log, where they belong.
        addBubble(
          `Exported ${json.slides} pages — ${(json.bytes / 1024).toFixed(0)} KB\n${json.filename}`,
          'ai',
        );
        window.open(new URL(json.url, location.origin).href, '_blank');
        return { message: 'Export started' };
      } finally {
        btn.textContent = original;
      }
    }, 'Export'),
  );
}

/* ---------------- utils ---------------- */

function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/* ---------------- bootstrap ---------------- */

function initAll() {
  initTabs();
  initChat();
  initTemplate();
  initIcons();

  loadIcons()
    .then(() => {
      renderIconCategories();
      renderIcons();
      state.selectedIcon = state.icons.icons.find((i) => i.name === 'printer') || state.icons.icons[0];
      renderIcons();
    })
    .catch((err) => setStatus(explainError(err), 'error'));
}

if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
  Office.onReady((info) => {
    initAll();
    if (info.host !== Office.HostType.PowerPoint) {
      setStatus('Open this add-in inside PowerPoint', 'error');
    }
  });
} else {
  // Opened directly in a browser — lets the UI be reviewed without Office.
  initAll();
  setStatus('Browser preview mode — Office actions only work inside PowerPoint', 'info');
}
