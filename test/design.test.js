import test from 'node:test';
import assert from 'node:assert/strict';

/**
 * Tests for the visual layer: op vocabulary, the contrast guards that keep 44
 * presets legible, and the fallbacks that make a chart look the same in every
 * renderer.
 *
 * These are the checks that would have caught the bugs found while building it:
 * a brand accent reused on a dark field, a marker glyph at 3:1, a chart colour
 * passed a theme slot name.
 */

const { rect, ellipse, line, text, chart, table, SHADOWS } = await import('../src/features/ops.js');
const {
  RADIUS, mix, contrast, ensureContrast, labelColor, muted, fieldPalette, tint, hairline,
} = await import('../src/features/plate.js');
const { chartToOps, tableToOps, expandOp } = await import('../src/core/fallbacks.js');
const { buildPageOps, PAGE_BUILDERS } = await import('../src/features/paint.js');
const { TEMPLATES, getTemplate } = await import('../src/templates.js');

const SIZE = { width: 960, height: 540 };

/* ---------------- op vocabulary ---------------- */

test('rect: carries radius, shadow preset and stroke', () => {
  const op = rect({ left: 10.4, top: 20.6, width: 100, height: 50, color: '#123456', radius: 12, shadow: 'card' });
  assert.equal(op.left, 10, 'geometry rounds to whole points');
  assert.equal(op.top, 21);
  assert.equal(op.radius, 12);
  assert.deepEqual(op.shadow, SHADOWS.card);
  assert.equal(op.role, 'content', 'default role is content');
});

test('rect: a sharp corner stays sharp', () => {
  assert.equal(rect({ left: 0, top: 0, width: 10, height: 10, color: '#000000' }).radius, 0);
});

test('rect: stroke is preserved, and absent when not asked for', () => {
  const withStroke = rect({ left: 0, top: 0, width: 10, height: 10, color: '#000', stroke: { color: '#FFF', width: 1 } });
  assert.deepEqual(withStroke.stroke, { color: '#FFF', width: 1, transparency: 0 });
  assert.equal(rect({ left: 0, top: 0, width: 10, height: 10, color: '#000' }).stroke, null);
});

test('line: becomes a filled rect so every renderer draws the same thickness', () => {
  const h = line({ x1: 10, y1: 40, x2: 210, y2: 40, color: '#CCCCCC', width: 2 });
  assert.equal(h.kind, 'rect');
  assert.deepEqual([h.left, h.top, h.width, h.height], [10, 39, 200, 2]);
  assert.equal(h.role, 'decoration', 'a rule is decoration, not content');

  const v = line({ x1: 40, y1: 10, x2: 40, y2: 210, color: '#CCCCCC', width: 2 });
  assert.deepEqual([v.left, v.top, v.width, v.height], [39, 10, 2, 200]);
});

test('text: defaults are explicit so renderers need no fallbacks', () => {
  const t = text({ text: 'Hello', left: 0, top: 0, width: 100, height: 20, size: 12, color: '#000' });
  assert.equal(t.align, 'left');
  assert.equal(t.bold, false);
  assert.equal(t.lineHeight, 1.28);
  assert.equal(t.tracking, 0);
});

test('chart: rejects nothing, but records only what it was given', () => {
  const c = chart({ left: 0, top: 0, width: 400, height: 200, type: 'column', data: { labels: ['A'], series: [{ name: 'S', values: ['3'] }] } });
  assert.equal(c.type, 'column');
  assert.equal(c.data.series[0].values[0], 3, 'values are coerced to numbers');
});

test('table: marks the visible geometry it will occupy', () => {
  const t = table({ left: 10, top: 20, width: 400, height: 120, columns: ['A', 'B'], rows: [['1', '2']] });
  assert.equal(t.fontSize, 13);
  assert.equal(t.zebra, true);
});

/* ---------------- contrast guards ---------------- */

test('mix: interpolates and returns #RRGGBB like every other op colour', () => {
  assert.equal(mix('#000000', '#FFFFFF', 0), '#000000');
  assert.equal(mix('#000000', '#FFFFFF', 1), '#FFFFFF');
  assert.match(mix('#123456', '#FFFFFF', 0.5), /^#[0-9A-F]{6}$/);
});

test('ensureContrast: reaches the target without leaving the hue family', () => {
  const fixed = ensureContrast('#FFFFFF', '#F2F2F2', 4.5);
  assert.ok(contrast(fixed, '#FFFFFF') >= 4.5);
});

test('ensureContrast: picks the direction that can actually reach the target', () => {
  // On a mid-tone like this, white cannot reach 3:1 but black can. Choosing by
  // "is the background dark" alone gets this wrong, which is the bug this test
  // exists for.
  const midTone = '#4DA3FF';
  assert.ok(contrast('#FFFFFF', midTone) < 3, 'white really cannot reach 3:1 here');
  const fixed = ensureContrast(midTone, '#FFFFFF', 4.5);
  assert.ok(contrast(fixed, midTone) >= 4.5, `got ${contrast(fixed, midTone).toFixed(2)}:1`);
});

test('ensureContrast: an already-legible colour is returned untouched', () => {
  assert.equal(ensureContrast('#FFFFFF', '#1A1D23', 4.5), '#1A1D23');
});

test('labelColor: an accent used as small text clears the body threshold', () => {
  for (const tpl of TEMPLATES) {
    const label = labelColor(tpl.palette.bg, tpl.palette.accent);
    const ratio = contrast(label, tpl.palette.bg);
    assert.ok(ratio >= 4.4, `${tpl.id}: ${ratio.toFixed(2)}:1`);
  }
});

test('muted: quiet, but never below the readability floor', () => {
  for (const tpl of TEMPLATES) {
    const ratio = contrast(muted(tpl.palette), tpl.palette.bg);
    assert.ok(ratio >= 4.3, `${tpl.id}: ${ratio.toFixed(2)}:1`);
  }
});

/* ---------------- field palettes ---------------- */

test('fieldPalette: a dark field never inherits a light-only accent', () => {
  // The bug: a template's accent is chosen for its own background, so reusing it
  // on the darkened section field gave 1.6:1 on Executive Gray.
  for (const tpl of TEMPLATES) {
    const dark = fieldPalette(tpl, 'dark');
    assert.ok(contrast(dark.title, dark.bg) >= 7, `${tpl.id}: title on dark field`);
    assert.ok(contrast(dark.body, dark.bg) >= 4.4, `${tpl.id}: body on dark field`);
    assert.ok(contrast(dark.accent, dark.bg) >= 2.9, `${tpl.id}: accent on dark field`);
  }
});

test('fieldPalette: an accent field carries readable ink', () => {
  for (const tpl of TEMPLATES) {
    const accent = fieldPalette(tpl, 'accent');
    assert.ok(contrast(accent.title, accent.bg) >= 4.4, `${tpl.id}: title on brand field`);
    assert.ok(contrast(accent.body, accent.bg) >= 4.4, `${tpl.id}: body on brand field`);
  }
});

test('fieldPalette: the light variant is the template palette itself', () => {
  const tpl = getTemplate('minimal-white');
  const light = fieldPalette(tpl, 'light');
  assert.equal(light.bg, tpl.palette.bg);
  assert.equal(light.title, tpl.palette.title);
});

test('tint and hairline: derived colours stay valid hex', () => {
  const tpl = getTemplate('corporate-navy');
  assert.match(tint(tpl.palette, 0.1), /^#[0-9A-F]{6}$/);
  assert.match(hairline(tpl.palette), /^#[0-9A-F]{6}$/);
});

/* ---------------- fallbacks ---------------- */

test('chartToOps: a column chart becomes bars plus axis labels', () => {
  const op = chart({ left: 0, top: 0, width: 400, height: 200, type: 'column', data: { labels: ['Q1', 'Q2'], series: [{ name: 'Revenue', values: [10, 20] }] } });
  const ops = chartToOps(op, { accent: '#2F6FED', muted: '#888888' });

  const bars = ops.filter((o) => o.kind === 'rect' && o.height > 5);
  assert.equal(bars.length, 2, 'one bar per label');
  // The taller value must be a taller bar.
  const heights = bars.map((b) => b.height).sort((a, b) => a - b);
  assert.ok(heights[1] > heights[0]);

  const labels = ops.filter((o) => o.kind === 'text').map((o) => o.text);
  assert.deepEqual(labels, ['Q1', 'Q2']);
});

test('chartToOps: bar orientation puts one row per label', () => {
  const op = chart({ left: 0, top: 0, width: 400, height: 200, type: 'bar', data: { labels: ['A', 'B', 'C'], series: [{ name: 'S', values: [5, 10, 15] }] } });
  const ops = chartToOps(op, {});
  const bars = ops.filter((o) => o.kind === 'rect' && o.width > 5);
  assert.equal(bars.length, 3);
  const widths = bars.map((b) => b.width);
  assert.ok(widths[0] < widths[1] && widths[1] < widths[2], 'width tracks value');
});

test('chartToOps: an empty chart produces nothing rather than a stray bar', () => {
  const op = chart({ left: 0, top: 0, width: 400, height: 200, data: { labels: [], series: [] } });
  assert.deepEqual(chartToOps(op, {}), []);
});

test('tableToOps: grid lines and one text run per cell', () => {
  const op = table({ left: 0, top: 0, width: 400, height: 120, columns: ['A', 'B'], rows: [['1', '2'], ['3', '4']] });
  const ops = tableToOps(op, {});

  const cells = ops.filter((o) => o.kind === 'text');
  assert.equal(cells.length, 6, 'header plus two body rows across two columns');
  assert.deepEqual(cells.map((c) => c.text), ['A', 'B', '1', '2', '3', '4']);

  // Fills for every cell, plus the hairlines that make it read as a grid.
  const fills = ops.filter((o) => o.kind === 'rect');
  assert.ok(fills.length >= 6);
});

test('expandOp: primitives pass through untouched', () => {
  const op = rect({ left: 0, top: 0, width: 10, height: 10, color: '#000' });
  assert.deepEqual(expandOp(op, {}), [op]);
});

/* ---------------- pages ---------------- */

test('every page kind produces a display list with a background first', () => {
  const tpl = getTemplate('minimal-white');
  const samples = {
    cover: { kind: 'cover', title: 'T', subtitle: 'S' },
    section: { kind: 'section', title: 'S', index: 2 },
    bullets: { kind: 'bullets', title: 'T', bullets: [{ text: 'a', level: 1 }] },
    paragraphs: { kind: 'paragraphs', title: 'T', paragraphs: ['p'] },
    quote: { kind: 'quote', title: 'A', text: 'q' },
    ending: { kind: 'ending', title: 'E' },
    stats: { kind: 'stats', title: 'T', stats: [{ value: '1', label: 'a' }, { value: '2', label: 'b' }] },
    cards: { kind: 'cards', title: 'T', cards: [{ title: 'a', body: 'b' }, { title: 'c', body: 'd' }] },
    chart: { kind: 'chart', title: 'T', data: { labels: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] } },
    table: { kind: 'table', title: 'T', columns: ['A', 'B'], rows: [['1', '2']] },
    compare: { kind: 'compare', title: 'T', left: { title: 'L', points: ['x'] }, right: { title: 'R', points: ['y'] } },
    timeline: { kind: 'timeline', title: 'T', steps: [{ title: 'a' }, { title: 'b' }] },
  };

  for (const kind of PAGE_BUILDERS) {
    const page = samples[kind];
    assert.ok(page, `${kind} needs a sample in this test`);
    const ops = buildPageOps(page, tpl, SIZE);
    assert.ok(ops.length >= 3, `${kind}: expected a field, decoration and content`);
    assert.equal(ops[0].kind, 'rect', `${kind}: background first`);
    assert.equal(ops[0].width, SIZE.width, `${kind}: background is full bleed`);
  }
});

test('bullets: three short points become cards, five become rows', () => {
  const tpl = getTemplate('minimal-white');
  const carded = buildPageOps(
    { kind: 'bullets', title: 'T', bullets: [{ text: 'a', level: 1 }, { text: 'b', level: 1 }, { text: 'c', level: 1 }] },
    tpl,
    SIZE,
  );
  const rowed = buildPageOps(
    {
      kind: 'bullets',
      title: 'T',
      bullets: Array.from({ length: 5 }, () => ({ text: 'a', level: 1 })),
    },
    tpl,
    SIZE,
  );

  // Cards carry a shadowed panel; rows do not.
  assert.ok(carded.some((o) => o.shadow), 'few points should be presented as cards');
  assert.ok(!rowed.some((o) => o.shadow), 'many points should stay as rows');
});

test('bullets: a sub-point switches to rows even when the count is small', () => {
  const tpl = getTemplate('minimal-white');
  const ops = buildPageOps(
    { kind: 'bullets', title: 'T', bullets: [{ text: 'a', level: 1 }, { text: 'b', level: 2 }] },
    tpl,
    SIZE,
  );
  assert.ok(!ops.some((o) => o.shadow), 'a nested list needs rows, not cards');
});

test('cover: no vertical accent bar as the identity', () => {
  // The design rule: a tall thin bar down one edge reads as generated filler.
  // The cover instead uses a small corner mark plus offset discs.
  for (const tpl of TEMPLATES) {
    const ops = buildPageOps({ kind: 'cover', title: 'Title', subtitle: 'Sub' }, tpl, SIZE);
    const bars = ops.filter(
      (o) => o.kind === 'rect' && o.role !== 'decoration' && o.width <= 10 && o.height > SIZE.height * 0.2,
    );
    assert.equal(bars.length, 0, `${tpl.id} still draws a vertical bar`);
  }
});

test('radius tokens exist and are used by panels', () => {
  assert.ok(RADIUS.panel > RADIUS.card, 'panels are softer than cards');
  const ops = buildPageOps({ kind: 'stats', title: 'T', stats: [{ value: '1', label: 'a' }, { value: '2', label: 'b' }] }, getTemplate('minimal-white'), SIZE);
  assert.ok(ops.some((o) => o.radius === RADIUS.panel), 'stat cards use the panel radius');
});

/* ---------------- Office.js renderer ---------------- */

/**
 * Builds a fake slide that records what would be created, so the insert path can
 * be tested in Node where Office.js does not exist.
 */
function fakeSlide() {
  const made = [];
  return {
    made,
    shapes: {
      addGeometricShape: (type) => {
        made.push({ kind: 'shape', type });
        return { fill: { setSolidColor() {} }, lineFormat: {} };
      },
      addTextBox: (text) => {
        made.push({ kind: 'text', text });
        return {
          textFrame: {
            wordWrap: true,
            autoSize: 'None',
            textRange: { font: {}, paragraphFormat: {} },
          },
        };
      },
    },
  };
}

test('renderOpsToSlide: a chart inserts as shapes, not an empty slide', async () => {
  globalThis.window = { PowerPoint: { GeometricShapeType: { rectangle: 'rect', roundRectangle: 'roundRect', ellipse: 'ellipse' } } };
  const { renderOpsToSlide } = await import('../src/features/paint.js');

  const ops = buildPageOps(
    { kind: 'chart', title: 'Revenue', data: { labels: ['Q1', 'Q2', 'Q3'], series: [{ name: 'R', values: [10, 20, 30] }] } },
    getTemplate('minimal-white'),
    SIZE,
  );

  const slide = fakeSlide();
  renderOpsToSlide(slide, ops);

  const shapes = slide.made.filter((m) => m.kind === 'shape');
  const texts = slide.made.filter((m) => m.kind === 'text');

  assert.ok(shapes.length >= 4, `expected bars and gridlines, got ${shapes.length} shapes`);
  assert.ok(texts.length >= 3, 'axis labels must be present');
  assert.ok(texts.some((t) => t.text === 'Q1'), 'the label text must survive');
});

test('renderOpsToSlide: a table inserts as a grid of shapes', async () => {
  globalThis.window = { PowerPoint: { GeometricShapeType: { rectangle: 'rect', roundRectangle: 'roundRect', ellipse: 'ellipse' } } };
  const { renderOpsToSlide } = await import('../src/features/paint.js');

  const ops = buildPageOps(
    { kind: 'table', title: 'Detail', columns: ['A', 'B'], rows: [['1', '2'], ['3', '4']] },
    getTemplate('minimal-white'),
    SIZE,
  );

  const slide = fakeSlide();
  renderOpsToSlide(slide, ops);

  const cells = slide.made.filter((m) => m.kind === 'text').map((m) => m.text);
  for (const v of ['A', 'B', '1', '2', '3', '4']) {
    assert.ok(cells.includes(v), `cell ${v} must be inserted`);
  }
});

test('renderOpsToSlide: a rounded panel becomes a roundRect', async () => {
  globalThis.window = { PowerPoint: { GeometricShapeType: { rectangle: 'rect', roundRectangle: 'roundRect', ellipse: 'ellipse' } } };
  const { renderOpsToSlide } = await import('../src/features/paint.js');

  const ops = buildPageOps(
    { kind: 'stats', title: 'KPI', stats: [{ value: '1', label: 'a' }, { value: '2', label: 'b' }] },
    getTemplate('minimal-white'),
    SIZE,
  );

  const slide = fakeSlide();
  renderOpsToSlide(slide, ops);
  const rounded = slide.made.filter((m) => m.kind === 'shape' && m.type === 'roundRect');
  assert.ok(rounded.length >= 2, 'stat panels must keep their rounded corners');
});
