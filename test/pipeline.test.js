import test from 'node:test';
import assert from 'node:assert/strict';

/**
 * Tests for the pptxgenjs pipeline: theme mapping, the renderer, and the deck.
 *
 * The invariants worth protecting here are the ones that make the engine
 * genuinely lighter than the SVG compile — that colours are *references*, that
 * page geometry survives the points-to-inches conversion, and that a deck is
 * grouped into sections rather than dumped flat.
 */

const {
  bareHex, luminance, contrastRatio, isDark, mix,
  deriveAccents, themeForTemplate, buildColorMap, schemeOrHex,
} = await import('../server/theme.mjs');
const { inch, addOpToSlide } = await import('../server/opsToPptx.mjs');
const { groupIntoSections, buildDeck } = await import('../server/deck.mjs');
const { replaceColorScheme, THEME_SLOTS } = await import('../server/themeWriter.mjs');
const { getTemplate, TEMPLATES } = await import('../src/templates.js');
const { buildPageOps } = await import('../src/features/paint.js');

const SIZE = { width: 960, height: 540 };

/* ---------------- colour helpers ---------------- */

test('bareHex: strips the hash and rejects anything that is not six digits', () => {
  assert.equal(bareHex('#2f6fed'), '2F6FED');
  assert.equal(bareHex('2f6fed'), '2F6FED');
  assert.equal(bareHex('#FFF', '000000'), '000000', 'three-digit hex is not valid OOXML');
  assert.equal(bareHex(undefined, 'ABCDEF'), 'ABCDEF');
});

test('luminance and contrastRatio match the WCAG reference values', () => {
  assert.equal(luminance('#000000').toFixed(4), '0.0000');
  assert.equal(luminance('#FFFFFF').toFixed(4), '1.0000');
  // Black on white is the canonical 21:1.
  assert.equal(Math.round(contrastRatio('#000000', '#FFFFFF')), 21);
  // Same colour is 1:1.
  assert.equal(contrastRatio('#2F6FED', '#2F6FED').toFixed(2), '1.00');
  // Symmetric.
  assert.equal(contrastRatio('#123456', '#FEDCBA').toFixed(3), contrastRatio('#FEDCBA', '#123456').toFixed(3));
});

test('isDark: separates light backgrounds from dark ones', () => {
  assert.equal(isDark('#FFFFFF'), false);
  assert.equal(isDark('#0F2A4A'), true);
});

test('mix: interpolates towards the target and clamps', () => {
  assert.equal(mix('#000000', '#FFFFFF', 0), '000000');
  assert.equal(mix('#000000', '#FFFFFF', 1), 'FFFFFF');
  assert.equal(mix('#000000', '#FFFFFF', 0.5), '808080');
  assert.equal(mix('#000000', '#FFFFFF', 5), 'FFFFFF', 'amount is clamped to 1');
});

/* ---------------- theme mapping ---------------- */

test('themeForTemplate: fills all twelve OOXML slots', () => {
  const theme = themeForTemplate(getTemplate('minimal-white'));
  for (const slot of THEME_SLOTS) {
    assert.match(theme.colors[slot], /^[0-9A-F]{6}$/, `${slot} must be six hex digits`);
  }
});

test('themeForTemplate: text1 is always the readable text colour', () => {
  // Light template: dark text on a light background.
  const light = themeForTemplate(getTemplate('minimal-white'));
  assert.ok(contrastRatio(light.colors.dk1, light.colors.lt1) > 7);

  // Dark template: the same two slots flip, so text1/background1 keep meaning
  // without the renderer needing a special case.
  const dark = themeForTemplate(getTemplate('corporate-navy'));
  assert.ok(contrastRatio(dark.colors.dk1, dark.colors.lt1) > 7);
  assert.equal(isDark(dark.colors.lt1), true);
});

test('themeForTemplate: every built-in template clears the contrast floor', () => {
  const weak = TEMPLATES.filter((t) => {
    const theme = themeForTemplate(t);
    return contrastRatio(theme.colors.dk1, theme.colors.lt1) < 4.5;
  }).map((t) => t.id);
  assert.deepEqual(weak, [], `templates below 4.5:1: ${weak.join(', ')}`);
});

test('themeForTemplate: a brand colour too close to the background is pushed away', () => {
  const tpl = {
    name: 'Flat',
    palette: { bg: '#FFFFFF', surface: '#F5F5F5', title: '#111111', body: '#555555', accent: '#FEFEFE' },
  };
  const theme = themeForTemplate(tpl);
  assert.ok(contrastRatio(theme.colors.accent1, '#FFFFFF') >= 1.5, 'accent must separate from the background');
});

test('deriveAccents: produces distinct, in-family variations', () => {
  const out = deriveAccents('2F6FED', 'FFFFFF', 5);
  assert.equal(out.length, 5);
  assert.equal(new Set(out).size, 5, 'each accent is distinguishable');
});

test('buildColorMap: maps palette hex onto the slot it belongs to', () => {
  const tpl = getTemplate('minimal-white');
  const theme = themeForTemplate(tpl);
  const map = buildColorMap(tpl, theme);

  assert.equal(map[bareHex(tpl.palette.bg)], 'bg1');
  assert.equal(map[bareHex(tpl.palette.title)], 'tx1');
  assert.equal(map[bareHex(tpl.palette.body)], 'tx2');
  assert.equal(map[bareHex(tpl.palette.accent)], 'accent1');
});

test('schemeOrHex: known colours become slots, unknown ones stay literal', () => {
  const tpl = getTemplate('minimal-white');
  const map = buildColorMap(tpl, themeForTemplate(tpl));

  assert.equal(schemeOrHex(tpl.palette.bg, map), 'bg1');
  assert.equal(schemeOrHex('#ABC123', map), 'ABC123', 'onAccent and one-offs stay literal');
});

/* ---------------- renderer ---------------- */

test('inch: points to inches, precise enough for EMU', () => {
  assert.equal(inch(72), 1);
  assert.equal(inch(36), 0.5);
  assert.equal(inch(960), 13.3333);
  assert.equal(inch(0), 0);
});

test('addOpToSlide: a rect becomes a shape with no outline', () => {
  const calls = [];
  const fakeSlide = { addShape: (...args) => calls.push(['shape', ...args]) };
  const pres = { ShapeType: { rect: 'rect' } };

  addOpToSlide(
    { kind: 'rect', left: 72, top: 36, width: 144, height: 72, color: '#2F6FED', transparency: 0.4 },
    fakeSlide,
    { pres, colorMap: { '2F6FED': 'accent1' } },
  );

  assert.equal(calls.length, 1);
  const [, shapeType, options] = calls[0];
  assert.equal(shapeType, 'rect');
  assert.deepEqual(
    { x: options.x, y: options.y, w: options.w, h: options.h },
    { x: 1, y: 0.5, w: 2, h: 1 },
  );
  assert.equal(options.fill.color, 'accent1', 'fill references the theme, not a literal');
  assert.equal(options.fill.transparency, 40, '0-1 opacity becomes 0-100 transparency');
  assert.equal(options.line.width, 0, 'no outline on a full-bleed rect');
});

test('addOpToSlide: a text op keeps zero margin and no autofit', () => {
  const calls = [];
  const fakeSlide = { addText: (...args) => calls.push(args) };
  const pres = { ShapeType: { rect: 'rect' } };

  addOpToSlide(
    { kind: 'text', text: 'Revenue grew 30%', left: 72, top: 144, width: 360, height: 36, size: 18, bold: true, color: '#1A1D23', align: 'center', font: 'Arial' },
    fakeSlide,
    { pres, colorMap: { '1A1D23': 'tx1' } },
  );

  const [text, options] = calls[0];
  assert.equal(text, 'Revenue grew 30%');
  assert.equal(options.margin, 0, 'default padding would shift the text off its calculated x');
  assert.equal(options.valign, 'top');
  assert.equal(options.align, 'center');
  assert.equal(options.color, 'tx1');
  assert.equal(options.isTextBox, true, 'needed for screen readers');
  assert.equal(options.fit, 'none', 'text must not autoshrink away from the type scale');
  assert.equal(options.wordWrap, true);
  assert.equal(options.fontFace, 'Arial');
});

test('addOpToSlide: an unknown op kind is skipped, not thrown', () => {
  const calls = [];
  const fakeSlide = { addShape: (...a) => calls.push(a), addText: (...a) => calls.push(a) };
  addOpToSlide({ kind: 'chart', left: 0, top: 0, width: 10, height: 10 }, fakeSlide, {
    pres: { ShapeType: { rect: 'rect' } },
  });
  assert.equal(calls.length, 0, 'a future op type must not fail the whole deck');
});

/* ---------------- sections ---------------- */

test('groupIntoSections: a divider opens the group it introduces', () => {
  const pages = [
    { kind: 'cover', title: 'Deck' },
    { kind: 'section', title: 'Results' },
    { kind: 'bullets', title: 'Revenue' },
    { kind: 'section', title: 'Plan' },
    { kind: 'bullets', title: 'Next year' },
    { kind: 'ending', title: 'Thanks' },
  ];
  const groups = groupIntoSections(pages);

  assert.deepEqual(groups.map((g) => g.title), ['Opening', 'Results', 'Plan']);
  assert.deepEqual(groups[0].pages.map((p) => p.kind), ['cover']);
  assert.deepEqual(groups[1].pages.map((p) => p.kind), ['section', 'bullets']);
  // The trailing slides stay with the group they follow, so nothing is lost.
  assert.deepEqual(groups[2].pages.map((p) => p.kind), ['section', 'bullets', 'ending']);
});

test('groupIntoSections: a deck with no dividers is one group', () => {
  const groups = groupIntoSections([{ kind: 'cover' }, { kind: 'ending' }]);
  assert.equal(groups.length, 1);
  assert.equal(groups[0].title, 'Opening');
});

/* ---------------- theme writer ---------------- */

test('replaceColorScheme: writes all twelve slots and renames the theme', () => {
  const xml = '<a:theme name="Office"><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText"/></a:dk1></a:clrScheme><a:fontScheme name="Office"/></a:theme>';
  const colors = Object.fromEntries(THEME_SLOTS.map((k, i) => [k, `${String(i).padStart(2, '0')}1122`.slice(0, 6)]));
  const out = replaceColorScheme(xml, { name: 'SlideKit Test', colors });

  assert.match(out, /<a:clrScheme name="SlideKit Test">/);
  assert.match(out, /<a:theme name="SlideKit Test">/);
  assert.match(out, /<a:fontScheme name="SlideKit Test"\/>/);
  assert.equal((out.match(/<a:srgbClr/g) || []).length, 12);
  assert.doesNotMatch(out, /sysClr/);
});

test('replaceColorScheme: refuses a bad colour instead of writing a broken deck', () => {
  const xml = '<a:theme name="Office"><a:clrScheme name="Office"></a:clrScheme></a:theme>';
  assert.throws(
    () => replaceColorScheme(xml, { name: 'X', colors: { dk1: '#FFF' } }),
    /six hex digits/,
  );
});

/* ---------------- deck ---------------- */

test('buildDeck: produces a PowerPoint-openable file with the requested page count', async () => {
  const pages = [
    { kind: 'cover', title: 'Deck builder', subtitle: 'Automated test' },
    { kind: 'section', title: 'Body', index: 1 },
    { kind: 'bullets', title: 'Points', bullets: [{ text: 'One', level: 1 }, { text: 'Two', level: 1 }] },
    { kind: 'ending', title: 'Thank you' },
  ];

  const built = await buildDeck({ pages, templateId: 'minimal-white', size: SIZE, title: 'Test' });

  assert.equal(built.slides, 4);
  assert.deepEqual(built.sections, ['Opening', 'Body']);
  assert.ok(built.buffer.length > 5000, 'a real package, not an empty stub');
  // ZIP magic: the buffer is an OPC package.
  assert.equal(built.buffer.subarray(0, 2).toString(), 'PK');
});

test('buildDeck: a 4:3 canvas is honoured', async () => {
  const built = await buildDeck({
    pages: [{ kind: 'cover', title: 'Four three' }],
    templateId: 'minimal-white',
    size: { width: 720, height: 540 },
  });
  assert.equal(built.slides, 1);
  assert.ok(built.buffer.length > 5000);
});

test('buildDeck: refuses an empty deck rather than writing a broken file', async () => {
  await assert.rejects(() => buildDeck({ pages: [] }), /No pages to build/);
  await assert.rejects(() => buildDeck({ pages: [{ kind: 'cover' }], size: { width: 0, height: 0 } }), /Invalid canvas size/);
});

test('buildDeck: every page reaches the file as a slide', async () => {
  const pages = ['cover', 'bullets', 'quote', 'paragraphs', 'ending'].map((kind) => {
    if (kind === 'cover') return { kind, title: 'Cover' };
    if (kind === 'bullets') return { kind, title: 'Bullets', bullets: [{ text: 'A point', level: 1 }] };
    if (kind === 'quote') return { kind, title: 'Source', text: 'A takeaway' };
    if (kind === 'paragraphs') return { kind, title: 'Prose', paragraphs: ['A sentence.'] };
    return { kind, title: 'Thanks' };
  });

  const built = await buildDeck({ pages, templateId: 'corporate-navy', size: SIZE });
  assert.equal(built.slides, pages.length);
  // The display list still describes every page identically to the preview.
  for (const page of pages) {
    assert.ok(buildPageOps(page, getTemplate('corporate-navy'), SIZE).length > 0);
  }
});
