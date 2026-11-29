import test from 'node:test';
import assert from 'node:assert/strict';

const { TEMPLATES, getTemplate, CATEGORIES, templatesByCategory } = await import('../src/templates.js');
const { BRAND_TEMPLATES } = await import('../src/brandTemplates.js');
const { buildPageOps } = await import('../src/features/paint.js');

const SIZE = { width: 960, height: 540 };

/**
 * Brand presets are generated from ppt-master's Markdown specs, so these tests
 * guard the contract between the extractor and the painters: every generated
 * preset must be paintable, readable, and uniquely identifiable.
 */

test('brands were extracted', () => {
  assert.ok(BRAND_TEMPLATES.length >= 18, `expected 18+ brands, got ${BRAND_TEMPLATES.length}`);
});

test('TEMPLATES includes built-ins then brands', () => {
  assert.equal(TEMPLATES.length, 24 + BRAND_TEMPLATES.length);
  // Built-in ids must not shift, or saved decks would change template.
  assert.equal(TEMPLATES[0].id, 'minimal-white');
  assert.equal(TEMPLATES[23].id, 'steel');
});

test('every brand has a complete palette', () => {
  for (const b of BRAND_TEMPLATES) {
    for (const key of ['bg', 'surface', 'title', 'body', 'accent', 'onAccent']) {
      assert.match(b.palette[key], /^#[0-9A-F]{6}$/i, `${b.id}.${key} = ${b.palette[key]}`);
    }
  }
});

test('brand ids are unique across the whole template set', () => {
  const ids = TEMPLATES.map((t) => t.id);
  assert.equal(new Set(ids).size, ids.length, 'duplicate template id');
});

test('brand names are unique enough to tell apart', () => {
  const names = BRAND_TEMPLATES.map((b) => b.name);
  assert.equal(new Set(names).size, names.length, 'duplicate brand name');
});

test('every brand carries its ppt-master provenance', () => {
  for (const b of BRAND_TEMPLATES) {
    assert.equal(b.source, 'ppt-master');
    assert.ok(b.brandId, `${b.id} is missing brandId`);
  }
});

test('known brand signature colours survive extraction', () => {
  const byId = Object.fromEntries(BRAND_TEMPLATES.map((b) => [b.brandId, b]));
  // These are the documented identity colours; a mapping regression would flip
  // them to black, which is exactly the bug the first extraction had.
  assert.equal(byId.mckinsey.palette.accent, '#051C2C', 'McKinsey deep navy');
  assert.equal(byId.accenture.palette.accent, '#A100FF', 'Accenture violet');
  assert.equal(byId.bcg.palette.accent, '#147B58', 'BCG forest green');
  assert.equal(byId.deloitte.palette.accent, '#86BC25', 'Deloitte green');
  assert.equal(byId.nvidia.palette.accent, '#76B900', 'NVIDIA green');
  assert.equal(byId.ibm.palette.accent, '#0F62FE', 'IBM blue');
});

test('brand titles are never a saturated signature colour on light backgrounds', () => {
  // A violet or orange headline reads as an error state, so the extractor falls
  // back to near-black unless the identity colour is genuinely dark.
  for (const b of BRAND_TEMPLATES.filter((x) => !x.dark)) {
    const c = b.palette.title.replace('#', '');
    const r = parseInt(c.slice(0, 2), 16);
    const g = parseInt(c.slice(2, 4), 16);
    const bl = parseInt(c.slice(4, 6), 16);
    const luma = (0.299 * r + 0.587 * g + 0.114 * bl) / 255;
    assert.ok(luma < 0.5, `${b.name} title ${b.palette.title} is too bright (luma ${luma.toFixed(2)})`);
  }
});

test('body text is darker than the background on light brands', () => {
  const lum = (hex) => {
    const c = hex.replace('#', '');
    return (
      (0.299 * parseInt(c.slice(0, 2), 16) +
        0.587 * parseInt(c.slice(2, 4), 16) +
        0.114 * parseInt(c.slice(4, 6), 16)) /
      255
    );
  };
  for (const b of BRAND_TEMPLATES.filter((x) => !x.dark)) {
    const gap = lum(b.palette.bg) - lum(b.palette.body);
    assert.ok(gap > 0.2, `${b.name} body text has too little contrast (${gap.toFixed(2)})`);
  }
});

test('every brand is paintable and stays inside the slide', () => {
  const page = {
    kind: 'bullets',
    title: 'Key results',
    bullets: [
      { text: 'Revenue up 30% year over year', level: 1 },
      { text: 'Customers grew from 120 to 240', level: 2 },
    ],
  };
  for (const b of BRAND_TEMPLATES) {
    const ops = buildPageOps(page, b, SIZE);
    assert.ok(ops.length > 0, `${b.id} produced no ops`);
    for (const op of ops) {
      assert.ok(op.width > 0 && op.height > 0, `${b.id} has a zero-size op`);
      assert.ok(op.left >= -2 && op.top >= -2, `${b.id} op starts off-slide`);
      assert.ok(op.left + op.width <= SIZE.width + 2, `${b.id} op overflows right`);
      assert.ok(op.top + op.height <= SIZE.height + 2, `${b.id} op overflows bottom`);
    }
  }
});

test('brand covers render with the brand accent', () => {
  const tpl = getTemplate('brand-bcg');
  const ops = buildPageOps({ kind: 'cover', title: 'Strategy review', subtitle: 'For the board' }, tpl, SIZE);
  const accentOps = ops.filter((o) => o.kind === 'rect' && o.color === '#147B58');
  assert.ok(accentOps.length > 0, 'cover should use the BCG green somewhere');
});

test('brand category is exposed to the UI', () => {
  const brand = CATEGORIES.find((c) => c.id === 'brand');
  assert.ok(brand, 'brand category missing');
  assert.equal(brand.label, 'Brand');
});

test('templatesByCategory filters brands correctly', () => {
  const list = templatesByCategory('brand');
  assert.equal(list.length, BRAND_TEMPLATES.length);
  assert.ok(list.every((t) => t.category === 'brand'));
});

test('an unknown template id falls back instead of throwing', () => {
  const t = getTemplate('brand-does-not-exist');
  assert.ok(t && t.id, 'should fall back to the first template');
});
