import test from 'node:test';
import assert from 'node:assert/strict';

/**
 * Tests for the planning service and the spec-lock builder.
 *
 * The planner's normalisation is the part that can silently corrupt a deck: the
 * model returns untrusted JSON, and a roster that is not well-formed reaches the
 * painters. Everything here targets that boundary.
 */

const { buildSpecLock } = await import('../server/pptCapabilities.mjs');
const { getTemplate, metricsFor } = await import('../src/templates.js');

const SIZE = { width: 960, height: 540 };

/* ---------------- spec lock ---------------- */

test('buildSpecLock: declares the canvas it was given', () => {
  const lock = buildSpecLock('minimal-white', SIZE);
  assert.match(lock, /- viewBox: 0 0 960 540/);
  assert.match(lock, /- format: PPT 16:9/);
});

test('buildSpecLock: uses the template palette', () => {
  const tpl = getTemplate('brand-mckinsey');
  const lock = buildSpecLock('brand-mckinsey', SIZE);
  assert.ok(lock.includes(`- bg: ${tpl.palette.bg}`), 'bg from palette');
  assert.ok(lock.includes(`- accent: ${tpl.palette.accent}`), 'accent from palette');
  assert.ok(lock.includes(`- text: ${tpl.palette.title}`), 'text from palette');
});

test('buildSpecLock: size anchors match what the painters actually use', () => {
  // If these drift, the checker reports false "outside role anchor" warnings.
  const m = metricsFor(SIZE);
  const lock = buildSpecLock('forest', SIZE);
  assert.ok(lock.includes(`- body: ${m.bodySize}`), `body ${m.bodySize}`);
  assert.ok(lock.includes(`- title: ${m.pageTitleSize}`), `title ${m.pageTitleSize}`);
  assert.ok(lock.includes(`- cover_title: ${m.coverTitleSize}`), `cover ${m.coverTitleSize}`);
  assert.ok(lock.includes(`- bullet: ${m.bulletSize}`), `bullet ${m.bulletSize}`);
});

test('buildSpecLock: required schema keys are present', () => {
  const lock = buildSpecLock('steel', SIZE);
  for (const key of ['pptx_structure', 'typography', 'colors', 'font_family', 'title_family', 'body_family']) {
    assert.ok(lock.includes(key), `missing ${key}`);
  }
  assert.match(lock, /- mode: flat/);
});

test('buildSpecLock: follows the scaling for a 4:3 canvas', () => {
  const lock = buildSpecLock('paper', { width: 720, height: 540 });
  assert.match(lock, /- viewBox: 0 0 720 540/);
  const m = metricsFor({ width: 720, height: 540 });
  assert.ok(lock.includes(`- body: ${m.bodySize}`));
});

test('buildSpecLock: unknown template id still produces a valid lock', () => {
  const lock = buildSpecLock('does-not-exist', SIZE);
  assert.match(lock, /typography/);
  assert.match(lock, /- mode: flat/);
});

/* ---------------- planner normalisation ---------------- */

/**
 * planner.mjs imports config at module load, which reads .env. Importing it is
 * safe without a key; only the network calls require one.
 */
const planner = await import('../server/planner.mjs');

test('extractJson: plain JSON', () => {
  assert.deepEqual(planner.extractJson('{"a":1}'), { a: 1 });
});

test('extractJson: fenced JSON', () => {
  assert.deepEqual(planner.extractJson('```json\n{"a":2}\n```'), { a: 2 });
});

test('extractJson: JSON inside prose', () => {
  assert.deepEqual(planner.extractJson('Here you go: {"a":3} hope that helps'), { a: 3 });
});

test('extractJson: rejects non-JSON', () => {
  assert.throws(() => planner.extractJson('no json here'), /valid JSON/);
});

test('planStage1: rejects a missing brief before calling the model', async () => {
  await assert.rejects(() => planner.planStage1(''), /brief is required/i);
});

test('planStage2: rejects a missing brief before calling the model', async () => {
  await assert.rejects(() => planner.planStage2('', {}), /brief is required/i);
});

/**
 * Stage-2 normalisation runs after the model call, so it cannot be reached
 * without a key. The behaviours it enforces are asserted through the exported
 * helper surface where possible, and the rest is covered by the live UI test.
 */
test('planner exports the two stages as separate functions', () => {
  assert.equal(typeof planner.planStage1, 'function');
  assert.equal(typeof planner.planStage2, 'function');
});

/* ---------------- quality report shaping ---------------- */

const { checkQuality } = await import('../server/pptCapabilities.mjs');

test('checkQuality: rejects an empty page list before spawning Python', async () => {
  await assert.rejects(() => checkQuality([], {}), /No pages to check/);
});

test('checkQuality: a real run returns a shaped report', async (t) => {
  // This exercises the actual Python checker. Skip when ppt-master is absent so
  // the suite stays runnable on a machine without the checkout.
  const { capabilityStatus } = await import('../server/pptCapabilities.mjs');
  const caps = capabilityStatus();
  if (!caps.available.quality) {
    t.skip('svg_quality_checker.py not available');
    return;
  }

  const { buildPageOps } = await import('../src/features/paint.js');
  const { opsToSvg } = await import('../src/core/opsToSvg.js');

  const pages = [
    { kind: 'cover', title: 'Quality probe', subtitle: 'Automated test' },
    { kind: 'bullets', title: 'Findings', bullets: [{ text: 'Revenue up 30%', level: 1 }] },
  ];
  const tpl = getTemplate('minimal-white');
  const svgs = pages.map((pg) => opsToSvg(buildPageOps(pg, tpl, SIZE), SIZE));

  const report = await checkQuality(
    svgs.map((svg, i) => ({ name: `${i + 1}.svg`, svg })),
    { stage: 'final', templateId: 'minimal-white', size: SIZE },
  );

  assert.equal(typeof report.ok, 'boolean');
  assert.equal(report.detailAvailable, true);
  assert.ok(Array.isArray(report.blocking));
  assert.ok(Array.isArray(report.warnings));
  assert.equal(typeof report.counts.blocking, 'number');

  // `ok` must agree with the counts, or a caller would ship a blocked deck.
  assert.equal(report.ok, report.counts.blocking === 0, 'ok must mirror the blocking count');
});
