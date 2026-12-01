import test from 'node:test';
import assert from 'node:assert/strict';

/**
 * Tests for the planning service and the spec-lock builder.
 *
 * The planner's normalisation is the part that can silently corrupt a deck: the
 * model returns untrusted JSON, and a roster that is not well-formed reaches the
 * painters. Everything here targets that boundary.
 */

const { getTemplate, metricsFor } = await import('../src/templates.js');

const SIZE = { width: 960, height: 540 };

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

// The checker no longer shells out to Python: it is arithmetic over the display
// list, so these assertions run everywhere with no fixture and no skip.
const { checkDeck, checkPage, backgroundAt } = await import('../server/quality.mjs');
const { buildPageOps: buildOps } = await import('../src/features/paint.js');

const cleanDeck = () =>
  [
    { kind: 'cover', title: 'Quality probe', subtitle: 'Automated test' },
    { kind: 'bullets', title: 'Findings', bullets: [{ text: 'Revenue up 30%', level: 1 }] },
  ].map((pg, i) => ({ page: `p${i + 1}`, ops: buildOps(pg, getTemplate('minimal-white'), SIZE), size: SIZE }));

test('checkDeck: a correctly laid out deck passes', () => {
  const report = checkDeck(cleanDeck());
  assert.equal(report.ok, true);
  assert.equal(report.counts.blocking, 0);
  assert.equal(report.detailAvailable, true);
});

test('checkDeck: ok always mirrors the blocking count', () => {
  const report = checkDeck(cleanDeck());
  assert.equal(report.ok, report.counts.blocking === 0, 'ok must mirror the blocking count');
});

test('checkDeck: catches a box that runs past the slide edge', () => {
  // A synthetic op, so the test asserts the detector rather than whatever the
  // painters happen to do at this size.
  const ops = [
    { kind: 'rect', left: 0, top: 0, width: 960, height: 540, color: '#FFFFFF' },
    { kind: 'text', text: 'Off the page', left: 100, top: 520, width: 400, height: 60, size: 20, bold: false, color: '#1A1D23', align: 'left' },
  ];
  const report = checkDeck([{ page: 'p1', ops, size: SIZE }]);
  assert.equal(report.ok, false);
  assert.match(report.blocking[0].message, /past the bottom edge/);
});

test('checkDeck: catches a real page whose bullets do not fit', () => {
  // Six bullets of ~110 CJK characters each run past the 540pt canvas once the
  // layout can no longer compress the gaps. Five still fit, so the threshold is
  // real rather than "any long content fails".
  const bullets = Array.from({ length: 6 }, () => ({ text: '要'.repeat(110), level: 1 }));

  const fits = buildOps({ kind: 'bullets', title: 'Fits', bullets: bullets.slice(0, 5) }, getTemplate('minimal-white'), SIZE);
  assert.equal(checkDeck([{ page: 'ok', ops: fits, size: SIZE }]).ok, true, 'five bullets must fit');

  const ops = buildOps({ kind: 'bullets', title: 'Too much', bullets }, getTemplate('minimal-white'), SIZE);
  const report = checkDeck([{ page: 'p7', ops, size: SIZE }]);

  assert.equal(report.ok, false);
  assert.ok(report.counts.blocking > 0);
  assert.ok(report.blocking.every((b) => b.page.startsWith('p7.')), 'every finding names its page');
});

test('backgroundAt: the last covering rect wins, matching paint order', () => {
  const ops = [
    { kind: 'rect', left: 0, top: 0, width: 100, height: 100, color: '#FFFFFF' },
    { kind: 'rect', left: 0, top: 0, width: 50, height: 50, color: '#123456' },
  ];
  assert.equal(backgroundAt(ops, 10, 10), '#123456');
  assert.equal(backgroundAt(ops, 80, 80), '#FFFFFF');
});

test('checkPage: an unreadable contrast pair blocks', () => {
  const ops = [
    { kind: 'rect', left: 0, top: 0, width: 960, height: 540, color: '#FFFFFF' },
    { kind: 'text', text: 'Nearly invisible', left: 100, top: 100, width: 400, height: 40, size: 20, bold: false, color: '#F2F2F2', align: 'left' },
  ];
  const report = checkPage(ops, { width: 960, height: 540 });
  assert.equal(report.blocking.some((b) => /contrast/i.test(b.message)), true);
});
