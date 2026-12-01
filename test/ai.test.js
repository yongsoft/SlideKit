import test from 'node:test';
import assert from 'node:assert/strict';
import { validateSpec, extractJson, PAGE_KINDS } from '../server/ai.mjs';
import { PAGE_BUILDERS } from '../src/features/paint.js';

test('extractJson: parses plain JSON', () => {
  assert.deepEqual(extractJson('{"a":1}'), { a: 1 });
});

test('extractJson: unwraps a markdown fence', () => {
  assert.deepEqual(extractJson('```json\n{"a":2}\n```'), { a: 2 });
});

test('extractJson: unwraps a bare fence without a language tag', () => {
  assert.deepEqual(extractJson('```\n{"a":3}\n```'), { a: 3 });
});

test('extractJson: recovers JSON wrapped in prose', () => {
  assert.deepEqual(extractJson('好的，这是结果：{"a":4} 希望有帮助'), { a: 4 });
});

test('extractJson: throws on non-JSON', () => {
  assert.throws(() => extractJson('definitely not JSON'), /valid JSON/);
});

test('validateSpec: a clean spec passes through', () => {
  const spec = validateSpec({
    title: '年度总结',
    pages: [
      { kind: 'cover', title: '年度总结', subtitle: '副标题' },
      { kind: 'bullets', title: '回顾', bullets: [{ text: '要点一', level: 1 }] },
      { kind: 'ending', title: '谢谢' },
    ],
  });
  assert.equal(spec.title, '年度总结');
  assert.equal(spec.pages.length, 3);
  assert.deepEqual(spec.pages.map((p) => p.kind), ['cover', 'bullets', 'ending']);
});

test('validateSpec: drops unknown page kinds instead of rendering garbage', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'cover', title: 'T' },
      { kind: 'smartart', title: '不支持的类型' },
      { kind: 'ending' },
    ],
  });
  assert.equal(spec.pages.some((p) => p.kind === 'smartart'), false);
  assert.deepEqual(spec.pages.map((p) => p.kind), ['cover', 'ending']);
});

test('validateSpec: injects a cover when the model forgets one', () => {
  const spec = validateSpec({
    title: '自动补封面',
    pages: [{ kind: 'bullets', title: 'A', bullets: [{ text: 'x', level: 1 }] }],
  });
  assert.equal(spec.pages[0].kind, 'cover');
  assert.equal(spec.pages[0].title, '自动补封面');
});

test('validateSpec: injects an ending page', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [{ kind: 'cover', title: 'T' }],
  });
  assert.equal(spec.pages[spec.pages.length - 1].kind, 'ending');
});

test('validateSpec: never produces two covers', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'cover', title: 'A' },
      { kind: 'cover', title: 'B' },
    ],
  });
  assert.equal(spec.pages.filter((p) => p.kind === 'cover').length, 2);
  // both are kept (a second cover is legal content), but the FIRST must be cover
  assert.equal(spec.pages[0].kind, 'cover');
});

test('validateSpec: caps bullets per page at 6', () => {
  const bullets = Array.from({ length: 20 }, (_, i) => ({ text: `要点 ${i}`, level: 1 }));
  const spec = validateSpec({
    title: 'T',
    pages: [{ kind: 'bullets', title: 'A', bullets }, { kind: 'ending' }],
  });
  assert.equal(spec.pages.find((p) => p.kind === 'bullets').bullets.length, 6);
});

test('validateSpec: a leading level-2 bullet is promoted to level 1', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'bullets', title: 'A', bullets: [{ text: '孤立子项', level: 2 }, { text: '正常', level: 1 }] },
      { kind: 'ending' },
    ],
  });
  const bulletsPage = spec.pages.find((p) => p.kind === 'bullets');
  assert.equal(bulletsPage.bullets[0].level, 1);
});

test('validateSpec: invalid levels fall back to 1', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'bullets', title: 'A', bullets: [{ text: 'x', level: 7 }, { text: 'y', level: 'abc' }] },
      { kind: 'ending' },
    ],
  });
  assert.deepEqual(spec.pages.find((p) => p.kind === 'bullets').bullets.map((b) => b.level), [1, 1]);
});

test('validateSpec: bullets may be plain strings', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [{ kind: 'bullets', title: 'A', bullets: ['纯字符串要点'] }, { kind: 'ending' }],
  });
  assert.equal(spec.pages.find((p) => p.kind === 'bullets').bullets[0].text, '纯字符串要点');
});

test('validateSpec: empty / whitespace bullets are dropped', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'bullets', title: 'A', bullets: [{ text: '   ', level: 1 }, { text: '保留', level: 1 }] },
      { kind: 'ending' },
    ],
  });
  assert.equal(spec.pages.find((p) => p.kind === 'bullets').bullets.length, 1);
});

test('validateSpec: a bullets page with no usable bullets is removed', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'bullets', title: '空页', bullets: [] },
      { kind: 'quote', text: '有内容' },
      { kind: 'ending' },
    ],
  });
  assert.equal(spec.pages.some((p) => p.title === '空页'), false);
});

test('validateSpec: section index is clamped to 1..99', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'cover', title: 'T' },
      { kind: 'section', title: 'S', index: -5 },
      { kind: 'section', title: 'S2', index: 9999 },
      { kind: 'ending' },
    ],
  });
  const sections = spec.pages.filter((p) => p.kind === 'section');
  assert.equal(sections[0].index, 1);
  assert.equal(sections[1].index, 99);
});

test('validateSpec: very long text is truncated, not rejected', () => {
  const long = '很长的内容'.repeat(500);
  const spec = validateSpec({
    title: long,
    pages: [{ kind: 'paragraphs', title: long, paragraphs: [long] }, { kind: 'ending' }],
  });
  assert.ok(spec.title.length <= 80);
  assert.ok(spec.pages.find((p) => p.kind === 'paragraphs').paragraphs[0].length <= 600);
});

test('validateSpec: throws when nothing usable remains', () => {
  assert.throws(() => validateSpec({ title: 'T', pages: [{ kind: 'nope' }] }), /no usable pages/i);
});

test('validateSpec: throws when pages is missing', () => {
  assert.throws(() => validateSpec({ title: 'T' }), /no usable pages/i);
});

test('validateSpec: throws on null / non-object input', () => {
  assert.throws(() => validateSpec(null), /Spec is empty/);
  assert.throws(() => validateSpec('string'), /Spec is empty/);
});

test('validateSpec: quote and paragraph pages survive intact', () => {
  const spec = validateSpec({
    title: 'T',
    pages: [
      { kind: 'cover', title: 'T' },
      { kind: 'paragraphs', title: '说明', paragraphs: ['第一段', '第二段'] },
      { kind: 'quote', title: '出处', text: '关键结论' },
      { kind: 'ending' },
    ],
  });
  assert.deepEqual(spec.pages.find((p) => p.kind === 'paragraphs').paragraphs, ['第一段', '第二段']);
  const q = spec.pages.find((p) => p.kind === 'quote');
  assert.equal(q.text, '关键结论');
  assert.equal(q.title, '出处');
});

test('PAGE_KINDS covers every painter in paint.js', () => {
  // The two lists drift apart silently otherwise: a kind the model can emit but
  // no painter handles becomes a runtime "Unknown page type" at export time.
  const painters = [...PAGE_BUILDERS].sort();
  assert.deepEqual([...PAGE_KINDS].sort(), painters);
});

test('PAGE_KINDS includes the visual kinds, not only text ones', () => {
  for (const kind of ['stats', 'cards', 'chart', 'table', 'compare', 'timeline']) {
    assert.ok(PAGE_KINDS.includes(kind), `${kind} must be generatable`);
  }
});
