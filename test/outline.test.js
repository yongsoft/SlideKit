import test from 'node:test';
import assert from 'node:assert/strict';
import { parseOutline, planSlides, chunkBullets, describePlan } from '../src/core/outline.js';

const SAMPLE = `# 2026 年度总结
面向管理层的回顾

## 业绩回顾
- 营收同比增长 30%
- 客户数从 120 增至 240
  - 其中订阅客户占 60%

## 问题与挑战
- 供应链成本上升
> 成本压力是明年最大的变量

## 明年计划
- 拓展华南市场
- 上线第二代产品`;

test('parseOutline: title, subtitle and block count', () => {
  const p = parseOutline(SAMPLE);
  assert.equal(p.title, '2026 年度总结');
  assert.equal(p.subtitle, '面向管理层的回顾');
  assert.equal(p.blocks.length, 3);
  assert.deepEqual(p.blocks.map((b) => b.heading), ['业绩回顾', '问题与挑战', '明年计划']);
});

test('parseOutline: bullets keep source order and nesting level', () => {
  const p = parseOutline(SAMPLE);
  const first = p.blocks[0].bullets;
  assert.equal(first.length, 3);
  assert.deepEqual(first.map((b) => b.level), [1, 1, 2]);
  assert.equal(first[2].text, '其中订阅客户占 60%');
});

test('parseOutline: quote is separated from bullets', () => {
  const p = parseOutline(SAMPLE);
  const block = p.blocks[1];
  assert.deepEqual(block.bullets.map((b) => b.text), ['供应链成本上升']);
  assert.deepEqual(block.quotes, ['成本压力是明年最大的变量']);
});

test('parseOutline: empty input yields empty structure', () => {
  const p = parseOutline('');
  assert.equal(p.title, null);
  assert.deepEqual(p.blocks, []);
});

test('parseOutline: whitespace-only input yields no blocks', () => {
  const p = parseOutline('   \n\n\t\n  ');
  assert.equal(p.title, null);
  assert.equal(p.blocks.length, 0);
});

test('parseOutline: paragraph before any heading becomes subtitle only when a title exists', () => {
  const withTitle = parseOutline('# T\nlead line\n## A\n- x');
  assert.equal(withTitle.subtitle, 'lead line');

  const noTitle = parseOutline('just a paragraph\n## A\n- x');
  assert.equal(noTitle.subtitle, null);
  assert.deepEqual(noTitle.blocks[0].paragraphs, ['just a paragraph']);
});

test('parseOutline: --- forces a new block', () => {
  const p = parseOutline('# T\n## A\n- one\n---\n- two');
  assert.equal(p.blocks.length, 2);
  assert.equal(p.blocks[0].bullets.length, 1);
  assert.equal(p.blocks[1].heading, null);
  assert.deepEqual(p.blocks[1].bullets.map((b) => b.text), ['two']);
});

test('parseOutline: a second H1 becomes a section heading', () => {
  const p = parseOutline('# Deck\n# Chapter Two\n- a');
  assert.equal(p.title, 'Deck');
  assert.equal(p.blocks.length, 1);
  assert.equal(p.blocks[0].heading, 'Chapter Two');
});

test('parseOutline: numbered lists are treated as bullets', () => {
  const p = parseOutline('## Steps\n1. 第一步\n2. 第二步');
  assert.equal(p.blocks[0].bullets.length, 2);
  assert.equal(p.blocks[0].bullets[0].text, '第一步');
});

test('planSlides: cover, content and ending in order', () => {
  const pages = planSlides(parseOutline(SAMPLE));
  assert.equal(pages[0].kind, 'cover');
  assert.equal(pages[0].title, '2026 年度总结');
  assert.equal(pages[pages.length - 1].kind, 'ending');
  const kinds = pages.map((p) => p.kind);
  assert.ok(kinds.includes('bullets'));
  assert.ok(kinds.includes('quote'));
});

test('planSlides: heading-only section becomes a divider page', () => {
  const pages = planSlides(parseOutline('# D\n## 第一部分\n## 第二部分\n- a'));
  const sections = pages.filter((p) => p.kind === 'section');
  assert.equal(sections.length, 1);
  assert.equal(sections[0].title, '第一部分');
  assert.equal(sections[0].index, 1);
});

test('planSlides: too many bullets are split across pages and marked 续', () => {
  const bullets = Array.from({ length: 14 }, (_, i) => `- 要点 ${i + 1}`).join('\n');
  const pages = planSlides(parseOutline(`# D\n## 长列表\n${bullets}`), { maxBulletsPerSlide: 6 });
  const bulletPages = pages.filter((p) => p.kind === 'bullets');
  assert.equal(bulletPages.length, 3);
  assert.equal(bulletPages[0].continued, false);
  assert.equal(bulletPages[1].continued, true);
  assert.equal(bulletPages[0].bullets.length + bulletPages[1].bullets.length + bulletPages[2].bullets.length, 14);
});

test('planSlides: cover only when a title exists', () => {
  const pages = planSlides(parseOutline('## A\n- x'));
  assert.equal(pages[0].kind, 'bullets');
  assert.equal(pages.filter((p) => p.kind === 'cover').length, 0);
});

test('planSlides: ending can be disabled', () => {
  const pages = planSlides(parseOutline('# D\n- a'), { includeEnding: false });
  assert.equal(pages.filter((p) => p.kind === 'ending').length, 0);
});

test('planSlides: empty outline plans nothing', () => {
  assert.deepEqual(planSlides(parseOutline('')), []);
  assert.deepEqual(planSlides(null), []);
});

test('chunkBullets: nested bullets cost half a slot', () => {
  const bullets = [
    { text: 'a', level: 1 },
    { text: 'a1', level: 2 },
    { text: 'a2', level: 2 },
    { text: 'b', level: 1 },
    { text: 'b1', level: 2 },
  ];
  const chunks = chunkBullets(bullets, 2);
  // 1 + 0.5 + 0.5 = 2 fills page one, then b(1) + b1(0.5) on page two
  assert.equal(chunks.length, 2);
  assert.deepEqual(chunks[0].map((b) => b.text), ['a', 'a1', 'a2']);
  assert.deepEqual(chunks[1].map((b) => b.text), ['b', 'b1']);
});

test('chunkBullets: empty input', () => {
  assert.deepEqual(chunkBullets([], 5), []);
  assert.deepEqual(chunkBullets(null, 5), []);
});

test('describePlan: numbers pages from 1 and labels kinds', () => {
  const rows = describePlan(planSlides(parseOutline(SAMPLE)));
  assert.equal(rows[0].no, 1);
  assert.equal(rows[0].kind, 'Cover');
  assert.equal(rows[rows.length - 1].kind, 'Closing');
});
