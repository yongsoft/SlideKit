import test from 'node:test';
import assert from 'node:assert/strict';
import { opsToSvg, wrapText, pagesToSvgList } from '../src/core/opsToSvg.js';
import { buildPageOps } from '../src/features/paint.js';
import { TEMPLATES } from '../src/templates.js';

const SIZE = { width: 960, height: 540 };
const tpl = TEMPLATES[0];

test('opsToSvg: produces a well-formed svg root with matching viewBox', () => {
  const svg = opsToSvg([{ kind: 'rect', left: 0, top: 0, width: 960, height: 540, color: '#FFFFFF' }], SIZE);
  assert.match(svg, /^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg"/);
  assert.match(svg, /viewBox="0 0 960 540"/);
  assert.match(svg, /<\/svg>$/);
  assert.equal((svg.match(/<svg/g) || []).length, 1);
});

test('opsToSvg: rect keeps geometry and colour', () => {
  const svg = opsToSvg([{ kind: 'rect', left: 10, top: 20, width: 30, height: 40, color: '#D24726' }], SIZE);
  assert.match(svg, /<rect x="10" y="20" width="30" height="40" fill="#D24726"\/>/);
});

test('opsToSvg: transparency becomes opacity', () => {
  const svg = opsToSvg([{ kind: 'rect', left: 0, top: 0, width: 10, height: 10, color: '#000000', transparency: 0.55 }], SIZE);
  assert.match(svg, /opacity="0\.450"/);
});

test('opsToSvg: text stays real text, not paths', () => {
  const svg = opsToSvg(
    [{ kind: 'text', text: '营收增长', left: 100, top: 100, width: 400, height: 60, size: 30, color: '#1A1D23', bold: true, font: 'PingFang SC', align: 'left' }],
    SIZE,
  );
  assert.match(svg, /<text /);
  assert.match(svg, />营收增长</);
  assert.match(svg, /font-size="30"/);
  assert.match(svg, /font-weight="700"/);
  assert.ok(!svg.includes('<path'), 'must not convert text to outlines');
});

test('opsToSvg: XML reserved characters are escaped', () => {
  const svg = opsToSvg(
    [{ kind: 'text', text: 'A & B <script> "quoted"', left: 0, top: 0, width: 400, height: 40, size: 18, color: '#000000', align: 'left' }],
    SIZE,
  );
  assert.ok(svg.includes('&amp;'), 'ampersand escaped');
  assert.ok(svg.includes('&lt;script&gt;'), 'angle brackets escaped');
  assert.ok(!svg.includes('<script>'), 'no raw tag injection');
  assert.ok(svg.includes('&quot;quoted&quot;'));
});

test('opsToSvg: alignment maps to text-anchor', () => {
  const mk = (align) =>
    opsToSvg([{ kind: 'text', text: 'x', left: 100, top: 0, width: 200, height: 40, size: 18, color: '#000', align }], SIZE);
  assert.match(mk('left'), /text-anchor="start"/);
  assert.match(mk('center'), /text-anchor="middle"/);
  assert.match(mk('right'), /text-anchor="end"/);
});

test('opsToSvg: centred text anchors at the box midpoint', () => {
  const svg = opsToSvg(
    [{ kind: 'text', text: 'x', left: 100, top: 0, width: 200, height: 40, size: 18, color: '#000', align: 'center' }],
    SIZE,
  );
  assert.match(svg, /<tspan x="200"/);
});

test('wrapText: keeps short text on one line', () => {
  assert.deepEqual(wrapText('hello', 500, 18), ['hello']);
});

test('wrapText: breaks CJK when the width is exceeded', () => {
  const lines = wrapText('这是一段比较长的中文内容需要折行', 100, 20);
  assert.ok(lines.length > 1, `expected multiple lines, got ${lines.length}`);
});

test('wrapText: preserves explicit newlines', () => {
  const lines = wrapText('a\nb\nc', 500, 18);
  assert.deepEqual(lines, ['a', 'b', 'c']);
});

test('wrapText: empty input yields a single empty line', () => {
  assert.deepEqual(wrapText('', 300, 18), ['']);
});

test('wrapText: does not lose characters while wrapping', () => {
  const src = '营收同比增长百分之三十，客户数从一百二十增至二百四十';
  const joined = wrapText(src, 120, 20).join('');
  assert.equal(joined, src);
});

test('opsToSvg: every template page converts without throwing', () => {
  const pages = [
    { kind: 'cover', title: '年度总结', subtitle: '副标题' },
    { kind: 'section', title: '业绩', index: 1 },
    { kind: 'bullets', title: '回顾', bullets: [{ text: '要点一', level: 1 }, { text: '细项', level: 2 }] },
    { kind: 'paragraphs', title: '说明', paragraphs: ['一段话'] },
    { kind: 'quote', title: '出处', text: '关键结论' },
    { kind: 'ending', title: '谢谢' },
  ];
  for (const t of TEMPLATES) {
    for (const p of pages) {
      const svg = opsToSvg(buildPageOps(p, t, SIZE), SIZE);
      assert.ok(svg.startsWith('<svg'), `${t.id}/${p.kind} must start with <svg`);
      assert.ok(svg.trimEnd().endsWith('</svg>'), `${t.id}/${p.kind} must end with </svg>`);
      // no unclosed tag markers
      assert.equal((svg.match(/<text/g) || []).length, (svg.match(/<\/text>/g) || []).length, `${t.id}/${p.kind} text tags balanced`);
    }
  }
});

test('pagesToSvgList: names pages in zero-padded order', () => {
  const pages = [{ kind: 'cover', title: 'A' }, { kind: 'ending', title: 'B' }];
  const list = pagesToSvgList(pages, tpl, SIZE, buildPageOps);
  assert.deepEqual(list.map((p) => p.name), ['01.svg', '02.svg']);
  assert.ok(list.every((p) => p.svg.startsWith('<svg')));
});

test('opsToSvg: lang is emitted for the compiler', () => {
  const svg = opsToSvg([{ kind: 'rect', left: 0, top: 0, width: 10, height: 10, color: '#fff' }], SIZE, { lang: 'en-US' });
  assert.match(svg, /lang="en-US"/);
});
