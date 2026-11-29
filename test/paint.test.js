import test from 'node:test';
import assert from 'node:assert/strict';

// paint.js imports core/ppt.js which touches `window` only when called, and
// features/paint.js imports PPT at module scope only as a function reference,
// so importing it in Node is safe.
const { buildPageOps, estimateLines } = await import('../src/features/paint.js');
const { TEMPLATES } = await import('../src/templates.js');

const SIZES = {
  '16:9': { width: 960, height: 540 },
  '4:3': { width: 720, height: 540 },
};

const PAGES = {
  cover: { kind: 'cover', title: '2026 年度工作总结', subtitle: '面向管理层的回顾' },
  coverLong: { kind: 'cover', title: '一个非常非常长的标题用来测试换行是否会把文字挤出页面边缘的情况', subtitle: '副标题' },
  section: { kind: 'section', title: '业绩回顾', index: 3 },
  bullets: {
    kind: 'bullets',
    title: '业绩回顾',
    bullets: [
      { text: '营收同比增长 30%，达 1.2 亿', level: 1 },
      { text: '客户数从 120 增至 240', level: 1 },
      { text: '其中订阅客户占 60%', level: 2 },
      { text: 'NPS 由 52 提升至 68', level: 1 },
    ],
  },
  bulletsFull: {
    kind: 'bullets',
    title: '六条要点',
    bullets: Array.from({ length: 6 }, (_, i) => ({
      text: `第 ${i + 1} 条要点，内容长度中等偏上以便测试纵向排布`,
      level: 1,
    })),
  },
  bulletsLongText: {
    kind: 'bullets',
    title: '长文本',
    bullets: [
      { text: '这一条要点非常长，长到必须折成好几行才能放得下，用来验证自动换行与行高估算不会把后续要点推出页面底部之外', level: 1 },
      { text: '第二条', level: 1 },
    ],
  },
  paragraphs: { kind: 'paragraphs', title: '说明', paragraphs: ['第一段文字。', '第二段文字。'] },
  quote: { kind: 'quote', title: '彼得·德鲁克', text: '效率是把事情做对，效能是做对的事情。' },
  ending: { kind: 'ending', title: '谢谢' },
};

const tpl = TEMPLATES[0];

for (const [sizeName, size] of Object.entries(SIZES)) {
  for (const [pageName, page] of Object.entries(PAGES)) {
    test(`buildPageOps[${sizeName}/${pageName}]: ops stay inside the slide`, () => {
      const ops = buildPageOps(page, tpl, size);
      assert.ok(ops.length > 0, 'must produce ops');

      const TOL = 2; // rounding tolerance
      for (const op of ops) {
        assert.ok(op.width > 0, `${op.kind} width must be positive: ${op.width}`);
        assert.ok(op.height > 0, `${op.kind} height must be positive: ${op.height}`);
        assert.ok(op.left >= -TOL, `${op.kind} left out of bounds: ${op.left}`);
        assert.ok(op.top >= -TOL, `${op.kind} top out of bounds: ${op.top}`);
        assert.ok(op.left + op.width <= size.width + TOL, `${op.kind} overflows right: ${op.left + op.width} > ${size.width}`);
        assert.ok(op.top + op.height <= size.height + TOL, `${op.kind} overflows bottom: ${op.top + op.height} > ${size.height}`);
      }
    });

    test(`buildPageOps[${sizeName}/${pageName}]: first op is the full-bleed background`, () => {
      const [bg] = buildPageOps(page, tpl, size);
      assert.equal(bg.kind, 'rect');
      assert.equal(bg.left, 0);
      assert.equal(bg.top, 0);
      assert.equal(bg.width, size.width);
      assert.equal(bg.height, size.height);
      assert.equal(bg.color, tpl.palette.bg);
    });

    test(`buildPageOps[${sizeName}/${pageName}]: font sizes are sane`, () => {
      const textOps = buildPageOps(page, tpl, size).filter((o) => o.kind === 'text');
      for (const t of textOps) {
        assert.ok(t.size >= 8 && t.size <= 120, `font size out of range: ${t.size}`);
        assert.ok(t.text.length > 0 || page.kind === 'bullets', 'text op should carry content');
      }
    });
  }
}

test('cover: subtitle sits below the title', () => {
  const ops = buildPageOps(PAGES.cover, tpl, SIZES['16:9']);
  const texts = ops.filter((o) => o.kind === 'text');
  assert.equal(texts.length, 2);
  assert.ok(texts[1].top >= texts[0].top + texts[0].height - 1, 'subtitle must not overlap the title');
});

test('bullets: consecutive bullets do not overlap vertically', () => {
  const ops = buildPageOps(PAGES.bullets, tpl, SIZES['16:9']);
  const bullets = ops.filter((o) => o.kind === 'text').slice(1); // skip title
  for (let i = 1; i < bullets.length; i++) {
    assert.ok(
      bullets[i].top >= bullets[i - 1].top + bullets[i - 1].height - 1,
      `bullet ${i} overlaps the previous one`,
    );
  }
});

test('bullets: nested bullet is indented relative to its parent', () => {
  const ops = buildPageOps(PAGES.bullets, tpl, SIZES['16:9']);
  const bullets = ops.filter((o) => o.kind === 'text').slice(1);
  assert.ok(bullets[2].left > bullets[0].left, 'level 2 bullet must be indented');
  assert.ok(bullets[2].size < bullets[0].size, 'level 2 bullet must be smaller');
});

test('bullets: "(cont.)" suffix appears on continuation pages', () => {
  const ops = buildPageOps({ ...PAGES.bullets, continued: true }, tpl, SIZES['16:9']);
  const title = ops.find((o) => o.kind === 'text');
  assert.match(title.text, /\(cont\.\)$/);
});

test('bullets: six long bullets still fit above the bottom margin', () => {
  const size = SIZES['16:9'];
  const ops = buildPageOps(PAGES.bulletsFull, tpl, size);
  const bullets = ops.filter((o) => o.kind === 'text').slice(1);
  const last = bullets[bullets.length - 1];
  assert.ok(last.top + last.height <= size.height, `last bullet ends at ${last.top + last.height}, slide is ${size.height}`);
});

test('section: number and title sit in different halves', () => {
  const ops = buildPageOps(PAGES.section, tpl, SIZES['16:9']);
  const texts = ops.filter((o) => o.kind === 'text');
  assert.equal(texts[0].text, '03', 'section index is zero padded');
  assert.ok(texts[1].left > texts[0].left + texts[0].width * 0.5);
});

test('ending: the closing line is centred', () => {
  const ops = buildPageOps(PAGES.ending, tpl, SIZES['16:9']);
  const t = ops.find((o) => o.kind === 'text');
  assert.equal(t.align, 'center');
  assert.equal(t.left, 0);
});

test('every template produces the same op count for a page (no palette-dependent branching)', () => {
  const counts = TEMPLATES.map((t) => buildPageOps(PAGES.bullets, t, SIZES['16:9']).length);
  assert.equal(new Set(counts).size, 1, `op counts differ across templates: ${counts}`);
});

test('estimateLines: short latin text is one line', () => {
  assert.equal(estimateLines('Hello', 400, 18), 1);
});

test('estimateLines: CJK text scales with width', () => {
  const s = '这是一段需要换行的中文内容用于测试行数估算是否合理';
  const wide = estimateLines(s, 900, 18);
  const narrow = estimateLines(s, 300, 18);
  assert.ok(narrow > wide, `narrow(${narrow}) should exceed wide(${wide})`);
});

test('estimateLines: empty text still occupies one line', () => {
  assert.equal(estimateLines('', 300, 18), 1);
});

test('buildPageOps: unknown page kind throws', () => {
  assert.throws(() => buildPageOps({ kind: 'nope' }, tpl, SIZES['16:9']), /Unknown page type/);
});
