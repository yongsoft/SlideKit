import test from 'node:test';
import assert from 'node:assert/strict';

/**
 * applyTemplate talks to Office.js, which cannot run in Node. To test its
 * decision logic without a host, this stubs a minimal PowerPoint object graph
 * and records the operations the module queues.
 *
 * That is enough to catch the two things that actually break:
 *   - the background rect must be sent to the back, or it hides the slide
 *   - text colour must switch with the template, including on dark palettes
 */

const ops = [];

function makeShape(init = {}) {
  const shape = {
    id: init.id || `s${ops.length}`,
    name: init.name || '',
    type: init.type || 'geometricShape',
    left: 0,
    top: 0,
    width: 100,
    height: 50,
    _fill: null,
    fill: {
      setSolidColor: (c) => {
        shape._fill = c;
        ops.push({ op: 'fill', id: shape.id, color: c });
      },
    },
    lineFormat: {
      set visible(v) {
        ops.push({ op: 'line', id: shape.id, visible: v });
      },
    },
    textFrame: {
      hasText: Boolean(init.hasText),
      load() {},
      textRange: {
        font: {
          load() {},
          size: init.fontSize ?? 18,
          _color: null,
          _name: null,
          set color(c) {
            this._color = c;
            ops.push({ op: 'textColor', id: shape.id, color: c });
          },
          get color() {
            return this._color;
          },
          set name(n) {
            this._name = n;
            ops.push({ op: 'textFont', id: shape.id, name: n });
          },
          get name() {
            return this._name;
          },
        },
      },
    },
    load() {},
    delete() {
      ops.push({ op: 'delete', id: shape.id });
    },
    setZOrder(pos) {
      ops.push({ op: 'zOrder', id: shape.id, position: pos });
    },
  };
  return shape;
}

function makeSlide(shapes) {
  const slide = {
    shapes: {
      items: shapes,
      load() {},
      addGeometricShape: (type, opts) => {
        const s = makeShape({ id: `new${ops.length}`, type });
        Object.assign(s, opts);
        shapes.push(s);
        ops.push({ op: 'addShape', id: s.id, width: opts.width, height: opts.height });
        return s;
      },
    },
  };
  return slide;
}

/** Installs the stub globals that src/ modules expect. */
async function withStub(shapeSets, run) {
  ops.length = 0;

  const slides = shapeSets.map((shapes) => makeSlide(shapes.map((s) => makeShape(s))));

  const context = {
    presentation: {
      slides: { load() {}, items: slides },
      pageSetup: {
        load() {},
        slideWidth: 960,
        slideHeight: 540,
      },
    },
    sync: async () => {},
  };

  globalThis.window = {
    PowerPoint: {
      ShapeType: { geometricShape: 'geometricShape', textBox: 'textBox', placeholder: 'placeholder' },
      run: async (fn) => fn(context),
    },
  };
  globalThis.Office = {
    context: { requirements: { isSetSupported: () => true } },
  };

  try {
    return await run();
  } finally {
    delete globalThis.window;
    delete globalThis.Office;
  }
}

const load = () => import('../src/features/applyTemplate.js?t=' + Date.now());

test('applyTemplate: adds one background per slide and sends it to the back', async () => {
  const { applyTemplate } = await load();

  await withStub(
    [[{ name: 'Title', hasText: true, fontSize: 32 }], [{ name: 'Body', hasText: true, fontSize: 16 }]],
    async () => {
      const res = await applyTemplate('corporate-navy');
      assert.equal(res.stats.backgroundsAdded, 2);
      assert.equal(res.stats.backgroundFailed, 0);
    },
  );

  const zOrders = ops.filter((o) => o.op === 'zOrder');
  assert.equal(zOrders.length, 2, 'both backgrounds must be sent to the back');
  assert.ok(zOrders.every((o) => o.position === 'SendToBack'));
});

test('applyTemplate: background uses the template bg colour', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ name: 'Title', hasText: true, fontSize: 32 }]], async () => {
    await applyTemplate('corporate-navy');
  });

  // corporate-navy bg is #0F2A4A -> hex without '#'
  const fills = ops.filter((o) => o.op === 'fill');
  assert.ok(fills.some((f) => f.color === '0F2A4A'), `fills: ${JSON.stringify(fills)}`);
});

test('applyTemplate: re-applying reuses the existing background rect', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ name: '__slidekit_bg', hasText: false }, { name: 'Title', hasText: true }]], async () => {
    const res = await applyTemplate('forest');
    assert.equal(res.stats.backgroundsAdded, 0);
    assert.equal(res.stats.backgroundsReused, 1);
  });

  // a reused background must not be duplicated
  assert.equal(ops.filter((o) => o.op === 'addShape').length, 0);
});

test('applyTemplate: title vs body colours are chosen by font size', async () => {
  const { applyTemplate } = await load();

  await withStub(
    [[
      { id: 'title', name: 'T', hasText: true, fontSize: 32 },
      { id: 'body', name: 'B', hasText: true, fontSize: 14 },
    ]],
    async () => {
      await applyTemplate('minimal-white');
    },
  );

  const titleColor = ops.find((o) => o.op === 'textColor' && o.id === 'title').color;
  const bodyColor = ops.find((o) => o.op === 'textColor' && o.id === 'body').color;
  // minimal-white title #1A1D23, body #5A6270
  assert.equal(titleColor, '1A1D23');
  assert.equal(bodyColor, '5A6270');
  assert.notEqual(titleColor, bodyColor);
});

test('applyTemplate: dark template flips text to light', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ id: 't', name: 'T', hasText: true, fontSize: 30 }]], async () => {
    await applyTemplate('ink-gold');
  });

  const color = ops.find((o) => o.op === 'textColor').color;
  // ink-gold title is #FFFFFF; a naive implementation would leave it dark
  assert.equal(color, 'FFFFFF');
});

test('applyTemplate: sets the template font family', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ id: 't', name: 'T', hasText: true, fontSize: 30 }]], async () => {
    await applyTemplate('minimal-white');
  });

  const font = ops.find((o) => o.op === 'textFont');
  assert.ok(font && font.name.length > 0, 'font name should be applied');
});

test('applyTemplate: shapes without text are left alone', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ id: 'pic', name: 'Picture', type: 'image', hasText: false }]], async () => {
    const res = await applyTemplate('forest');
    assert.equal(res.stats.restyled, 0);
  });

  assert.equal(ops.filter((o) => o.op === 'textColor').length, 0);
});

test('applyTemplate: counts titles separately for the summary', async () => {
  const { applyTemplate } = await load();

  await withStub(
    [[
      { name: 'a', hasText: true, fontSize: 40 },
      { name: 'b', hasText: true, fontSize: 12 },
      { name: 'c', hasText: true, fontSize: 28 },
    ]],
    async () => {
      const res = await applyTemplate('forest');
      assert.equal(res.stats.restyled, 3);
      assert.equal(res.stats.titles, 2);
    },
  );
});

test('applyTemplate: summary mentions the template name', async () => {
  const { applyTemplate } = await load();

  await withStub([[{ name: 'T', hasText: true }]], async () => {
    const res = await applyTemplate('ocean');
    assert.match(res.message, /Ocean/);
  });
});

test('applyTemplate: throws when the deck has no slides', async () => {
  const { applyTemplate } = await load();
  await withStub([], async () => {
    await assert.rejects(() => applyTemplate('forest'), /no slides/i);
  });
});
