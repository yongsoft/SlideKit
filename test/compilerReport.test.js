import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCompilerStdout, summariseReport, describeCompile } from '../server/compilerReport.mjs';

// Real output captured from a 3-page compile. Kept verbatim so the parser is
// tested against the format ppt-master actually emits, not an idealised one.
const REAL = `Warning: dangerous nonconforming SVG export is enabled. Supported compatibility rewrites will run before strict conversion; visual fidelity must be reviewed.
PPT Master - SVG to native DrawingML PPTX Tool
==================================================
  Project path: /tmp/logtest
  SVG directory: svg_output
  Output file: /tmp/logtest/out.pptx

  Using SVG viewBox dimensions: 960 540 px
  Slide dimensions: 960 x 540 px
  SVG file count: 3
  Mode: Native DrawingML shapes (directly editable)
  Native table/chart objects: Chart/Table replacement disabled
  PPTX structure: flat
  Image optimization: Enabled (preferred cap 2560 px, unchanged bytes preserved, JPEG q85 when re-encoded)
  Transition effect: Fade
  Speaker notes: Enabled (no notes files found)

  Lowered positional <tspan> using preserve text flow
  Converted 4 elements, skipped 0, promoted 1 background
  [Slide 1/3] 01.svg (Native)
  Lowered positional <tspan> using preserve text flow
  Converted 11 elements, skipped 0, promoted 1 background
  [Slide 2/3] 02.svg (Native)
  Lowered positional <tspan> using preserve text flow
  Converted 2 elements, skipped 0, promoted 1 background
  [Slide 3/3] 03.svg (Native)
  Flat structure: project-owned Master + Blank Layout (10 stock layout(s), 2 stock content shape(s) removed, 6 system footer hook(s) retained)
  Flat theme: 1 theme part(s), stock text defaults retained (no theme contract)

[Done] Saved: /tmp/logtest/out.pptx
  Trace: /tmp/logtest/validation/out.trace.json
  Slides: 3; unselected Layout prototype carriers: 0
  [POSTFLIGHT] status=passed-with-warnings quality_gate=not-provided slides=3 warning_categories=2
  [POSTFLIGHT][WARNING] quality_gate=not-provided
  [POSTFLIGHT][WARNING] dangerous_nonconforming_svg_export=enabled
  [PPTX] /tmp/logtest/out.pptx
  [REPORT] /tmp/logtest/validation/out.report.json
`;

test('parse: canvas and slide size', () => {
  const d = parseCompilerStdout(REAL);
  assert.deepEqual(d.canvas, { width: 960, height: 540 });
  assert.deepEqual(d.slideSize, { width: 960, height: 540 });
});

test('parse: run-level decisions', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.svgCount, 3);
  assert.equal(d.mode, 'Native DrawingML shapes (directly editable)');
  assert.equal(d.chartTables, 'Chart/Table replacement disabled');
  assert.equal(d.structure, 'flat');
  assert.equal(d.transition, 'Fade');
  assert.match(d.notes, /Enabled/);
  assert.match(d.imageOptimization, /preferred cap 2560/);
});

test('parse: one entry per slide with element counts', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.slides.length, 3);
  assert.deepEqual(
    d.slides.map((s) => ({ i: s.index, n: s.name, c: s.converted, p: s.promotedBackground })),
    [
      { i: 1, n: '01.svg', c: 4, p: 1 },
      { i: 2, n: '02.svg', c: 11, p: 1 },
      { i: 3, n: '03.svg', c: 2, p: 1 },
    ],
  );
});

test('parse: totals are summed, not taken from the last slide', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.totals.converted, 17);
  assert.equal(d.totals.skipped, 0);
  assert.equal(d.totals.promotedBackground, 3);
});

test('parse: tspan lowering is recorded per slide', () => {
  const d = parseCompilerStdout(REAL);
  assert.ok(d.slides.every((s) => s.tspanLowered === true));
});

test('parse: master decision includes layout and stock-shape counts', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.master.layouts, 10);
  assert.equal(d.master.stockShapesRemoved, 2);
  assert.equal(d.master.footerHooksRetained, 6);
});

test('parse: postflight status and warnings', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.postflight.status, 'passed-with-warnings');
  assert.equal(d.postflight.qualityGate, 'not-provided');
  assert.equal(d.postflight.slides, 3);
  assert.equal(d.postflight.warningCategories, 2);
  assert.deepEqual(d.postflight.warnings, [
    'quality_gate=not-provided',
    'dangerous_nonconforming_svg_export=enabled',
  ]);
});

test('parse: output, trace and report paths', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.outputPath, '/tmp/logtest/out.pptx');
  assert.equal(d.tracePath, '/tmp/logtest/validation/out.trace.json');
  assert.equal(d.reportPath, '/tmp/logtest/validation/out.report.json');
  assert.equal(d.completed, true);
});

test('parse: top-level warning is captured', () => {
  const d = parseCompilerStdout(REAL);
  assert.equal(d.warnings.length, 1);
  assert.match(d.warnings[0], /dangerous nonconforming SVG export is enabled/);
});

test('parse: empty output does not throw and yields nulls', () => {
  const d = parseCompilerStdout('');
  assert.equal(d.svgCount, null);
  assert.equal(d.completed, false);
  assert.deepEqual(d.slides, []);
  assert.equal(d.totals.converted, 0);
});

test('parse: partial output before a failure still yields parsed slides', () => {
  const partial = `  SVG file count: 2
  Converted 5 elements, skipped 1, promoted 0 background
  [Slide 1/2] 01.svg (Native)
SvgNativeConversionError: 02.svg: invalid project text property(s)`;
  const d = parseCompilerStdout(partial);
  assert.equal(d.svgCount, 2);
  assert.equal(d.slides.length, 1);
  assert.equal(d.slides[0].converted, 5);
  assert.equal(d.totals.skipped, 1);
  assert.equal(d.completed, false);
});

test('parse: skipped elements are counted', () => {
  const d = parseCompilerStdout('  Converted 3 elements, skipped 2, promoted 0 background');
  assert.equal(d.totals.skipped, 2);
  assert.equal(d.slides[0].skipped, 2);
});

test('summariseReport: condenses a real report', () => {
  const report = {
    status: 'passed-with-warnings',
    output: { bytes: 15888 },
    source: { svg_slide_count: 3, fingerprint: { digest: 'a0b9b3e038ea4f3c' } },
    package: { slides: 3, masters: 1, layouts: 1, notes: 0 },
    checks: {
      zip_integrity: 'passed',
      slide_count: 'passed',
      transitions: 'enforced-at-build',
      compatibility_normalization: 'warning',
      quality_gate: 'not-provided',
    },
    resources: {
      fonts: { stacks: ['PingFang SC'], unsafe_exported_faces: [] },
      images: { data_uri: 0, local: 0, external: 0 },
      unresolved_template_tokens: [],
    },
    deck_motion: { transition: { effect: 'fade' }, animation: { effect: 'none' } },
    export_policy: { dangerous_normalization_count: 0 },
  };

  const s = summariseReport(report);
  assert.equal(s.status, 'passed-with-warnings');
  assert.equal(s.slides, 3);
  assert.equal(s.bytes, 15888);
  assert.deepEqual(s.fonts, ['PingFang SC']);
  assert.equal(s.transition, 'fade');
  assert.equal(s.dangerousNormalizationCount, 0);
  // only genuinely non-passing checks are surfaced
  assert.deepEqual(s.checksNotPassing, ['compatibility_normalization=warning', 'quality_gate=not-provided']);
});

test('summariseReport: null-safe', () => {
  assert.equal(summariseReport(null), null);
  assert.equal(summariseReport(undefined), null);
  const empty = summariseReport({});
  assert.equal(empty.status, null);
  assert.deepEqual(empty.checksNotPassing, []);
});

test('describeCompile: reads like a sentence', () => {
  const d = parseCompilerStdout(REAL);
  const text = describeCompile(d);
  assert.match(text, /3 pages/);
  assert.match(text, /17 shapes converted/);
  assert.match(text, /3 backgrounds promoted/);
  assert.match(text, /2 stock shapes removed/);
  assert.match(text, /postflight passed-with-warnings/);
});

test('describeCompile: handles null', () => {
  assert.equal(describeCompile(null), '');
});
