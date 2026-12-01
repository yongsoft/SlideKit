/**
 * Display list -> pptxgenjs. The fourth renderer.
 *
 * The other three consume `buildPageOps` output as follows:
 *   renderOpsToSlide   Office.js shapes, straight into the open deck
 *   drawOpsToCanvas    the task-pane preview and every thumbnail
 *   opsToSvg           ppt-master's compiler input
 *
 * This one writes a .pptx directly, in-process, with no Python and no
 * intermediate file format. Because it reads the same ops, the canvas preview
 * cannot disagree with the exported slide — the guarantee the SVG route also
 * had, without the 548 MB dependency.
 *
 * Units: the display list is in points (the Office.js API unit); pptxgenjs
 * takes inches. 1 in = 72 pt, and every conversion is centralised in `inch()`.
 *
 * Colours arrive as hex. Where the palette has a theme slot the hex resolves to
 * a `schemeClr` reference, which is what makes the deck restyle when the theme
 * changes — see theme.mjs.
 */

import { bareHex, schemeOrHex } from './theme.mjs';

const PT_PER_IN = 72;

/** Points -> inches, rounded to 4dp (pptxgenjs writes EMU; finer is noise). */
export function inch(pt) {
  return Math.round((Number(pt) / PT_PER_IN) * 10000) / 10000;
}

const ALIGN = { left: 'left', center: 'center', right: 'right' };

/**
 * Builds the pptxgenjs fill/line pair for an area op.
 *
 * `transparency` is 0-100 on fills in pptxgenjs while the display list uses
 * 0-1 opacity, and a mismatch here silently produces opaque decorations over
 * the whole slide — so it is converted in exactly one place.
 */
function areaOptions(op, paint) {
  const fill = { color: paint(op.color) };
  if (op.transparency) fill.transparency = Math.round(op.transparency * 100);

  const out = { fill };

  if (op.stroke && op.stroke.width > 0) {
    out.line = { color: paint(op.stroke.color), width: op.stroke.width };
    if (op.stroke.transparency) out.line.transparency = Math.round(op.stroke.transparency * 100);
  } else {
    // No outline: pptxgenjs defaults to a hairline, which would show as a grey
    // seam on full-bleed rectangles and between shoulder-to-shoulder cards.
    out.line = { width: 0, color: paint(op.color) };
  }

  if (op.shadow) {
    out.shadow = {
      type: 'outer',
      color: '000000',
      blur: op.shadow.blur,
      offset: Math.max(0, op.shadow.offset),
      angle: op.shadow.angle ?? 90,
      opacity: op.shadow.opacity ?? 0.12,
    };
  }

  return out;
}

/**
 * Maps one op onto a slide.
 *
 * @param {object} op display-list entry from buildPageOps
 * @param {object} slide pptxgenjs slide
 * @param {{pres:object, colorMap?:object}} ctx
 */
/** @param {object} op @param {object} slide @param {{pres:object, colorMap?:object}} ctx */
export function addOpToSlide(op, slide, ctx) {
  // Colours resolve through the theme when the palette has a matching slot, so
  // the finished deck restyles with Design > Themes instead of being pinned to
  // the hex it was drawn with.
  const paint = (c) => schemeOrHex(c, ctx.colorMap);
  const box = { x: inch(op.left), y: inch(op.top), w: inch(op.width), h: inch(op.height) };

  if (op.kind === 'rect') {
    const rounded = op.radius > 0;
    const shape = rounded ? ctx.pres.ShapeType.roundRect : ctx.pres.ShapeType.rect;

    const options = { ...box, ...areaOptions(op, paint) };
    if (rounded) {
      // rectRadius is a fraction of the shorter side, not a point value.
      const shorter = Math.max(1, Math.min(op.width, op.height));
      options.rectRadius = Math.min(0.5, op.radius / shorter);
    }

    slide.addShape(shape, options);
    return;
  }

  if (op.kind === 'ellipse') {
    slide.addShape(ctx.pres.ShapeType.ellipse, { ...box, ...areaOptions(op, paint) });
    return;
  }

  if (op.kind === 'chart') {
    addChart(op, slide, ctx, paint);
    return;
  }

  if (op.kind === 'table') {
    addTable(op, slide, ctx, paint);
    return;
  }

  if (op.kind !== 'text') {
    // Unknown kinds are skipped rather than thrown: a new op type should
    // degrade to "not exported" instead of failing the whole deck.
    return;
  }

  const options = {
    ...box,
    fontSize: op.size,
    color: paint(op.color),
    bold: Boolean(op.bold),
    italic: Boolean(op.italic),
    align: ALIGN[op.align] || 'left',
    // Text boxes carry ~0.05in of internal padding per side by default, which
    // would push left-aligned text off the margin the layout calculated.
    margin: 0,
    valign: 'top',
    wordWrap: true,
    // Do not let PowerPoint shrink the text to fit: the box height already
    // came from estimateLines(), so shrinking would silently change the
    // type scale away from the theme.
    fit: 'none',
    // Without this the shape lacks txBox="1" and screen readers announce the
    // text as a graphic rather than a text box.
    isTextBox: true,
  };

  if (op.font) options.fontFace = op.font;
  // pptxgenjs calls it charSpacing and ignores `letterSpacing` silently.
  if (op.tracking) options.charSpacing = op.tracking;
  if (op.lineHeight && Math.abs(op.lineHeight - 1.28) > 0.01) {
    options.lineSpacingMultiple = op.lineHeight;
  }

  slide.addText(String(op.text ?? ''), options);
}

/**
 * Native chart.
 *
 * pptxgenjs has one chart type for both orientations: `bar` plus `barDir`.
 * The display list's `column` is vertical, `bar` is horizontal.
 */
function addChart(op, slide, ctx, paint) {
  // Charts and tables take literal hex only: pptxgenjs writes those colours as
  // <a:srgbClr val="...">, so a theme slot name would corrupt the package. This
  // is the one place where the theme indirection cannot be used, and the
  // themeWriter guard exists to catch it if that ever changes.
  const literal = (c) => bareHex(c);

  const data = (op.data?.series || []).map((s) => ({
    name: s.name || 'Series',
    labels: op.data.labels,
    values: s.values,
  }));
  if (!data.length) return;

  const palette = (op.colors || []).map(literal);
  const ink = op.textColor ? literal(op.textColor) : '444444';

  const options = {
    x: inch(op.left),
    y: inch(op.top),
    w: inch(op.width),
    h: inch(op.height),
    barDir: op.type === 'bar' ? 'bar' : 'col',
    barGrouping: 'clustered',
    barGapWidthPct: 60,
    showValue: Boolean(op.showValues),
    dataLabelPosition: 'outEnd',
    dataLabelColor: ink,
    dataLabelFontSize: 10,
    catAxisLabelColor: ink,
    valAxisLabelColor: ink,
    catAxisLineShow: false,
    valAxisLineShow: false,
    valGridLine: { color: 'E6EAF0', size: 0.5 },
    catGridLine: { style: 'none' },
    showLegend: data.length > 1,
    legendPos: 'b',
    legendColor: ink,
    showTitle: Boolean(op.title),
    title: op.title || undefined,
    titleColor: ink,
    titleFontSize: 12,
    // A single series takes one colour; several take the derived family.
    chartColors: palette.length ? palette : undefined,
    border: { pt: 0, color: 'FFFFFF' },
  };

  if (op.font) {
    options.catAxisLabelFontFace = op.font;
    options.valAxisLabelFontFace = op.font;
    options.dataLabelFontFace = op.font;
  }

  slide.addChart(ctx.pres.ChartType.bar, data, options);
}

/** Native table. */
function addTable(op, slide, ctx, paint) {
  const rowsTotal = op.rows.length + 1;
  if (!rowsTotal || !op.columns.length) return;

  // Cell fills are literal hex for the same reason as chart colours.
  const literal = (c) => bareHex(c);
  const headerFill = literal(op.headerColor || '#2F6FED');
  const bodyFill = literal(op.bodyColor || '#FFFFFF');
  const stripe = op.stripeColor ? literal(op.stripeColor) : null;
  const ink = literal(op.textColor || '#1A1D23');
  const headerInk = literal(op.headerTextColor || '#FFFFFF');

  const cell = (value, isHeader, rowIndex) => {
    const options = {
      bold: isHeader,
      color: isHeader ? headerInk : ink,
      fill: { color: isHeader ? headerFill : stripe && rowIndex % 2 === 1 ? stripe : bodyFill },
      fontSize: op.fontSize,
      margin: Math.max(2, Math.round(op.fontSize * 0.32)),
      valign: 'middle',
    };
    if (op.font) options.fontFace = op.font;
    return { text: String(value ?? ''), options };
  };

  const data = [
    op.columns.map((c) => cell(c, true, 0)),
    ...op.rows.map((r, ri) => r.map((c) => cell(c, false, ri + 1))),
  ];

  slide.addTable(data, {
    x: inch(op.left),
    y: inch(op.top),
    w: inch(op.width),
    rowH: inch(op.height / rowsTotal),
    border: { type: 'solid', pt: 0.75, color: 'DDE3EA' },
    autoPage: false,
    valign: 'middle',
  });

  void ctx;
  void paint;
}

/**
 * Renders one page's display list onto a new slide.
 *
 * @param {object} pres pptxgenjs presentation
 * @param {Array<object>} ops display list
 * @param {{masterName?:string, sectionTitle?:string, theme?:object, colorMap?:object}} [opts]
 * @returns {object} the created slide
 */
export function renderOpsToPptx(pres, ops, opts = {}) {
  const slide = pres.addSlide({
    masterName: opts.masterName,
    sectionTitle: opts.sectionTitle,
  });

  const ctx = { pres, theme: opts.theme, colorMap: opts.colorMap };
  for (const op of ops) addOpToSlide(op, slide, ctx);
  return slide;
}

export { bareHex };
