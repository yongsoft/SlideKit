/**
 * The display-list vocabulary.
 *
 * Every page is an array of these plain objects, in points, with no reference to
 * Office, the DOM or a canvas. Four renderers consume them:
 *
 *   renderOpsToSlide   Office.js shapes into the open deck
 *   drawOpsToCanvas    the task-pane preview and every thumbnail
 *   renderOpsToPptx    a .pptx written in-process (pptxgenjs)
 *   opsToSvg           SVG, for the optional ppt-master engine
 *
 * Keeping every visual decision here — radius, shadow, tint — is what lets the
 * preview promise what the export delivers. If a renderer cannot express
 * something, it must degrade visibly rather than silently differ.
 *
 * Ops are *ordered*: later ops paint over earlier ones, and the first rectangle
 * on a page is the background that every contrast check reads from.
 */

/**
 * Ops carry an optional `role`, which the quality checker reads:
 *
 *   'content'     (default) something the reader must be able to read
 *   'chrome'      page number, deck mark — deliberately quiet
 *   'decoration'  bleeds off the slide on purpose, not a layout mistake
 *
 * Without this, a checker cannot tell an intentional bleed from a bug, and
 * ends up either crying wolf on every cover or being switched off.
 */
export const ROLE = { content: 'content', chrome: 'chrome', decoration: 'decoration' };

/** Rounds to 2dp: sub-point precision is noise and bloats the SVG path. */
const n = (v) => Math.round(Number(v) || 0);

/**
 * Shadow presets, in points.
 *
 * `card` is the workhorse: enough offset to lift a panel off the background
 * without reading as a 2010-era drop shadow. `lift` is for the one element a
 * page wants the eye to land on.
 */
export const SHADOWS = {
  card: { blur: 14, offset: 3, angle: 90, opacity: 0.1 },
  lift: { blur: 26, offset: 7, angle: 90, opacity: 0.16 },
  glow: { blur: 30, offset: 0, angle: 0, opacity: 0.2 },
};

const shadowFor = (shadow) => {
  if (!shadow) return null;
  if (typeof shadow === 'object') return shadow;
  return SHADOWS[shadow] || null;
};

/**
 * A filled area.
 *
 * @param {object} o
 * @param {number} o.left
 * @param {number} o.top
 * @param {number} o.width
 * @param {number} o.height
 * @param {string} o.color fill, `#RRGGBB`
 * @param {number} [o.radius] corner radius in points; 0 is a sharp corner
 * @param {number} [o.transparency] 0..1, for decorative washes
 * @param {string|object} [o.shadow] a SHADOWS key or an explicit preset
 * @param {{color:string,width:number,transparency?:number}} [o.stroke] outline
 */
export const rect = (o) => ({
  kind: 'rect',
  left: n(o.left),
  top: n(o.top),
  width: Math.max(0, n(o.width)),
  height: Math.max(0, n(o.height)),
  color: o.color,
  radius: Math.max(0, n(o.radius || 0)),
  transparency: o.transparency || 0,
  shadow: shadowFor(o.shadow),
  role: o.role || 'content',
  stroke: o.stroke
    ? { color: o.stroke.color, width: Math.max(0, Number(o.stroke.width) || 0), transparency: o.stroke.transparency || 0 }
    : null,
});

/**
 * An ellipse — measured as a bounding box, like every other op, so layout code
 * never has to think in radii.
 */
export const ellipse = (o) => ({
  kind: 'ellipse',
  left: n(o.left),
  top: n(o.top),
  width: Math.max(0, n(o.width)),
  height: Math.max(0, n(o.height)),
  color: o.color,
  transparency: o.transparency || 0,
  shadow: shadowFor(o.shadow),
  role: o.role || 'content',
  stroke: o.stroke
    ? { color: o.stroke.color, width: Math.max(0, Number(o.stroke.width) || 0), transparency: o.stroke.transparency || 0 }
    : null,
});

/**
 * A straight rule. Drawn as a filled rectangle rather than a line so every
 * renderer treats its thickness identically — a 1pt "line" in PowerPoint is a
 * stroke centred on a path, which reads differently from canvas.
 *
 * @param {{x1:number,y1:number,x2:number,y2:number,color:string,width?:number,transparency?:number}} o
 */
export const line = (o) => {
  const horizontal = Math.abs(o.x2 - o.x1) >= Math.abs(o.y2 - o.y1);
  const thickness = Math.max(1, n(o.width || 1));
  // The thickness is centred on the path, so a rule at y=40 with width 2 occupies
  // 39..41. Anchoring the top edge on the path instead would make a hairline sit
  // a pixel low and a thick rule look offset from the text it separates.
  const half = thickness / 2;
  return {
    kind: 'rect',
    left: n(horizontal ? Math.min(o.x1, o.x2) : Math.min(o.x1, o.x2) - half),
    top: n(horizontal ? Math.min(o.y1, o.y2) - half : Math.min(o.y1, o.y2)),
    width: Math.max(1, n(horizontal ? Math.abs(o.x2 - o.x1) : thickness)),
    height: Math.max(1, n(horizontal ? thickness : Math.abs(o.y2 - o.y1))),
    color: o.color,
    radius: 0,
    transparency: o.transparency || 0,
    shadow: null,
    role: o.role || 'decoration',
    stroke: null,
  };
};

/**
 * A run of text.
 *
 * @param {object} o
 * @param {string} o.text
 * @param {number} o.left @param {number} o.top
 * @param {number} o.width @param {number} o.height
 * @param {number} o.size font size in points
 * @param {string} o.color
 * @param {boolean} [o.bold]
 * @param {boolean} [o.italic]
 * @param {'left'|'center'|'right'} [o.align]
 * @param {string} [o.font] font family
 * @param {number} [o.tracking] letter spacing in points, for eyebrow labels
 * @param {number} [o.lineHeight] multiple of the font size; defaults to 1.28
 */
export const text = (o) => ({
  kind: 'text',
  text: String(o.text ?? ''),
  left: n(o.left),
  top: n(o.top),
  width: Math.max(0, n(o.width)),
  height: Math.max(0, n(o.height)),
  size: Math.max(1, n(o.size)),
  bold: Boolean(o.bold),
  italic: Boolean(o.italic),
  color: o.color,
  align: o.align || 'left',
  font: o.font,
  tracking: Number(o.tracking) || 0,
  lineHeight: Number(o.lineHeight) || 1.28,
  role: o.role || 'content',
});

/**
 * A chart. Native in PowerPoint; approximated by the other renderers so the
 * preview still shows the shape of the data.
 *
 * @param {object} o
 * @param {'column'|'bar'|'line'|'pie'|'doughnut'} o.type
 * @param {{labels:string[], series:{name:string, values:number[]}[]}} o.data
 * @param {string[]} [o.colors] one per series (or per slice for pie)
 * @param {boolean} [o.showValues]
 */
export const chart = (o) => ({
  kind: 'chart',
  type: o.type || 'column',
  left: n(o.left),
  top: n(o.top),
  width: Math.max(0, n(o.width)),
  height: Math.max(0, n(o.height)),
  title: o.title || '',
  data: {
    labels: (o.data?.labels || []).map(String),
    series: (o.data?.series || []).map((s) => ({
      name: String(s.name ?? ''),
      values: (s.values || []).map((v) => Number(v) || 0),
    })),
  },
  colors: o.colors || [],
  showValues: Boolean(o.showValues),
  font: o.font,
  textColor: o.textColor,
  role: o.role || 'content',
});

/**
 * A table. Native in PowerPoint.
 *
 * @param {object} o
 * @param {string[]} o.columns header cells
 * @param {string[][]} o.rows body cells
 */
export const table = (o) => ({
  kind: 'table',
  left: n(o.left),
  top: n(o.top),
  width: Math.max(0, n(o.width)),
  height: n(o.height),
  columns: (o.columns || []).map(String),
  rows: (o.rows || []).map((r) => r.map(String)),
  headerColor: o.headerColor,
  headerTextColor: o.headerTextColor,
  bodyColor: o.bodyColor,
  textColor: o.textColor,
  stripeColor: o.stripeColor,
  fontSize: Number(o.fontSize) || 13,
  font: o.font,
  zebra: o.zebra !== false,
});

/** Kinds that carry text, so the quality checker knows what to measure. */
export const TEXT_KINDS = new Set(['text']);

/** Kinds that paint an area, so the checker knows what can occlude. */
export const AREA_KINDS = new Set(['rect', 'ellipse', 'chart', 'table']);
