/**
 * Page layout as a *display list*, plus the renderers that consume it.
 *
 * Splitting layout from rendering buys three things:
 *   1. The task-pane preview draws the same ops as PowerPoint, so what you see
 *      is what you get — no drifting second implementation.
 *   2. Layout can be unit tested in Node (bounds, sizes, ordering) even though
 *      Office.js cannot run there.
 *   3. Swap the renderer to change output without touching layout maths.
 *
 * Two rules the layout depends on:
 *   - Background first. `slide.background.fill` needs PowerPointApi 1.10, so a
 *     full-bleed rect is used instead; z-order follows creation order.
 *   - Blank layout only. Otherwise inherited placeholders show through.
 */

import { PPT } from '../core/ppt.js';
import { metricsFor } from '../templates.js';

const hex = (c) => String(c || '#000000').replace('#', '');

/** Rough line count for mixed CJK/latin text in a given box width. */
export function estimateLines(str, widthPt, fontPt) {
  const text = String(str ?? '');
  if (!text) return 1;
  let units = 0;
  for (const ch of text) {
    units += /[\u3000-\u9fff\uff00-\uffef]/.test(ch) ? 1 : 0.52;
  }
  const perLine = Math.max(1, Math.floor(widthPt / fontPt));
  return Math.max(1, Math.ceil(units / perLine));
}

/* ---------- display list builders ---------- */

const rectOp = (left, top, width, height, color, transparency) => ({
  kind: 'rect',
  left: Math.round(left),
  top: Math.round(top),
  width: Math.max(0, Math.round(width)),
  height: Math.max(0, Math.round(height)),
  color,
  transparency,
});

const textOp = (o) => ({
  kind: 'text',
  text: String(o.text ?? ''),
  left: Math.round(o.left),
  top: Math.round(o.top),
  width: Math.max(0, Math.round(o.width)),
  height: Math.max(0, Math.round(o.height)),
  size: Math.round(o.size),
  bold: Boolean(o.bold),
  color: o.color,
  align: o.align || 'left',
  font: o.font,
});

/**
 * Cover with a vertical accent bar on the left and a left-aligned title.
 */
function coverBar(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];

  const barW = Math.max(4, Math.round(m.width * 0.011));
  const barTop = m.height * 0.3;
  ops.push(rectOp(m.margin, barTop, barW, m.height * 0.34, tpl.palette.accent));

  const textLeft = m.margin + barW + m.width * 0.035;
  const textWidth = m.width - textLeft - m.margin;
  const titleLines = estimateLines(page.title, textWidth, m.coverTitleSize);
  const titleHeight = titleLines * m.coverTitleSize * 1.45;

  ops.push(
    textOp({
      text: page.title,
      left: textLeft,
      top: barTop - m.coverTitleSize * 0.25,
      width: textWidth,
      height: titleHeight,
      size: m.coverTitleSize,
      bold: true,
      color: tpl.palette.title,
      font: tpl.fontTitle,
    }),
  );

  if (page.subtitle) {
    ops.push(
      textOp({
        text: page.subtitle,
        left: textLeft,
        top: barTop - m.coverTitleSize * 0.25 + titleHeight + m.height * 0.03,
        width: textWidth,
        height: m.subtitleSize * 1.8,
        size: m.subtitleSize,
        color: tpl.palette.body,
        font: tpl.fontBody,
      }),
    );
  }

  const dot = Math.round(m.height * 0.052);
  ops.push(
    rectOp(m.width - m.margin - dot, m.height - m.margin - dot, dot, dot, tpl.palette.accent, 0.55),
  );
  return ops;
}

/**
 * Centred cover: title and subtitle centred, with a short accent rule beneath.
 */
function coverCenter(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];

  const textWidth = m.width - m.margin * 2;
  const titleLines = estimateLines(page.title, textWidth, m.coverTitleSize);
  const titleHeight = titleLines * m.coverTitleSize * 1.45;
  const blockHeight = titleHeight + (page.subtitle ? m.subtitleSize * 2.4 : 0) + m.height * 0.07;
  const top = Math.max(m.height * 0.22, (m.height - blockHeight) / 2);

  ops.push(
    textOp({
      text: page.title,
      left: m.margin,
      top,
      width: textWidth,
      height: titleHeight,
      size: m.coverTitleSize,
      bold: true,
      color: tpl.palette.title,
      align: 'center',
      font: tpl.fontTitle,
    }),
  );

  if (page.subtitle) {
    ops.push(
      textOp({
        text: page.subtitle,
        left: m.margin,
        top: top + titleHeight + m.height * 0.03,
        width: textWidth,
        height: m.subtitleSize * 1.8,
        size: m.subtitleSize,
        color: tpl.palette.body,
        align: 'center',
        font: tpl.fontBody,
      }),
    );
  }

  const ruleW = Math.round(m.width * 0.09);
  ops.push(
    rectOp(
      (m.width - ruleW) / 2,
      top + blockHeight - m.height * 0.02,
      ruleW,
      Math.max(2, Math.round(m.height * 0.006)),
      tpl.palette.accent,
    ),
  );
  return ops;
}

/**
 * Banded cover: a solid accent band across the top, title sitting beneath it.
 */
function coverBand(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];

  const bandH = Math.round(m.height * 0.24);
  ops.push(rectOp(0, 0, m.width, bandH, tpl.palette.accent));

  // A small wordmark inside the band keeps it from reading as empty colour.
  const markSize = Math.round(m.height * 0.028);
  ops.push(
    textOp({
      text: 'SLIDEKIT',
      left: m.margin,
      top: bandH / 2 - markSize * 0.7,
      width: m.width * 0.4,
      height: markSize * 1.6,
      size: markSize,
      bold: true,
      color: tpl.palette.onAccent,
      font: tpl.fontLatin,
    }),
  );

  const textWidth = m.width - m.margin * 2;
  const titleTop = bandH + m.height * 0.09;
  const titleLines = estimateLines(page.title, textWidth, m.coverTitleSize);
  const titleHeight = titleLines * m.coverTitleSize * 1.45;

  ops.push(
    textOp({
      text: page.title,
      left: m.margin,
      top: titleTop,
      width: textWidth,
      height: titleHeight,
      size: m.coverTitleSize,
      bold: true,
      color: tpl.palette.title,
      font: tpl.fontTitle,
    }),
  );

  if (page.subtitle) {
    ops.push(
      textOp({
        text: page.subtitle,
        left: m.margin,
        top: titleTop + titleHeight + m.height * 0.035,
        width: textWidth,
        height: m.subtitleSize * 1.8,
        size: m.subtitleSize,
        color: tpl.palette.body,
        font: tpl.fontBody,
      }),
    );
  }
  return ops;
}

const COVER_STYLES = { bar: coverBar, center: coverCenter, band: coverBand };

function buildCover(tpl, m, page) {
  const build = COVER_STYLES[tpl.coverStyle] || coverBar;
  return build(tpl, m, page);
}

function buildSection(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];
  ops.push(rectOp(0, 0, m.width * 0.42, m.height, tpl.palette.surface));

  const numSize = Math.round(m.height * 0.16);
  ops.push(
    textOp({
      text: String(page.index ?? '').padStart(2, '0'),
      left: m.margin,
      top: m.height * 0.26,
      width: m.width * 0.3,
      height: numSize * 1.3,
      size: numSize,
      bold: true,
      color: tpl.palette.accent,
      font: tpl.fontLatin,
    }),
  );

  const textLeft = m.width * 0.42 + m.width * 0.055;
  const textWidth = m.width - textLeft - m.margin;
  const size = Math.round(m.pageTitleSize * 1.15);
  const lines = estimateLines(page.title, textWidth, size);
  const titleHeight = lines * m.pageTitleSize * 1.5;

  ops.push(
    textOp({
      text: page.title,
      left: textLeft,
      top: m.height * 0.4,
      width: textWidth,
      height: titleHeight,
      size,
      bold: true,
      color: tpl.palette.title,
      font: tpl.fontTitle,
    }),
  );

  ops.push(
    rectOp(
      textLeft,
      m.height * 0.4 + titleHeight + m.height * 0.035,
      Math.round(m.width * 0.1),
      Math.max(2, Math.round(m.height * 0.005)),
      tpl.palette.accent,
    ),
  );
  return ops;
}

/** Shared header for content pages: accent marker + title + hairline rule. */
function buildContentHeader(tpl, m, ops, title, continued) {
  const marker = Math.round(m.height * 0.026);
  ops.push(rectOp(m.margin, m.titleTop + marker * 0.35, marker, marker, tpl.palette.accent));

  ops.push(
    textOp({
      text: continued && title ? `${title} (cont.)` : title || '',
      left: m.margin + marker + m.width * 0.018,
      top: m.titleTop,
      width: m.contentWidth - marker - m.width * 0.018,
      height: m.pageTitleSize * 1.5,
      size: m.pageTitleSize,
      bold: true,
      color: tpl.palette.title,
      font: tpl.fontTitle,
    }),
  );

  const ruleTop = m.titleTop + m.pageTitleSize * 1.55;
  ops.push(rectOp(m.margin, ruleTop, m.contentWidth, 1, tpl.palette.surface));
  return ruleTop;
}

function buildBullets(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];
  const ruleTop = buildContentHeader(tpl, m, ops, page.title, page.continued);

  const bullets = page.bullets || [];
  const bodySize = m.bulletSize;
  const bulletLeftBase = m.margin + m.width * 0.012;
  const textLeftBase = bulletLeftBase + m.width * 0.032;
  const textWidth = m.width - textLeftBase - m.margin;

  const measured = bullets.map((b) => {
    const size = b.level >= 2 ? Math.round(bodySize * 0.9) : bodySize;
    const indent = b.level >= 2 ? m.width * 0.032 : 0;
    const lines = estimateLines(b.text, textWidth - indent, size);
    return { b, size, indent, height: lines * size * 1.5 };
  });

  const startY = ruleTop + m.height * 0.055;
  const bottomLimit = m.height - m.height * 0.075;
  const totalHeight = measured.reduce((sum, x) => sum + x.height, 0);
  const slots = Math.max(1, measured.length);
  const freeSpace = bottomLimit - startY - totalHeight;
  const gap = Math.min(bodySize * 2.1, Math.max(bodySize * 0.55, freeSpace / slots));

  let cursor = startY;
  for (const { b, size, indent, height } of measured) {
    const dot = b.level >= 2 ? Math.round(size * 0.34) : Math.round(size * 0.4);
    ops.push(
      rectOp(
        bulletLeftBase + indent,
        cursor + size * 0.42,
        dot,
        dot,
        tpl.palette.accent,
        b.level >= 2 ? 0.45 : 0,
      ),
    );
    ops.push(
      textOp({
        text: b.text,
        left: textLeftBase + indent,
        top: cursor,
        width: textWidth - indent,
        height,
        size,
        color: tpl.palette.body,
        font: tpl.fontBody,
      }),
    );
    cursor += height + gap;
  }
  return ops;
}

function buildParagraphs(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];
  const ruleTop = buildContentHeader(tpl, m, ops, page.title, page.continued);

  let cursor = ruleTop + m.height * 0.06;
  const bodySize = m.bodySize;
  for (const p of page.paragraphs || []) {
    const lines = estimateLines(p, m.contentWidth, bodySize);
    const h = lines * bodySize * 1.7;
    ops.push(
      textOp({
        text: p,
        left: m.margin,
        top: cursor,
        width: m.contentWidth,
        height: h,
        size: bodySize,
        color: tpl.palette.body,
        font: tpl.fontBody,
      }),
    );
    cursor += h + bodySize * 0.75;
  }
  return ops;
}

function buildQuote(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];

  const quoteSize = Math.round(m.height * 0.048);
  const boxLeft = m.margin + m.width * 0.055;
  const boxWidth = m.width - boxLeft - m.margin - m.width * 0.04;
  const lines = estimateLines(page.text, boxWidth, quoteSize);
  const boxHeight = lines * quoteSize * 1.55;
  const top = m.height * 0.34;

  ops.push(
    rectOp(m.margin, top, Math.max(3, Math.round(m.width * 0.005)), Math.max(boxHeight, m.height * 0.16), tpl.palette.accent),
  );

  ops.push(
    textOp({
      text: page.text,
      left: boxLeft,
      top,
      width: boxWidth,
      height: boxHeight,
      size: quoteSize,
      color: tpl.palette.title,
      font: tpl.fontTitle,
    }),
  );

  if (page.title) {
    ops.push(
      textOp({
        text: `— ${page.title}`,
        left: boxLeft,
        top: top + boxHeight + m.height * 0.045,
        width: boxWidth,
        height: m.bodySize * 1.6,
        size: m.bodySize,
        color: tpl.palette.body,
        font: tpl.fontBody,
      }),
    );
  }
  return ops;
}

function buildEnding(tpl, m, page) {
  const ops = [rectOp(0, 0, m.width, m.height, tpl.palette.bg)];
  const endSize = Math.round(m.height * 0.1);
  const top = m.height * 0.42;

  ops.push(
    textOp({
      text: page.title || 'Thank you',
      left: 0,
      top,
      width: m.width,
      height: endSize * 1.4,
      size: endSize,
      bold: true,
      color: tpl.palette.title,
      align: 'center',
      font: tpl.fontTitle,
    }),
  );

  const ruleW = Math.round(m.width * 0.07);
  ops.push(
    rectOp(
      (m.width - ruleW) / 2,
      top + endSize * 1.55,
      ruleW,
      Math.max(2, Math.round(m.height * 0.006)),
      tpl.palette.accent,
    ),
  );
  return ops;
}

const BUILDERS = {
  cover: buildCover,
  section: buildSection,
  bullets: buildBullets,
  paragraphs: buildParagraphs,
  quote: buildQuote,
  ending: buildEnding,
};

/**
 * Computes the display list for one page.
 * @param {{kind:string}} page
 * @param {object} tpl template preset
 * @param {{width:number,height:number}} size slide size in points
 * @returns {Array<object>} ops, background rect first
 */
export function buildPageOps(page, tpl, size) {
  const build = BUILDERS[page?.kind];
  if (!build) throw new Error(`Unknown page type: ${page?.kind}`);
  return build(tpl, metricsFor(size), page);
}

/* ---------- renderer: PowerPoint ---------- */

function hideLine(shape) {
  try {
    if (shape.lineFormat) shape.lineFormat.visible = false;
  } catch {
    /* lineFormat is optional on some hosts */
  }
}

const ALIGN = { left: 'Left', center: 'Center', right: 'Right' };

/** Draws a display list onto a real slide. Only queues work — caller syncs. */
export function renderOpsToSlide(slide, ops) {
  const ShapeType = PPT().GeometricShapeType;

  for (const op of ops) {
    if (op.kind === 'rect') {
      const shape = slide.shapes.addGeometricShape(ShapeType.rectangle, {
        left: op.left,
        top: op.top,
        width: op.width,
        height: op.height,
      });
      shape.fill.setSolidColor(hex(op.color));
      if (op.transparency) {
        try {
          shape.fill.transparency = op.transparency;
        } catch {
          /* not every fill supports transparency */
        }
      }
      hideLine(shape);
      continue;
    }

    const box = slide.shapes.addTextBox(op.text, {
      left: op.left,
      top: op.top,
      width: op.width,
      height: op.height,
    });

    const tf = box.textFrame;
    try {
      tf.wordWrap = true;
      tf.autoSize = 'None';
    } catch {
      /* optional */
    }

    const font = tf.textRange.font;
    font.size = op.size;
    font.bold = op.bold;
    font.color = hex(op.color);
    if (op.font) font.name = op.font;

    try {
      tf.textRange.paragraphFormat.horizontalAlignment = ALIGN[op.align] || 'Left';
    } catch {
      /* enum names differ across hosts */
    }
  }
}

/** Convenience: build + render in one call. */
export function paintPage(slide, tpl, size, page) {
  renderOpsToSlide(slide, buildPageOps(page, tpl, size));
}
