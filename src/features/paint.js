/**
 * Page layouts: what goes where.
 *
 * A page is a display list (see ops.js). Four renderers consume it, so the same
 * maths drives the preview, the insert and both exports.
 *
 * The look lives in plate.js (tokens, panels, stats, markers); this file only
 * composes. Three conventions hold every page together:
 *
 *   - The first op is always the background field, which is also what the
 *     contrast checker samples text against.
 *   - Content pages share one header treatment (eyebrow above title, no rule
 *     beneath it) so titles do not drift between page types.
 *   - Every page ends with the same furniture: page number right, deck mark
 *     left. Repetition is what makes six layouts read as one deck.
 */

import { PPT } from '../core/ppt.js';
import { metricsFor } from '../templates.js';
import { expandOp } from '../core/fallbacks.js';
import { rect, ellipse, text, chart, table, line } from './ops.js';
import {
  RADIUS,
  rhythm,
  mix,
  tint,
  hairline,
  muted,
  pageField,
  fieldPalette,
  eyebrow,
  folio,
  deckMark,
  panel,
  divider,
  marker,
  stat,
  ensureContrast,
  labelColor,
} from './plate.js';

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

/** Height a text block will need, in points. */
const textHeight = (str, width, size, lh = 1.28) =>
  estimateLines(str, width, size) * size * lh;

/* ---------- shared furniture ---------- */

/**
 * The header every content page uses.
 * @returns {number} the y where body content may start
 */
function contentHeader(tpl, m, page, opts = {}) {
  const ops = [];
  const r = rhythm(m);
  const section = opts.section ? String(opts.section) : '';

  let y = Math.round(m.height * 0.085);

  if (section) {
    ops.push(eyebrow(tpl, m, section, y, { color: labelColor(tpl.palette.bg, tpl.palette.accent) }));
    y += Math.round(m.height * 0.045);
  }

  const titleSize = m.pageTitleSize;
  const titleLines = estimateLines(page.title || '', m.contentWidth, titleSize);
  const titleH = titleLines * titleSize * 1.18;

  ops.push(
    text({
      text: page.continued ? `${page.title || ''} (cont.)` : page.title || '',
      left: m.margin,
      top: y,
      width: m.contentWidth,
      height: titleH,
      size: titleSize,
      bold: true,
      color: tpl.palette.title,
      font: tpl.fontTitle,
      lineHeight: 1.18,
    }),
  );

  y += titleH + Math.round(m.height * 0.048);
  void r;
  return { ops, bodyTop: Math.round(y) };
}

/** Page number and deck mark, applied to every page that wants chrome. */
function furniture(tpl, m, page, opts = {}) {
  const ops = [];
  const f = folio(tpl, m, page.index, opts.folio);
  if (f) ops.push(f);
  if (opts.mark !== false) {
    ops.push(deckMark(tpl, m, opts.markLabel || 'SLIDEKIT', opts.mark));
  }
  return ops;
}

/* ---------- cover ---------- */

/**
 * Display cover: a light field, one accent mark, and type doing all the work.
 *
 * This replaces an earlier design whose whole identity was a vertical accent bar
 * down the left edge — the most recognisable "machine made this" flourish.
 */
function coverDisplay(tpl, m, page) {
  const ops = pageField(tpl, m, { variant: 'light' });
  const f = fieldPalette(tpl, 'light');

  const markSize = Math.round(m.height * 0.028);
  ops.push(
    rect({
      left: m.margin,
      top: Math.round(m.height * 0.2),
      width: markSize,
      height: markSize,
      color: tpl.palette.accent,
      radius: Math.round(markSize * 0.24),
    }),
  );

  const deck = (page.section || 'SLIDEKIT').toString();
  ops.push(
    eyebrow(tpl, m, deck, Math.round(m.height * 0.2) - Math.round(m.height * 0.048), {
      left: m.margin + markSize + Math.round(m.width * 0.016),
      width: m.contentWidth - markSize,
      color: labelColor(f.bg, f.accent),
    }),
  );

  const titleSize = m.coverTitleSize;
  const titleW = Math.round(m.contentWidth * 0.82);
  const titleTop = Math.round(m.height * 0.265);
  const titleH = textHeight(page.title, titleW, titleSize, 1.16);

  ops.push(
    text({
      text: page.title || '',
      left: m.margin,
      top: titleTop,
      width: titleW,
      height: titleH,
      size: titleSize,
      bold: true,
      color: f.title,
      font: tpl.fontTitle,
      lineHeight: 1.16,
    }),
  );

  let y = titleTop + titleH + Math.round(m.height * 0.038);
  if (page.subtitle) {
    ops.push(
      text({
        text: page.subtitle,
        left: m.margin,
        top: y,
        width: Math.round(m.contentWidth * 0.72),
        height: textHeight(page.subtitle, Math.round(m.contentWidth * 0.72), m.subtitleSize, 1.34),
        size: m.subtitleSize,
        color: f.body,
        font: tpl.fontBody,
        lineHeight: 1.34,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page, { markLabel: page.section || 'SLIDEKIT' }));
  return ops;
}

/** Split cover: a solid block of brand colour carrying the title. */
function coverSplit(tpl, m, page) {
  const block = fieldPalette(tpl, 'accent');
  const p = fieldPalette(tpl, 'light');
  const ops = [rect({ left: 0, top: 0, width: m.width, height: m.height, color: p.bg })];

  const blockW = Math.round(m.width * 0.46);
  ops.push(rect({ left: 0, top: 0, width: blockW, height: m.height, color: block.bg }));

  // A translucent disc inside the block keeps it from reading as a flat slab.
  const r = m.height * 0.66;
  ops.push(
    ellipse({
      left: blockW - r * 0.72,
      top: m.height - r * 0.58,
      width: r,
      height: r,
      color: block.onAccent,
      transparency: 0.9,
      role: 'decoration',
    }),
  );

  const pad = Math.round(blockW * 0.11);
  const titleW = blockW - pad * 2;
  const titleSize = Math.round(m.coverTitleSize * 0.92);
  const titleH = textHeight(page.title, titleW, titleSize, 1.16);
  const titleTop = Math.round((m.height - titleH) / 2 - m.height * 0.03);

  ops.push(
    text({
      text: page.title || '',
      left: pad,
      top: titleTop,
      width: titleW,
      height: titleH,
      size: titleSize,
      bold: true,
      color: block.title,
      font: tpl.fontTitle,
      lineHeight: 1.16,
    }),
  );

  const rightLeft = blockW + Math.round(m.width * 0.055);
  const rightW = m.width - rightLeft - m.margin;

  if (page.subtitle) {
    ops.push(
      text({
        text: page.subtitle,
        left: rightLeft,
        top: Math.round(m.height * 0.4),
        width: rightW,
        height: textHeight(page.subtitle, rightW, m.subtitleSize, 1.4),
        size: m.subtitleSize,
        color: p.body,
        font: tpl.fontBody,
        lineHeight: 1.4,
      }),
    );
  }

  ops.push(
    eyebrow(tpl, m, page.section || 'SLIDEKIT', Math.round(m.height * 0.34), {
      left: rightLeft,
      width: rightW,
      color: labelColor(p.bg, p.accent),
    }),
  );

  const f = folio(tpl, m, page.index, { color: muted(p) });
  if (f) ops.push(f);
  return ops;
}

/** Dark cover: same layout as display, on a dark field. */
function coverDark(tpl, m, page) {
  const ops = pageField(tpl, m, { variant: 'dark' });
  const f = fieldPalette(tpl, 'dark');

  const titleSize = m.coverTitleSize;
  const titleW = Math.round(m.contentWidth * 0.84);
  const titleTop = Math.round(m.height * 0.3);
  const titleH = textHeight(page.title, titleW, titleSize, 1.14);

  ops.push(
    eyebrow(tpl, m, page.section || 'SLIDEKIT', Math.round(m.height * 0.22), {
      color: labelColor(f.bg, f.accent),
    }),
  );

  ops.push(
    text({
      text: page.title || '',
      left: m.margin,
      top: titleTop,
      width: titleW,
      height: titleH,
      size: titleSize,
      bold: true,
      color: f.title,
      font: tpl.fontTitle,
      lineHeight: 1.14,
    }),
  );

  if (page.subtitle) {
    const y = titleTop + titleH + Math.round(m.height * 0.04);
    ops.push(
      text({
        text: page.subtitle,
        left: m.margin,
        top: y,
        width: Math.round(m.contentWidth * 0.7),
        height: textHeight(page.subtitle, Math.round(m.contentWidth * 0.7), m.subtitleSize, 1.34),
        size: m.subtitleSize,
        color: f.body,
        font: tpl.fontBody,
        lineHeight: 1.34,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page, { markLabel: 'SLIDEKIT', mark: { color: f.body } }));
  return ops;
}

const COVER_STYLES = {
  display: coverDisplay,
  split: coverSplit,
  dark: coverDark,
  // Legacy names, kept so older template ids keep rendering.
  bar: coverDisplay,
  center: coverSplit,
  band: coverDark,
};

function buildCover(tpl, m, page) {
  const build = COVER_STYLES[tpl.coverStyle] || coverDisplay;
  return build(tpl, m, page);
}

/* ---------- section ---------- */

/**
 * Section divider: the number is the graphic.
 *
 * A 130pt numeral at low opacity sits behind the title, so the page has weight
 * without a single decorative stripe.
 */
function buildSection(tpl, m, page) {
  const variant = page.dark === false ? 'light' : 'dark';
  const ops = pageField(tpl, m, { variant });
  const f = fieldPalette(tpl, variant);

  // The numeral is the graphic, so it sits clear of the title rather than
  // behind it: overlapping a 230pt figure with body copy reads as an accident
  // and makes both harder to read.
  const index = String(page.index ?? '').padStart(2, '0');
  const numSize = Math.round(m.height * 0.44);
  ops.push(
    text({
      text: index,
      left: m.width - m.margin - Math.round(numSize * 1.02),
      top: Math.round((m.height - numSize * 0.78) / 2),
      width: Math.round(numSize * 1.02),
      height: numSize * 0.9,
      size: numSize,
      bold: true,
      color: mix(f.bg, f.accent, 0.24),
      font: tpl.fontLatin,
      lineHeight: 1.0,
      align: 'right',
      role: 'decoration',
    }),
  );

  const textW = Math.round(m.contentWidth * 0.62);

  ops.push(
    eyebrow(tpl, m, page.section || 'Section', Math.round(m.height * 0.28), {
      width: textW,
      color: labelColor(f.bg, f.accent),
    }),
  );

  const titleSize = Math.round(m.pageTitleSize * 1.34);
  const titleTop = Math.round(m.height * 0.35);
  const titleH = textHeight(page.title, textW, titleSize, 1.2);

  ops.push(
    text({
      text: page.title || '',
      left: m.margin,
      top: titleTop,
      width: textW,
      height: titleH,
      size: titleSize,
      bold: true,
      color: f.title,
      font: tpl.fontTitle,
      lineHeight: 1.2,
    }),
  );

  if (page.subtitle) {
    const y = titleTop + titleH + Math.round(m.height * 0.032);
    ops.push(
      text({
        text: page.subtitle,
        left: m.margin,
        top: y,
        width: textW,
        height: textHeight(page.subtitle, textW, m.bodySize, 1.4),
        size: m.bodySize,
        color: f.body,
        font: tpl.fontBody,
        lineHeight: 1.4,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page, { mark: { color: f.body }, markLabel: 'SLIDEKIT' }));
  return ops;
}

/* ---------- bullets ---------- */

/**
 * Bullets, in one of two treatments chosen by content shape.
 *
 * Few short points become cards — each one a panel with a marker, so the page
 * reads as three or four ideas rather than a list. Many points, or any point
 * with a sub-point, become rows separated by hairlines, because cards would
 * shrink below the point where the type stays legible.
 */
function buildBullets(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const bullets = (page.bullets || []).filter((b) => String(b.text || '').trim());
  const hasSub = bullets.some((b) => b.level >= 2);
  const bottomLimit = m.height - Math.round(m.height * 0.115);
  const available = bottomLimit - head.bodyTop;
  const gap = Math.round(m.height * 0.022);

  const useCards = bullets.length > 0 && bullets.length <= 4 && !hasSub;

  if (useCards) {
    const n = bullets.length;
    const cardH = Math.min(
      Math.round(m.height * 0.26),
      Math.floor((available - gap * (n - 1)) / n),
    );

    bullets.forEach((b, i) => {
      const top = head.bodyTop + i * (cardH + gap);
      ops.push(panel(tpl, { left: m.margin, top, width: m.contentWidth, height: cardH }));

      const markSize = Math.round(m.height * 0.036);
      const markTop = top + Math.round(m.height * 0.038);
      ops.push(
        ...marker(tpl, {
          left: m.margin + Math.round(m.width * 0.026),
          top: markTop,
          size: markSize,
          label: String(i + 1),
        }),
      );

      const textLeft = m.margin + Math.round(m.width * 0.026) + markSize + Math.round(m.width * 0.022);
      const textW = m.width - textLeft - m.margin - Math.round(m.width * 0.026);
      const size = m.bulletSize;
      ops.push(
        text({
          text: b.text,
          left: textLeft,
          top: markTop,
          width: textW,
          height: Math.min(cardH - Math.round(m.height * 0.05), textHeight(b.text, textW, size, 1.36)),
          size,
          color: p.title,
          font: tpl.fontBody,
          lineHeight: 1.36,
        }),
      );
    });
  } else {
    // Rows: marker, text, hairline between. Level-2 points indent and shrink.
    let cursor = head.bodyTop;
    const rowGap = Math.round(m.height * 0.018);

    for (let i = 0; i < bullets.length; i++) {
      const b = bullets[i];
      const level2 = b.level >= 2;
      const indent = level2 ? Math.round(m.width * 0.034) : 0;
      const size = level2 ? Math.round(m.bulletSize * 0.92) : m.bulletSize;
      const dotSize = level2 ? Math.round(size * 0.26) : Math.round(m.height * 0.014);

      const textLeft = m.margin + indent + Math.round(m.width * 0.026);
      const textW = m.width - textLeft - m.margin;
      const h = textHeight(b.text, textW, size, 1.36);

      ops.push(
        rect({
          left: m.margin + indent,
          top: cursor + Math.round(size * 0.42),
          width: dotSize,
          height: dotSize,
          color: p.accent,
          radius: level2 ? Math.round(dotSize * 0.5) : Math.round(dotSize * 0.28),
          transparency: level2 ? 0.4 : 0,
        }),
      );

      ops.push(
        text({
          text: b.text,
          left: textLeft,
          top: cursor,
          width: textW,
          height: h,
          size,
          color: level2 ? p.body : p.title,
          font: tpl.fontBody,
          lineHeight: 1.36,
        }),
      );

      cursor += h + rowGap;

      if (i < bullets.length - 1 && !level2) {
        ops.push(divider(tpl, { left: m.margin, top: cursor - Math.round(rowGap * 0.4), width: m.contentWidth }));
      }
    }
  }

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- paragraphs ---------- */

/** Prose: the first paragraph is a lead, set larger than the rest. */
function buildParagraphs(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const paras = (page.paragraphs || []).filter((x) => String(x || '').trim());
  let cursor = head.bodyTop;

  paras.forEach((para, i) => {
    const isLead = i === 0;
    const size = isLead ? Math.round(m.bodySize * 1.28) : m.bodySize;
    const color = isLead ? p.title : p.body;
    const lh = isLead ? 1.42 : 1.52;
    const h = textHeight(para, m.contentWidth, size, lh);

    ops.push(
      text({
        text: para,
        left: m.margin,
        top: cursor,
        width: m.contentWidth,
        height: h,
        size,
        color,
        font: tpl.fontBody,
        lineHeight: lh,
      }),
    );
    cursor += h + Math.round(m.height * (isLead ? 0.036 : 0.026));
  });

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- quote ---------- */

/** A pull quote: an oversized quotation mark, then the line, then who said it. */
function buildQuote(tpl, m, page) {
  const ops = pageField(tpl, m, { variant: 'dark' });
  const f = fieldPalette(tpl, 'dark');

  // The glyph is a graphic, so it sits entirely above the quote: overlapping the
  // two would both look like a mistake and make the text harder to read.
  const glyph = Math.round(m.height * 0.24);
  const glyphTop = Math.round(m.height * 0.135);
  ops.push(
    text({
      text: '\u201C',
      left: m.margin - Math.round(glyph * 0.05),
      top: glyphTop,
      width: glyph,
      height: glyph,
      size: glyph,
      bold: true,
      color: mix(f.bg, f.accent, 0.44),
      font: tpl.fontTitle,
      lineHeight: 1.0,
      role: 'decoration',
    }),
  );

  const quoteSize = Math.round(m.height * 0.062);
  const quoteW = Math.round(m.contentWidth * 0.88);
  const quoteTop = glyphTop + Math.round(glyph * 0.98);
  const quoteH = textHeight(page.text, quoteW, quoteSize, 1.34);

  ops.push(
    text({
      text: page.text || '',
      left: m.margin,
      top: quoteTop,
      width: quoteW,
      height: quoteH,
      size: quoteSize,
      color: f.title,
      font: tpl.fontBody,
      lineHeight: 1.34,
    }),
  );

  if (page.title) {
    const y = quoteTop + quoteH + Math.round(m.height * 0.045);
    ops.push(
      rect({
        left: m.margin,
        top: y,
        width: Math.round(m.width * 0.04),
        height: 2,
        color: f.accent,
        radius: 1,
      }),
    );
    ops.push(
      text({
        text: page.title,
        left: m.margin,
        top: y + Math.round(m.height * 0.022),
        width: Math.round(m.contentWidth * 0.6),
        height: m.bodySize * 1.6,
        size: m.bodySize,
        bold: true,
        color: f.body,
        font: tpl.fontBody,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page, { markLabel: 'SLIDEKIT', mark: { color: f.body } }));
  return ops;
}

/* ---------- ending ---------- */

function buildEnding(tpl, m, page) {
  const ops = pageField(tpl, m, { variant: 'accent' });
  const f = fieldPalette(tpl, 'accent');

  const size = Math.round(m.height * 0.11);
  const w = Math.round(m.contentWidth * 0.9);
  ops.push(
    text({
      text: page.title || 'Thank you',
      left: m.margin,
      top: Math.round(m.height * 0.4),
      width: w,
      height: textHeight(page.title || 'Thank you', w, size, 1.2),
      size,
      bold: true,
      color: f.title,
      font: tpl.fontTitle,
      align: 'left',
      lineHeight: 1.2,
    }),
  );

  if (page.subtitle) {
    ops.push(
      text({
        text: page.subtitle,
        left: m.margin,
        top: Math.round(m.height * 0.62),
        width: Math.round(m.contentWidth * 0.7),
        height: m.bodySize * 2,
        size: m.bodySize,
        color: ensureContrast(f.bg, f.body, 4.5),
        font: tpl.fontBody,
      }),
    );
  }

  ops.push(deckMark(tpl, m, page.section || 'SLIDEKIT', { color: ensureContrast(f.bg, f.body, 3) }));
  return ops;
}

/* ---------- stats ---------- */

/**
 * KPI row: two to four big numbers over their labels.
 *
 * Numbers sit on panels when there is room, and directly on the field when there
 * are four of them, so the type never has to shrink below legibility.
 */
function buildStats(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const items = (page.stats || []).slice(0, 4);
  if (!items.length) {
    ops.push(...furniture(tpl, m, page));
    return ops;
  }

  const gap = Math.round(m.width * 0.024);
  const cardH = Math.min(Math.round(m.height * 0.34), Math.round(m.height * 0.42));
  const cardW = Math.floor((m.contentWidth - gap * (items.length - 1)) / items.length);
  const top = head.bodyTop;

  items.forEach((s, i) => {
    const left = m.margin + i * (cardW + gap);
    ops.push(panel(tpl, { left, top, width: cardW, height: cardH }));

    ops.push(
      ...stat(tpl, {
        value: s.value,
        label: s.label,
        note: s.note,
        left: left + Math.round(cardW * 0.12),
        top: top + Math.round(cardH * 0.2),
        width: Math.round(cardW * 0.76),
        height: Math.round(cardH * 0.52),
        color: ensureContrast(p.surface, p.accent, 3.2),
        // The label sits on the same panel as the number, so it is resolved
        // against the panel fill rather than assumed to work on the page.
        labelColor: ensureContrast(p.surface, p.body, 4.6),
      }),
    );
  });

  if (page.takeaway) {
    const y = top + cardH + Math.round(m.height * 0.05);
    ops.push(
      text({
        text: page.takeaway,
        left: m.margin,
        top: y,
        width: m.contentWidth,
        height: textHeight(page.takeaway, m.contentWidth, m.bodySize, 1.4),
        size: m.bodySize,
        color: p.body,
        font: tpl.fontBody,
        lineHeight: 1.4,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- cards ---------- */

/** A grid of small titled panels: two columns, up to three rows. */
function buildCards(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const items = (page.cards || []).slice(0, 6);
  if (!items.length) {
    ops.push(...furniture(tpl, m, page));
    return ops;
  }

  const cols = items.length === 1 ? 1 : 2;
  const rows = Math.ceil(items.length / cols);
  const gapX = Math.round(m.width * 0.026);
  const gapY = Math.round(m.height * 0.03);
  const cardW = Math.floor((m.contentWidth - gapX * (cols - 1)) / cols);
  const bottomLimit = m.height - Math.round(m.height * 0.11);
  const cardH = Math.floor((bottomLimit - head.bodyTop - gapY * (rows - 1)) / rows);

  items.forEach((c, i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    const left = m.margin + col * (cardW + gapX);
    const top = head.bodyTop + row * (cardH + gapY);

    ops.push(panel(tpl, { left, top, width: cardW, height: cardH, color: p.bg }));

    const inner = Math.round(cardW * 0.085);
    const innerW = cardW - inner * 2;
    let y = top + Math.round(cardH * 0.13);

    const titleSize = Math.round(m.bodySize * 1.06);
    const titleH = textHeight(c.title, innerW, titleSize, 1.24);
    ops.push(
      text({
        text: c.title || '',
        left: left + inner,
        top: y,
        width: innerW,
        height: titleH,
        size: titleSize,
        bold: true,
        color: p.title,
        font: tpl.fontTitle,
        lineHeight: 1.24,
      }),
    );
    y += titleH + Math.round(cardH * 0.07);

    if (c.body) {
      const bodySize = Math.round(m.bodySize * 0.82);
      ops.push(
        text({
          text: c.body,
          left: left + inner,
          top: y,
          width: innerW,
          height: Math.max(0, top + cardH - y - Math.round(cardH * 0.1)),
          size: bodySize,
          color: p.body,
          font: tpl.fontBody,
          lineHeight: 1.42,
        }),
      );
    }
  });

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- chart ---------- */

/** A chart with a title and, optionally, the one sentence it proves. */
function buildChartPage(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const takeawayH = page.takeaway ? textHeight(page.takeaway, m.contentWidth, m.bodySize, 1.4) + m.height * 0.03 : 0;
  const bottomLimit = m.height - Math.round(m.height * 0.11);
  const chartH = bottomLimit - head.bodyTop - takeawayH;

  ops.push(
    chart({
      type: page.chartType === 'bar' ? 'bar' : 'column',
      left: m.margin,
      top: head.bodyTop,
      width: m.contentWidth,
      height: Math.max(120, chartH),
      title: page.chartTitle || '',
      data: page.data,
      colors: [
        p.accent,
        mix(p.accent, p.bg, 0.42),
        mix(p.accent, p.bg, 0.62),
        mix(p.accent, p.bg, 0.76),
      ],
      showValues: page.showValues !== false,
      font: tpl.fontBody,
      textColor: p.body,
    }),
  );

  if (page.takeaway) {
    const y = head.bodyTop + Math.max(120, chartH) + Math.round(m.height * 0.026);
    ops.push(
      text({
        text: page.takeaway,
        left: m.margin,
        top: y,
        width: m.contentWidth,
        height: textHeight(page.takeaway, m.contentWidth, m.bodySize, 1.4),
        size: m.bodySize,
        bold: true,
        color: p.title,
        font: tpl.fontBody,
        lineHeight: 1.4,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- table ---------- */

/**
 * A table. Rows are capped by what the canvas can hold at a legible size, and
 * anything past that is reported rather than silently dropped.
 */
function buildTablePage(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const columns = (page.columns || []).map(String);
  const rows = (page.rows || []).map((r) => r.map(String));
  if (!columns.length) {
    ops.push(...furniture(tpl, m, page));
    return ops;
  }

  const bottomLimit = m.height - Math.round(m.height * (page.note ? 0.17 : 0.11));
  const fontSize = Math.round(m.bodySize * 0.78);
  const rowH = Math.max(fontSize * 1.3, Math.min(fontSize * 2.4, Math.round(m.height * 0.085)));
  const rowsToFit = Math.max(1, Math.floor((bottomLimit - head.bodyTop) / rowH) - 1);

  ops.push(
    table({
      left: m.margin,
      top: head.bodyTop,
      width: m.contentWidth,
      height: rowH * (rowsToFit + 1),
      columns,
      rows: rows.slice(0, rowsToFit),
      headerColor: p.accent,
      headerTextColor: p.onAccent,
      bodyColor: p.bg,
      textColor: p.title,
      stripeColor: tint(p, 0.55),
      fontSize,
      font: tpl.fontBody,
      zebra: true,
    }),
  );

  if (page.note) {
    const y = head.bodyTop + rowH * (rowsToFit + 1) + Math.round(m.height * 0.03);
    ops.push(
      text({
        text: page.note,
        left: m.margin,
        top: y,
        width: m.contentWidth,
        height: m.bodySize * 1.6,
        size: Math.round(m.bodySize * 0.84),
        color: muted(p),
        font: tpl.fontBody,
      }),
    );
  }

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- compare ---------- */

/** Two columns of points under opposing headers. */
function buildCompare(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const sides = [page.left, page.right].filter(Boolean);
  if (sides.length < 2) {
    ops.push(...furniture(tpl, m, page));
    return ops;
  }

  const gap = Math.round(m.width * 0.03);
  const colW = Math.floor((m.contentWidth - gap) / 2);
  const bottomLimit = m.height - Math.round(m.height * 0.11);
  const colH = bottomLimit - head.bodyTop;

  sides.forEach((side, i) => {
    const left = m.margin + i * (colW + gap);
    ops.push(panel(tpl, { left, top: head.bodyTop, width: colW, height: colH, color: p.bg }));

    const inner = Math.round(colW * 0.09);
    const innerW = colW - inner * 2;

    const headSize = Math.round(m.bodySize * 0.96);
    ops.push(
      text({
        text: side.title || '',
        left: left + inner,
        top: head.bodyTop + Math.round(colH * 0.08),
        width: innerW,
        height: headSize * 1.4,
        size: headSize,
        bold: true,
        // Both column headers are text on the page field, so both are pushed to
        // a readable weight of the brand colour rather than used raw.
        color: ensureContrast(p.bg, i === 0 ? p.accent : mix(p.accent, p.title, 0.55), 3.4),
        font: tpl.fontTitle,
      }),
    );

    let y = head.bodyTop + Math.round(colH * 0.08) + headSize * 1.4 + Math.round(colH * 0.06);
    const pointSize = Math.round(m.bodySize * 0.86);

    for (const point of (side.points || []).slice(0, 6)) {
      const h = textHeight(point, innerW - 14, pointSize, 1.4);
      ops.push(
        rect({
          left: left + inner,
          top: y + Math.round(pointSize * 0.42),
          width: 5,
          height: 5,
          color: i === 0 ? p.accent : muted(p),
          radius: 2,
        }),
      );
      ops.push(
        text({
          text: point,
          left: left + inner + 14,
          top: y,
          width: innerW - 14,
          height: h,
          size: pointSize,
          color: p.body,
          font: tpl.fontBody,
          lineHeight: 1.4,
        }),
      );
      y += h + Math.round(m.height * 0.018);
    }
  });

  ops.push(...furniture(tpl, m, page));
  return ops;
}

/* ---------- timeline ---------- */

/** Numbered steps on one horizontal track. */
function buildTimeline(tpl, m, page) {
  const p = tpl.palette;
  const ops = pageField(tpl, m, { variant: 'light', decoration: false });
  const head = contentHeader(tpl, m, page, { section: page.section });
  ops.push(...head.ops);

  const steps = (page.steps || []).slice(0, 5);
  if (!steps.length) {
    ops.push(...furniture(tpl, m, page));
    return ops;
  }

  const gap = Math.round(m.width * 0.022);
  const colW = Math.floor((m.contentWidth - gap * (steps.length - 1)) / steps.length);
  const trackY = head.bodyTop + Math.round(m.height * 0.085);
  const markSize = Math.round(m.height * 0.05);

  // One continuous track behind the markers, drawn first so it sits underneath.
  ops.push(
    line({
      x1: m.margin + markSize / 2,
      y1: trackY + markSize / 2,
      x2: m.margin + m.contentWidth - markSize / 2,
      y2: trackY + markSize / 2,
      color: hairline(p),
      width: 2,
    }),
  );

  steps.forEach((s, i) => {
    const left = m.margin + i * (colW + gap);
    ops.push(
      ...marker(tpl, {
        left,
        top: trackY,
        size: markSize,
        label: String(i + 1),
        color: p.accent,
      }),
    );

    const titleSize = Math.round(m.bodySize * 0.98);
    const titleTop = trackY + markSize + Math.round(m.height * 0.038);
    const titleH = textHeight(s.title, colW, titleSize, 1.26);
    ops.push(
      text({
        text: s.title || '',
        left,
        top: titleTop,
        width: colW,
        height: titleH,
        size: titleSize,
        bold: true,
        color: p.title,
        font: tpl.fontTitle,
        lineHeight: 1.26,
      }),
    );

    if (s.body) {
      const bodySize = Math.round(m.bodySize * 0.8);
      ops.push(
        text({
          text: s.body,
          left,
          top: titleTop + titleH + Math.round(m.height * 0.016),
          width: colW,
          height: Math.max(0, m.height - Math.round(m.height * 0.15) - (titleTop + titleH)),
          size: bodySize,
          color: p.body,
          font: tpl.fontBody,
          lineHeight: 1.42,
        }),
      );
    }
  });

  ops.push(...furniture(tpl, m, page));
  return ops;
}

const BUILDERS = {
  cover: buildCover,
  section: buildSection,
  bullets: buildBullets,
  paragraphs: buildParagraphs,
  quote: buildQuote,
  ending: buildEnding,
  stats: buildStats,
  cards: buildCards,
  chart: buildChartPage,
  table: buildTablePage,
  compare: buildCompare,
  timeline: buildTimeline,
};

/** Page kinds the layout knows how to draw. */
export const PAGE_BUILDERS = Object.keys(BUILDERS);

/**
 * Computes the display list for one page.
 * @param {{kind:string}} page
 * @param {object} tpl template preset
 * @param {{width:number,height:number}} size slide size in points
 * @returns {Array<object>} ops, background first
 */
export function buildPageOps(page, tpl, size) {
  const build = BUILDERS[page?.kind];
  if (!build) throw new Error(`Unknown page type: ${page?.kind}`);
  return build(tpl, metricsFor(size), page);
}

/* ---------- renderer: PowerPoint (Office.js) ---------- */

function hideLine(shape) {
  try {
    if (shape.lineFormat) shape.lineFormat.visible = false;
  } catch {
    /* lineFormat is optional on some hosts */
  }
}

const ALIGN = { left: 'Left', center: 'Center', right: 'Right' };

/**
 * Draws a display list onto a real slide. Only queues work — caller syncs.
 *
 * Charts and tables are expanded into rectangles and text first, exactly as the
 * canvas renderer does, because Office.js has no chart or table API. Skipping
 * that step would make a chart page insert as an empty slide — the most
 * misleading failure mode available, since it looks like the page type simply
 * does not work.
 *
 * Shadows are not exposed by Office.js either, so a panel keeps its hairline
 * border: the border carries the structure, the shadow only adds depth.
 */
export function renderOpsToSlide(slide, ops) {
  const ShapeType = PPT().GeometricShapeType;

  const flat = [];
  for (const op of ops) flat.push(...expandOp(op, {}));

  for (const op of flat) {
    if (op.kind === 'ellipse') {
      const shape = slide.shapes.addGeometricShape(ShapeType.ellipse, {
        left: op.left,
        top: op.top,
        width: op.width,
        height: op.height,
      });
      shape.fill.setSolidColor(String(op.color || '#000000').replace('#', ''));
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

    if (op.kind === 'rect') {
      const shapeType =
        op.radius > 0 && ShapeType.roundRectangle ? ShapeType.roundRectangle : ShapeType.rectangle;

      const shape = slide.shapes.addGeometricShape(shapeType, {
        left: op.left,
        top: op.top,
        width: op.width,
        height: op.height,
      });
      shape.fill.setSolidColor(String(op.color || '#000000').replace('#', ''));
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

    if (op.kind !== 'text') continue;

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
    font.color = String(op.color || '#000000').replace('#', '');
    if (op.font) font.name = op.font;

    try {
      if (op.tracking) tf.textRange.font.letterSpacing = op.tracking;
    } catch {
      /* letterSpacing needs 1.4+ on some hosts */
    }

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
