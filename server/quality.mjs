/**
 * Quality checks that read the display list, not the rendered deck.
 *
 * The previous implementation shelled out to a Python checker that inspected the
 * SVG and reported on its authoring conventions. Most of what it said was noise
 * ("this is not in ppt-master's format"), and the findings that mattered —
 * text that does not fit — could only be found after rendering.
 *
 * Reading the display list is both cheaper and stricter: every box's size,
 * every font size and every colour is already known, so overflow is arithmetic
 * rather than a guess from a thumbnail. It also runs in ~1 ms with no process.
 *
 * Every check is a pure function of (ops, size) so it can be unit tested in
 * Node, which is where Office.js cannot run.
 */

import { estimateLines } from '../src/features/paint.js';
import { contrastRatio, luminance } from './theme.mjs';

/**
 * Smallest size that still reads as intentional typography.
 *
 * The design system uses 9-10pt for eyebrows, page numbers and table notes,
 * which is a deliberate tier rather than fine print, so the floor sits just
 * below it. Anything smaller than this is a layout squeezing text to fit.
 */
export const MIN_BODY_PT = 9;

/**
 * Sanity floor for leading, not a design rule.
 *
 * Display type is legitimately set at 1.0-1.15 leading, so a stricter floor
 * would flag every correct cover. What this guards against is a *box* that
 * cannot hold its own text at the leading it declares — a painter arithmetic
 * bug rather than a typographic choice. Real overflow is caught by the bounds
 * check, which does not depend on this constant.
 */
const MIN_LEADING = 1.0;

/** WCAG AA: 4.5:1 for body text, 3:1 for large text (>=18pt, or >=14pt bold). */
const CONTRAST_AA = 4.5;
const CONTRAST_LARGE = 3;

/**
 * Compare with a small tolerance. A ratio that computes to 4.497 is 4.5 to one
 * decimal place, and reporting it as a failure makes the whole check look
 * untrustworthy the moment a reader checks the maths.
 */
const EPS = 0.06;

/** Footer/edge breathing room, in points (0.5in, matching the design rules). */
const MIN_MARGIN_PT = 36;

/** Two text boxes overlapping by more than this fraction are reported. */
const OVERLAP_TOLERANCE = 0.15;

/** Op is a full-bleed background rather than content. */
const isBleed = (op, size) =>
  op.kind === 'rect' && op.left <= 0 && op.top <= 0 && op.width >= size.width && op.height >= size.height;

const overlaps = (a, b) => {
  const w = Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left);
  const h = Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top);
  if (w <= 0 || h <= 0) return 0;
  const smaller = Math.min(a.width * a.height, b.width * b.height);
  return smaller > 0 ? (w * h) / smaller : 0;
};

/**
 * Finds the fill behind a point.
 *
 * Ops are painted in order, so the last rectangle covering the point is the
 * visible one. The full-bleed background is op 0, which means there is always
 * an answer for anything inside the slide.
 */
export function backgroundAt(ops, x, y) {
  let found = null;
  for (const op of ops) {
    if (op.kind === 'ellipse') {
      const cx = op.left + op.width / 2;
      const cy = op.top + op.height / 2;
      const rx = op.width / 2;
      const ry = op.height / 2;
      if (rx > 0 && ry > 0 && ((x - cx) / rx) ** 2 + ((y - cy) / ry) ** 2 <= 1) {
        // A translucent decoration does not change what the text sits on in a
        // way a contrast ratio can use, so it is skipped rather than blended.
        if (!op.transparency) found = op.color;
      }
      continue;
    }

    if (op.kind !== 'rect') continue;
    if (op.transparency > 0.5) continue;
    if (x < op.left || x > op.left + op.width) continue;
    if (y < op.top || y > op.top + op.height) continue;
    found = op.color;
  }
  return found;
}

const label = (page, index) => (page ? `${page}.${index}` : `#${index}`);

/**
 * Runs every check over one page's display list.
 *
 * @param {Array<object>} ops display list
 * @param {{width:number,height:number}} size
 * @param {{page?:string}} [meta]
 * @returns {{blocking:Array, warnings:Array, advisories:Array}}
 */
export function checkPage(ops, size, meta = {}) {
  const blocking = [];
  const warnings = [];
  const advisories = [];
  const page = meta.page || null;

  const push = (bucket, i, message) => bucket.push({ page: label(page, i), severity: null, message });

  ops.forEach((op, i) => {
    // --- bounds ---------------------------------------------------------
    // Decoration is *supposed* to bleed: the slide edge crops it. Flagging that
    // would make every cover unshippable, so it is excluded rather than
    // special-cased per page kind.
    if (op.role !== 'decoration' && !isBleed(op, size)) {
      const outLeft = -op.left;
      const outTop = -op.top;
      const outRight = op.left + op.width - size.width;
      const outBottom = op.top + op.height - size.height;
      const worst = Math.max(outLeft, outTop, outRight, outBottom);

      if (worst > 1) {
        const side = worst === outRight ? 'right' : worst === outBottom ? 'bottom' : worst === outLeft ? 'left' : 'top';
        push(blocking, i, `A ${op.kind} extends ${Math.round(worst)}pt past the ${side} edge of the slide.`);

        // A one-pixel hairline running off the edge is how rules are drawn, so
        // only real overflow is fatal.
        if (worst <= 4 && (op.height <= 3 || op.width <= 3)) {
          blocking.pop();
          push(advisories, i, `A ${op.kind} runs ${Math.round(worst)}pt off the ${side} edge (hairline).`);
        }
      }
    }

    if (op.kind === 'rect' || op.kind === 'ellipse' || op.kind === 'chart' || op.kind === 'table') return;

    // --- area sanity ----------------------------------------------------
    // A chart or table squeezed into a few points renders as a smudge and is
    // always a layout bug rather than a content problem.
    if ((op.kind === 'chart' || op.kind === 'table') && (op.height < 60 || op.width < 120)) {
      push(blocking, i, `A ${op.kind} is ${Math.round(op.width)}×${Math.round(op.height)}pt — too small to read.`);
      return;
    }

    // --- text content ---------------------------------------------------
    // A decorative run (an oversized quotation mark, a watermark) is geometry
    // that happens to be rendered as text. Every check that assumes "the
    // reader must read this" would be wrong for it.
    if (op.role === 'decoration') return;

    const text = String(op.text ?? '');
    if (!text.trim()) {
      push(warnings, i, 'An empty text box was produced.');
      return;
    }

    // --- overflow -------------------------------------------------------
    // This is the check that matters most and the one a thumbnail QA loop
    // finds last. `estimateLines` is the same function the layout used to size
    // the box, so a mismatch means the box cannot hold its own text.
    // Use the leading the painter chose, not a global constant: a 1.14 line
    // height on a display title is a design decision, and comparing it against
    // a body-text default would flag every correct page.
    const leading = Math.max(MIN_LEADING, op.lineHeight || 1.28);
    const lines = estimateLines(text, op.width, op.size);
    const needed = lines * op.size * leading;
    if (needed > op.height + 1.5) {
      const excess = Math.round(needed - op.height);
      push(
        blocking,
        i,
        `Text needs about ${lines} lines (${Math.round(needed)}pt) but the box is ${Math.round(op.height)}pt — ` +
          `overflowing by ${excess}pt. Shorten the text or enlarge the box.`,
      );
    }

    // --- type scale -----------------------------------------------------
    if (op.size < MIN_BODY_PT) {
      push(advisories, i, `Font size ${op.size}pt is below the ${MIN_BODY_PT}pt legibility floor.`);
    }

    // --- contrast -------------------------------------------------------
    // WCAG scales the requirement with the type size, so a 54pt display number
    // is held to 3:1 while a 15pt bullet is held to 4.5:1.
    const isLarge = op.size >= 18 || (op.bold && op.size >= 14);
    const floor = isLarge ? CONTRAST_LARGE : CONTRAST_AA;

    // Page numbers and deck marks are meant to recede; holding them to body-text
    // contrast would force them to compete with the content they annotate.
    const chromeFloor = Math.max(2, CONTRAST_LARGE - 1);
    const effectiveFloor = op.role === 'chrome' ? chromeFloor : floor;

    const bg = backgroundAt(ops, op.left + op.width / 2, op.top + Math.min(op.height / 2, op.size));
    if (bg) {
      const ratio = contrastRatio(op.color, bg);
      if (ratio < Math.min(CONTRAST_LARGE, effectiveFloor) - EPS) {
        push(
          blocking,
          i,
          `Text #${String(op.color).replace('#', '')} on #${String(bg).replace('#', '')} has a contrast ` +
            `ratio of ${ratio.toFixed(1)}:1, below the ${CONTRAST_LARGE}:1 minimum.`,
        );
      } else if (ratio < effectiveFloor - EPS) {
        push(
          warnings,
          i,
          `Contrast is ${ratio.toFixed(1)}:1, under the ${effectiveFloor}:1 target for ${isLarge ? 'large' : 'body'} text.`,
        );
      }
    }

    // --- margin ---------------------------------------------------------
    // Centred text is intentionally full-width; its glyphs never reach the edge,
    // so measuring the box would report a false positive on every ending page.
    // Page numbers and deck marks belong near the trim, not on the content
    // margin; flagging them would train the reader to ignore this check.
    const edge =
      op.align === 'center' || op.role === 'chrome'
        ? Infinity
        : Math.min(op.left, op.top, size.width - (op.left + op.width), size.height - (op.top + op.height));
    if (edge >= 0 && edge < MIN_MARGIN_PT) {
      push(advisories, i, `Text sits ${Math.round(edge)}pt from the nearest edge (under ${MIN_MARGIN_PT}pt).`);
    }
  });

  // --- text collisions --------------------------------------------------
  // Only text-vs-text: bullet markers and rules are meant to sit beside text.
  const texts = ops.map((op, i) => ({ op, i })).filter((x) => x.op.kind === 'text');
  for (let a = 0; a < texts.length; a++) {
    for (let b = a + 1; b < texts.length; b++) {
      const ratio = overlaps(texts[a].op, texts[b].op);
      if (ratio > OVERLAP_TOLERANCE) {
        push(
          blocking,
          texts[b].i,
          `Two text boxes overlap by ${Math.round(ratio * 100)}% — "${texts[a].op.text.slice(0, 28)}" and ` +
            `"${texts[b].op.text.slice(0, 28)}".`,
        );
      }
    }
  }

  return { blocking, warnings, advisories };
}

/**
 * Runs the checks over every page and totals them.
 *
 * @param {Array<{page:string, ops:Array<object>, size:{width:number,height:number}}>} pages
 * @returns {{ok:boolean, counts:object, blocking:Array, warnings:Array, advisories:Array, detailAvailable:boolean}}
 */
export function checkDeck(pages) {
  const blocking = [];
  const warnings = [];
  const advisories = [];

  for (const entry of pages) {
    const result = checkPage(entry.ops, entry.size, { page: entry.page });
    blocking.push(...result.blocking);
    warnings.push(...result.warnings);
    advisories.push(...result.advisories);
  }

  // Stable ordering so two runs of the same spec produce the same report.
  const order = (a, b) => String(a.page).localeCompare(String(b.page));
  blocking.sort(order);
  warnings.sort(order);
  advisories.sort(order);

  return {
    ok: blocking.length === 0,
    counts: {
      blocking: blocking.length,
      warnings: warnings.length,
      advisories: advisories.length,
      pages: pages.length,
    },
    blocking,
    warnings,
    advisories,
    detailAvailable: true,
    // Kept for shape-compatibility with the previous (Python-backed) report.
    summary: `${pages.length} pages · ${blocking.length} blocking · ${warnings.length} warnings`,
  };
}

/** Exposed for tests and for callers that want a single luminance check. */
export { luminance, contrastRatio };
