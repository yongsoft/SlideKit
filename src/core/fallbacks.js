/**
 * Faithful fallbacks for ops that only some renderers can draw natively.
 *
 * PowerPoint has real charts and tables. Office.js, canvas and SVG do not, so
 * those renderers expand a `chart` or `table` op into the primitives they *can*
 * draw: rectangles and text.
 *
 * The point is parity. A preview that showed a pie chart while the export wrote
 * a bar chart would be the exact failure this codebase is built to avoid, so
 * the vocabulary only admits chart types that expand into the same picture
 * everywhere. `column` and `bar` qualify; pie does not, so it is not offered.
 */

import { rect, text, line } from '../features/ops.js';

/** Interior padding of a chart's plot area, in points. */
const PAD = { top: 10, right: 10, bottom: 26, left: 34 };

const niceCeil = (v) => {
  if (!Number.isFinite(v) || v <= 0) return 1;
  const mag = 10 ** Math.floor(Math.log10(v));
  const norm = v / mag;
  const step = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10;
  return step * mag;
};

/**
 * Expands a chart op into bars, axis labels and an optional value column.
 *
 * @param {object} op chart op from ops.js
 * @param {{grid?:string, muted?:string}} [theme] colours for chrome
 * @returns {Array<object>} ops that draw the same data
 */
export function chartToOps(op, theme = {}) {
  const out = [];
  const labels = op.data?.labels || [];
  const series = op.data?.series || [];
  if (!labels.length || !series.length) return out;

  const grid = theme.grid || '#E4E8EE';
  const muted = theme.muted || '#8A919D';
  const colors = op.colors.length ? op.colors : [theme.accent || '#2F6FED'];

  const plot = {
    left: op.left + PAD.left,
    top: op.top + PAD.top,
    width: Math.max(20, op.width - PAD.left - PAD.right),
    height: Math.max(20, op.height - PAD.top - PAD.bottom),
  };

  const all = series.flatMap((s) => s.values);
  const max = niceCeil(Math.max(...all, 0));
  const labelSize = Math.max(8, Math.round(op.height * 0.055));

  if (op.type === 'bar') {
    // One row per label, one segment per series.
    const rowH = plot.height / labels.length;
    const segH = Math.max(4, (rowH * 0.62) / series.length);

    labels.forEach((label, i) => {
      const rowTop = plot.top + i * rowH;
      out.push(
        text({
          text: label,
          left: op.left,
          top: rowTop + rowH / 2 - labelSize * 0.7,
          width: PAD.left - 4,
          height: labelSize * 1.4,
          size: labelSize,
          color: muted,
          align: 'right',
          font: op.font,
        }),
      );
      series.forEach((s, si) => {
        const v = s.values[i] || 0;
        const w = (v / max) * plot.width;
        out.push(
          rect({
            left: plot.left,
            top: rowTop + rowH * 0.19 + si * segH,
            width: w,
            height: segH,
            color: colors[si % colors.length],
            radius: 2,
          }),
        );
        if (op.showValues) {
          out.push(
            text({
              text: String(v),
              left: plot.left + w + 4,
              top: rowTop + rowH * 0.19 + si * segH - 1,
              width: 46,
              height: segH + 2,
              size: labelSize,
              color: muted,
              font: op.font,
            }),
          );
        }
      });
    });
    return out;
  }

  // column: one column per label, one bar per series inside it.
  const baseY = plot.top + plot.height;
  const slot = plot.width / labels.length;

  // Three horizontal gridlines, including the baseline.
  for (const frac of [0, 0.5, 1]) {
    const y = baseY - plot.height * frac;
    out.push(line({ x1: plot.left, y1: y, x2: plot.left + plot.width, y2: y, color: grid, width: 1 }));
  }

  const barW = Math.max(4, (slot * 0.56) / series.length);

  labels.forEach((label, i) => {
    const slotLeft = plot.left + i * slot;
    series.forEach((s, si) => {
      const v = s.values[i] || 0;
      const h = max ? (v / max) * plot.height : 0;
      const left = slotLeft + (slot - barW * series.length) / 2 + si * barW;
      out.push(
        rect({
          left,
          top: baseY - h,
          width: barW,
          height: Math.max(1, h),
          color: colors[si % colors.length],
          radius: 2,
        }),
      );
      if (op.showValues) {
        out.push(
          text({
            text: String(v),
            left: left - barW * 0.4,
            top: baseY - h - labelSize * 1.5,
            width: barW * 1.8,
            height: labelSize * 1.4,
            size: labelSize,
            color: muted,
            align: 'center',
            font: op.font,
          }),
        );
      }
    });

    out.push(
      text({
        text: label,
        left: slotLeft,
        top: baseY + 5,
        width: slot,
        height: labelSize * 1.6,
        size: labelSize,
        color: muted,
        align: 'center',
        font: op.font,
      }),
    );
  });

  return out;
}

/**
 * Expands a table op into a grid of cells.
 *
 * PowerPoint gets a native table; everyone else gets rectangles and text with
 * the same alignment and striping, so the preview is a true picture of the file.
 *
 * @param {object} op table op from ops.js
 * @param {{border?:string, headerText?:string, body?:string, stripe?:string}} [theme]
 */
export function tableToOps(op, theme = {}) {
  const out = [];
  const cols = op.columns.length;
  if (!cols) return out;

  const border = theme.border || '#DDE3EA';
  const headerFill = op.headerColor || theme.accent || '#2F6FED';
  const headerText = op.headerTextColor || '#FFFFFF';
  const bodyFill = op.bodyColor || '#FFFFFF';
  const textColor = op.textColor || theme.body || '#1A1D23';
  const stripe = op.stripeColor || theme.stripe || null;

  const rowsTotal = op.rows.length + 1;
  const rowH = op.height ? op.height / rowsTotal : Math.round(op.fontSize * 2.1);
  const colW = op.width / cols;
  const cellPad = Math.max(4, Math.round(op.fontSize * 0.42));

  const cell = (value, r, c, isHeader) => {
    const left = op.left + c * colW;
    const top = op.top + r * rowH;

    const fill = isHeader ? headerFill : stripe && r % 2 === 0 ? stripe : bodyFill;
    out.push(rect({ left, top, width: colW, height: rowH, color: fill }));

    out.push(
      text({
        text: String(value ?? ''),
        left: left + cellPad,
        top: top + Math.max(0, (rowH - op.fontSize * 1.3) / 2),
        width: colW - cellPad * 2,
        height: op.fontSize * 1.4,
        size: op.fontSize,
        bold: isHeader,
        color: isHeader ? headerText : textColor,
        font: op.font,
        lineHeight: 1.2,
      }),
    );
  };

  // Header row, then body rows.
  op.columns.forEach((c, ci) => cell(c, 0, ci, true));
  op.rows.forEach((row, ri) => row.forEach((v, ci) => cell(v, ri + 1, ci, false)));

  // Hairlines on top of the fills, so the grid reads as a table rather than
  // as a stack of coloured bands.
  for (let r = 0; r <= rowsTotal; r++) {
    const y = op.top + r * rowH;
    out.push(line({ x1: op.left, y1: y, x2: op.left + op.width, y2: y, color: border, width: 1 }));
  }
  for (let c = 0; c <= cols; c++) {
    const x = op.left + c * colW;
    out.push(line({ x1: x, y1: op.top, x2: x, y2: op.top + rowH * rowsTotal, color: border, width: 1 }));
  }

  return out;
}

/**
 * Expands any op a renderer cannot draw natively.
 * Returns the op itself when it is already primitive.
 */
export function expandOp(op, theme) {
  if (op.kind === 'chart') return chartToOps(op, theme);
  if (op.kind === 'table') return tableToOps(op, theme);
  return [op];
}
