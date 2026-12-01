/**
 * Canvas preview renderer for the display list produced by paint.js.
 *
 * Shares its input with every other renderer, so the preview cannot drift from
 * the real output — it is the same layout maths, a different backend.
 *
 * Charts and tables are expanded into rectangles and text by fallbacks.js, which
 * is also what the Office.js renderer does, so the thumbnail shows the same
 * picture the export will contain rather than an idealised one.
 */

import { expandOp } from './fallbacks.js';

/** #RRGGBB + alpha -> rgba() string. */
function withAlpha(color, transparency = 0) {
  const c = String(color || '#000000').replace('#', '');
  const r = parseInt(c.slice(0, 2), 16) || 0;
  const g = parseInt(c.slice(2, 4), 16) || 0;
  const b = parseInt(c.slice(4, 6), 16) || 0;
  return `rgba(${r},${g},${b},${1 - (transparency || 0)})`;
}

/** Rounded-rect path, with a manual fallback for older canvas engines. */
function path_rr(ctx, x, y, w, h, r) {
  const radius = Math.max(0, Math.min(r, w / 2, h / 2));
  ctx.beginPath();
  if (radius < 0.5) {
    ctx.rect(x, y, w, h);
    return;
  }
  if (typeof ctx.roundRect === 'function') {
    ctx.roundRect(x, y, w, h, radius);
    return;
  }
  ctx.moveTo(x + radius, y);
  ctx.lineTo(x + w - radius, y);
  ctx.arcTo(x + w, y, x + w, y + radius, radius);
  ctx.lineTo(x + w, y + h - radius);
  ctx.arcTo(x + w, y + h, x + w - radius, y + h, radius);
  ctx.lineTo(x + radius, y + h);
  ctx.arcTo(x, y + h, x, y + h - radius, radius);
  ctx.lineTo(x, y + radius);
  ctx.arcTo(x, y, x + radius, y, radius);
  ctx.closePath();
}

/** Applies an op's shadow to the context, in points. */
function applyShadow(ctx, shadow, scale) {
  if (!shadow) {
    ctx.shadowColor = 'transparent';
    ctx.shadowBlur = 0;
    ctx.shadowOffsetY = 0;
    return;
  }
  ctx.shadowColor = `rgba(0,0,0,${shadow.opacity ?? 0.12})`;
  // Canvas blur is roughly twice the OOXML value at the same visual weight.
  ctx.shadowBlur = (shadow.blur || 10) * scale * 0.9;
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = (shadow.offset || 0) * scale;
}

/**
 * @param {CanvasRenderingContext2D} ctx
 * @param {Array<object>} ops display list
 * @param {{width:number,height:number}} size slide size in points
 * @param {number} scale pixels per point
 * @param {{accent?:string, body?:string, border?:string}} [theme] for expansions
 */
export function drawOpsToCanvas(ctx, ops, size, scale, theme = {}) {
  ctx.save();
  ctx.clearRect(0, 0, size.width * scale, size.height * scale);
  ctx.scale(scale, scale);
  ctx.textBaseline = 'top';
  ctx.shadowColor = 'transparent';

  const flat = [];
  for (const op of ops) flat.push(...expandOp(op, theme));

  for (const op of flat) {
    if (op.kind === 'rect') {
      applyShadow(ctx, op.shadow, scale);
      path_rr(ctx, op.left, op.top, op.width, op.height, op.radius || 0);
      if (op.color) {
        ctx.fillStyle = withAlpha(op.color, op.transparency);
        ctx.fill();
      }
      // Stroke after clearing the shadow, or the outline is drawn twice.
      ctx.shadowColor = 'transparent';
      if (op.stroke && op.stroke.width > 0) {
        ctx.strokeStyle = withAlpha(op.stroke.color, op.stroke.transparency);
        ctx.lineWidth = op.stroke.width;
        ctx.stroke();
      }
      continue;
    }

    if (op.kind === 'ellipse') {
      applyShadow(ctx, op.shadow, scale);
      ctx.beginPath();
      ctx.ellipse(
        op.left + op.width / 2,
        op.top + op.height / 2,
        Math.max(0.5, op.width / 2),
        Math.max(0.5, op.height / 2),
        0,
        0,
        Math.PI * 2,
      );
      if (op.color) {
        ctx.fillStyle = withAlpha(op.color, op.transparency);
        ctx.fill();
      }
      ctx.shadowColor = 'transparent';
      if (op.stroke && op.stroke.width > 0) {
        ctx.strokeStyle = withAlpha(op.stroke.color, op.stroke.transparency);
        ctx.lineWidth = op.stroke.width;
        ctx.stroke();
      }
      continue;
    }

    if (op.kind !== 'text') continue;

    ctx.shadowColor = 'transparent';
    const style = `${op.italic ? 'italic ' : ''}${op.bold ? '600 ' : ''}${op.size}px -apple-system, "PingFang SC", "Helvetica Neue", sans-serif`;
    ctx.font = style;
    ctx.fillStyle = op.color;

    const align = op.align === 'center' ? 'center' : op.align === 'right' ? 'right' : 'left';
    ctx.textAlign = align;
    const x = align === 'center' ? op.left + op.width / 2 : align === 'right' ? op.left + op.width : op.left;

    const lineHeight = op.size * (op.lineHeight || 1.28);
    const lines = wrapLines(ctx, op.text, op.width);

    if (op.tracking) {
      // Modern Chrome supports letterSpacing; older engines simply tighten less.
      try {
        ctx.letterSpacing = `${op.tracking}px`;
        ctx.font = style;
      } catch {
        /* optional */
      }
    } else {
      try {
        ctx.letterSpacing = '0px';
      } catch {
        /* optional */
      }
    }

    lines.forEach((line, i) => {
      if (line) ctx.fillText(line, x, op.top + i * lineHeight);
    });
  }

  ctx.restore();
}

/** Greedy wrap that handles CJK (break anywhere) and latin (break on spaces). */
export function wrapLines(ctx, text, maxWidth) {
  const out = [];
  for (const paragraph of String(text ?? '').split('\n')) {
    if (paragraph === '') {
      out.push('');
      continue;
    }
    let line = '';
    const tokens = paragraph.match(/[\u3000-\u9fff\uff00-\uffef]|[^\s\u3000-\u9fff\uff00-\uffef]+|\s+/g) || [];
    for (const tok of tokens) {
      const candidate = line + tok;
      if (line && ctx.measureText(candidate).width > maxWidth) {
        out.push(line.replace(/\s+$/, ''));
        line = tok.replace(/^\s+/, '');
      } else {
        line = candidate;
      }
    }
    out.push(line.replace(/\s+$/, ''));
  }
  return out.length ? out : [''];
}
