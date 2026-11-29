/**
 * Canvas preview renderer for the display list produced by paint.js.
 *
 * Shares its input with the PowerPoint renderer, so the preview cannot drift
 * from the real output — it is the same layout maths, a different backend.
 */

/** #RRGGBB + alpha -> rgba() string. */
function withAlpha(color, transparency = 0) {
  const c = String(color || '#000000').replace('#', '');
  const r = parseInt(c.slice(0, 2), 16) || 0;
  const g = parseInt(c.slice(2, 4), 16) || 0;
  const b = parseInt(c.slice(4, 6), 16) || 0;
  return `rgba(${r},${g},${b},${1 - (transparency || 0)})`;
}

/**
 * @param {CanvasRenderingContext2D} ctx
 * @param {Array<object>} ops display list
 * @param {{width:number,height:number}} size slide size in points
 * @param {number} scale pixels per point
 */
export function drawOpsToCanvas(ctx, ops, size, scale) {
  ctx.save();
  ctx.clearRect(0, 0, size.width * scale, size.height * scale);
  ctx.scale(scale, scale);
  ctx.textBaseline = 'top';

  for (const op of ops) {
    if (op.kind === 'rect') {
      ctx.fillStyle = withAlpha(op.color, op.transparency);
      ctx.fillRect(op.left, op.top, op.width, op.height);
      continue;
    }

    ctx.fillStyle = op.color;
    ctx.font = `${op.bold ? '600 ' : ''}${op.size}px -apple-system, "PingFang SC", "Helvetica Neue", sans-serif`;

    const align = op.align === 'center' ? 'center' : op.align === 'right' ? 'right' : 'left';
    ctx.textAlign = align;
    const x = align === 'center' ? op.left + op.width / 2 : align === 'right' ? op.left + op.width : op.left;

    const lineHeight = op.size * 1.45;
    wrapLines(ctx, op.text, op.width).forEach((line, i) => {
      ctx.fillText(line, x, op.top + i * lineHeight);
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
