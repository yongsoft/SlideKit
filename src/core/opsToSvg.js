/**
 * Display list -> SVG.
 *
 * Third renderer alongside PowerPoint shapes and canvas. This one exists so the
 * pages SlideKit already knows how to lay out can be compiled by ppt-master
 * (svg_to_pptx.py) into high-fidelity native DrawingML.
 *
 * SVG has no automatic text wrapping, so lines are broken here using the same
 * CJK/latin width heuristic as the other renderers.
 */

const escapeXml = (s) =>
  String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');

/** Approximate advance width of one character, in em. */
function charWidth(ch) {
  if (/[\u3000-\u9fff\uff00-\uffef]/.test(ch)) return 1;
  if (/[iIlj.,:;'!|]/.test(ch)) return 0.28;
  if (/[mwMW]/.test(ch)) return 0.85;
  if (/[A-Z]/.test(ch)) return 0.68;
  return 0.52;
}

/** Greedy wrap using measured character advances. */
export function wrapText(text, maxWidthPt, fontPt) {
  const out = [];
  for (const paragraph of String(text ?? '').split('\n')) {
    if (paragraph === '') {
      out.push('');
      continue;
    }
    let line = '';
    let width = 0;
    for (const ch of paragraph) {
      const w = charWidth(ch) * fontPt;
      if (line && width + w > maxWidthPt) {
        out.push(line);
        line = ch;
        width = w;
      } else {
        line += ch;
        width += w;
      }
    }
    out.push(line);
  }
  return out.length ? out : [''];
}

/**
 * ppt-master's converter accepts only a closed set of text properties:
 * font-family, font-size, font-weight, font-style, text-anchor,
 * letter-spacing, text-decoration, baseline-shift.
 *
 * `dominant-baseline` and `white-space` are explicitly rejected, so vertical
 * placement is done with explicit per-line `y` attributes instead. SVG's
 * default baseline sits about 0.8em below the visual top of a line, which is
 * what CAP_HEIGHT_RATIO compensates for.
 */
const CAP_HEIGHT_RATIO = 0.8;

function opToSvg(op) {
  if (op.kind === 'rect') {
    const opacity = op.transparency ? ` opacity="${(1 - op.transparency).toFixed(3)}"` : '';
    return `<rect x="${op.left}" y="${op.top}" width="${op.width}" height="${op.height}" fill="${op.color}"${opacity}/>`;
  }

  const anchor = op.align === 'center' ? 'middle' : op.align === 'right' ? 'end' : 'start';
  const x = op.align === 'center' ? op.left + op.width / 2 : op.align === 'right' ? op.left + op.width : op.left;

  // Keep text as real <text> so it stays editable after compilation.
  const lines = wrapText(op.text, op.width, op.size);
  const lineHeight = op.size * 1.45;
  const firstBaseline = op.top + op.size * CAP_HEIGHT_RATIO;

  const tspans = lines
    .map((line, i) => {
      const y = Math.round((firstBaseline + i * lineHeight) * 100) / 100;
      const lx = Math.round(x * 100) / 100;
      return `<tspan x="${lx}" y="${y}">${escapeXml(line)}</tspan>`;
    })
    .join('');

  const family = escapeXml(op.font || 'PingFang SC');
  const weight = op.bold ? ' font-weight="700"' : '';

  return (
    `<text font-family="${family}" font-size="${op.size}"${weight} fill="${op.color}" ` +
    `text-anchor="${anchor}">${tspans}</text>`
  );
}

/**
 * Renders one page's display list as a standalone SVG document.
 *
 * @param {Array<object>} ops display list from buildPageOps
 * @param {{width:number,height:number}} size
 * @param {{lang?:string}} [opts]
 * @returns {string} SVG markup
 */
export function opsToSvg(ops, size, opts = {}) {
  const lang = opts.lang || 'zh-CN';
  const body = ops.map(opToSvg).join('\n  ');
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size.width}" height="${size.height}" ` +
    `viewBox="0 0 ${size.width} ${size.height}" lang="${escapeXml(lang)}">\n  ${body}\n</svg>`
  );
}

/** Renders many pages at once; index order is preserved by the compiler. */
export function pagesToSvgList(pages, tpl, size, buildPageOps) {
  return pages.map((page, i) => ({
    name: `${String(i + 1).padStart(2, '0')}.svg`,
    svg: opsToSvg(buildPageOps(page, tpl, size), size),
  }));
}
