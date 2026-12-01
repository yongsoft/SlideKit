/**
 * The design system: tokens plus the composite pieces every page reuses.
 *
 * layout (`paint.js`) decides *what goes where*; this file decides *how it
 * looks*. Splitting them means a template's character lives in one place —
 * change RADIUS here and every card, chip and marker follows.
 *
 * Three rules the system enforces, because violating any of them is what makes
 * a generated deck read as machine-made:
 *
 *   1. **No accent stripes.** A vertical or horizontal bar used as decoration
 *      (rather than as a rule between two blocks of content) is the single most
 *      recognisable "AI slide" tell. Depth comes from tint and shadow instead.
 *   2. **Dominance, not equality.** One field carries 60-70% of the visual
 *      weight, one supports it, one sharp accent appears sparingly.
 *   3. **One motif, repeated.** The motif is a rounded panel with a hairline
 *      border and a soft shadow. It appears on cards, stat callouts and quote
 *      blocks so a deck reads as one system rather than six unrelated layouts.
 */

import { rect, ellipse, text, line } from './ops.js';

/** Corner radii, in points. */
export const RADIUS = {
  panel: 12,
  card: 10,
  chip: 6,
  pill: 999,
};

/** Gaps and margins, in points, derived from the slide rather than fixed. */
export const rhythm = (m) => ({
  gap: Math.round(m.width * 0.022),
  gutter: Math.round(m.width * 0.03),
  margin: m.margin,
  contentWidth: m.contentWidth,
});

/* ---------- colour helpers ---------- */

const clamp = (v) => Math.max(0, Math.min(255, Math.round(v)));

const parse = (hex) => {
  const c = String(hex || '000000').replace('#', '');
  return [parseInt(c.slice(0, 2), 16) || 0, parseInt(c.slice(2, 4), 16) || 0, parseInt(c.slice(4, 6), 16) || 0];
};

/** Every op colour in the codebase is `#RRGGBB`; keep derived colours matching. */
const toHex = (rgb) => '#' + rgb.map((v) => clamp(v).toString(16).padStart(2, '0')).join('').toUpperCase();

/** Mixes `amount` (0..1) of `to` into `from`. */
export function mix(from, to, amount) {
  const a = parse(from);
  const b = parse(to);
  const t = Math.max(0, Math.min(1, amount));
  return toHex(a.map((v, i) => v * (1 - t) + b[i] * t));
}

/** Weighted mix of two colours, in 8-bit sRGB. */
export const between = mix;

/** WCAG relative luminance, 0 (black) .. 1 (white). */
export function luminance(color) {
  const [r, g, b] = parse(color).map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** WCAG contrast ratio, 1 .. 21. */
export function contrast(a, b) {
  const la = luminance(a);
  const lb = luminance(b);
  const [hi, lo] = la >= lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}

const isDarkColor = (c) => luminance(c) < 0.4;

/**
 * Pushes a colour toward black or white until it reaches a contrast target on
 * the given background.
 *
 * This is the guard that keeps the palette honest across 44 presets: a brand
 * accent is picked to look right somewhere, not on every field it will later be
 * placed against. Mixing toward the opposite end of the scale is the least
 * disruptive way to keep the hue recognisable while making the text legible.
 *
 * @param {string} bg the colour the text will sit on
 * @param {string} color the preferred ink
 * @param {number} target WCAG ratio to reach
 */
export function ensureContrast(bg, color, target = 4.5) {
  if (contrast(color, bg) >= target) return color;

  // Try both directions and keep whichever gets closer. Choosing by "is the
  // background dark" fails near the threshold: a mid-tone like #4DA3FF needs
  // dark ink, but its luminance reads as "dark background" and the naive check
  // would push the text to white, which is worse.
  const candidates = ['#000000', '#FFFFFF'].map((toward) => {
    let best = color;
    let bestRatio = contrast(color, bg);
    for (let step = 1; step <= 24; step++) {
      const c = mix(color, toward, step / 24);
      const r = contrast(c, bg);
      if (r > bestRatio) {
        best = c;
        bestRatio = r;
      }
      if (r >= target) return { color: c, ratio: r, reached: true };
    }
    return { color: best, ratio: bestRatio, reached: false };
  });

  const hit = candidates.find((c) => c.reached);
  if (hit) return hit.color;
  // Nothing reached the target: return the higher-contrast option rather than
  // pretending the problem is solved.
  return candidates.sort((a, b) => b.ratio - a.ratio)[0].color;
}

/**
 * The brand colour, adjusted to be readable as small text on a field.
 * Eyebrows and labels are 9-10pt, so they need the body-text target.
 */
export const labelColor = (fieldBg, accent, target = 4.6) => ensureContrast(fieldBg, accent, target);

/**
 * A wash of the accent over the background.
 *
 * This is what replaces gradients: pptxgenjs drops `gradFill` silently, so a
 * "gradient" would work in the preview and vanish in the export. A single
 * derived tint is honest in all four renderers.
 */
export const tint = (palette, amount = 0.1) =>
  mix(palette.bg, palette.accent, amount);

/** A hairline that reads as a border on light and dark backgrounds alike. */
export const hairline = (palette) => mix(palette.bg, palette.title, 0.14);

/**
 * Muted text: quieter than body, but still readable.
 *
 * A fixed mix produced 3.2:1 on some presets, which is below every threshold —
 * so the mix is used as a starting point and then pulled back if needed.
 */
export function muted(palette) {
  const candidate = mix(palette.body, palette.bg, 0.34);
  return ensureContrast(palette.bg, candidate, 4.6);
}

/* ---------- page furniture ---------- */

/**
 * The background: a full-bleed field plus the motif's decorative geometry.
 *
 * The decorations are large, very translucent ellipses pushed past the edges.
 * They give the flat colour field depth that a gradient would, using only
 * features every renderer supports.
 *
 * @param {object} tpl
 * @param {object} m metrics from metricsFor()
 * @param {{variant?:'light'|'dark'|'accent', decoration?:boolean}} [opts]
 */
export function pageField(tpl, m, opts = {}) {
  const variant = opts.variant || 'light';
  const fp = fieldPalette(tpl, variant);
  const p = tpl.palette;
  const bg = fp.bg;

  const ops = [rect({ left: 0, top: 0, width: m.width, height: m.height, color: bg })];

  if (opts.decoration === false) return ops;

  // Two offset discs: one bleeding off the top-right, one off the bottom-left.
  // Sized as fractions of the slide so 4:3 does not crop them oddly.
  const r1 = m.height * 0.82;
  ops.push(
    ellipse({
      left: m.width - r1 * 0.62,
      top: -r1 * 0.46,
      width: r1,
      height: r1,
      color: variant === 'light' ? p.accent : fp.accent,
      transparency: variant === 'accent' ? 0.9 : 0.93,
      role: 'decoration',
    }),
  );

  const r2 = m.height * 0.6;
  ops.push(
    ellipse({
      left: -r2 * 0.5,
      top: m.height - r2 * 0.52,
      width: r2,
      height: r2,
      color: variant === 'light' ? p.accent : fp.accent,
      transparency: variant === 'accent' ? 0.88 : 0.95,
      role: 'decoration',
    }),
  );

  return ops;
}

/**
 * The palette for a given field, not for the template.
 *
 * This is the fix for a bug class that only showed up across all 44 presets: a
 * template's accent is chosen to work on its own background, so putting that
 * accent on a deliberately dark section field made it unreadable (1.6:1 on
 * Executive Gray). Every page must ask for the palette that suits the field it
 * is painting, never reuse the template's directly.
 *
 * @param {object} tpl
 * @param {'light'|'dark'|'accent'} [variant]
 * @returns {{bg:string, surface:string, title:string, body:string, accent:string, onAccent:string, dark:boolean}}
 */
export function fieldPalette(tpl, variant = 'light') {
  const p = tpl.palette;
  if (variant === 'accent') {
    // A field of the brand colour: text has to be the colour chosen to sit on it.
    // A brand colour used as a full field is the hardest case: white on an
    // orange is only 3.0:1, which is legal for display type but looks muddy.
    // The ink is lifted until it is comfortably readable instead.
    const title = ensureContrast(p.accent, p.onAccent, 4.6);
    return {
      bg: p.accent,
      surface: mix(p.accent, p.onAccent, 0.14),
      title,
      body: ensureContrast(p.accent, mix(p.onAccent, p.accent, 0.26), 4.6),
      accent: title,
      onAccent: p.accent,
      dark: isDarkColor(p.accent),
    };
  }

  if (variant === 'dark') {
    // Keep a dark template's own background so its character survives; darken a
    // light one to the near-black this variant promises.
    const bg = isDarkColor(p.bg) ? p.bg : mix(p.bg, '#000000', 0.88);
    const title = '#FFFFFF';
    const body = mix('#FFFFFF', p.bg, 0.24);

    // An accent that only works on white is lifted until it works here too.
    const accent = contrast(p.accent, bg) >= 3 ? p.accent : mix(p.accent, '#FFFFFF', 0.52);

    return {
      bg,
      surface: mix(bg, '#FFFFFF', 0.1),
      title,
      body,
      accent,
      onAccent: isDarkColor(accent) ? '#FFFFFF' : bg,
      dark: true,
    };
  }

  return { ...p, dark: Boolean(tpl.dark) };
}

/** The field colour a variant paints, without generating ops. */
export function fieldColor(tpl, variant = 'light') {
  return fieldPalette(tpl, variant).bg;
}

/**
 * The eyebrow: a short, letter-spaced label above a title.
 *
 * It carries the section name, which is how a reader keeps their place without
 * yet another rule under the title.
 */
export function eyebrow(tpl, m, label, top, opts = {}) {
  const color = opts.color || tpl.palette.accent;
  const size = Math.max(9, Math.round(m.height * 0.019));
  return text({
    text: String(label || '').toUpperCase(),
    left: opts.left ?? m.margin,
    top,
    width: opts.width ?? m.contentWidth,
    height: size * 1.6,
    size,
    bold: true,
    tracking: size * 0.16,
    color,
    font: tpl.fontLatin,
    align: opts.align || 'left',
  });
}

/** Page number, bottom-right, small and muted. */
export function folio(tpl, m, index, opts = {}) {
  if (!index) return null;
  const size = Math.max(9, Math.round(m.height * 0.018));
  const color = opts.color || muted(tpl.palette);
  const pad = Math.round(m.height * 0.035);
  return text({
    text: String(index).padStart(2, '0'),
    left: m.width - m.margin - 40,
    top: m.height - pad - size,
    width: 40,
    height: size * 1.4,
    size,
    color,
    align: 'right',
    font: tpl.fontLatin,
    role: 'chrome',
  });
}

/** A small mark in the corner: the deck's own identity, not decoration. */
export function deckMark(tpl, m, label, opts = {}) {
  const size = Math.max(9, Math.round(m.height * 0.017));
  const pad = Math.round(m.height * 0.035);
  return text({
    text: String(label || 'SLIDEKIT').toUpperCase(),
    left: m.margin,
    top: m.height - pad - size,
    width: m.contentWidth * 0.5,
    height: size * 1.4,
    size,
    bold: true,
    tracking: size * 0.14,
    color: opts.color || muted(tpl.palette),
    font: tpl.fontLatin,
    role: 'chrome',
  });
}

/**
 * A panel: the deck's single motif.
 *
 * Rounded, hairline-bordered, softly shadowed. Never a stripe, never a
 * gradient — the depth is the shadow, the separation is the border.
 */
export function panel(tpl, o) {
  return rect({
    left: o.left,
    top: o.top,
    width: o.width,
    height: o.height,
    color: o.color || tpl.palette.surface,
    radius: o.radius ?? RADIUS.panel,
    transparency: o.transparency || 0,
    shadow: o.shadow === null ? null : o.shadow || 'card',
    stroke: o.stroke === null ? null : o.stroke || { color: hairline(tpl.palette), width: 0.75 },
  });
}

/** A thin rule used *between* content blocks, never as decoration. */
export function divider(tpl, o) {
  return line({
    x1: o.left,
    y1: o.top,
    x2: o.left + o.width,
    y2: o.top,
    color: o.color || hairline(tpl.palette),
    width: o.width_ || 1,
    transparency: o.transparency || 0,
    role: 'decoration',
  });
}

/**
 * A numbered or lettered marker: a filled rounded square holding a glyph.
 *
 * Used for step numbers and stat ranks. Squares with generous radius read as
 * deliberate; circles at small sizes look like bullets.
 */
export function marker(tpl, o) {
  const size = o.size || 26;
  const fill = o.color || tpl.palette.accent;
  // The glyph sits on the marker's own fill, which is often a mid-tone brand
  // colour where the template's `onAccent` only reaches 3:1 — below what a
  // 12pt numeral needs. Contrast is resolved against the fill, not the slide.
  const glyph = ensureContrast(fill, o.textColor || tpl.palette.onAccent, 4.6);

  return [
    rect({
      left: o.left,
      top: o.top,
      width: size,
      height: size,
      color: fill,
      radius: Math.round(size * 0.3),
      transparency: o.transparency || 0,
    }),
    text({
      text: String(o.label ?? ''),
      left: o.left,
      top: o.top + size * 0.16,
      width: size,
      height: size * 0.7,
      size: Math.round(size * 0.44),
      bold: true,
      color: glyph,
      align: 'center',
      font: tpl.fontLatin,
    }),
  ];
}

/**
 * A stat callout: a large number with a small label beneath.
 *
 * The size contrast is the point — 54pt against 12pt is what makes a number read
 * as evidence rather than as a paragraph.
 */
export function stat(tpl, o) {
  const numberSize = o.numberSize || Math.round(o.height * 0.46);
  const labelSize = o.labelSize || Math.max(10, Math.round(numberSize * 0.24));
  const ops = [
    text({
      text: String(o.value ?? ''),
      left: o.left,
      top: o.top,
      width: o.width,
      height: numberSize * 1.16,
      size: numberSize,
      bold: true,
      color: o.color || tpl.palette.accent,
      align: o.align || 'left',
      font: tpl.fontLatin,
      lineHeight: 1.1,
    }),
    text({
      text: String(o.label ?? ''),
      left: o.left,
      top: o.top + numberSize * 1.2,
      width: o.width,
      height: labelSize * 2.6,
      size: labelSize,
      color: o.labelColor || tpl.palette.body,
      align: o.align || 'left',
      font: tpl.fontBody,
      lineHeight: 1.3,
    }),
  ];
  if (o.note) {
    ops.push(
      text({
        text: String(o.note),
        left: o.left,
        top: o.top + numberSize * 1.2 + labelSize * 2.7,
        width: o.width,
        height: labelSize * 1.8,
        size: Math.round(labelSize * 0.86),
        color: o.labelColor || muted(tpl.palette),
        align: o.align || 'left',
        font: tpl.fontBody,
      }),
    );
  }
  return ops;
}
