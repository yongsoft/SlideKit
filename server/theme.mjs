/**
 * Template palette -> OOXML theme.
 *
 * This is the whole point of the pptxgenjs pipeline: instead of baking hex
 * literals into every shape (what an SVG compile does), each colour is written
 * as a *reference* to a theme slot. Change the twelve slots and the deck
 * restyles — which is a thing PowerPoint users actually do via Design > Themes.
 *
 * Slot semantics in OOXML, and how SlideKit's six palette keys map onto them:
 *
 *   dk1 / text1        primary text       <- palette.title
 *   lt1 / background1  slide background   <- palette.bg
 *   dk2 / text2        secondary text     <- palette.body
 *   lt2 / background2  cards, bands       <- palette.surface
 *   accent1            brand colour       <- palette.accent
 *   accent2..6         chart series       <- derived from accent
 *   hlink / folHlink   hyperlinks         <- accent
 *
 * A dark template works without special-casing: lt1 becomes the dark background
 * and dk1 the light text, so text1/background1 keep their meaning.
 */

const HEX6 = /^[0-9A-Fa-f]{6}$/;

/** `#2F6FED` -> `2F6FED`. pptxgenjs corrupts files on a leading hash. */
export function bareHex(color, fallback = '000000') {
  const cleaned = String(color ?? '').trim().replace(/^#/, '');
  return HEX6.test(cleaned) ? cleaned.toUpperCase() : fallback;
}

/** sRGB -> relative luminance per WCAG 2.x, 0 (black) .. 1 (white). */
export function luminance(color) {
  const c = bareHex(color, '000000');
  const channel = (offset) => {
    const v = parseInt(c.slice(offset, offset + 2), 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * channel(0) + 0.7152 * channel(2) + 0.0722 * channel(4);
}

/** WCAG contrast ratio between two colours, 1 .. 21. */
export function contrastRatio(a, b) {
  const la = luminance(a);
  const lb = luminance(b);
  const [hi, lo] = la >= lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}

/** True when a background is dark enough to need light text. */
export function isDark(color) {
  return luminance(color) < 0.4;
}

/** Mixes `amount` (0..1) of `to` into `from`. */
export function mix(from, to, amount) {
  const a = bareHex(from, '000000');
  const b = bareHex(to, 'FFFFFF');
  const t = Math.min(1, Math.max(0, amount));
  const part = (i) =>
    Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t)
      .toString(16)
      .padStart(2, '0');
  return (part(0) + part(2) + part(4)).toUpperCase();
}

/**
 * Derives chart accents from the brand colour.
 *
 * Chart series need to be distinguishable from each other and legible on the
 * background, which one accent cannot do alone. Alternating lighten/darken
 * keeps every series recognisably in the same family.
 */
export function deriveAccents(accent, bg, count = 5) {
  const towards = isDark(bg) ? 'FFFFFF' : '000000';
  const steps = [0.18, 0.34, 0.5, 0.66, 0.8];
  return steps.slice(0, count).map((step, i) => mix(accent, towards, i % 2 === 0 ? step : step * 0.72));
}

/**
 * Builds the twelve OOXML theme slots for a template.
 *
 * @param {object} tpl template preset from src/templates.js
 * @returns {{name:string, colors:Record<string,string>, scheme:Record<string,string>}}
 */
export function themeForTemplate(tpl) {
  const p = tpl?.palette || {};
  const bg = bareHex(p.bg, 'FFFFFF');
  const surface = bareHex(p.surface, mix(bg, isDark(bg) ? 'FFFFFF' : '000000', 0.08));
  const title = bareHex(p.title, isDark(bg) ? 'FFFFFF' : '1A1D23');
  const body = bareHex(p.body, isDark(bg) ? 'C9D2DE' : '5A6270');
  const accent = bareHex(p.accent, '2F6FED');

  // A brand colour that is too close to the background would make every rule
  // and marker invisible; nudge it until it separates.
  const readable =
    contrastRatio(accent, bg) >= 1.6 ? accent : mix(accent, isDark(bg) ? 'FFFFFF' : '000000', 0.35);

  const derived = deriveAccents(readable, bg, 5);

  // pptxgenjs's own scheme names, for `pres.SchemeColor`.
  const scheme = {
    text1: 'tx1',
    text2: 'tx2',
    background1: 'bg1',
    background2: 'bg2',
    accent1: 'accent1',
    accent2: 'accent2',
    accent3: 'accent3',
    accent4: 'accent4',
    accent5: 'accent5',
    accent6: 'accent6',
  };

  return {
    // Kept on the deck so PowerPoint's Design > Themes shows a real name
    // rather than the temp directory the compiler happened to use.
    name: tpl?.name || 'SlideKit',
    colors: {
      dk1: title,
      lt1: bg,
      dk2: body,
      lt2: surface,
      accent1: readable,
      accent2: derived[0],
      accent3: derived[1],
      accent4: derived[2],
      accent5: derived[3],
      accent6: derived[4],
      hlink: readable,
      folHlink: derived[1],
    },
    scheme,
    // Resolved hex, for the places pptxgenjs insists on literal colour.
    resolved: {
      bg,
      surface,
      title,
      body,
      accent: readable,
      onAccent: contrastRatio(readable, 'FFFFFF') >= 4.5 ? 'FFFFFF' : bareHex(p.onAccent, isDark(readable) ? 'FFFFFF' : '000000'),
    },
  };
}

/** The theme object `applyTheme` writes into ppt/theme/theme1.xml. */
export function themeForApply(theme) {
  return { name: theme.name, colors: theme.colors };
}

/**
 * Reverse map: literal hex in the display list -> pptxgenjs scheme name.
 *
 * This is what turns "we wrote the right palette into the theme" into "the deck
 * restyles when the theme changes". The display list only carries hex, because
 * that is what Office.js and canvas need; without this map every shape would
 * still be pinned to a literal colour and Design > Themes would do nothing.
 *
 * Order matters: text roles are inserted last so that a template whose
 * background and title happen to share a hex still resolves text as text.
 *
 * @param {object} tpl template preset
 * @param {ReturnType<typeof themeForTemplate>} theme
 * @returns {Record<string,string>} upper-case hex -> scheme name
 */
export function buildColorMap(tpl, theme) {
  const p = tpl?.palette || {};
  const map = {};

  const put = (hex, slot) => {
    const key = bareHex(hex, '');
    if (key) map[key] = slot;
  };

  // Backgrounds first, so they lose any tie against a text role.
  put(p.bg, 'bg1');
  put(theme?.colors?.lt1, 'bg1');
  put(p.surface, 'bg2');
  put(theme?.colors?.lt2, 'bg2');

  // Text roles.
  put(p.title, 'tx1');
  put(theme?.colors?.dk1, 'tx1');
  put(p.body, 'tx2');
  put(theme?.colors?.dk2, 'tx2');

  // Accent last: it also anchors chart series.
  put(p.accent, 'accent1');
  put(theme?.colors?.accent1, 'accent1');

  return map;
}

/**
 * Resolves a display-list hex to a theme slot when one exists.
 *
 * `onAccent` is deliberately left as a literal: it means "text printed on the
 * brand colour", which is not any single slot — mapping it to lt1 would break
 * on the banded cover where the band is dark and the text light.
 *
 * @param {string} color hex from an op
 * @param {Record<string,string>} [colorMap]
 */
export function schemeOrHex(color, colorMap) {
  const key = bareHex(color, '000000');
  return colorMap?.[key] || key;
}
