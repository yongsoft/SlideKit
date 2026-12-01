/**
 * Writes a real colour scheme into a deck pptxgenjs already produced.
 *
 * pptxgenjs can set the theme's two fonts but hard-codes Office's stock palette,
 * so `schemeClr` references resolve to Office blue and orange until the twelve
 * slots are written into ppt/theme/theme1.xml. This runs as a post-step, after
 * `writeFile()`, because there is no API for it.
 *
 * Everything is validated *before* the buffer is produced: a broken colour or a
 * stray dash style makes PowerPoint offer to repair the deck, and a half-written
 * file is worse than a clear error.
 *
 * Implementation is our own (not copied from any vendor skill) and deliberately
 * narrow: replace the scheme, rename the theme parts, reject anything that is
 * not six hex digits, drop directory entries.
 */

import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);

/** jszip ships with pptxgenjs; resolve it from there so we don't depend on hoisting. */
function loadJSZip() {
  try {
    return require(require.resolve('jszip', { paths: [require.resolve('pptxgenjs')] }));
  } catch {
    return require('jszip');
  }
}

export const THEME_SLOTS = [
  'dk1', 'lt1', 'dk2', 'lt2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
];

const HEX6 = /^[0-9A-Fa-f]{6}$/;
const THEME_PART = 'ppt/theme/theme1.xml';

/** Escapes the little that goes into XML attributes here. */
const xmlAttr = (s) =>
  String(s ?? '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

/**
 * Replaces `<a:clrScheme>` and renames the theme.
 * @param {string} xml contents of theme1.xml
 * @param {{name:string, colors:Record<string,string>}} theme
 */
export function replaceColorScheme(xml, theme) {
  if (!theme?.name) throw new Error('theme.name is required; nothing was written');
  if (!theme.colors) throw new Error('theme.colors is required; nothing was written');

  const missing = THEME_SLOTS.filter((k) => !HEX6.test(String(theme.colors[k] ?? '')));
  if (missing.length) {
    const detail = missing.map((k) => `${k}=${JSON.stringify(theme.colors[k])}`).join(', ');
    throw new Error(
      `theme colours must be six hex digits without "#": ${detail}. Nothing was written.`,
    );
  }

  const name = xmlAttr(theme.name);
  const scheme =
    `<a:clrScheme name="${name}">` +
    THEME_SLOTS.map((k) => `<a:${k}><a:srgbClr val="${String(theme.colors[k]).toUpperCase()}"/></a:${k}>`).join('') +
    '</a:clrScheme>';

  const out = xml
    .replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => scheme)
    // The theme, its colour scheme and its font scheme each carry a name; none
    // should still say "Office" once the deck has an identity.
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_, head) => `${head}${name}"`);

  if (!out.includes(name)) {
    throw new Error(`${THEME_PART} has no <a:clrScheme>; this expects the part pptxgenjs writes.`);
  }
  return out;
}

/**
 * Rewrites a pptx buffer so it carries a real theme.
 *
 * @param {Buffer|Uint8Array} buffer deck bytes from pptxgenjs
 * @param {{name:string, colors:Record<string,string>}} theme
 * @returns {Promise<Buffer>}
 */
export async function applyTheme(buffer, theme) {
  const JSZip = loadJSZip();
  const zip = await JSZip.loadAsync(buffer);

  if (!zip.file(THEME_PART)) {
    throw new Error(`deck has no ${THEME_PART}; it was not produced by pptxgenjs`);
  }

  const xml = await zip.file(THEME_PART).async('string');
  zip.file(THEME_PART, replaceColorScheme(xml, theme));

  // A `schemeClr` slipped into an option that only takes hex is written as
  // `<a:srgbClr val="bg2"/>`, which is not a colour and corrupts the deck.
  for (const name of Object.keys(zip.files)) {
    if (!name.endsWith('.xml')) continue;
    const part = await zip.file(name).async('string');
    const bad = part.match(/<a:srgbClr val="((?![0-9A-Fa-f]{6}")[^"]*)"/);
    if (bad) {
      throw new Error(
        `${name} has <a:srgbClr val="${bad[1]}">, which is not six hex digits — most likely a ` +
          'theme slot passed to an option that takes literal hex (grid line, shadow, chart colours).',
      );
    }
  }

  // Directory entries are not parts; some cloud editors object to them.
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir) delete zip.files[name];
  }

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
