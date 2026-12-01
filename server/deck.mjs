/**
 * Page spec -> .pptx, entirely in Node.
 *
 * This replaces the SVG-compile route as the default engine. The layout maths is
 * unchanged (`buildPageOps` from src/features/paint.js — the same function the
 * task pane uses for its preview), so export fidelity is a property of the
 * shared display list rather than of the writer.
 *
 * What the pptxgenjs route buys over compiling SVG:
 *   - no Python, no subprocess, no temp directory: ~1 ms/page
 *   - real theme slots, so Design > Themes restyles the whole deck
 *   - sections become PowerPoint outline groups instead of only visual dividers
 *   - native tables/charts are available for future page kinds
 *
 * What it gives up: arbitrary vector paths (the display list has none) and
 * ppt-master's authoring-convention checks (replaced by quality.mjs, which is
 * deterministic because it reads the display list instead of the output).
 */

import pptxgen from 'pptxgenjs';

import { getTemplate } from '../src/templates.js';
import { buildPageOps } from '../src/features/paint.js';
import { themeForTemplate, buildColorMap } from './theme.mjs';
import { applyTheme } from './themeWriter.mjs';
import { renderOpsToPptx } from './opsToPptx.mjs';

const PT_PER_IN = 72;

/** Layout name registered per canvas size; PowerPoint needs a stable name. */
const layoutName = (size) => `SlideKit ${size.width}x${size.height}`;

/**
 * Groups pages into PowerPoint sections.
 *
 * A `section` page is a visual divider, so it starts the group it introduces.
 * Anything before the first divider belongs to an opening group. Without this,
 * every slide lands in a stray "Default" section in PowerPoint's outline pane.
 *
 * @param {Array<object>} pages
 * @returns {Array<{title:string, pages:Array<object>}>}
 */
export function groupIntoSections(pages) {
  const groups = [];
  let current = { title: 'Opening', pages: [] };

  for (const page of pages) {
    if (page.kind === 'section') {
      if (current.pages.length) groups.push(current);
      // The divider itself opens the new group.
      current = { title: (page.title || 'Section').slice(0, 60), pages: [page] };
      continue;
    }
    current.pages.push(page);
  }
  if (current.pages.length) groups.push(current);

  return groups.length ? groups : [{ title: 'Slides', pages: [] }];
}

/**
 * Builds a deck and returns its bytes.
 *
 * @param {object} input
 * @param {Array<object>} input.pages validated page specs
 * @param {string} [input.templateId]
 * @param {{width:number,height:number}} [input.size] in points
 * @param {string} [input.title] used for document properties
 * @returns {Promise<{buffer:Buffer, slides:number, sections:string[], theme:object, ms:number}>}
 */
export async function buildDeck(input = {}) {
  const started = Date.now();
  const pages = Array.isArray(input.pages) ? input.pages : [];
  if (!pages.length) throw new Error('No pages to build');

  const size = input.size || { width: 960, height: 540 };
  if (!size.width || !size.height) throw new Error('Invalid canvas size');

  const tpl = getTemplate(input.templateId);
  const theme = themeForTemplate(tpl);
  // Lets every shape reference a theme slot instead of a literal hex.
  const colorMap = buildColorMap(tpl, theme);

  const pres = new pptxgen();
  // defineLayout must run before the `layout` setter: pptxgenjs validates the
  // name immediately and throws UNKNOWN-LAYOUT otherwise.
  const name = layoutName(size);
  pres.defineLayout({ name, width: size.width / PT_PER_IN, height: size.height / PT_PER_IN });
  pres.layout = name;

  // pptxgenjs writes theme fonts itself; the colours come later via applyTheme.
  pres.theme = {
    headFontFace: tpl.fontTitle || tpl.fontLatin || 'Arial',
    bodyFontFace: tpl.fontBody || tpl.fontLatin || 'Arial',
  };

  if (input.title) {
    pres.title = input.title;
    pres.subject = 'Built with SlideKit';
  }

  // A single layout is enough: every page paints its own background, rules and
  // title at exact coordinates. The layout exists to carry the theme background
  // and to give PowerPoint a named frame it can restyle.
  pres.defineSlideMaster({
    title: 'SLIDEKIT',
    background: { color: theme.colors.lt1 },
  });

  const groups = groupIntoSections(pages);
  let rendered = 0;

  for (const group of groups) {
    // Declaring the section right before its first slide is what pptxgenjs
    // expects; declaring them all up front leaves continuation slides orphaned.
    pres.addSection({ title: group.title });

    for (const page of group.pages) {
      const ops = buildPageOps(page, tpl, size);
      renderOpsToPptx(pres, ops, { masterName: 'SLIDEKIT', sectionTitle: group.title, theme, colorMap });
      rendered += 1;
    }
  }

  const raw = await pres.write({ outputType: 'nodebuffer' });
  const buffer = await applyTheme(Buffer.from(raw), { name: theme.name, colors: theme.colors });

  return {
    buffer,
    slides: rendered,
    sections: groups.map((g) => g.title),
    theme,
    ms: Date.now() - started,
  };
}
