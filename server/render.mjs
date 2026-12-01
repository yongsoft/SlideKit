/**
 * The one place that decides which writer runs.
 *
 * Two engines exist and both consume the same display list:
 *
 *   pptxgenjs  (default)  server/deck.mjs    — writes OOXML in-process
 *   pptmaster            server/pptmaster.mjs — compiles SVG via a Python CLI
 *
 * The caller computes the display list once (it needs it for quality checking
 * too), so both engines and the checker are guaranteed to be looking at the
 * same pages.
 */

import { config } from './config.mjs';
import { buildDeck } from './deck.mjs';
import { saveDeck } from './store.mjs';
import { compileSvgsToPptx, pptMasterStatus } from './pptmaster.mjs';
import { opsToSvg } from '../src/core/opsToSvg.js';

/**
 * Renders one page's display list to SVG, for the ppt-master engine.
 * @param {Array<object>} ops
 * @param {{width:number,height:number}} size
 */
export function pageToSvg(ops, size) {
  return opsToSvg(ops, size);
}

/**
 * Renders a validated deck to a .pptx on disk.
 *
 * @param {object} input
 * @param {Array<Array<object>>} input.opsList one display list per page
 * @param {Array<object>} input.pages the page specs those ops came from
 * @param {string} [input.templateId]
 * @param {{width:number,height:number}} input.size
 * @param {string} input.title
 * @param {string} [input.rid]
 * @returns {Promise<object>} { filename, url, slides, bytes, ms, engine, ... }
 */
export async function renderDeck(input) {
  const { pages, opsList, size, title, templateId, rid } = input;

  if (config.engine === 'pptmaster') {
    const svgs = opsList.map((ops) => opsToSvg(ops, size));
    const result = await compileSvgsToPptx(
      svgs.map((svg, i) => ({ name: `${i + 1}.svg`, svg })),
      { name: title, templateId, rid },
    );
    return {
      ...result,
      url: `/api/download?f=${encodeURIComponent(result.filename)}`,
      engine: 'pptmaster',
    };
  }

  const built = await buildDeck({ pages, templateId, size, title });
  const saved = await saveDeck(built.buffer, title);

  return {
    ...saved,
    slides: built.slides,
    ms: built.ms,
    sections: built.sections,
    theme: built.theme.name,
    url: `/api/download?f=${encodeURIComponent(saved.filename)}`,
    engine: 'pptxgenjs',
  };
}

/** Engine availability, for /api/health and /api/capabilities. */
export function engineStatus() {
  const pm = pptMasterStatus();
  return {
    active: config.engine,
    engines: {
      pptxgenjs: {
        available: true,
        note: 'Writes .pptx in Node. No Python, no subprocess, ~1 ms/page.',
        features: ['theme colours', 'sections', 'native tables', 'native charts'],
      },
      pptmaster: {
        available: pm.available,
        path: pm.path,
        hint: pm.hint,
        features: ['arbitrary vector paths'],
      },
    },
  };
}
