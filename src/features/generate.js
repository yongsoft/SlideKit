import { PPT, requireApi, slideSize } from '../core/ppt.js';
import { parseOutline, planSlides } from '../core/outline.js';
import { getTemplate } from '../templates.js';
import { paintPage } from './paint.js';

/**
 * Finds a placeholder-free layout in the deck.
 *
 * Generated pages are drawn with real shapes, so any inherited placeholder
 * ("Click to add title") would appear as stray empty boxes. Using the blank
 * layout avoids that. `layout.type` needs 1.8, so the name is also matched as
 * a fallback for localised PowerPoint installs.
 */
async function findBlankLayout(context) {
  const masters = context.presentation.slideMasters.load('id, layouts/items/id, layouts/items/name');
  await context.sync();

  const candidates = [];
  for (const master of masters.items) {
    for (const layout of master.layouts.items) {
      candidates.push({ master, layout });
    }
  }
  if (candidates.length === 0) throw new Error('This template has no usable layouts');

  // Prefer an explicit "Blank" layout by name (works on localised installs).
  const blank = candidates.find(({ layout }) =>
    /^(blank|空白|leer|vide|leeg|cavı|空白)$/i.test(String(layout.name || '').trim()),
  );
  const picked = blank || candidates[candidates.length - 1];
  return { slideMasterId: picked.master.id, layoutId: picked.layout.id };
}

/** Appends `count` slides using the given master/layout and returns them. */
async function addSlides(context, addOptions, count) {
  const existing = context.presentation.slides.getCount();
  await context.sync();
  const before = existing.value;

  for (let i = 0; i < count; i++) {
    context.presentation.slides.add(addOptions);
  }
  await context.sync();

  const slides = context.presentation.slides;
  slides.load('items');
  await context.sync();

  const added = slides.items.slice(before);
  if (added.length !== count) {
    throw new Error(`Unexpected slide count (expected ${count}, got ${added.length})`);
  }
  return added;
}

/**
 * Generates slides from a text outline.
 *
 * @param {string} outlineText
 * @param {{templateId?: string, maxBulletsPerSlide?: number,
 *          includeCover?: boolean, includeEnding?: boolean, endingText?: string}} opts
 */
export async function generateFromOutline(outlineText, opts = {}) {
  requireApi('1.3', 'generate slides');

  const parsed = parseOutline(outlineText);
  const pages = planSlides(parsed, {
    maxBulletsPerSlide: opts.maxBulletsPerSlide ?? 6,
    includeCover: opts.includeCover !== false,
    includeEnding: opts.includeEnding !== false,
    endingText: opts.endingText || 'Thank you',
  });

  if (pages.length === 0) {
    throw new Error('The outline is empty. Use "## Heading" and "- bullet" lines.');
  }

  const tpl = getTemplate(opts.templateId);

  return window.PowerPoint.run(async (context) => {
    const size = await slideSize(context);
    const addOptions = await findBlankLayout(context);
    const slides = await addSlides(context, addOptions, pages.length);

    // Painting is synchronous per slide: each painter only *queues* shape
    // creation, so a single sync at the end commits the whole batch.
    slides.forEach((slide, i) => {
      paintPage(slide, tpl, size, pages[i]);
    });
    await context.sync();

    return {
      ok: true,
      message: `Built ${pages.length} slides (template: ${tpl.name})`,
      stats: { pages: pages.length, template: tpl.name },
    };
  });
}

/** Page kinds offered by the "insert a single designed page" control. */
export const PAGE_KINDS = [
  { id: 'cover', label: 'Cover' },
  { id: 'section', label: 'Section' },
  { id: 'bullets', label: 'Bullets' },
  { id: 'quote', label: 'Quote' },
  { id: 'ending', label: 'Closing' },
];

/**
 * Inserts one designed page — the "template" use case: pick a preset and a
 * page kind, get a ready-to-edit slide.
 */
export async function insertTemplatePage({ templateId, kind, title, subtitle, bullets, quote }) {
  requireApi('1.3', 'insert a template page');

  const tpl = getTemplate(templateId);

  const pages = {
    cover: () => ({ kind: 'cover', title: title || 'Title', subtitle: subtitle || '' }),
    section: () => ({ kind: 'section', title: title || 'Section title', index: 1 }),
    bullets: () => ({
      kind: 'bullets',
      title: title || 'Key points',
      bullets: (bullets && bullets.length ? bullets : ['First point', 'Second point', 'Third point']).map((t) => ({
        text: t,
        level: 1,
      })),
    }),
    quote: () => ({ kind: 'quote', title: '', text: quote || 'Write the key takeaway here' }),
    ending: () => ({ kind: 'ending', title: title || 'Thank you' }),
  };

  const build = pages[kind];
  if (!build) throw new Error(`Unknown page type: ${kind}`);
  const page = build();

  return window.PowerPoint.run(async (context) => {
    const size = await slideSize(context);
    const addOptions = await findBlankLayout(context);
    const [slide] = await addSlides(context, addOptions, 1);
    paintPage(slide, tpl, size, page);
    await context.sync();

    return { ok: true, message: `Inserted a ${PAGE_KINDS.find((k) => k.id === kind)?.label || ''} page` };
  });
}

/** Parses an outline and returns the plan without touching the deck (for the UI preview). */
export function previewPlan(outlineText, limits = {}) {
  const parsed = parseOutline(outlineText);
  return { parsed, pages: planSlides(parsed, limits) };
}

/**
 * Inserts an already-planned page list (e.g. one produced by the AI) into the
 * deck as native, editable shapes.
 *
 * Kept separate from `generateFromOutline` because the AI path never goes
 * through the outline parser — the model returns page specs directly.
 *
 * @param {object[]} pages descriptors accepted by paint.js
 * @param {string} templateId
 */
export async function insertPlannedPages(pages, templateId) {
  requireApi('1.3', 'insert slides');

  if (!Array.isArray(pages) || pages.length === 0) {
    throw new Error('No pages to insert');
  }

  const tpl = getTemplate(templateId);

  return window.PowerPoint.run(async (context) => {
    const size = await slideSize(context);
    const addOptions = await findBlankLayout(context);
    const slides = await addSlides(context, addOptions, pages.length);

    slides.forEach((slide, i) => {
      paintPage(slide, tpl, size, pages[i]);
    });
    await context.sync();

    return { ok: true, message: `Inserted ${pages.length} slides (template: ${tpl.name})` };
  });
}
