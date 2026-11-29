import { PPT, requireApi, allSlides, slideSize } from '../core/ppt.js';
import { getTemplate } from '../templates.js';

/**
 * Re-skins the open deck with a template.
 *
 * What it changes:
 *   - the slide background (a full-bleed rect, sent to the back)
 *   - every text run's colour (title vs body decided by font size)
 *   - every text run's font family
 *
 * What it deliberately does NOT change:
 *   - font sizes, so existing layout and line breaks survive
 *   - shapes with solid fills, since recolouring arbitrary graphics usually
 *     makes a designed deck worse rather than better
 *
 * The background rect is tagged with BG_NAME so re-applying a different template
 * recolours the existing rect instead of stacking another one on top.
 */

const BG_NAME = '__slidekit_bg';
const TITLE_THRESHOLD = 24; // pt; matches the Optimize-era convention

const hex = (c) => String(c || '#000000').replace('#', '');

export async function applyTemplate(templateId, opts = {}) {
  // setZOrder is what makes a background rect sit behind existing content.
  requireApi('1.8', 'apply template');

  const tpl = getTemplate(templateId);
  const { restyleText = true, addBackground = true } = opts;

  return window.PowerPoint.run(async (context) => {
    const slides = await allSlides(context);
    if (slides.length === 0) throw new Error('This presentation has no slides');

    const size = await slideSize(context);

    // Round 1: shapes of every slide
    slides.forEach((slide) => slide.shapes.load('items'));
    await context.sync();

    const allShapes = slides.flatMap((slide) => slide.shapes.items.map((shape) => ({ slide, shape })));
    if (allShapes.length === 0 && !addBackground) {
      return { ok: true, message: 'Nothing to restyle on these slides' };
    }

    // Round 2: names and types, so the background rect can be found and text shapes identified
    allShapes.forEach(({ shape }) => shape.load('name,type'));
    await context.sync();

    const ShapeType = PPT().ShapeType;
    const textTypes = new Set([ShapeType.geometricShape, ShapeType.textBox, ShapeType.placeholder]);

    let backgroundsReused = 0;
    let backgroundsAdded = 0;
    let backgroundFailed = 0;

    for (const slide of slides) {
      const existing = slide.shapes.items.find((s) => s.name === BG_NAME);

      if (existing) {
        existing.fill.setSolidColor(hex(tpl.palette.bg));
        backgroundsReused += 1;
        continue;
      }

      if (!addBackground) continue;

      const rect = slide.shapes.addGeometricShape(ShapeType.rectangle, {
        left: 0,
        top: 0,
        width: size.width,
        height: size.height,
      });
      rect.name = BG_NAME;
      rect.fill.setSolidColor(hex(tpl.palette.bg));
      try {
        if (rect.lineFormat) rect.lineFormat.visible = false;
      } catch {
        /* lineFormat is optional on some hosts */
      }
      try {
        rect.setZOrder('SendToBack');
        backgroundsAdded += 1;
      } catch {
        // Without z-order control the rect would cover the slide, so undo it.
        backgroundFailed += 1;
        try {
          rect.delete();
        } catch {
          /* ignore */
        }
      }
    }

    let restyled = 0;
    let titles = 0;

    if (restyleText) {
      const textShapes = allShapes.filter(({ shape }) => textTypes.has(shape.type));

      // Round 3: does each shape hold text, and at what size
      textShapes.forEach(({ shape }) => shape.textFrame.load('hasText'));
      await context.sync();

      const withText = textShapes.filter(({ shape }) => shape.textFrame.hasText === true);
      withText.forEach(({ shape }) => shape.textFrame.textRange.font.load('size'));
      await context.sync();

      // Round 4: apply colour and font family
      for (const { shape } of withText) {
        const font = shape.textFrame.textRange.font;
        let current = null;
        try {
          current = font.size;
        } catch {
          current = null;
        }
        const isTitle = typeof current === 'number' && current >= TITLE_THRESHOLD;
        if (isTitle) titles += 1;

        font.color = hex(isTitle ? tpl.palette.title : tpl.palette.body);
        if (tpl.fontTitle) font.name = tpl.fontTitle;
        restyled += 1;
      }
    }

    await context.sync();

    const parts = [`Applied ${tpl.name}`];
    if (backgroundsAdded) parts.push(`${backgroundsAdded} backgrounds`);
    if (backgroundsReused) parts.push(`${backgroundsReused} refreshed`);
    if (restyled) parts.push(`${restyled} text boxes (${titles} titles)`);
    if (backgroundFailed) parts.push(`${backgroundFailed} backgrounds skipped (no z-order support)`);

    return {
      ok: true,
      message: parts.join(', '),
      stats: { slides: slides.length, backgroundsAdded, backgroundsReused, restyled, titles, backgroundFailed },
    };
  });
}
