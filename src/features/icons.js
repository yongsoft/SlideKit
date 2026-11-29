import { PPT, requireApi, explainError, selectedShapesWithBoxes, slideSize } from '../core/ppt.js';
import { rasterizeIcon, toRawBase64 } from '../core/rasterize.js';

/**
 * PowerPoint's ShapeFill.setImage takes "base64EncodedImage", but host builds
 * disagree on whether that includes the `data:image/png;base64,` prefix.
 * Strategy: queue every fill with the raw payload, sync once; if the host
 * rejects it, re-queue with the full data URL and sync again.
 */
async function fillShapes(context, shapes, dataUrl) {
  for (const shape of shapes) {
    shape.fill.setImage(toRawBase64(dataUrl));
  }
  try {
    await context.sync();
  } catch (firstError) {
    for (const shape of shapes) {
      shape.fill.setImage(dataUrl);
    }
    try {
      await context.sync();
    } catch {
      throw firstError;
    }
  }

  for (const shape of shapes) {
    try {
      if (shape.lineFormat) shape.lineFormat.visible = false;
    } catch {
      /* lineFormat is optional in some hosts */
    }
  }
  await context.sync();
}

/**
 * Insert one icon on the active slide: centred on the current selection when
 * shapes are selected, otherwise centred on the slide.
 */
export async function insertIcon(icon, opts) {
  requireApi('1.8', 'insert icon');
  const { color = '#1F2937', strokeWidth = 2, sizePt = 80 } = opts || {};

  if (!icon || !icon.body) throw new Error('Pick an icon first');
  const dataUrl = await rasterizeIcon(icon, { color, strokeWidth });

  return window.PowerPoint.run(async (context) => {
    const slide = context.presentation.getSelectedSlides().getItemAt(0);

    let anchor = null;
    try {
      const selected = await selectedShapesWithBoxes(context);
      if (selected.length > 0) {
        const lefts = selected.map((s) => s.left);
        const tops = selected.map((s) => s.top);
        const rights = selected.map((s) => s.left + s.width);
        const bottoms = selected.map((s) => s.top + s.height);
        const cx = (Math.min(...lefts) + Math.max(...rights)) / 2;
        const cy = (Math.min(...tops) + Math.max(...bottoms)) / 2;
        anchor = { left: cx - sizePt / 2, top: cy - sizePt / 2 };
      }
    } catch {
      /* fall back to the slide centre */
    }

    if (!anchor) {
      const size = await slideSize(context);
      anchor = {
        left: size.width / 2 - sizePt / 2,
        top: size.height / 2 - sizePt / 2,
      };
    }

    const shape = slide.shapes.addGeometricShape(PPT().GeometricShapeType.rectangle, {
      left: Math.round(anchor.left),
      top: Math.round(anchor.top),
      width: sizePt,
      height: sizePt,
    });

    await fillShapes(context, [shape], dataUrl);
    return { ok: true, message: `Icon inserted (${sizePt}pt)` };
  });
}

/**
 * Replace every selected shape with the icon, keeping position, size and
 * z-order — the fastest way to turn placeholder rectangles into icons.
 */
export async function replaceSelectedShapes(icon, opts) {
  requireApi('1.8', 'replace shapes with an icon');
  const { color = '#1F2937', strokeWidth = 2 } = opts || {};

  if (!icon || !icon.body) throw new Error('Pick an icon first');
  const dataUrl = await rasterizeIcon(icon, { color, strokeWidth });

  return window.PowerPoint.run(async (context) => {
    const shapes = await selectedShapesWithBoxes(context);
    if (shapes.length === 0) throw new Error('Select one or more shapes on the slide first');

    await fillShapes(context, shapes, dataUrl);
    return { ok: true, message: `Replaced ${shapes.length} shapes with the icon` };
  });
}

/** Small preview used by the icon grid; returns a data URL for an <img>. */
export async function previewIcon(icon, opts) {
  try {
    return await rasterizeIcon(icon, { ...opts, pixelSize: 96 });
  } catch (err) {
    throw new Error(explainError(err));
  }
}
