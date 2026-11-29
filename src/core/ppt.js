/**
 * Thin wrappers over the PowerPoint JavaScript API.
 *
 * Version notes that shaped this file:
 *   - getSelectedShapes()  -> PowerPointApi 1.5
 *   - ShapeCollection.addPicture() is BETA only, so icons are inserted as a
 *     geometric shape filled with an image (ShapeFill.setImage, 1.8).
 *   - Shape.delete() is not documented everywhere, so it is feature-checked.
 */

export const PPT = () => window.PowerPoint;

/** Throws a user-facing error when the host is too old for a feature. */
export function requireApi(version, featureName) {
  if (!Office.context.requirements.isSetSupported('PowerPointApi', version)) {
    throw new Error(`"${featureName}" needs PowerPoint API ${version}, which this version of PowerPoint does not support. Please update Office.`);
  }
}

/** Turns any thrown value into something readable in the task pane. */
export function explainError(err) {
  if (!err) return 'Unknown error';
  if (err instanceof Error) return err.message;
  if (typeof err === 'string') return err;
  if (err.message) return err.message;
  if (err.debugInfo && err.debugInfo.message) return err.debugInfo.message;
  return String(err);
}

/** Selected shapes with geometry loaded. Requires PowerPointApi 1.5. */
export async function selectedShapesWithBoxes(context) {
  requireApi('1.5', 'read selected shapes');
  const shapes = context.presentation.getSelectedShapes();
  shapes.load('items');
  await context.sync();

  const items = shapes.items;
  if (items.length > 0) {
    items.forEach((s) => s.load('left,top,width,height,id,type,name'));
    await context.sync();
  }
  return items;
}

/** All slides in the deck. */
export async function allSlides(context) {
  const slides = context.presentation.slides;
  slides.load('items');
  await context.sync();
  return slides.items;
}

/** Slides currently selected in the thumbnail pane (first item is the active one). */
export async function selectedSlides(context) {
  requireApi('1.5', 'read selected slides');
  const slides = context.presentation.getSelectedSlides();
  slides.load('items');
  await context.sync();
  return slides.items;
}

/** Shapes of one slide, `items` loaded. */
export async function slideShapes(context, slide) {
  slide.shapes.load('items');
  await context.sync();
  return slide.shapes.items;
}

/** Slide size in points, with a 16:9 fallback. */
export async function slideSize(context) {
  try {
    const setup = context.presentation.pageSetup;
    setup.load('slideWidth,slideHeight');
    await context.sync();
    return { width: setup.slideWidth, height: setup.slideHeight };
  } catch {
    return { width: 960, height: 540 };
  }
}

/** Applies new positions to shapes in a single batch. */
export function applyPositions(context, shapes, positions) {
  shapes.forEach((shape, i) => {
    const p = positions[i];
    if (!p) return;
    shape.left = p.left;
    shape.top = p.top;
  });
  return context.sync();
}

export function toBoxes(shapes) {
  return shapes.map((s) => ({ left: s.left, top: s.top, width: s.width, height: s.height }));
}
