/**
 * Turns a vector icon (24x24 stroke path) into a PNG data URL.
 *
 * Why PNG instead of SVG: PowerPoint's ShapeCollection has no stable SVG
 * insertion API (addPicture is BETA), but ShapeFill.setImage has been stable
 * since PowerPointApi 1.8. Rasterising at 512px keeps icons sharp at any
 * realistic slide size.
 */

const VIEWBOX_PADDING = 1; // lucide strokes are 2px wide and can clip at the edge

export function iconToSvgMarkup(icon, { color = '#1F2937', strokeWidth = 2, pixelSize = 512 } = {}) {
  const vb = `-${VIEWBOX_PADDING} -${VIEWBOX_PADDING} ${24 + VIEWBOX_PADDING * 2} ${24 + VIEWBOX_PADDING * 2}`;
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${pixelSize}" height="${pixelSize}" ` +
    `viewBox="${vb}" fill="none" stroke="${color}" stroke-width="${strokeWidth}" ` +
    `stroke-linecap="round" stroke-linejoin="round">${icon.body}</svg>`
  );
}

/**
 * @returns {Promise<string>} `data:image/png;base64,...`
 */
export async function rasterizeIcon(icon, opts = {}) {
  const { pixelSize = 512 } = opts;
  const markup = iconToSvgMarkup(icon, { ...opts, pixelSize });
  const src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(markup)}`;

  const img = new Image();
  img.decoding = 'sync';
  await new Promise((resolve, reject) => {
    img.onload = resolve;
    img.onerror = () => reject(new Error('Failed to render the icon — try another one'));
    img.src = src;
  });

  const canvas = document.createElement('canvas');
  canvas.width = pixelSize;
  canvas.height = pixelSize;
  const ctx = canvas.getContext('2d');
  ctx.clearRect(0, 0, pixelSize, pixelSize);
  ctx.drawImage(img, 0, 0, pixelSize, pixelSize);

  try {
    return canvas.toDataURL('image/png');
  } catch (err) {
    throw new Error('Could not convert the icon to an image: ' + (err?.message || err));
  }
}

/** Strips the data-url prefix, since setImage expects raw base64. */
export function toRawBase64(dataUrl) {
  const comma = dataUrl.indexOf(',');
  return comma >= 0 ? dataUrl.slice(comma + 1) : dataUrl;
}
