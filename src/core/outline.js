/**
 * Outline parsing and slide planning — pure functions, no Office.js.
 *
 * Input is a Markdown-ish outline:
 *
 *   # 2026 Annual Review    -> deck title (cover slide)
 *   A quarterly update       -> cover subtitle (plain line before first ##)
 *   ## Results               -> content slide heading
 *   - Revenue up 30%         -> bullet, level 1
 *     - Subscriptions 60%    -> bullet, level 2 (indented)
 *   > Cost is the variable   -> quote
 *   ---                     -> explicit page break
 *
 * `planSlides` then decides the page sequence, including splitting a section
 * with too many bullets into "(cont.)" pages.
 */

export const DEFAULT_LIMITS = {
  maxBulletsPerSlide: 6,
  includeCover: true,
  includeEnding: true,
  endingText: 'Thank you',
};

const H1_RE = /^#\s+(.*)$/;
const H2_RE = /^##\s+(.*)$/;
const H3_RE = /^###\s+(.*)$/;
const QUOTE_RE = /^>\s?(.*)$/;
const HR_RE = /^(-{3,}|\*{3,}|_{3,})$/;
const LIST_RE = /^(\s*)(?:[-*•·]|\d+[.)])\s+(.*)$/;

const emptyBlock = () => ({ heading: null, bullets: [], paragraphs: [], quotes: [] });

/**
 * @param {string} text
 * @returns {{title: string|null, subtitle: string|null, blocks: Array<{
 *   heading: string|null, bullets: Array<{text: string, level: number}>,
 *   paragraphs: string[], quotes: string[]
 * }>}}
 */
export function parseOutline(text) {
  const lines = String(text ?? '').replace(/\r\n?/g, '\n').split('\n');

  const result = { title: null, subtitle: null, blocks: [] };
  let current = null;
  let seenHeading = false;

  const ensure = () => {
    if (!current) {
      current = emptyBlock();
      result.blocks.push(current);
    }
    return current;
  };

  for (const raw of lines) {
    const line = raw.replace(/\t/g, '    ');
    const trimmed = line.trim();
    if (trimmed === '') continue;

    if (HR_RE.test(trimmed)) {
      current = null; // force a fresh block for whatever follows
      continue;
    }

    let m;

    // ### pushes a nested bullet unless the block is still empty.
    if ((m = trimmed.match(H3_RE))) {
      const block = ensure();
      if (!block.heading && block.bullets.length === 0 && block.paragraphs.length === 0) {
        block.heading = m[1].trim();
      } else {
        block.bullets.push({ text: m[1].trim(), level: 2 });
      }
      seenHeading = true;
      continue;
    }

    if ((m = trimmed.match(H2_RE))) {
      current = emptyBlock();
      result.blocks.push(current);
      current.heading = m[1].trim();
      seenHeading = true;
      continue;
    }

    if ((m = trimmed.match(H1_RE))) {
      if (result.title === null) {
        result.title = m[1].trim();
        continue;
      }
      // A second H1 behaves like a section heading.
      current = emptyBlock();
      result.blocks.push(current);
      current.heading = m[1].trim();
      seenHeading = true;
      continue;
    }

    if ((m = trimmed.match(QUOTE_RE))) {
      const q = m[1].trim();
      if (q) ensure().quotes.push(q);
      continue;
    }

    if ((m = line.match(LIST_RE))) {
      ensure().bullets.push({ text: m[2].trim(), level: m[1].length >= 2 ? 2 : 1 });
      continue;
    }

    // Plain text: the cover subtitle until the first heading, else a paragraph.
    if (result.title !== null && !seenHeading && result.blocks.length === 0) {
      result.subtitle = result.subtitle ? `${result.subtitle} ${trimmed}` : trimmed;
    } else {
      ensure().paragraphs.push(trimmed);
    }
  }

  result.blocks = result.blocks.filter(
    (b) => b.heading || b.bullets.length || b.paragraphs.length || b.quotes.length,
  );

  return result;
}

/**
 * Turns a parsed outline into an ordered list of page descriptors.
 *
 * Page kinds: cover | section | bullets | paragraphs | quote | ending
 *
 * @param {ReturnType<typeof parseOutline>} parsed
 * @param {Partial<typeof DEFAULT_LIMITS>} [limits]
 */
export function planSlides(parsed, limits = {}) {
  const cfg = { ...DEFAULT_LIMITS, ...limits };
  const max = Math.max(1, cfg.maxBulletsPerSlide);
  const pages = [];

  if (!parsed || (!parsed.title && parsed.blocks.length === 0)) return pages;

  if (cfg.includeCover && parsed.title) {
    pages.push({ kind: 'cover', title: parsed.title, subtitle: parsed.subtitle || '' });
  }

  let sectionNo = 0;
  for (const block of parsed.blocks) {
    const hasContent = block.bullets.length || block.paragraphs.length || block.quotes.length;
    if (!block.heading && !hasContent) continue;

    if (block.heading) sectionNo += 1;

    // A heading with no body gets a divider page of its own.
    if (block.heading && !hasContent) {
      pages.push({ kind: 'section', title: block.heading, index: sectionNo });
      continue;
    }

    if (block.bullets.length) {
      chunkBullets(block.bullets, max).forEach((chunk, i) => {
        pages.push({
          kind: 'bullets',
          title: block.heading || '',
          bullets: chunk,
          continued: i > 0,
        });
      });
    }

    if (block.paragraphs.length) {
      pages.push({
        kind: 'paragraphs',
        title: block.heading || '',
        paragraphs: block.paragraphs,
        continued: block.bullets.length > 0,
      });
    }

    if (block.quotes.length) {
      pages.push({ kind: 'quote', title: block.heading || '', text: block.quotes.join('\n') });
    }
  }

  if (cfg.includeEnding) pages.push({ kind: 'ending', title: cfg.endingText });

  return pages;
}

/**
 * Groups bullets into pages. A level-2 bullet costs half a slot and never
 * starts a page on its own, so a nested list stays with its parent.
 */
export function chunkBullets(bullets, max) {
  if (!bullets || bullets.length === 0) return [];
  const chunks = [];
  let current = [];
  let weight = 0;

  for (const b of bullets) {
    const cost = b.level >= 2 ? 0.5 : 1;
    if (current.length > 0 && weight + cost > max) {
      chunks.push(current);
      current = [];
      weight = 0;
    }
    current.push(b);
    weight += cost;
  }
  if (current.length) chunks.push(current);
  return chunks;
}

/** Human-readable summary for the UI preview. */
export function describePlan(pages) {
  const labels = {
    cover: 'Cover',
    section: 'Section',
    bullets: 'Bullets',
    paragraphs: 'Text',
    quote: 'Quote',
    ending: 'Closing',
  };
  return pages.map((p, i) => ({
    no: i + 1,
    kind: labels[p.kind] || p.kind,
    title: p.title || p.text || '',
    extra: p.continued ? ' (cont.)' : '',
  }));
}
