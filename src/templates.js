/**
 * Template presets.
 *
 * Why templates are *painted* rather than stored as .potx:
 * PowerPoint's JS API cannot set slide master or theme, and SlideBackground
 * (slide.background.fill) only landed in PowerPointApi 1.10 — a preview tier.
 * So a template is a palette + typographic rules + a cover treatment, and each
 * page is drawn with real shapes. A full-bleed rectangle created first acts as
 * the background because shape creation order determines z-order.
 */

import { BRAND_TEMPLATES } from './brandTemplates.js';

/** Slide sizes in points. */
export const SLIDE_SIZES = {
  wide: { width: 960, height: 540 },
  standard: { width: 720, height: 540 },
};

/** Categories drive the filter chips in the Template tab. */
export const CATEGORIES = [
  { id: 'all', label: 'All' },
  { id: 'minimal', label: 'Minimal' },
  { id: 'business', label: 'Business' },
  { id: 'bold', label: 'Bold' },
  { id: 'warm', label: 'Warm' },
  { id: 'nature', label: 'Nature' },
  { id: 'creative', label: 'Creative' },
  { id: 'tech', label: 'Tech' },
  { id: 'brand', label: 'Brand' },
];

/**
 * Palette keys used by the painters:
 *   bg       full-bleed background
 *   surface  cards / bands / hairlines
 *   title    headings
 *   body     paragraphs and bullets
 *   accent   brand colour: rules, numbers, markers
 *   onAccent text placed on top of the accent colour
 *
 * coverStyle varies the cover layout only, so templates stay visually distinct
 * even when two palettes are close:
 *   'bar'    left accent bar, title aligned left (default)
 *   'center' centred title above a short rule
 *   'band'   accent band across the top, title beneath it
 */
export const TEMPLATES = [
  // ---- minimal -----------------------------------------------------------
  {
    id: 'minimal-white',
    name: 'Minimal White',
    desc: 'Neutral and restrained',
    category: 'minimal',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FFFFFF', surface: '#F4F6F9', title: '#1A1D23', body: '#5A6270', accent: '#2F6FED', onAccent: '#FFFFFF' },
  },
  {
    id: 'paper',
    name: 'Paper',
    desc: 'Soft off-white, centred covers',
    category: 'minimal',
    dark: false,
    coverStyle: 'center',
    palette: { bg: '#FCFBF8', surface: '#F1EEE7', title: '#26221B', body: '#6A6255', accent: '#8A7B63', onAccent: '#FFFFFF' },
  },
  {
    id: 'academic-gray',
    name: 'Academic Gray',
    desc: 'Low distraction, thesis defence',
    category: 'minimal',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FFFFFF', surface: '#F2F4F6', title: '#202428', body: '#5C646E', accent: '#4A5560', onAccent: '#FFFFFF' },
  },
  {
    id: 'quiet-blue',
    name: 'Quiet Blue',
    desc: 'Muted blue, calm pacing',
    category: 'minimal',
    dark: false,
    coverStyle: 'center',
    palette: { bg: '#FAFCFE', surface: '#EAF1F8', title: '#182B42', body: '#5B6E85', accent: '#5B8FC7', onAccent: '#FFFFFF' },
  },

  // ---- business ----------------------------------------------------------
  {
    id: 'corporate-navy',
    name: 'Corporate Navy',
    desc: 'Composed, external reporting',
    category: 'business',
    dark: true,
    coverStyle: 'bar',
    palette: { bg: '#0F2A4A', surface: '#17395F', title: '#FFFFFF', body: '#B9CDE3', accent: '#4DA3FF', onAccent: '#0F2A4A' },
  },
  {
    id: 'executive-gray',
    name: 'Executive Gray',
    desc: 'Board decks, understated',
    category: 'business',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FFFFFF', surface: '#F0F1F3', title: '#1C1F24', body: '#5D646E', accent: '#3D4650', onAccent: '#FFFFFF' },
  },
  {
    id: 'slate-pro',
    name: 'Slate Pro',
    desc: 'Banded cover, consulting feel',
    category: 'business',
    dark: false,
    coverStyle: 'band',
    palette: { bg: '#FFFFFF', surface: '#EDF0F4', title: '#1B2430', body: '#5A6472', accent: '#2D4C6B', onAccent: '#FFFFFF' },
  },
  {
    id: 'boardroom-blue',
    name: 'Boardroom Blue',
    desc: 'Classic blue, quarterly reviews',
    category: 'business',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FFFFFF', surface: '#EFF4FA', title: '#132A45', body: '#566B84', accent: '#1F5FA8', onAccent: '#FFFFFF' },
  },

  // ---- bold --------------------------------------------------------------
  {
    id: 'ink-gold',
    name: 'Ink & Gold',
    desc: 'High contrast, launches',
    category: 'bold',
    dark: true,
    coverStyle: 'bar',
    palette: { bg: '#16181D', surface: '#23262E', title: '#FFFFFF', body: '#A8B0BE', accent: '#F2B33D', onAccent: '#16181D' },
  },
  {
    id: 'brand-red',
    name: 'Brand Red',
    desc: 'Matches the add-in accent',
    category: 'bold',
    dark: false,
    coverStyle: 'band',
    palette: { bg: '#FFFFFF', surface: '#FDF1EC', title: '#1A1D23', body: '#626B7A', accent: '#D24726', onAccent: '#FFFFFF' },
  },
  {
    id: 'blackout',
    name: 'Blackout',
    desc: 'Pure black, centred and stark',
    category: 'bold',
    dark: true,
    coverStyle: 'center',
    palette: { bg: '#0B0C0E', surface: '#1A1C21', title: '#FFFFFF', body: '#9AA3B0', accent: '#E5E7EB', onAccent: '#0B0C0E' },
  },
  {
    id: 'ember',
    name: 'Ember',
    desc: 'Dark with warm orange accent',
    category: 'bold',
    dark: true,
    coverStyle: 'bar',
    palette: { bg: '#1A1512', surface: '#2A211B', title: '#FFF7EF', body: '#BFAE9E', accent: '#F07A3C', onAccent: '#1A1512' },
  },

  // ---- warm --------------------------------------------------------------
  {
    id: 'warm-paper',
    name: 'Warm Paper',
    desc: 'Friendly, training sessions',
    category: 'warm',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FFFBF7', surface: '#FDEEE2', title: '#3D2B1F', body: '#7A6659', accent: '#E8752B', onAccent: '#FFFFFF' },
  },
  {
    id: 'terracotta',
    name: 'Terracotta',
    desc: 'Earthy reds, centred covers',
    category: 'warm',
    dark: false,
    coverStyle: 'center',
    palette: { bg: '#FFFCF9', surface: '#F8E9E1', title: '#3B2320', body: '#7D5F58', accent: '#C05B3F', onAccent: '#FFFFFF' },
  },
  {
    id: 'sand',
    name: 'Sand',
    desc: 'Muted ochre, banded cover',
    category: 'warm',
    dark: false,
    coverStyle: 'band',
    palette: { bg: '#FDFAF3', surface: '#F3EBDA', title: '#3A3123', body: '#77694F', accent: '#B98C3C', onAccent: '#FFFFFF' },
  },

  // ---- nature ------------------------------------------------------------
  {
    id: 'forest',
    name: 'Forest',
    desc: 'Sustainability and environment',
    category: 'nature',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#F7FAF7', surface: '#E7F0E7', title: '#1E3D2A', body: '#5A7263', accent: '#2F8F5B', onAccent: '#FFFFFF' },
  },
  {
    id: 'sage',
    name: 'Sage',
    desc: 'Quiet green, centred covers',
    category: 'nature',
    dark: false,
    coverStyle: 'center',
    palette: { bg: '#FAFBF7', surface: '#ECF0E4', title: '#2A3226', body: '#66705C', accent: '#7C9668', onAccent: '#FFFFFF' },
  },
  {
    id: 'ocean',
    name: 'Ocean',
    desc: 'Deep teal, banded cover',
    category: 'nature',
    dark: true,
    coverStyle: 'band',
    palette: { bg: '#08262B', surface: '#0F3A40', title: '#EAFBFC', body: '#9CC4C8', accent: '#3FC2B5', onAccent: '#08262B' },
  },

  // ---- creative ----------------------------------------------------------
  {
    id: 'soft-violet',
    name: 'Soft Violet',
    desc: 'Creative, product and design',
    category: 'creative',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FBFAFF', surface: '#F1EEFB', title: '#2E2440', body: '#6B6280', accent: '#7B5CE0', onAccent: '#FFFFFF' },
  },
  {
    id: 'midnight-purple',
    name: 'Midnight Purple',
    desc: 'Dark violet, centred covers',
    category: 'creative',
    dark: true,
    coverStyle: 'center',
    palette: { bg: '#171227', surface: '#251C3D', title: '#F5F1FF', body: '#B0A6CC', accent: '#A78BFA', onAccent: '#171227' },
  },
  {
    id: 'coral-pop',
    name: 'Coral Pop',
    desc: 'Bright coral, banded cover',
    category: 'creative',
    dark: false,
    coverStyle: 'band',
    palette: { bg: '#FFFCFB', surface: '#FFEDE9', title: '#3A2126', body: '#7E6266', accent: '#FF6B52', onAccent: '#FFFFFF' },
  },
  {
    id: 'candy',
    name: 'Candy',
    desc: 'Playful pink, centred covers',
    category: 'creative',
    dark: false,
    coverStyle: 'center',
    palette: { bg: '#FFFBFD', surface: '#FCEAF2', title: '#3A1F2C', body: '#7E5E6C', accent: '#E8609B', onAccent: '#FFFFFF' },
  },

  // ---- tech --------------------------------------------------------------
  {
    id: 'terminal-green',
    name: 'Terminal Green',
    desc: 'Developer and infra talks',
    category: 'tech',
    dark: true,
    coverStyle: 'bar',
    palette: { bg: '#0C1210', surface: '#15201C', title: '#E8FFF4', body: '#8FB8A6', accent: '#3DDC84', onAccent: '#0C1210' },
  },
  {
    id: 'steel',
    name: 'Steel',
    desc: 'Cool grey, technical specs',
    category: 'tech',
    dark: false,
    coverStyle: 'bar',
    palette: { bg: '#FBFCFD', surface: '#EDF1F5', title: '#1B2229', body: '#5B6672', accent: '#4F7FA8', onAccent: '#FFFFFF' },
  },
];

// Brand presets extracted from ppt-master's identity library, appended after the
// built-in palettes so existing template ids never shift.
for (const b of BRAND_TEMPLATES) TEMPLATES.push(b);

export function getTemplate(id) {
  return TEMPLATES.find((t) => t.id === id) || TEMPLATES[0];
}

export function templatesByCategory(categoryId) {
  if (!categoryId || categoryId === 'all') return TEMPLATES;
  return TEMPLATES.filter((t) => t.category === categoryId);
}

export const FONT_STACK = {
  cn: 'PingFang SC',
  latin: 'Helvetica Neue',
};

// Fonts are identical across presets but kept per-template so a future preset
// can switch to a serif or condensed face without touching the painters.
for (const t of TEMPLATES) {
  t.fontTitle = t.fontTitle || FONT_STACK.cn;
  t.fontBody = t.fontBody || FONT_STACK.cn;
  t.fontLatin = t.fontLatin || FONT_STACK.latin;
  t.coverStyle = t.coverStyle || 'bar';
}

/** Page-level typographic metrics, expressed as a fraction of the slide. */
export const METRICS = {
  margin: 0.082,       // outer margin, fraction of slide WIDTH
  titleTop: 0.1,       // title box top, fraction of HEIGHT
  titleSize: 0.078,    // cover title  (~42pt on 16:9)
  pageTitleSize: 0.056,// content title (~30pt)
  subtitleSize: 0.034,
  bodySize: 0.036,
  bulletSize: 0.034,
  maxBulletsPerSlide: 6,
};

/** Builds a metrics object scaled to a concrete slide size. */
export function metricsFor(size) {
  const { width, height } = size;
  return {
    width,
    height,
    margin: Math.round(width * METRICS.margin),
    contentWidth: Math.round(width * (1 - METRICS.margin * 2)),
    titleTop: Math.round(height * METRICS.titleTop),
    coverTitleSize: Math.round(height * METRICS.titleSize),
    pageTitleSize: Math.round(height * METRICS.pageTitleSize),
    subtitleSize: Math.round(height * METRICS.subtitleSize),
    bodySize: Math.round(height * METRICS.bodySize),
    bulletSize: Math.round(height * METRICS.bulletSize),
  };
}
