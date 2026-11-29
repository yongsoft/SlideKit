/**
 * Extracts ppt-master's brand presets into a JSON file SlideKit can use.
 *
 * ppt-master ships 21 brand identity presets (McKinsey, BCG, Deloitte, PwC,
 * Huawei, Tencent, Alibaba, ...) as Markdown design specs with colour and
 * typography tables. Parsing them is far cheaper than reimplementing the brand
 * systems by hand, and the source is MIT.
 *
 * The parser is deliberately tolerant: one brand in the set uses a slightly
 * different table, so missing roles fall back to derived values rather than
 * dropping the whole brand.
 *
 * Usage: node scripts/extract-brand-templates.mjs
 */
import { readFileSync, writeFileSync, readdirSync, existsSync, statSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const brandsDir = join(root, 'ppt-master/skills/ppt-master/templates/brands');
const outFile = join(root, 'src/brandTemplates.js');

if (!existsSync(brandsDir)) {
  console.error(`Brand presets not found at ${brandsDir}`);
  console.error('Clone ppt-master into SlideKit/ first, then rerun.');
  process.exit(1);
}

/** Pulls `| role | \`#RRGGBB\` |` rows out of the colour table. */
function parseColors(markdown) {
  const colors = {};
  const rowRe = /^\|\s*([a-z0-9_-]+)\s*\|\s*`?(#[0-9A-Fa-f]{6})`?\s*\|/gm;
  // Scope to the colour section when it exists, so a stray hex elsewhere cannot
  // be mistaken for a palette role.
  const sectionMatch = markdown.match(/##\s*(?:II|2)[.\s]*Colou?r Scheme([\s\S]*?)(?=\n##\s|$)/i);
  const scope = sectionMatch ? sectionMatch[1] : markdown;
  let m;
  while ((m = rowRe.exec(scope)) !== null) {
    const role = m[1].toLowerCase();
    if (!colors[role]) colors[role] = m[2].toUpperCase();
  }
  return colors;
}

/** Pulls the first font family out of the typography table rows. */
function parseFonts(markdown) {
  const pick = (role) => {
    const re = new RegExp(`^\\|\\s*${role}\\s*\\|\\s*\`([^\`]+)\``, 'mi');
    const m = markdown.match(re);
    return m ? m[1].trim() : null;
  };

  const title = pick('title');
  const body = pick('body');

  // "Arial, \"Microsoft YaHei\", sans-serif" -> "Arial"
  const first = (stack) => {
    if (!stack) return null;
    const firstToken = stack.split(',')[0].trim().replace(/^["']|["']$/g, '');
    return firstToken || null;
  };

  return {
    title: first(title),
    body: first(body),
    stack: title || body || null,
  };
}

/** Reads the YAML front matter without pulling in a YAML dependency. */
function parseFrontMatter(markdown) {
  const m = markdown.match(/^---\n([\s\S]*?)\n---/);
  if (!m) return {};
  const out = {};
  for (const line of m[1].split('\n')) {
    const kv = line.match(/^([a-z_]+):\s*(.*)$/i);
    if (kv) out[kv[1]] = kv[2].replace(/^["']|["']$/g, '').trim();
  }
  return out;
}

/** Shortens a summary to something that fits a template card. */
function shortDesc(summary) {
  if (!summary) return '';
  // Summaries read "McKinsey-style consulting identity — deep navy and ...";
  // keep the part before the dash.
  const head = summary.split('—')[0].trim();
  const cleaned = head.replace(/-style\b/i, '').replace(/\s+identity$/i, '').trim();
  return cleaned || head;
}

const brands = [];

for (const name of readdirSync(brandsDir).sort()) {
  const dir = join(brandsDir, name);
  if (!statSync(dir).isDirectory()) continue;

  const specPath = join(dir, 'templates', 'design_spec.md');
  if (!existsSync(specPath)) continue;

  const md = readFileSync(specPath, 'utf8');
  const fm = parseFrontMatter(md);
  const colors = parseColors(md);
  const fonts = parseFonts(md);

  // Require enough of a palette to be useful; otherwise skip rather than emit a
  // half-coloured template that would render badly.
  const brandPrimary = colors.primary;
  const bg = colors.bg || colors.background;
  if (!brandPrimary || !bg) {
    console.warn(`skip ${name}: missing primary/bg (${Object.keys(colors).join(',')})`);
    continue;
  }

  // ppt-master's roles and SlideKit's roles are not the same mapping:
  //   brand primary  = the signature identity colour (navy, violet, forest)
  //   brand accent   = usually a secondary/deeper tone, often black
  // So the signature colour becomes SlideKit's *accent*, which is what draws
  // rules, markers and numbers in the painters.
  const accent = brandPrimary;
  const surface = colors.surface || bg;
  const body = colors['muted-text'] || colors['muted_text'] || (isDark(bg) ? '#C9D1DA' : '#5A6270');
  const border = colors.border || surface;

  const dark = isDark(bg);

  // A saturated signature colour makes a poor heading colour (violet headlines
  // read as an error state), so titles use it only when it is genuinely dark.
  const title = dark
    ? '#FFFFFF'
    : luma(accent) <= 0.34
      ? accent
      : '#1A1D23';

  brands.push({
    id: `brand-${slug(name)}`,
    name: humanName(name, fm),
    desc: shortDesc(fm.summary),
    category: 'brand',
    dark,
    coverStyle: 'bar',
    source: 'ppt-master',
    brandId: name,
    palette: {
      bg,
      surface,
      title,
      body,
      accent,
      border,
      onAccent: luma(accent) > 0.62 ? '#1A1D23' : '#FFFFFF',
    },
    fontTitle: fonts.title || undefined,
    fontBody: fonts.body || undefined,
  });
}

/** Perceived luminance 0..1, used for contrast decisions. */
function luma(hex) {
  const c = String(hex).replace('#', '');
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  // Rec. 601 luma
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
}

function slug(s) {
  return s
    .toLowerCase()
    .replace(/[^a-z0-9\u4e00-\u9fff]+/g, '-')
    .replace(/^-+|-+$/g, '');
}

/** Turns "mckinsey" / "中国电信" into a display name. */
function humanName(dir, fm) {
  const known = {
    mckinsey: 'McKinsey',
    bcg: 'BCG',
    bain: 'Bain',
    pwc: 'PwC',
    deloitte: 'Deloitte',
    accenture: 'Accenture',
    google: 'Google',
    microsoft: 'Microsoft',
    ibm: 'IBM',
    nvidia: 'NVIDIA',
    aws: 'AWS',
    anthropic: 'Anthropic',
    jpmorgan: 'J.P. Morgan',
    huawei: 'Huawei',
    tencent: 'Tencent',
    alibaba: 'Alibaba',
    xiaomi: 'Xiaomi',
    'zcare-rescue': 'Z-Care',
  };
  if (known[dir]) return known[dir];
  if (fm.brand_id && fm.brand_id !== dir) return fm.brand_id;
  return dir;
}

/** Perceived luminance, to decide whether text should be light or dark. */
function isDark(hex) {
  return luma(hex) < 0.55;
}

// Emitted as an ES module so both the task pane and the Node backend can import
// it statically — no fetch timing, and compile can use brand palettes too.
const banner = `/**
 * GENERATED FILE — do not edit by hand.
 *
 * Source: ppt-master templates/brands (MIT, https://github.com/hugohe3/ppt-master)
 * Regenerate: npm run brands
 *
 * Colours are approximations of each organisation's identity, not official
 * brand tokens. ${brands.length} presets extracted on ${new Date().toISOString().slice(0, 10)}.
 */

export const BRAND_TEMPLATES = `;

writeFileSync(outFile, banner + JSON.stringify(brands, null, 2) + ';\n', 'utf8');

console.log(`Wrote ${outFile}`);
console.log(`Brands: ${brands.length}`);
for (const b of brands) {
  console.log(`  ${b.name.padEnd(14)} ${b.palette.bg} / ${b.palette.accent}  ${b.dark ? 'dark ' : 'light'}  ${b.desc.slice(0, 40)}`);
}
