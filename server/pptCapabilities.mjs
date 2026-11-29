/**
 * ppt-master capabilities exposed as services.
 *
 * ppt-master ships 84 Python scripts. Only a subset is usable outside its agent
 * workflow: the deterministic ones. This module wraps those, and each function
 * says plainly what it can and cannot do — a wrapper that oversells a checker is
 * worse than no wrapper.
 *
 * Wrappable (deterministic CLI):
 *   - svg_quality_checker.py   page geometry / text / contrast diagnostics
 *   - animation_config.py      scaffold and validate the motion sidecar
 *   - text_measure.py          measure and wrap text to a pixel width
 *   - analyze_images.py        objective image file facts
 *
 * Not wrappable (these are Markdown instructions executed by an AI agent, not
 * programs): the Strategist planning, the two-stage confirmation, and template
 * selection. Those are reimplemented in ai.mjs / planner.mjs as LLM prompts.
 */
import { mkdir, rm, writeFile, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { existsSync } from 'node:fs';

import { scriptPath, runPython, runJson } from './pyRunner.mjs';
import { getTemplate, metricsFor } from '../src/templates.js';
import { config } from './config.mjs';
import { info, warn, debug } from './log.mjs';

/** Which wrappable capabilities are actually present in the checkout. */
export function capabilityStatus() {
  const want = {
    quality: 'svg_quality_checker.py',
    animations: 'animation_config.py',
    textMeasure: 'text_measure.py',
    imageAnalysis: 'analyze_images.py',
    templateApply: 'apply_template.py',
    imageGen: 'image_gen.py',
    imageSearch: 'image_search.py',
  };
  const out = {};
  for (const [key, rel] of Object.entries(want)) {
    out[key] = Boolean(scriptPath(rel));
  }
  return { available: out, python: config.pythonPath };
}

/* ------------------------------------------------------------------ */
/* quality                                                             */
/* ------------------------------------------------------------------ */

/**
 * Builds a `spec_lock.md` for the given template and canvas.
 *
 * This is the single change that unlocks ppt-master's *real* page checks. Without
 * a lock the checker stops at "Master export requires spec_lock.md typography
 * rows" and never gets to geometry, text extents or contrast. With one, blocking
 * drops to zero and it starts reporting genuine design drift (for example a font
 * size that falls outside every declared role anchor).
 *
 * The size anchors are taken from metricsFor(), i.e. the exact values the
 * painters use, so the lock cannot disagree with the rendered pages.
 */
export function buildSpecLock(templateId, size) {
  const tpl = getTemplate(templateId);
  const m = metricsFor(size);
  const p = tpl.palette;

  const roles = [
    ['title', m.pageTitleSize],
    ['cover_title', m.coverTitleSize],
    ['subtitle', m.subtitleSize],
    ['body', m.bodySize],
    ['bullet', m.bulletSize],
  ].filter(([, v]) => Number.isFinite(v) && v > 0);

  const family = tpl.fontTitle || 'PingFang SC';

  return [
    '<!-- ppt-master-schema: spec-lock/v1 -->',
    '# Execution Lock',
    '',
    '## canvas',
    `- viewBox: 0 0 ${size.width} ${size.height}`,
    '- format: PPT 16:9',
    '',
    '## colors',
    `- bg: ${p.bg}`,
    `- primary: ${p.accent}`,
    `- accent: ${p.accent}`,
    `- text: ${p.title}`,
    '',
    '## typography',
    `- font_family: ${family}`,
    `- title_family: ${tpl.fontTitle || family}`,
    `- body_family: ${tpl.fontBody || family}`,
    ...roles.map(([role, v]) => `- ${role}: ${v}`),
    '',
    '## icons',
    '- library: none',
    '- inventory: none',
    '',
    '## pptx_structure',
    '- mode: flat',
    '',
    '## forbidden',
    '- `mask`, `<style>`, `class`, external CSS, `<foreignObject>`, `textPath`, `@font-face`, `<animate*>`, `<set>`, `<script>` / event attributes, `<iframe>`',
    '- HTML named entities in text; write typography as raw Unicode and escape XML reserved characters',
    '',
  ].join('\n');
}

/** Severity buckets the checker uses. Mapped to something a UI can colour.
 */
const SEVERITY = { blocking: 'error', introduced: 'warning', inherited: 'info' };

/**
 * Runs ppt-master's SVG quality checker over a set of page SVGs.
 *
 * What it genuinely checks: element bounds, text extents against their boxes,
 * contrast, grouping conventions, and its own authoring contract.
 *
 * Caveat worth knowing: SlideKit's SVGs are a display list rendered to SVG, not
 * ppt-master's authoring format, so the checker reports a lot of "noncanonical"
 * advisories that are not real defects. Those are filtered out below by default
 * so the output stays actionable.
 *
 * @param {Array<{name:string, svg:string}>} svgs
 * @param {{stage?:'early'|'final', includeAdvisories?:boolean}} [opts]
 */
export async function checkQuality(svgs, opts = {}) {
  const script = scriptPath('svg_quality_checker.py');
  if (!script) throw new Error('svg_quality_checker.py not found in the ppt-master checkout');
  if (!svgs?.length) throw new Error('No pages to check');

  const stage = opts.stage === 'early' ? 'early' : 'final';
  const work = join(tmpdir(), `SlideKit-qc-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`);
  const dir = join(work, 'svg_output');
  // The checker writes to <parent-of-target>/validation/, i.e. the project root
  // when the target is its svg_output/ directory. Verified against the CLI.
  const reportPath = join(work, 'validation', 'svg_quality_report.json');

  try {
    await mkdir(dir, { recursive: true });
    for (let i = 0; i < svgs.length; i++) {
      await writeFile(join(dir, `${String(i + 1).padStart(2, '0')}.svg`), svgs[i].svg, 'utf8');
    }

    // A project-level lock file. Without it the checker stops at a configuration
    // error and never inspects the pages themselves.
    if (opts.templateId && opts.size) {
      await writeFile(join(work, 'spec_lock.md'), buildSpecLock(opts.templateId, opts.size), 'utf8');
    }

    let stdout = '';
    try {
      const run = await runPython(
        [script, dir, '--canonical-authoring', '--stage', stage, '--json'],
        { cwd: work, timeoutMs: Math.min(config.compileTimeoutMs, 90_000) },
      );
      stdout = run.stdout;
    } catch (err) {
      // The checker exits non-zero when it finds blocking issues; that is a
      // normal result, not a failure of the wrapper.
      stdout = err.stdout || '';
      if (!stdout) throw err;
      debug('quality', 'checker exited non-zero, parsing output anyway');
    }

    const report = existsSync(reportPath)
      ? parseReportFile(await readFile(reportPath, 'utf8'))
      : parseReportFromStdout(stdout);

    info('quality', 'checked pages', {
      pages: svgs.length,
      stage,
      ok: report.ok,
      blocking: report.counts.blocking,
      warnings: report.counts.warnings,
      noiseDropped: report.counts.noiseDropped ?? 0,
    });

    return report;
  } finally {
    await rm(work, { recursive: true, force: true }).catch(() => {});
  }
}

function parseReportFile(text) {
  try {
    return normaliseReport(JSON.parse(text));
  } catch {
    return emptyReport();
  }
}

/**
 * Fallback when the JSON report is missing: scrape the counts from the human
 * summary. Detail is lost, so `ok` is derived from the same numbers to stay
 * consistent with the counts.
 */
function parseReportFromStdout(stdout) {
  const report = emptyReport();
  const blocking = /blocking:\s*(\d+)/i.exec(stdout);
  const introduced = /introduced:\s*(\d+)/i.exec(stdout);
  if (blocking) report.counts.blocking = Number(blocking[1]);
  if (introduced) report.counts.warnings = Number(introduced[1]);
  report.ok = report.counts.blocking === 0;
  report.detailAvailable = false;
  return report;
}

function emptyReport() {
  return { ok: true, blocking: [], warnings: [], advisories: [], counts: { blocking: 0, warnings: 0, advisories: 0 } };
}

/** Turns ppt-master's nested report into a flat, UI-friendly shape. */
function normaliseReport(raw) {
  const out = emptyReport();
  const categories = raw.categories || raw;

  // Advisories that describe a difference from ppt-master's own file
  // conventions rather than a defect. SlideKit renders a display list, so these
  // fire on every page and would bury anything actionable.
  const isNoise = (m) => /noncanonical|data-pptx-|authoring contract|ungrouped top-level/i.test(m);

  let noiseDropped = 0;

  for (const [key, sev] of Object.entries(SEVERITY)) {
    const bucket = categories[key];
    const issues = bucket?.issues || (Array.isArray(bucket) ? bucket : []);

    for (const issue of issues) {
      const message = String(issue.message || issue.detail || issue).slice(0, 400);
      if (sev !== 'error' && isNoise(message)) {
        noiseDropped += 1;
        continue;
      }
      const item = { page: issue.page || issue.file || null, severity: sev, message };
      if (sev === 'error') out.blocking.push(item);
      else if (sev === 'warning') out.warnings.push(item);
      else out.advisories.push(item);
    }
  }

  // Trust the checker's own totals over our item count: a category can carry a
  // count without listing every issue. Warnings subtract the noise we dropped.
  const blockingTotal = Math.max(out.blocking.length, categories.blocking?.count ?? 0);
  const introducedTotal = Math.max(
    out.warnings.length,
    (categories.introduced?.count ?? out.warnings.length) - noiseDropped,
  );

  out.counts = {
    blocking: blockingTotal,
    warnings: introducedTotal,
    advisories: out.advisories.length,
    noiseDropped,
  };
  out.ok = blockingTotal === 0;
  out.detailAvailable = true;
  if (raw.summary) out.summary = raw.summary;
  return out;
}

/* ------------------------------------------------------------------ */
/* text measurement                                                    */
/* ------------------------------------------------------------------ */

/**
 * Measures and wraps text using ppt-master's own font metrics, so a preview can
 * agree with what the exporter will compute.
 *
 * @param {string} text
 * @param {{width:number, fontSize:number, fontFamily?:string}} opts
 */
export async function measureText(text, opts) {
  const script = scriptPath('text_measure.py');
  if (!script) throw new Error('text_measure.py not found');
  const { width, fontSize, fontFamily = 'PingFang SC' } = opts || {};
  if (!width || !fontSize) throw new Error('width and fontSize are required');

  try {
    const json = await runJson(script, [
      'wrap',
      String(text),
      '--width',
      String(width),
      '--font-size',
      String(fontSize),
      '--font-family',
      fontFamily,
    ], { timeoutMs: 30_000 });
    return json;
  } catch (err) {
    warn('textMeasure', 'measurement failed, caller should fall back', { error: err.message });
    throw err;
  }
}

/* ------------------------------------------------------------------ */
/* animations                                                          */
/* ------------------------------------------------------------------ */

/**
 * Scaffolds a motion sidecar from page SVGs.
 *
 * Requires pages that carry `<g id="...">` groups: the scaffolder enumerates
 * animatable group ids, and a flat SVG has none, so this returns an empty
 * scaffold for SlideKit's current output. Reported honestly rather than silently.
 */
export async function scaffoldAnimations(svgs) {
  const script = scriptPath('animation_config.py');
  if (!script) throw new Error('animation_config.py not found');

  const work = join(tmpdir(), `SlideKit-anim-${Date.now()}`);
  const dir = join(work, 'svg_output');
  try {
    await mkdir(dir, { recursive: true });
    for (let i = 0; i < svgs.length; i++) {
      await writeFile(join(dir, `${String(i + 1).padStart(2, '0')}.svg`), svgs[i].svg, 'utf8');
    }

    // A project-level lock file. Without it the checker stops at a configuration
    // error and never inspects the pages themselves.
    if (opts.templateId && opts.size) {
      await writeFile(join(work, 'spec_lock.md'), buildSpecLock(opts.templateId, opts.size), 'utf8');
    }
    const { stdout } = await runPython([script, 'scaffold', work], { cwd: work, timeoutMs: 60_000 });
    const sidecar = join(work, 'animations.json');
    const data = existsSync(sidecar) ? JSON.parse(await readFile(sidecar, 'utf8')) : null;
    const groups = data ? countGroups(data) : 0;
    return {
      ok: true,
      groups,
      sidecar: data,
      note:
        groups === 0
          ? 'No animatable groups found. SlideKit pages are flat shapes, so the scaffolder has nothing to target; enabling animation needs pages authored with <g id> blocks.'
          : null,
      raw: stdout.slice(0, 500),
    };
  } finally {
    await rm(work, { recursive: true, force: true }).catch(() => {});
  }
}

function countGroups(obj) {
  if (!obj || typeof obj !== 'object') return 0;
  if (Array.isArray(obj)) return obj.reduce((n, v) => n + countGroups(v), 0);
  let n = 0;
  for (const [k, v] of Object.entries(obj)) {
    if (k === 'groups' && Array.isArray(v)) n += v.length;
    else if (typeof v === 'object') n += countGroups(v);
  }
  return n;
}
