/**
 * Parses ppt-master's compiler output into structured decisions.
 *
 * Why parse text at all: `svg_to_pptx.py` has no --json flag, so its stdout is
 * the only record of what it decided per slide (how many elements converted,
 * skipped, or promoted to a background). The postflight report file is richer
 * but only appears on success, so stdout parsing covers failures too.
 *
 * Pure functions only — no file or process access — so this is unit testable.
 */

const num = (s) => {
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
};

/**
 * Parses the human-readable stdout of svg_to_pptx.py.
 *
 * @param {string} stdout
 * @returns {object} decisions
 */
export function parseCompilerStdout(stdout) {
  const lines = String(stdout ?? '').split('\n');
  let pendingTspan = false;
  const out = {
    canvas: null,
    slideSize: null,
    svgCount: null,
    mode: null,
    chartTables: null,
    structure: null,
    imageOptimization: null,
    transition: null,
    notes: null,
    slides: [],
    totals: { converted: 0, skipped: 0, promotedBackground: 0 },
    master: null,
    theme: null,
    postflight: null,
    warnings: [],
    outputPath: null,
    tracePath: null,
    reportPath: null,
    completed: false,
  };

  for (const raw of lines) {
    const line = raw.trim();
    if (!line) continue;

    let m;

    if ((m = line.match(/^Using SVG viewBox dimensions:\s*([\d.]+)\s+([\d.]+)/))) {
      out.canvas = { width: num(m[1]), height: num(m[2]) };
      continue;
    }

    if ((m = line.match(/^Slide dimensions:\s*([\d.]+)\s*x\s*([\d.]+)/))) {
      out.slideSize = { width: num(m[1]), height: num(m[2]) };
      continue;
    }

    if ((m = line.match(/^SVG file count:\s*(\d+)/))) {
      out.svgCount = num(m[1]);
      continue;
    }

    if ((m = line.match(/^Mode:\s*(.+)$/))) {
      out.mode = m[1].trim();
      continue;
    }

    if ((m = line.match(/^Native table\/chart objects:\s*(.+)$/))) {
      out.chartTables = m[1].trim();
      continue;
    }

    if ((m = line.match(/^PPTX structure:\s*(.+)$/))) {
      out.structure = m[1].trim();
      continue;
    }

    if ((m = line.match(/^Image optimization:\s*(.+)$/))) {
      out.imageOptimization = m[1].trim();
      continue;
    }

    if ((m = line.match(/^Transition effect:\s*(.+)$/))) {
      out.transition = m[1].trim();
      continue;
    }

    if ((m = line.match(/^Speaker notes:\s*(.+)$/))) {
      out.notes = m[1].trim();
      continue;
    }

    // Per-slide conversion result.
    if ((m = line.match(/^Converted (\d+) elements?, skipped (\d+), promoted (\d+) background/))) {
      out.slides.push({
        index: out.slides.length + 1,
        name: null,
        converted: num(m[1]),
        skipped: num(m[2]),
        promotedBackground: num(m[3]),
        tspanLowered: pendingTspan,
      });
      pendingTspan = false;
      out.totals.converted += num(m[1]) ?? 0;
      out.totals.skipped += num(m[2]) ?? 0;
      out.totals.promotedBackground += num(m[3]) ?? 0;
      continue;
    }

    // [Slide 2/3] 02.svg (Native) — pairs with the previous "Converted" line.
    if ((m = line.match(/^\[Slide (\d+)\/(\d+)\]\s+(\S+)/))) {
      const idx = num(m[1]);
      const target = out.slides.find((s) => s.index === idx) || out.slides[out.slides.length - 1];
      if (target) target.name = m[3];
      continue;
    }

    if (/^Lowering positional <tspan>|^Lowered positional <tspan>/.test(line)) {
      // This line is printed *before* the "Converted" line of the same slide, so
      // flag it for the next slide entry rather than the previous one.
      pendingTspan = true;
      continue;
    }

    // Flat structure: project-owned Master + Blank Layout (10 stock layout(s),
    // 2 stock content shape(s) removed, 6 system footer hook(s) retained)
    if ((m = line.match(/^Flat structure:\s*(.+)$/))) {
      const detail = m[1];
      out.master = {
        summary: detail,
        layouts: match1(detail, /(\d+) stock layout/),
        stockShapesRemoved: match1(detail, /(\d+) stock content shape/),
        footerHooksRetained: match1(detail, /(\d+) system footer hook/),
      };
      continue;
    }

    if ((m = line.match(/^Flat theme:\s*(.+)$/))) {
      out.theme = { summary: m[1].trim(), parts: match1(m[1], /(\d+) theme part/) };
      continue;
    }

    if ((m = line.match(/^\[POSTFLIGHT\]\s+status=(\S+)\s+quality_gate=(\S+)\s+slides=(\d+)/))) {
      out.postflight = {
        status: m[1],
        qualityGate: m[2],
        slides: num(m[3]),
        warningCategories: match1(line, /warning_categories=(\d+)/),
        warnings: [],
      };
      continue;
    }

    if ((m = line.match(/^\[POSTFLIGHT\]\[WARNING\]\s+(.+)$/))) {
      if (out.postflight) out.postflight.warnings.push(m[1].trim());
      else out.warnings.push(m[1].trim());
      continue;
    }

    if ((m = line.match(/^\[Done\]\s+Saved:\s*(.+)$/))) {
      out.outputPath = m[1].trim();
      out.completed = true;
      continue;
    }

    if ((m = line.match(/^\s*Trace:\s*(.+)$/))) {
      out.tracePath = m[1].trim();
      continue;
    }

    if ((m = line.match(/^\s*\[REPORT\]\s*(.+)$/)) || (m = line.match(/^\s*Report:\s*(.+)$/))) {
      out.reportPath = m[1].trim();
      continue;
    }

    if (/^(Warning|WARNING):/.test(line)) {
      out.warnings.push(line.replace(/^(Warning|WARNING):\s*/, ''));
    }
  }

  return out;
}

function match1(text, re) {
  const m = String(text).match(re);
  return m ? num(m[1]) : null;
}

/**
 * Condenses the postflight report.json into the fields worth logging.
 *
 * @param {object} report parsed report.json
 */
export function summariseReport(report) {
  if (!report || typeof report !== 'object') return null;

  const checks = report.checks || {};
  const nonPassing = Object.entries(checks)
    .filter(([, v]) => v && !['passed', 'enforced-at-build', 'not-applicable'].includes(String(v)))
    .map(([k, v]) => `${k}=${v}`);

  const fonts = report.resources?.fonts || {};
  const images = report.resources?.images || {};

  return {
    status: report.status ?? null,
    slides: report.package?.slides ?? null,
    masters: report.package?.masters ?? null,
    layouts: report.package?.layouts ?? null,
    notes: report.package?.notes ?? null,
    bytes: report.output?.bytes ?? null,
    svgSlideCount: report.source?.svg_slide_count ?? null,
    fingerprint: report.source?.fingerprint?.digest?.slice(0, 12) ?? null,
    checksNotPassing: nonPassing,
    fonts: fonts.stacks || [],
    unsafeFonts: fonts.unsafe_exported_faces || [],
    images: { dataUri: images.data_uri ?? 0, local: images.local ?? 0, external: images.external ?? 0 },
    unresolvedTokens: report.resources?.unresolved_template_tokens || [],
    transition: report.deck_motion?.transition?.effect ?? null,
    animation: report.deck_motion?.animation?.effect ?? null,
    dangerousNormalizationCount: report.export_policy?.dangerous_normalization_count ?? null,
  };
}

/** One-line human summary of a compile, used in API responses and the UI. */
export function describeCompile(decisions) {
  if (!decisions) return '';
  const parts = [];
  if (decisions.svgCount) parts.push(`${decisions.svgCount} pages`);
  parts.push(`${decisions.totals.converted} shapes converted`);
  if (decisions.totals.skipped) parts.push(`${decisions.totals.skipped} skipped`);
  if (decisions.totals.promotedBackground) parts.push(`${decisions.totals.promotedBackground} backgrounds promoted`);
  if (decisions.master?.stockShapesRemoved) parts.push(`${decisions.master.stockShapesRemoved} stock shapes removed`);
  if (decisions.postflight?.status) parts.push(`postflight ${decisions.postflight.status}`);
  return parts.join(', ');
}
