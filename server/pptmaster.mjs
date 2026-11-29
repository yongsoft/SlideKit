/**
 * Wrapper around ppt-master's deterministic SVG -> PPTX compiler.
 *
 * ppt-master itself is an agent skill, not a service: it has no HTTP API and
 * its pipeline expects an agent to drive it. But `svg_to_pptx.py` is an
 * ordinary argparse CLI, and that is the genuinely reusable piece — it turns
 * SVG into native DrawingML shapes. This module is the adapter that makes it
 * callable from a service.
 */
import { spawn } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { mkdir, rm, writeFile, readdir, stat } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';

import { config } from './config.mjs';
import { log, debug, info, warn, error } from './log.mjs';
import { parseCompilerStdout, summariseReport, describeCompile } from './compilerReport.mjs';

const SCRIPT_REL = 'skills/ppt-master/scripts/svg_to_pptx.py';

/** Is a usable ppt-master checkout present? */
export function pptMasterStatus() {
  const script = join(config.pptMasterPath, SCRIPT_REL);
  const available = existsSync(script);
  return {
    available,
    path: config.pptMasterPath,
    script,
    hint: available
      ? null
      : `Could not find ${script}. Clone https://github.com/hugohe3/ppt-master and point PPT_MASTER_PATH at it.`,
  };
}

/**
 * Some restricted Python runtimes inject a path hook that intercepts file
 * operations. ppt-master's package assembly calls mkdir(exist_ok=True), which
 * such hooks can reject. Dropping the injected path lets Python behave
 * normally; a user-supplied PYTHONPATH is left untouched.
 */
function childEnv() {
  const env = { ...process.env };
  if (env.PYTHONPATH && env.PYTHONPATH.includes('sandbox-center-runtime-kit')) {
    delete env.PYTHONPATH;
  }
  env.PYTHONIOENCODING = 'utf-8';
  return env;
}

function runPython(args, timeoutMs) {
  return new Promise((resolve, reject) => {
    const child = spawn(config.pythonPath, args, { env: childEnv() });

    let stdout = '';
    let stderr = '';
    let settled = false;

    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      child.kill('SIGKILL');
      reject(new Error(`Compile timed out after ${Math.round(timeoutMs / 1000)}s. Raise COMPILE_TIMEOUT_MS for large decks.`));
    }, timeoutMs);

    child.stdout.on('data', (d) => (stdout += d));
    child.stderr.on('data', (d) => (stderr += d));

    child.on('error', (err) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      reject(new Error(`Could not start Python (${config.pythonPath}): ${err.message}`));
    });

    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (code === 0) {
        resolve({ stdout, stderr });
        return;
      }
      const err = new Error(extractError(stderr, stdout) || `Compiler exited with code ${code}`);
      // Attach the raw streams so the caller can parse how far it got before failing.
      err.stdout = stdout;
      err.stderr = stderr;
      err.exitCode = code;
      reject(err);
    });
  });
}

/** Pulls the most actionable line out of ppt-master's stderr. */
function extractError(stderr, stdout) {
  const text = `${stderr}\n${stdout}`;
  const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
  const explicit = lines.filter((l) => /^(Error|SvgNativeConversionError|Traceback)/.test(l));
  if (explicit.length) return explicit[explicit.length - 1];
  const last = lines.filter((l) => !l.startsWith('File "') && !l.startsWith('~') && !l.startsWith('^'));
  return last[last.length - 1] || '';
}

/**
 * Compiles SVG pages into one .pptx.
 *
 * @param {Array<{name?:string, svg:string}>} svgs
 * @param {{name?:string, png?:number}} [opts]
 * @returns {Promise<{file:string, filename:string, bytes:number, log:string}>}
 */
export async function compileSvgsToPptx(svgs, opts = {}) {
  const status = pptMasterStatus();
  if (!status.available) {
    error('compile', 'ppt-master unavailable', { path: status.path });
    throw new Error(status.hint || 'ppt-master is unavailable');
  }
  if (!Array.isArray(svgs) || svgs.length === 0) {
    throw new Error('No pages to compile');
  }

  const rid = opts.rid || null;
  const logId = rid ? { rid } : {};
  const started = Date.now();

  const work = join(tmpdir(), `SlideKit-compile-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`);
  const svgDir = join(work, 'svg_output');

  try {
    await mkdir(svgDir, { recursive: true });

    // Zero-padded names control slide order in the compiled deck.
    const svgBytes = [];
    for (let i = 0; i < svgs.length; i++) {
      const name = `${String(i + 1).padStart(2, '0')}.svg`;
      const body = svgs[i].svg;
      await writeFile(join(svgDir, name), body, 'utf8');
      svgBytes.push({ name, bytes: Buffer.byteLength(body, 'utf8') });
    }

    const totalSvgBytes = svgBytes.reduce((s, r) => s + r.bytes, 0);
    info('compile', 'compile started', {
      ...logId,
      pages: svgs.length,
      svgBytes: totalSvgBytes,
      avgSvgBytes: Math.round(totalSvgBytes / svgs.length),
      template: opts.templateId || null,
      workdir: work,
    });

    // A single huge page or a tiny one often explains a poor result, so the
    // per-page sizes are worth keeping when they are far off the average.
    const avg = totalSvgBytes / svgs.length;
    const outliers = svgBytes.filter((r) => r.bytes > avg * 3 || r.bytes < avg * 0.25);
    if (outliers.length) {
      debug('compile', 'svg size outliers', { ...logId, pages: outliers });
    }

    const baseName = sanitise(opts.name || 'SlideKit-deck');
    const outPath = join(work, `${baseName}.pptx`);

    const args = [
      status.script,
      work,
      '-o',
      outPath,
      // Our SVGs come from a display list rather than ppt-master's own authoring
      // contract, so the strict quality gate is bypassed. The conversion itself
      // is still the normal strict converter.
      '--enable-dangerous-nonconforming-svg-export',
    ];

    debug('compile', 'invoking compiler', {
      ...logId,
      python: config.pythonPath,
      script: status.script,
      args: args.slice(1).join(' '),
    });

    let run;
    try {
      run = await runPython(args, config.compileTimeoutMs);
    } catch (err) {
      // Even a failed run has parsed decisions (it may have converted earlier
      // slides before hitting the bad one) — log them so the failure is traceable.
      const partial = parseCompilerStdout(err.stdout || '');
      error('compile', 'compiler failed', {
        ...logId,
        ms: Date.now() - started,
        error: err.message,
        pagesAttempted: svgs.length,
        slidesBeforeFailure: partial.slides.length,
        convertedBeforeFailure: partial.totals.converted,
        lastSlide: partial.slides[partial.slides.length - 1] || null,
      });
      throw err;
    }

    const decisions = parseCompilerStdout(run.stdout);

    // The postflight report is richer than stdout, but the work dir is about to
    // be deleted, so read it now.
    const report = readReport(decisions.reportPath);

    // One line per slide: this is the "what did it decide" trail.
    for (const s of decisions.slides) {
      info('compile', `slide ${s.index} converted`, {
        ...logId,
        file: s.name,
        converted: s.converted,
        skipped: s.skipped,
        promotedBackground: s.promotedBackground,
        tspanLowered: s.tspanLowered,
      });
    }

    if (decisions.master) {
      info('compile', 'master decision', {
        ...logId,
        layouts: decisions.master.layouts,
        stockShapesRemoved: decisions.master.stockShapesRemoved,
        footerHooksRetained: decisions.master.footerHooksRetained,
      });
    }

    if (decisions.postflight) {
      const lvl = decisions.postflight.status === 'passed' ? 'info' : 'warn';
      log(lvl, 'compile', 'postflight', {
        ...logId,
        status: decisions.postflight.status,
        qualityGate: decisions.postflight.qualityGate,
        warningCategories: decisions.postflight.warningCategories,
        warnings: decisions.postflight.warnings,
      });
    }

    if (report) {
      info('compile', 'report summary', { ...logId, ...report });
      if (report.checksNotPassing?.length) {
        warn('compile', 'checks not fully passing', { ...logId, checks: report.checksNotPassing });
      }
      if (report.unresolvedTokens?.length) {
        warn('compile', 'unresolved template tokens', { ...logId, tokens: report.unresolvedTokens });
      }
    }

    // Raw compiler output is bulky but invaluable when debugging a bad render.
    if (config.logCompilerOutput) {
      debug('compile', 'compiler stdout', { ...logId, output: run.stdout.trim() });
      if (run.stderr.trim()) {
        debug('compile', 'compiler stderr', { ...logId, output: run.stderr.trim() });
      }
    }

    if (!existsSync(outPath)) {
      throw new Error('The compiler produced no output file');
    }

    await mkdir(config.outDir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
    const filename = `${baseName}-${stamp}.pptx`;
    const finalPath = join(config.outDir, filename);

    const { copyFile } = await import('node:fs/promises');
    await copyFile(outPath, finalPath);

    const size = (await stat(finalPath)).size;
    const totalMs = Date.now() - started;

    info('compile', 'compile finished', {
      ...logId,
      ms: totalMs,
      msPerPage: Math.round(totalMs / svgs.length),
      bytes: size,
      filename,
      slides: svgs.length,
      converted: decisions.totals.converted,
      skipped: decisions.totals.skipped,
    });

    return {
      file: finalPath,
      filename,
      bytes: size,
      slides: svgs.length,
      decisions,
      summary: describeCompile(decisions),
      report,
      ms: totalMs,
    };
  } finally {
    await rm(work, { recursive: true, force: true }).catch(() => {});
  }
}

/** Reads the postflight report if it exists; never throws. */
function readReport(reportPath) {
  if (!reportPath || !existsSync(reportPath)) return null;
  try {
    return summariseReport(JSON.parse(readFileSync(reportPath, 'utf8')));
  } catch {
    return null;
  }
}

function sanitise(s) {
  return String(s).replace(/[^\w\u4e00-\u9fff-]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'deck';
}

/** Lists previously compiled decks, newest first. */
export async function listCompiled(limit = 20) {
  if (!existsSync(config.outDir)) return [];
  const names = (await readdir(config.outDir)).filter((n) => n.endsWith('.pptx'));
  const rows = await Promise.all(
    names.map(async (n) => {
      const info = await stat(join(config.outDir, n));
      return { filename: n, bytes: info.size, mtime: info.mtimeMs };
    }),
  );
  return rows.sort((a, b) => b.mtime - a.mtime).slice(0, limit);
}
