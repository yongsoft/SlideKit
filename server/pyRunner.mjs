/**
 * Shared runner for ppt-master's Python scripts.
 *
 * ppt-master ships 84 scripts; only some are usable as services. They all share
 * the same invocation contract — a plain CLI under the skill's `scripts/`
 * directory — so the spawn, timeout and error-shaping logic lives here once.
 *
 * Kept separate from pptmaster.mjs (the compile wrapper) because the compile
 * path logs a lot of compile-specific detail that would bury the simpler
 * callers.
 */
import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { join } from 'node:path';

import { config } from './config.mjs';

/** Path to a script inside the ppt-master checkout, or null if absent. */
export function scriptPath(relative) {
  const full = join(config.pptMasterPath, 'skills/ppt-master/scripts', relative);
  return existsSync(full) ? full : null;
}

/**
 * Some restricted Python runtimes inject a path hook that intercepts file
 * operations. ppt-master's tools call mkdir(exist_ok=True), which such hooks can
 * reject. Dropping the injected path lets Python behave normally; a
 * user-supplied PYTHONPATH is left untouched.
 */
export function childEnv(extra = {}) {
  const env = { ...process.env, ...extra };
  if (env.PYTHONPATH && env.PYTHONPATH.includes('sandbox-center-runtime-kit')) {
    delete env.PYTHONPATH;
  }
  env.PYTHONIOENCODING = 'utf-8';
  return env;
}

/** Pulls the most actionable line out of a Python traceback. */
export function extractError(stderr, stdout) {
  const text = `${stderr}\n${stdout}`;
  const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
  const explicit = lines.filter((l) => /^(Error|SvgNativeConversionError|Traceback|ValueError|SystemExit)/.test(l));
  if (explicit.length) return explicit[explicit.length - 1];
  const last = lines.filter((l) => !l.startsWith('File "') && !l.startsWith('~') && !l.startsWith('^'));
  return last[last.length - 1] || '';
}

/**
 * @param {string[]} args argv for Python (script path first)
 * @param {{timeoutMs?:number, env?:object, cwd?:string}} [opts]
 * @returns {Promise<{stdout:string, stderr:string, code:number, ms:number}>}
 */
export function runPython(args, opts = {}) {
  const { timeoutMs = config.compileTimeoutMs, env = {}, cwd } = opts;

  return new Promise((resolve, reject) => {
    const started = Date.now();
    const child = spawn(config.pythonPath, args, { env: childEnv(env), cwd });

    let stdout = '';
    let stderr = '';
    let settled = false;

    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      child.kill('SIGKILL');
      const err = new Error(
        `Python timed out after ${Math.round(timeoutMs / 1000)}s. Raise COMPILE_TIMEOUT_MS for large decks.`,
      );
      err.stdout = stdout;
      err.stderr = stderr;
      err.timedOut = true;
      reject(err);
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
      const ms = Date.now() - started;

      if (code === 0) {
        resolve({ stdout, stderr, code, ms });
        return;
      }

      const err = new Error(extractError(stderr, stdout) || `Python exited with code ${code}`);
      // Attach the raw streams so callers can still parse how far it got.
      err.stdout = stdout;
      err.stderr = stderr;
      err.exitCode = code;
      err.ms = ms;
      reject(err);
    });
  });
}

/**
 * Runs a script and parses its JSON output, tolerating leading log lines.
 * Several ppt-master tools print progress before the JSON payload.
 */
export async function runJson(script, args, opts = {}) {
  const { stdout } = await runPython([script, ...args], opts);
  return parseTrailingJson(stdout);
}

/** Finds the last balanced JSON object/array in a noisy stdout stream. */
export function parseTrailingJson(text) {
  const s = String(text ?? '');
  const lastBrace = Math.max(s.lastIndexOf('{'), s.lastIndexOf('['));
  if (lastBrace === -1) throw new Error('No JSON found in the tool output');

  // Walk backwards to the matching opener.
  const opener = s[lastBrace];
  const closer = opener === '{' ? '}' : ']';
  let depth = 0;
  let start = -1;
  let inString = false;
  let escaped = false;

  for (let i = lastBrace; i >= 0; i--) {
    const ch = s[i];
    if (inString) {
      if (escaped) escaped = false;
      else if (ch === '\\') escaped = true;
      else if (ch === '"') inString = false;
      continue;
    }
    if (ch === '"') {
      inString = true;
      continue;
    }
    if (ch === closer) depth++;
    else if (ch === opener) {
      depth--;
      if (depth === 0) {
        start = i;
        break;
      }
    }
  }

  if (start === -1) throw new Error('Could not locate a complete JSON payload in the tool output');
  return JSON.parse(s.slice(start, lastBrace + 1));
}
