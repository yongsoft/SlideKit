/**
 * Configuration for the SlideKit backend.
 *
 * Values come from real environment variables first, then from `.env` files.
 * No dependency on dotenv — the parser below is deliberately small.
 */
import { readFileSync, existsSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));

/** Minimal .env reader: KEY=VALUE, # comments, optional quotes. */
export function loadEnvFile(path) {
  if (!existsSync(path)) return {};
  const out = {};
  for (const raw of readFileSync(path, 'utf8').split('\n')) {
    const line = raw.trim();
    if (!line || line.startsWith('#')) continue;
    const eq = line.indexOf('=');
    if (eq < 1) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      value = value.slice(1, -1);
    }
    out[key] = value;
  }
  return out;
}

/**
 * .env lookup order, most specific first:
 *   1. server/.env   — where the README tells you to put it
 *   2. .env          — project root, for people who prefer that
 * Real environment variables always win over both.
 */
const envFiles = [join(here, '.env'), join(here, '..', '.env')];
const fileEnv = envFiles.reduce((acc, path) => ({ ...acc, ...loadEnvFile(path) }), {});
const pick = (key, fallback = '') => process.env[key] ?? fileEnv[key] ?? fallback;

/**
 * ppt-master is now an *optional* fallback, not a requirement.
 *
 * The default engine writes .pptx directly in Node (server/deck.mjs), so a stock
 * checkout needs no Python at all. The SVG-compile path stays behind
 * ENGINE=pptmaster for anyone who wants it; it can live either inside the
 * project (`SlideKit/ppt-master`) or beside it (`Dev/ppt-master`), and the ones
 * that exist are probed rather than configured.
 */
function detectPptMaster() {
  const explicit = pick('PPT_MASTER_PATH', '');
  const candidates = explicit
    ? [resolve(explicit)]
    : [
        join(here, '..', 'ppt-master'), // vendored inside SlideKit/
        join(here, '..', '..', 'ppt-master'), // sibling of SlideKit/
      ];

  const SCRIPT = 'skills/ppt-master/scripts/svg_to_pptx.py';
  for (const dir of candidates) {
    if (existsSync(join(dir, SCRIPT))) return dir;
  }
  return candidates[0];
}

const pptMasterPath = detectPptMaster();

export const config = {
  port: Number(pick('PORT', '3456')),

  /**
   * Which writer produces .pptx files.
   *   pptxgenjs  (default) pure Node, ~1 ms/page, no Python, theme-driven
   *   pptmaster            SVG -> DrawingML via a Python subprocess
   */
  engine: pick('ENGINE', 'pptxgenjs').trim().toLowerCase() === 'pptmaster' ? 'pptmaster' : 'pptxgenjs',

  pptMasterPath,
  // Prefer ppt-master's own venv when present — it has python-pptx et al.
  pythonPath: pick('PYTHON_PATH', defaultPython(pptMasterPath)),
  compileTimeoutMs: Number(pick('COMPILE_TIMEOUT_MS', '120000')),

  // OpenAI-compatible chat endpoint. Leave the key empty to run without AI:
  // the task pane then reports it and falls back to the local outline mode.
  aiBaseUrl: pick('AI_BASE_URL', 'https://api.openai.com/v1'),
  aiApiKey: pick('AI_API_KEY', ''),
  aiModel: pick('AI_MODEL', 'gpt-4o-mini'),
  aiTimeoutMs: Number(pick('AI_TIMEOUT_MS', '90000')),

  // Where compiled .pptx files land.
  outDir: resolve(pick('OUT_DIR', join(here, '..', 'out'))),

  // Logging. Files are JSONL, one per day, pruned after LOG_KEEP_DAYS.
  logDir: resolve(pick('LOG_DIR', join(here, '..', 'logs'))),
  logLevel: pick('LOG_LEVEL', 'info'),
  logKeepDays: Number(pick('LOG_KEEP_DAYS', '30')),
  logConsole: pick('LOG_CONSOLE', 'true') !== 'false',
  // Full compiler stdout/stderr is large; keep it only when debugging.
  logCompilerOutput: pick('LOG_COMPILER_OUTPUT', 'true') !== 'false',

  // Task pane origin, for CORS.
  allowedOrigins: pick('ALLOWED_ORIGINS', 'https://localhost:3000')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean),

  // Which env file was actually read, surfaced by /api/health for debugging.
  envFile: envFiles.find((p) => existsSync(p)) || null,
};

function defaultPython(dir) {
  for (const rel of ['.venv/bin/python', 'venv/bin/python']) {
    const candidate = join(dir, rel);
    if (existsSync(candidate)) return candidate;
  }
  return 'python3';
}

export function llmConfigured() {
  return Boolean(config.aiApiKey && config.aiModel && config.aiBaseUrl);
}
