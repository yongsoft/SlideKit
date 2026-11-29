/**
 * Structured logging for the backend.
 *
 * Two outputs, two audiences:
 *   - JSONL files  -> machine-readable, for later analysis and tuning
 *   - console      -> human-readable, so you can watch a run in the terminal
 *
 * Every log line carries the request id, so one compile can be traced end to end
 * (request -> spec -> SVG -> compiler -> file) by grepping a single id.
 */
import { createWriteStream, existsSync, mkdirSync, readdirSync, readFileSync, statSync, unlinkSync } from 'node:fs';
import { join } from 'node:path';
import { randomUUID } from 'node:crypto';

import { config } from './config.mjs';

const LEVELS = { debug: 10, info: 20, warn: 30, error: 40 };
const MAX_BUFFER = 300;

let logDir = null;
let stream = null;
let streamDay = null;
let minLevel = LEVELS[config.logLevel] ?? LEVELS.info;

/** In-memory ring buffer so /api/logs is instant and needs no file scan. */
const recent = [];

export function initLogger(dir = config.logDir) {
  logDir = dir;
  mkdirSync(logDir, { recursive: true });
  minLevel = LEVELS[config.logLevel] ?? LEVELS.info;
  return logDir;
}

function dayStamp(d = new Date()) {
  return d.toISOString().slice(0, 10);
}

function fileFor(day) {
  return join(logDir, `backend-${day}.jsonl`);
}

function ensureStream(day) {
  if (!logDir) initLogger();
  if (stream && streamDay === day) return stream;
  if (stream) {
    try {
      stream.end();
    } catch {
      /* already closed */
    }
  }
  streamDay = day;
  stream = createWriteStream(fileFor(day), { flags: 'a' });
  stream.on('error', () => {
    // A broken log file must never take the service down.
    stream = null;
  });
  return stream;
}

/** Deletes log files older than `days`. */
export function pruneLogs(days = config.logKeepDays) {
  if (!existsSync(logDir)) return 0;
  const cutoff = Date.now() - days * 86400_000;
  let removed = 0;
  for (const name of readdirSync(logDir)) {
    if (!/^backend-\d{4}-\d{2}-\d{2}\.jsonl$/.test(name)) continue;
    const full = join(logDir, name);
    if (statSync(full).mtimeMs < cutoff) {
      try {
        unlinkSync(full);
        removed += 1;
      } catch {
        /* keep going */
      }
    }
  }
  return removed;
}

const pad = (n, w = 2) => String(n).padStart(w, '0');

function consoleLine(entry) {
  const t = new Date(entry.ts);
  const time = `${pad(t.getHours())}:${pad(t.getMinutes())}:${pad(t.getSeconds())}.${pad(t.getMilliseconds(), 3)}`;
  const tag = entry.level.toUpperCase().padEnd(5);
  const scope = entry.scope ? ` [${entry.scope}]` : '';
  const rid = entry.rid ? ` {${entry.rid.slice(0, 8)}}` : '';
  let line = `${time} ${tag}${scope}${rid} ${entry.msg}`;

  if (entry.data && Object.keys(entry.data).length) {
    line += ` ${compact(entry.data)}`;
  }
  return line;
}

function compact(obj) {
  const parts = [];
  for (const [k, v] of Object.entries(obj)) {
    if (v === undefined || v === null) continue;
    if (typeof v === 'object') {
      parts.push(`${k}=${JSON.stringify(v)}`);
    } else if (typeof v === 'string' && v.includes(' ')) {
      parts.push(`${k}="${v}"`);
    } else {
      parts.push(`${k}=${v}`);
    }
  }
  return parts.length ? parts.join(' ') : '';
}

/**
 * @param {'debug'|'info'|'warn'|'error'} level
 * @param {string} scope short subsystem name, e.g. 'compile' or 'api'
 * @param {string} msg human-readable one-liner
 * @param {object} [data] structured fields
 */
export function log(level, scope, msg, data = {}) {
  const lvl = LEVELS[level] ?? LEVELS.info;
  if (lvl < minLevel) return null;

  const entry = {
    ts: new Date().toISOString(),
    level,
    scope,
    msg,
    ...(data.rid ? { rid: data.rid } : {}),
    ...(Object.keys(data).length ? { data: stripRid(data) } : {}),
  };

  recent.push(entry);
  if (recent.length > MAX_BUFFER) recent.splice(0, recent.length - MAX_BUFFER);

  const s = ensureStream(dayStamp());
  if (s) {
    try {
      s.write(`${JSON.stringify(entry)}\n`);
    } catch {
      /* ignore */
    }
  }

  if (config.logConsole) {
    const line = consoleLine(entry);
    if (level === 'error') console.error(line);
    else if (level === 'warn') console.warn(line);
    else console.log(line);
  }

  return entry;
}

function stripRid(data) {
  const { rid, ...rest } = data;
  return rest;
}

export const debug = (scope, msg, data) => log('debug', scope, msg, data);
export const info = (scope, msg, data) => log('info', scope, msg, data);
export const warn = (scope, msg, data) => log('warn', scope, msg, data);
export const error = (scope, msg, data) => log('error', scope, msg, data);

/** Creates a request id and a logger pre-bound to it. */
export function requestScope(scope) {
  const rid = randomUUID();
  return {
    rid,
    debug: (msg, data = {}) => log('debug', scope, msg, { ...data, rid }),
    info: (msg, data = {}) => log('info', scope, msg, { ...data, rid }),
    warn: (msg, data = {}) => log('warn', scope, msg, { ...data, rid }),
    error: (msg, data = {}) => log('error', scope, msg, { ...data, rid }),
  };
}

/** Times a stage and logs its duration whatever the outcome. */
export async function timed(scope, name, fn, data = {}) {
  const start = Date.now();
  try {
    const result = await fn();
    log('info', scope, `${name} ok`, { ...data, ms: Date.now() - start });
    return result;
  } catch (err) {
    log('error', scope, `${name} failed`, {
      ...data,
      ms: Date.now() - start,
      error: err?.message || String(err),
    });
    throw err;
  }
}

/** Returns recent in-memory entries, newest last. */
export function recentEntries({ limit = 100, level = null, scope = null } = {}) {
  const floor = level ? (LEVELS[level] ?? 0) : 0;
  return recent
    .filter((e) => (!level || (LEVELS[e.level] ?? 0) >= floor) && (!scope || e.scope === scope))
    .slice(-limit);
}

/**
 * Reads a day's log file. Useful when the process restarted and the in-memory
 * buffer no longer has the entry you are chasing.
 */
export function readDay(day = dayStamp(), { limit = 500, level = null, scope = null } = {}) {
  const file = fileFor(day);
  if (!existsSync(file)) return [];
  const floor = level ? (LEVELS[level] ?? 0) : 0;
  const lines = readFileSync(file, 'utf8').split('\n').filter(Boolean);
  const parsed = [];
  for (const line of lines) {
    try {
      const e = JSON.parse(line);
      if (level && (LEVELS[e.level] ?? 0) < floor) continue;
      if (scope && e.scope !== scope) continue;
      parsed.push(e);
    } catch {
      /* skip malformed line */
    }
  }
  return parsed.slice(-limit);
}

export function logFiles() {
  if (!existsSync(logDir)) return [];
  return readdirSync(logDir)
    .filter((n) => /^backend-\d{4}-\d{2}-\d{2}\.jsonl$/.test(n))
    .sort()
    .map((n) => {
      const s = statSync(join(logDir, n));
      return { name: n, bytes: s.size, mtime: s.mtimeMs };
    });
}

/** Flushes and closes the write stream (used by tests and shutdown). */
export function closeLogger() {
  if (stream) {
    try {
      stream.end();
    } catch {
      /* ignore */
    }
    stream = null;
    streamDay = null;
  }
}
