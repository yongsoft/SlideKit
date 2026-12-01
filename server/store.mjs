/**
 * Where finished decks live on disk.
 *
 * Kept separate from both engines so switching engines does not change how
 * /api/download or /api/decks behave — only who writes the bytes.
 */

import { existsSync } from 'node:fs';
import { mkdir, readdir, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

import { config } from './config.mjs';

/** Strips characters that are illegal or awkward in a filename. */
export function sanitiseName(name, fallback = 'SlideKit-deck') {
  const cleaned = String(name ?? '')
    .replace(/[\\/:*?"<>|\u0000-\u001F]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 80);
  return cleaned || fallback;
}

/** `2026-11-30T13-45-12`, filesystem-safe and sortable. */
export function stamp(date = new Date()) {
  return date.toISOString().replace(/[:.]/g, '-').slice(0, 19);
}

/**
 * Writes a deck into the output directory and returns its public identity.
 *
 * @param {Buffer} buffer deck bytes
 * @param {string} title used for the filename
 * @returns {Promise<{file:string, filename:string, bytes:number}>}
 */
export async function saveDeck(buffer, title) {
  await mkdir(config.outDir, { recursive: true });
  const filename = `${sanitiseName(title)}-${stamp()}.pptx`;
  const file = join(config.outDir, filename);
  await writeFile(file, buffer);
  return { file, filename, bytes: buffer.length };
}

/** Most recently written decks, newest first. */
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
