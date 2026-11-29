/**
 * HTTP API, mounted on the same origin as the task pane.
 *
 * Same-origin matters: the task pane is served over https://localhost:3000, and
 * a browser blocks cross-origin http:// calls from an https page as mixed
 * content. Mounting /api here avoids that and makes CORS unnecessary.
 *
 * Routes
 *   GET  /api/health          capability report
 *   POST /api/generate        conversation -> page specs (LLM)
 *   POST /api/compile         page specs -> .pptx (ppt-master)
 *   GET  /api/download?f=     serve a compiled deck
 *   GET  /api/decks           recently compiled decks
 *   GET  /api/logs            recent backend log entries
 *   GET  /api/logs/files      log files on disk
 */
import { createReadStream, existsSync } from 'node:fs';
import { join, basename } from 'node:path';

import { config, llmConfigured } from './config.mjs';
import { generateSpec, validateSpec } from './ai.mjs';
import { compileSvgsToPptx, pptMasterStatus, listCompiled } from './pptmaster.mjs';
import { requestScope, recentEntries, readDay, logFiles } from './log.mjs';
import { checkQuality, capabilityStatus, scaffoldAnimations } from './pptCapabilities.mjs';
import { planStage1, planStage2 } from './planner.mjs';
import { getTemplate } from '../src/templates.js';
import { buildPageOps } from '../src/features/paint.js';
import { opsToSvg } from '../src/core/opsToSvg.js';

const MAX_BODY = 1024 * 512;

/** Keeps a user brief to a sane size before it reaches the model. */
const clampBrief = (s) => String(s ?? '').replace(/\s+/g, ' ').trim().slice(0, 4000); // 512 KB is far more than a page spec needs

function sendJson(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(body),
    'Cache-Control': 'no-store',
  });
  res.end(body);
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on('data', (c) => {
      size += c.length;
      if (size > MAX_BODY) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => {
      if (chunks.length === 0) return resolve({});
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
      } catch {
        reject(new Error('Request body is not valid JSON'));
      }
    });
    req.on('error', reject);
  });
}

/** Renders a spec into SVG strings using the same layout code as the add-in. */
export function specToSvgs(pages, templateId, size = { width: 960, height: 540 }) {
  const tpl = getTemplate(templateId);
  return pages.map((page) => opsToSvg(buildPageOps(page, tpl, size), size));
}

export async function handleApi(req, res, url) {
  const path = url.pathname;

  try {
    if (path === '/api/health' && req.method === 'GET') {
      const pm = pptMasterStatus();
      return sendJson(res, 200, {
        ok: true,
        pptMaster: pm,
        llm: {
          configured: llmConfigured(),
          model: llmConfigured() ? config.aiModel : null,
          baseUrl: llmConfigured() ? config.aiBaseUrl : null,
        },
        envFile: config.envFile,
        outDir: config.outDir,
        logDir: config.logDir,
        capabilities: capabilityStatus(),
      });
    }

    if (path === '/api/generate' && req.method === 'POST') {
      const rlog = requestScope('generate');
      const started = Date.now();
      const body = await readBody(req);
      const messages = Array.isArray(body.messages) ? body.messages : [];
      const cleaned = messages
        .filter((m) => m && typeof m.content === 'string' && (m.role === 'user' || m.role === 'assistant'))
        .map((m) => ({ role: m.role, content: String(m.content).slice(0, 4000) }));
      if (cleaned.length === 0) return sendJson(res, 400, { error: 'No conversation content provided' });

      const lastUser = [...cleaned].reverse().find((m) => m.role === 'user');
      rlog.info('generate requested', {
        turns: cleaned.length,
        prompt: lastUser ? lastUser.content.slice(0, 200) : null,
        model: config.aiModel,
      });

      const spec = await generateSpec(cleaned);

      rlog.info('generate produced spec', {
        ms: Date.now() - started,
        title: spec.title,
        pages: spec.pages.length,
        kinds: spec.pages.reduce((acc, p) => ({ ...acc, [p.kind]: (acc[p.kind] || 0) + 1 }), {}),
      });

      return sendJson(res, 200, { ok: true, rid: rlog.rid, ...spec });
    }

    if (path === '/api/compile' && req.method === 'POST') {
      const rlog = requestScope('compile');
      const body = await readBody(req);

      // Accept either raw page specs or a pre-validated spec object.
      const spec = body.pages ? body : body.spec;
      if (!spec) return sendJson(res, 400, { error: 'No page content provided' });

      const normalised = validateSpec({ title: spec.title || 'slides', pages: spec.pages || spec });
      const size = body.size || { width: 960, height: 540 };
      if (!size?.width || !size?.height) return sendJson(res, 400, { error: 'Invalid canvas size' });

      rlog.info('compile requested', {
        title: normalised.title,
        pages: normalised.pages.length,
        template: body.templateId || null,
        canvas: `${size.width}x${size.height}`,
      });

      const svgs = specToSvgs(normalised.pages, body.templateId, size);
      const result = await compileSvgsToPptx(
        svgs.map((svg, i) => ({ name: `${i + 1}.svg`, svg })),
        { name: normalised.title, templateId: body.templateId, rid: rlog.rid },
      );

      return sendJson(res, 200, {
        ok: true,
        rid: rlog.rid,
        ...result,
        url: `/api/download?f=${encodeURIComponent(result.filename)}`,
        title: normalised.title,
      });
    }

    if (path === '/api/download' && req.method === 'GET') {
      const requested = basename(url.searchParams.get('f') || '');
      if (!requested || !requested.endsWith('.pptx')) {
        return sendJson(res, 400, { error: 'Invalid filename' });
      }
      const file = join(config.outDir, requested);
      if (!existsSync(file)) return sendJson(res, 404, { error: 'File not found or already cleaned up' });

      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        'Content-Disposition': `attachment; filename="${encodeURIComponent(requested)}"`,
        'Cache-Control': 'no-store',
      });
      createReadStream(file).pipe(res);
      return undefined;
    }

    if (path === '/api/decks' && req.method === 'GET') {
      return sendJson(res, 200, { ok: true, decks: await listCompiled() });
    }

    if (path === '/api/logs' && req.method === 'GET') {
      const limit = Math.min(Number(url.searchParams.get('limit')) || 200, 2000);
      const level = url.searchParams.get('level') || null;
      const scope = url.searchParams.get('scope') || null;
      const rid = url.searchParams.get('rid') || null;
      const day = url.searchParams.get('day') || null;

      // Without ?day, serve the in-memory buffer (fast, survives nothing);
      // with ?day, read the file so entries survive a restart.
      let entries = day ? readDay(day, { limit, level, scope }) : recentEntries({ limit, level, scope });
      if (rid) entries = entries.filter((e) => e.rid === rid);

      return sendJson(res, 200, { ok: true, count: entries.length, entries });
    }

    if (path === '/api/logs/files' && req.method === 'GET') {
      return sendJson(res, 200, { ok: true, dir: config.logDir, files: logFiles() });
    }

    /* --- ppt-master capability endpoints ------------------------------ */

    if (path === '/api/capabilities' && req.method === 'GET') {
      return sendJson(res, 200, { ok: true, ...capabilityStatus() });
    }

    if (path === '/api/quality' && req.method === 'POST') {
      const rlog = requestScope('quality');
      const body = await readBody(req);
      const spec = body.pages ? body : body.spec;
      if (!spec) return sendJson(res, 400, { error: 'No page content provided' });

      const normalised = validateSpec({ title: spec.title || 'slides', pages: spec.pages || spec });
      const size = body.size || { width: 960, height: 540 };
      const svgs = specToSvgs(normalised.pages, body.templateId, size);

      rlog.info('quality requested', {
        pages: normalised.pages.length,
        template: body.templateId || null,
        stage: body.stage || 'final',
      });

      const report = await checkQuality(
        svgs.map((svg, i) => ({ name: `${i + 1}.svg`, svg })),
        { stage: body.stage, templateId: body.templateId, size },
      );

      return sendJson(res, 200, { ok: true, rid: rlog.rid, ...report });
    }

    if (path === '/api/animations' && req.method === 'POST') {
      const rlog = requestScope('animations');
      const body = await readBody(req);
      const spec = body.pages ? body : body.spec;
      if (!spec) return sendJson(res, 400, { error: 'No page content provided' });

      const normalised = validateSpec({ title: spec.title || 'slides', pages: spec.pages || spec });
      const size = body.size || { width: 960, height: 540 };
      const svgs = specToSvgs(normalised.pages, body.templateId, size);
      const result = await scaffoldAnimations(svgs);
      rlog.info('animations scaffolded', { groups: result.groups, pages: svgs.length });
      return sendJson(res, 200, { ok: true, rid: rlog.rid, ...result });
    }

    if (path === '/api/plan' && req.method === 'POST') {
      const rlog = requestScope('plan');
      const body = await readBody(req);
      const brief = clampBrief(body.brief);
      const stage = body.stage === 'stage2' ? 'stage2' : 'stage1';
      if (!brief) return sendJson(res, 400, { error: 'A brief is required' });

      rlog.info('plan requested', { stage, briefChars: brief.length, model: config.aiModel });

      const result =
        stage === 'stage2'
          ? await planStage2(brief, body.contract)
          : await planStage1(brief);

      rlog.info('plan produced', {
        stage,
        pages: result.roster?.length ?? null,
        directions: result.directions?.length ?? null,
        designMode: result.design_mode ?? null,
      });

      // Stage 1 output is a contract; Stage 2 output is a roster.
      return sendJson(res, 200, { ok: true, rid: rlog.rid, stage, ...result });
    }

    return sendJson(res, 404, { error: `Unknown endpoint ${path}` });
  } catch (err) {
    // Upstream model problems are not this server's fault, so they are not 500.
    const status =
      err.code === 'LLM_NOT_CONFIGURED'
        ? 503
        : err.code === 'LLM_AUTH' || err.code === 'LLM_ENDPOINT'
          ? 502
          : 500;
    return sendJson(res, status, { error: err.message || String(err), code: err.code || null });
  }
}
