/**
 * Minimal HTTPS static server for the add-in.
 *
 * Office requires HTTPS even for localhost, so this uses the locally trusted
 * certificate from office-addin-dev-certs. The first run may ask for your
 * macOS password in order to trust the certificate.
 *
 * Usage: npm start   (then open PowerPoint)
 */
import https from 'node:https';
import { readFile, stat } from 'node:fs/promises';
import { extname, join, normalize, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import devCerts from 'office-addin-dev-certs';

import { handleApi } from '../server/api.mjs';
import { engineStatus } from '../server/render.mjs';
import { config, llmConfigured } from '../server/config.mjs';
import { initLogger, pruneLogs, info, error, closeLogger } from '../server/log.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const PORT = Number(process.env.PORT) || 3000;

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.map': 'application/json',
};

async function handler(req, res) {
  try {
    const parsed = new URL(req.url || '/', `https://localhost:${PORT}`);

    // API lives on the same origin as the task pane, which keeps it out of
    // mixed-content and CORS trouble.
    if (parsed.pathname.startsWith('/api/')) {
      await handleApi(req, res, parsed);
      return;
    }

    const urlPath = decodeURIComponent(parsed.pathname);
    let rel = normalize(urlPath).replace(/^(\.\.[/\\])+/, '');
    if (rel === '/' || rel === '\\' || rel === '') rel = '/src/taskpane.html';
    // Browsers always ask for a favicon; serve the manifest icon instead of 404.
    if (rel === '/favicon.ico') rel = '/assets/manifest/icon-32.png';

    const filePath = join(root, rel);
    if (!filePath.startsWith(root)) {
      res.writeHead(403).end('Forbidden');
      return;
    }

    const fileInfo = await stat(filePath).catch(() => null);
    if (!fileInfo || fileInfo.isDirectory()) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }).end('Not found: ' + rel);
      return;
    }

    const body = await readFile(filePath);
    res.writeHead(200, {
      'Content-Type': MIME[extname(filePath).toLowerCase()] || 'application/octet-stream',
      'Cache-Control': 'no-store',
      // Office task panes are embedded in a frame
      'X-Frame-Options': 'ALLOWALL',
    });
    res.end(body);
  } catch (err) {
    error('server', 'request failed', { url: req.url, error: err?.message || String(err) });
    res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' }).end(String(err));
  }
}

initLogger();
const pruned = pruneLogs();

const options = await devCerts.getHttpsServerOptions();
const server = https.createServer(options, handler);

server.listen(PORT, '127.0.0.1', () => {
  const engines = engineStatus();
  const ai = llmConfigured();
  const svgReady = engines.engines.pptmaster.available;

  info('server', 'started', {
    url: `https://localhost:${PORT}`,
    engine: engines.active,
    svgFallback: svgReady ? 'ready' : 'unavailable',
    model: ai ? config.aiModel : 'not configured',
    logDir: config.logDir,
    logLevel: config.logLevel,
  });

  if (pruned) info('server', 'pruned old log files', { removed: pruned });

  console.log('');
  console.log(`  SlideKit is running: https://localhost:${PORT}/src/taskpane.html`);
  console.log('');
  console.log(`  Engine     : ${engines.active}${engines.active === 'pptxgenjs' ? ' (in-process, no Python)' : ''}`);
  console.log(`  SVG backup : ${svgReady ? 'available (ENGINE=pptmaster to use)' : 'not installed (optional)'}`);
  console.log(`  AI model   : ${ai ? `configured (${config.aiModel})` : 'not configured — set AI_API_KEY in server/.env'}`);
  console.log(`  Logs       : ${config.logDir} (level ${config.logLevel}, keep ${config.logKeepDays}d)`);
  console.log('');
  console.log('  Next: keep this running, then open SlideKit inside PowerPoint.');
  console.log('  Stop: Ctrl+C');
  console.log('');
});

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    info('server', 'shutting down', { signal });
    closeLogger();
    server.close(() => process.exit(0));
    // Do not hang forever on lingering keep-alive sockets.
    setTimeout(() => process.exit(0), 1500).unref();
  });
}
