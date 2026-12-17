// Minimal static web server for the production build (no npm dependencies).
// Serves dist/etl-generation-tool/browser and answers Angular routes with index.html, so deep links and refresh work.
//
//   node deploy/serve.mjs                 -> http://0.0.0.0:8080 (reachable at http://<vm-ip>:8080)
//   $env:PORT=9000; node deploy/serve.mjs -> another port
//
// Environment: PORT (default 8080), HOST (default 0.0.0.0 = all network interfaces), APP_DIR (default: the build output).

import { createServer } from 'node:http';
import { createReadStream, existsSync, statSync } from 'node:fs';
import { extname, join, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = resolve(process.env.APP_DIR ?? fileURLToPath(new URL('../dist/etl-generation-tool/browser', import.meta.url)));
const HOST = process.env.HOST ?? '0.0.0.0';
const PORT = Number(process.env.PORT ?? 8080);
const INDEX = join(ROOT, 'index.html');

if (!existsSync(INDEX)) {
  console.error(`index.html not found in ${ROOT}. Run "npm run build:prod" first (or set APP_DIR).`);
  process.exit(1);
}

const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.txt': 'text/plain; charset=utf-8',
  '.map': 'application/json; charset=utf-8',
};

/** Build output names carry a content hash (main-ABCD1234.js): those can be cached for good. */
const HASHED = /-[A-Z0-9]{8}\.(js|css)$/;

function fileFor(urlPath) {
  let rel;
  try {
    rel = decodeURIComponent(urlPath.split('?')[0]);
  } catch {
    return null;
  }
  const full = resolve(join(ROOT, rel));
  if (full !== ROOT && !full.startsWith(ROOT + sep)) return null;
  try {
    return statSync(full).isFile() ? full : null;
  } catch {
    return null;
  }
}

function send(res, file, method) {
  const name = file.split(sep).pop() ?? '';
  res.setHeader('Content-Type', TYPES[extname(file).toLowerCase()] ?? 'application/octet-stream');
  res.setHeader('Cache-Control', HASHED.test(name) ? 'public, max-age=31536000, immutable' : 'no-cache');
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.statusCode = 200;
  if (method === 'HEAD') return res.end();
  createReadStream(file).on('error', () => res.destroy()).pipe(res);
}

createServer((req, res) => {
  if (req.method !== 'GET' && req.method !== 'HEAD') {
    res.writeHead(405, { Allow: 'GET, HEAD' }).end();
    return;
  }
  const file = fileFor(req.url ?? '/');
  if (file) return send(res, file, req.method);

  // Unknown path: an Angular route (no file extension, or a browser page request) gets index.html; a missing asset gets 404.
  const path = (req.url ?? '/').split('?')[0];
  const wantsPage = !extname(path) || (req.headers.accept ?? '').includes('text/html');
  if (wantsPage) return send(res, INDEX, req.method);
  res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }).end('Not found');
}).listen(PORT, HOST, () => {
  console.log(`ETL Generation and Validation Tool: serving ${ROOT}`);
  console.log(`Listening on http://${HOST === '0.0.0.0' ? '<this-machine-ip>' : HOST}:${PORT}/`);
});
