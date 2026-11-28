// Small self-hosted server for pptx-web.
//
// It serves the built viewer (dist/), stores uploaded .pptx files in DATA_DIR
// and exposes every file at a short public link: /p/<slug>.
//
//   /                     viewer (open any file or URL, like before)
//   /p/<slug>             viewer that opens a hosted presentation
//   /files/<slug>         the raw .pptx file (add ?download=1 to download it)
//   /admin                admin panel (HTTP Basic Auth)
//   /admin/api/...        admin API used by the panel
//   /healthz              health check for Coolify / Docker
//
// Only Node.js built-ins are used, so there is nothing extra to install.

import { createReadStream, createWriteStream } from 'node:fs';
import { mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import http from 'node:http';
import path from 'node:path';
import { timingSafeEqual, randomUUID } from 'node:crypto';
import { pipeline } from 'node:stream/promises';
import { Transform } from 'node:stream';
import { fileURLToPath } from 'node:url';

import { detectImage, extractPptxThumbnail, imageSize, injectMetaTags } from './meta.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const SLUG_PATTERN = /^[a-z0-9](?:[a-z0-9-]{0,62}[a-z0-9])?$/;
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const ZIP_SIGNATURE = Buffer.from([0x50, 0x4b, 0x03, 0x04]);

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.wasm': 'application/wasm',
};

export function createApp(options = {}) {
  const distDir = path.resolve(options.distDir ?? path.join(HERE, '..', 'dist'));
  const adminDir = path.resolve(options.adminDir ?? path.join(HERE, 'admin'));
  const dataDir = path.resolve(options.dataDir ?? '/data');
  const filesDir = path.join(dataDir, 'files');
  const coversDir = path.join(dataDir, 'covers');
  const publicDir = path.resolve(options.publicDir ?? path.join(HERE, 'public'));
  const siteName = options.siteName || 'pptx-web';
  const publicUrl = options.publicUrl ? String(options.publicUrl).replace(/\/+$/, '') : '';
  const maxCoverBytes = 5 * 1024 * 1024;
  const metaFile = path.join(dataDir, 'presentations.json');
  const adminUser = options.adminUser ?? 'admin';
  const adminPassword = options.adminPassword ?? '';
  const maxBytes = options.maxBytes ?? 200 * 1024 * 1024;

  // All metadata writes go through this queue so two uploads never clobber
  // each other's changes to presentations.json.
  let queue = Promise.resolve();
  const serial = (task) => {
    const run = queue.then(task, task);
    queue = run.catch(() => {});
    return run;
  };

  async function ready() {
    await mkdir(filesDir, { recursive: true });
    await mkdir(coversDir, { recursive: true });
  }

  async function loadMeta() {
    try {
      return JSON.parse(await readFile(metaFile, 'utf8'));
    } catch (error) {
      if (error.code === 'ENOENT') return {};
      throw error;
    }
  }

  async function saveMeta(meta) {
    const temp = `${metaFile}.${randomUUID()}.tmp`;
    await writeFile(temp, `${JSON.stringify(meta, null, 2)}\n`);
    await rename(temp, metaFile);
  }

  const fileFor = (slug) => path.join(filesDir, `${slug}.pptx`);
  const coverFor = (slug, ext) => path.join(coversDir, `${slug}.${ext}`);

  // ----------------------------------------------------------- cover images
  // Every presentation can have a preview picture for social media. By
  // default it is the thumbnail PowerPoint stores inside the .pptx; the admin
  // can upload a better one (recommended: 1200 x 630 pixels).

  async function setCover(slug, entry, buffer, type, source) {
    await removeCoverFile(slug, entry);
    await writeFile(coverFor(slug, type.ext), buffer);
    const size = imageSize(buffer);
    entry.cover = {
      source,
      ext: type.ext,
      mime: type.mime,
      width: size?.width ?? null,
      height: size?.height ?? null,
      version: Date.now().toString(36),
    };
  }

  async function removeCoverFile(slug, entry) {
    if (entry.cover) await rm(coverFor(slug, entry.cover.ext), { force: true });
    entry.cover = null;
  }

  async function refreshEmbeddedCover(slug, entry) {
    if (entry.cover?.source === 'custom') return;
    const thumbnail = await extractPptxThumbnail(fileFor(slug));
    if (thumbnail) await setCover(slug, entry, thumbnail.buffer, thumbnail.type, 'embedded');
    else await removeCoverFile(slug, entry);
  }

  function baseUrl(req) {
    if (publicUrl) return publicUrl;
    // Coolify's proxy (Traefik/Caddy) tells us the public scheme and host.
    const proto = String(req.headers['x-forwarded-proto'] ?? 'http').split(',')[0].trim();
    const host = String(req.headers['x-forwarded-host'] ?? req.headers.host ?? 'localhost').split(',')[0].trim();
    return `${proto === 'https' ? 'https' : 'http'}://${host}`;
  }

  // ---------------------------------------------------------------- helpers

  function send(res, status, body, headers = {}) {
    const payload = typeof body === 'string' || Buffer.isBuffer(body) ? body : JSON.stringify(body);
    res.writeHead(status, {
      'Content-Type': typeof body === 'object' && !Buffer.isBuffer(body) ? MIME_TYPES['.json'] : 'text/plain; charset=utf-8',
      'Content-Length': Buffer.byteLength(payload),
      ...headers,
    });
    res.end(payload);
  }

  async function sendStatic(req, res, filePath, { cache = false } = {}) {
    let info;
    try {
      info = await stat(filePath);
    } catch {
      return false;
    }
    if (!info.isFile()) return false;
    res.writeHead(200, {
      'Content-Type': MIME_TYPES[path.extname(filePath)] ?? 'application/octet-stream',
      'Content-Length': info.size,
      'Cache-Control': cache ? 'public, max-age=31536000, immutable' : 'no-cache',
      'X-Content-Type-Options': 'nosniff',
    });
    if (req.method === 'HEAD') return res.end(), true;
    await pipeline(createReadStream(filePath), res);
    return true;
  }

  // Resolve a URL path inside a folder without letting "../" escape it.
  function safeJoin(root, urlPath) {
    const resolved = path.resolve(root, `.${path.posix.normalize(`/${urlPath}`)}`);
    return resolved === root || resolved.startsWith(`${root}${path.sep}`) ? resolved : null;
  }

  function isAdmin(req) {
    if (!adminPassword) return false;
    const header = req.headers.authorization ?? '';
    if (!header.startsWith('Basic ')) return false;
    const decoded = Buffer.from(header.slice(6), 'base64').toString('utf8');
    const separator = decoded.indexOf(':');
    if (separator < 0) return false;
    return (
      safeEqual(decoded.slice(0, separator), adminUser) &&
      safeEqual(decoded.slice(separator + 1), adminPassword)
    );
  }

  function asciiFilename(title) {
    const base = String(title).replace(/[^\x20-\x7e]/g, '_').replace(/["\\]/g, '_').trim() || 'presentation';
    return base.toLowerCase().endsWith('.pptx') ? base : `${base}.pptx`;
  }

  function contentDisposition(type, title) {
    const name = String(title).toLowerCase().endsWith('.pptx') ? String(title) : `${title}.pptx`;
    return `${type}; filename="${asciiFilename(title)}"; filename*=UTF-8''${encodeURIComponent(name)}`;
  }

  // ----------------------------------------------------------- public files

  async function serveFile(req, res, slug) {
    if (!SLUG_PATTERN.test(slug)) return send(res, 404, 'Not found');
    const meta = await loadMeta();
    const entry = meta[slug];
    if (!entry) return send(res, 404, 'Presentation not found');
    let info;
    try {
      info = await stat(fileFor(slug));
    } catch {
      return send(res, 404, 'Presentation not found');
    }
    const download = new URL(req.url, 'http://x').searchParams.has('download');
    res.writeHead(200, {
      'Content-Type': PPTX_MIME,
      'Content-Length': info.size,
      'Content-Disposition': contentDisposition(download ? 'attachment' : 'inline', entry.title),
      'Cache-Control': 'no-cache',
      'Last-Modified': info.mtime.toUTCString(),
      // Lets other sites (and the GitHub Pages viewer) open the link too.
      'Access-Control-Allow-Origin': '*',
      'X-Content-Type-Options': 'nosniff',
    });
    if (req.method === 'HEAD') return res.end();
    await pipeline(createReadStream(fileFor(slug)), res);
  }

  // -------------------------------------------------------------- admin API

  async function listPresentations() {
    const meta = await loadMeta();
    return Object.entries(meta)
      .map(([slug, entry]) => ({ slug, ...entry }))
      .sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)));
  }

  async function upload(req, res, url) {
    const slug = String(url.searchParams.get('slug') ?? '').trim().toLowerCase();
    const title = String(url.searchParams.get('title') ?? '').trim().slice(0, 200) || slug;
    const replace = url.searchParams.get('replace') === '1';
    if (!SLUG_PATTERN.test(slug)) {
      return send(res, 400, { error: 'Slug: only a-z, 0-9 and "-" (no "-" at the start or end), max 64 characters.' });
    }
    const declared = Number(req.headers['content-length']);
    if (Number.isFinite(declared) && declared > maxBytes) {
      return send(res, 413, { error: `File is larger than ${Math.round(maxBytes / 1024 / 1024)} MB.` });
    }

    if (!replace && (await loadMeta())[slug]) {
      return send(res, 409, { error: `The slug "${slug}" is already used. Tick "replace" to overwrite it.` });
    }

    // Stream the body to a temp file so large decks never sit in memory.
    const temp = path.join(filesDir, `.upload-${randomUUID()}`);
    let size = 0;
    let head = Buffer.alloc(0);
    const guard = new Transform({
      transform(chunk, _encoding, callback) {
        size += chunk.length;
        if (head.length < 4) head = Buffer.concat([head, chunk]).subarray(0, 4);
        if (size > maxBytes) return callback(Object.assign(new Error('too large'), { status: 413 }));
        callback(null, chunk);
      },
    });
    try {
      await pipeline(req, guard, createWriteStream(temp));
    } catch (error) {
      await rm(temp, { force: true });
      if (error.status === 413) {
        return send(res, 413, { error: `File is larger than ${Math.round(maxBytes / 1024 / 1024)} MB.` }, { Connection: 'close' });
      }
      throw error;
    }
    if (size === 0 || !head.equals(ZIP_SIGNATURE)) {
      await rm(temp, { force: true });
      return send(res, 400, { error: 'This is not a .pptx file (old .ppt files are not supported).' });
    }

    const result = await serial(async () => {
      const meta = await loadMeta();
      const existing = meta[slug];
      if (existing && !replace) {
        await rm(temp, { force: true });
        return { status: 409, body: { error: `The slug "${slug}" is already used. Tick "replace" to overwrite it.` } };
      }
      await rename(temp, fileFor(slug));
      const now = new Date().toISOString();
      const description = url.searchParams.has('description')
        ? String(url.searchParams.get('description')).trim().slice(0, 300)
        : (existing?.description ?? '');
      const entry = {
        title,
        description,
        originalName: String(url.searchParams.get('name') ?? '').slice(0, 200) || null,
        size,
        cover: existing?.cover ?? null,
        createdAt: existing?.createdAt ?? now,
        updatedAt: now,
      };
      await refreshEmbeddedCover(slug, entry);
      meta[slug] = entry;
      await saveMeta(meta);
      return { status: existing ? 200 : 201, body: { slug, ...meta[slug] } };
    });
    return send(res, result.status, result.body);
  }

  async function update(req, res, slug) {
    const body = await readJson(req);
    const nextSlug = String(body.slug ?? slug).trim().toLowerCase();
    if (!SLUG_PATTERN.test(nextSlug)) return send(res, 400, { error: 'Invalid slug.' });
    const result = await serial(async () => {
      const meta = await loadMeta();
      if (!meta[slug]) return { status: 404, body: { error: 'Presentation not found.' } };
      if (nextSlug !== slug && meta[nextSlug]) {
        return { status: 409, body: { error: `The slug "${nextSlug}" is already used.` } };
      }
      const entry = { ...meta[slug], updatedAt: new Date().toISOString() };
      if (typeof body.title === 'string' && body.title.trim()) entry.title = body.title.trim().slice(0, 200);
      if (typeof body.description === 'string') entry.description = body.description.trim().slice(0, 300);
      if (nextSlug !== slug) {
        await rename(fileFor(slug), fileFor(nextSlug));
        if (entry.cover) await rename(coverFor(slug, entry.cover.ext), coverFor(nextSlug, entry.cover.ext));
        delete meta[slug];
      }
      meta[nextSlug] = entry;
      await saveMeta(meta);
      return { status: 200, body: { slug: nextSlug, ...entry } };
    });
    return send(res, result.status, result.body);
  }

  async function remove(res, slug) {
    const result = await serial(async () => {
      const meta = await loadMeta();
      if (!meta[slug]) return { status: 404, body: { error: 'Presentation not found.' } };
      const entry = meta[slug];
      delete meta[slug];
      await saveMeta(meta);
      await rm(fileFor(slug), { force: true });
      await removeCoverFile(slug, entry);
      return { status: 200, body: { ok: true } };
    });
    return send(res, result.status, result.body);
  }

  async function putCover(req, res, slug) {
    let buffer;
    try {
      buffer = await readBody(req, maxCoverBytes);
    } catch {
      return send(res, 413, { error: 'The image is larger than 5 MB.' }, { Connection: 'close' });
    }
    const type = detectImage(buffer);
    if (!type) return send(res, 400, { error: 'Use a JPG, PNG or WebP image.' });
    const result = await serial(async () => {
      const meta = await loadMeta();
      const entry = meta[slug];
      if (!entry) return { status: 404, body: { error: 'Presentation not found.' } };
      await setCover(slug, entry, buffer, type, 'custom');
      entry.updatedAt = new Date().toISOString();
      await saveMeta(meta);
      return { status: 200, body: { slug, ...entry } };
    });
    return send(res, result.status, result.body);
  }

  async function deleteCover(res, slug) {
    const result = await serial(async () => {
      const meta = await loadMeta();
      const entry = meta[slug];
      if (!entry) return { status: 404, body: { error: 'Presentation not found.' } };
      // Go back to the picture stored inside the .pptx, if there is one.
      await removeCoverFile(slug, entry);
      await refreshEmbeddedCover(slug, entry);
      entry.updatedAt = new Date().toISOString();
      await saveMeta(meta);
      return { status: 200, body: { slug, ...entry } };
    });
    return send(res, result.status, result.body);
  }

  async function serveCover(req, res, slug) {
    const entry = SLUG_PATTERN.test(slug) ? (await loadMeta())[slug] : null;
    if (!entry?.cover) {
      const fallback = path.join(publicDir, 'og-default.png');
      if (await sendStatic(req, res, fallback)) return;
      return send(res, 404, 'Not found');
    }
    const filePath = coverFor(slug, entry.cover.ext);
    let info;
    try {
      info = await stat(filePath);
    } catch {
      return send(res, 404, 'Not found');
    }
    res.writeHead(200, {
      'Content-Type': entry.cover.mime,
      'Content-Length': info.size,
      'Cache-Control': 'public, max-age=300',
      'Access-Control-Allow-Origin': '*',
      'X-Content-Type-Options': 'nosniff',
    });
    if (req.method === 'HEAD') return res.end();
    await pipeline(createReadStream(filePath), res);
  }

  async function servePresentationPage(req, res, slug, entry) {
    const html = await readFile(path.join(distDir, 'index.html'), 'utf8');
    const base = baseUrl(req);
    const cover = entry.cover;
    const page = injectMetaTags(html, {
      siteName,
      title: entry.title,
      description: entry.description,
      url: `${base}/p/${slug}`,
      image: cover ? `${base}/covers/${slug}?v=${cover.version}` : `${base}/og-default.png`,
      imageType: cover ? cover.mime : 'image/png',
      imageWidth: cover ? cover.width : 1200,
      imageHeight: cover ? cover.height : 630,
    });
    send(res, 200, page, { 'Content-Type': MIME_TYPES['.html'], 'Cache-Control': 'no-cache' });
  }

  async function handleAdmin(req, res, url) {
    if (!adminPassword) {
      return send(res, 503, 'Admin panel is disabled. Set the ADMIN_PASSWORD environment variable and restart.');
    }
    if (!isAdmin(req)) {
      return send(res, 401, 'Login required', { 'WWW-Authenticate': 'Basic realm="pptx-web admin", charset="UTF-8"' });
    }

    const apiMatch = /^\/admin\/api\/presentations(?:\/([^/]+)(\/cover)?)?$/.exec(url.pathname);
    if (apiMatch) {
      // Basic Auth is sent automatically by the browser, so block requests
      // that come from other websites (CSRF). Our admin page sets this header.
      if (req.method !== 'GET' && req.headers['x-pptx-admin'] !== '1') {
        return send(res, 403, { error: 'Missing admin header.' });
      }
      const slug = apiMatch[1] ? decodeURIComponent(apiMatch[1]) : null;
      if (!slug && req.method === 'GET') return send(res, 200, await listPresentations());
      if (!slug && req.method === 'POST') return upload(req, res, url);
      if (slug && !SLUG_PATTERN.test(slug)) return send(res, 404, { error: 'Presentation not found.' });
      if (slug && apiMatch[2] && req.method === 'PUT') return putCover(req, res, slug);
      if (slug && apiMatch[2] && req.method === 'DELETE') return deleteCover(res, slug);
      if (apiMatch[2]) return send(res, 405, { error: 'Method not allowed.' });
      if (slug && req.method === 'PATCH') return update(req, res, slug);
      if (slug && req.method === 'DELETE') return remove(res, slug);
      return send(res, 405, { error: 'Method not allowed.' });
    }

    if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, 'Method not allowed');
    const rel = url.pathname.replace(/^\/admin\/?/, '') || 'index.html';
    const filePath = safeJoin(adminDir, rel);
    if (filePath && (await sendStatic(req, res, filePath))) return;
    return send(res, 404, 'Not found');
  }

  // ---------------------------------------------------------------- routing

  async function handle(req, res) {
    const url = new URL(req.url, 'http://localhost');
    const { pathname } = url;

    if (pathname === '/healthz') return send(res, 200, 'ok');
    if (pathname === '/admin' || pathname.startsWith('/admin/')) return handleAdmin(req, res, url);
    if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, 'Method not allowed');

    const fileMatch = /^\/files\/([^/]+?)(?:\.pptx)?$/.exec(pathname);
    if (fileMatch) return serveFile(req, res, decodeURIComponent(fileMatch[1]));

    const viewerMatch = /^\/p\/([^/]+)\/?$/.exec(pathname);
    if (viewerMatch) {
      const slug = decodeURIComponent(viewerMatch[1]);
      const known = SLUG_PATTERN.test(slug) && (await loadMeta())[slug];
      if (!known) return send(res, 404, 'Presentation not found');
      return servePresentationPage(req, res, slug, known);
    }

    const coverMatch = /^\/covers\/([^/]+)$/.exec(pathname);
    if (coverMatch) return serveCover(req, res, decodeURIComponent(coverMatch[1]));

    if (pathname === '/og-default.png' && (await sendStatic(req, res, path.join(publicDir, 'og-default.png')))) return;

    const filePath = safeJoin(distDir, pathname === '/' ? 'index.html' : decodeURIComponent(pathname));
    if (filePath && (await sendStatic(req, res, filePath, { cache: pathname.startsWith('/assets/') }))) return;
    return send(res, 404, 'Not found');
  }

  const server = http.createServer((req, res) => {
    handle(req, res).catch((error) => {
      // The visitor closed the tab mid-download: nothing to report.
      if (error?.code === 'ERR_STREAM_PREMATURE_CLOSE') return;
      console.error(error);
      if (!res.headersSent) send(res, 500, 'Internal server error');
      else res.destroy();
    });
  });
  // Big uploads over slow connections need time.
  server.requestTimeout = 30 * 60 * 1000;

  return { server, ready };
}

function safeEqual(a, b) {
  const left = Buffer.from(String(a));
  const right = Buffer.from(String(b));
  return left.length === right.length && timingSafeEqual(left, right);
}

async function readBody(req, limit) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > limit) throw new Error('Body too large');
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

async function readJson(req) {
  let raw = '';
  for await (const chunk of req) {
    raw += chunk;
    if (raw.length > 10_000) throw new Error('Body too large');
  }
  try {
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}
