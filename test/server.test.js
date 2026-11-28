import assert from 'node:assert/strict';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import test from 'node:test';

import { createApp } from '../server/app.js';

const PPTX = Buffer.concat([Buffer.from([0x50, 0x4b, 0x03, 0x04]), Buffer.alloc(64, 1)]);
const AUTH = { Authorization: `Basic ${Buffer.from('admin:secret').toString('base64')}` };
const ADMIN = { ...AUTH, 'X-Pptx-Admin': '1' };

async function start(t, options = {}) {
  const root = await mkdtemp(path.join(tmpdir(), 'pptx-web-'));
  const distDir = path.join(root, 'dist');
  await mkdir(distDir);
  await writeFile(path.join(distDir, 'index.html'), '<!doctype html><title>viewer</title>');
  const { server, ready } = createApp({
    distDir,
    dataDir: path.join(root, 'data'),
    adminPassword: 'secret',
    ...options,
  });
  await ready();
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(async () => {
    server.closeAllConnections();
    await new Promise((resolve) => server.close(resolve));
    await rm(root, { recursive: true, force: true });
  });
  const base = `http://127.0.0.1:${server.address().port}`;
  return (pathname, init) => fetch(`${base}${pathname}`, init);
}

const upload = (request, query, body = PPTX, headers = ADMIN) =>
  request(`/admin/api/presentations?${query}`, { method: 'POST', headers, body });

test('serves the viewer and a health check', async (t) => {
  const request = await start(t);
  assert.equal(await (await request('/')).text(), '<!doctype html><title>viewer</title>');
  assert.equal((await request('/healthz')).status, 200);
  assert.equal((await request('/../../etc/passwd')).status, 404);
});

test('admin requires a password', async (t) => {
  const request = await start(t);
  const response = await request('/admin/api/presentations');
  assert.equal(response.status, 401);
  assert.match(response.headers.get('www-authenticate'), /Basic/);
  const wrong = { Authorization: `Basic ${Buffer.from('admin:nope').toString('base64')}` };
  assert.equal((await request('/admin/', { headers: wrong })).status, 401);
});

test('admin is disabled without ADMIN_PASSWORD', async (t) => {
  const request = await start(t, { adminPassword: '' });
  assert.equal((await request('/admin/', { headers: AUTH })).status, 503);
});

test('uploads a presentation and serves it at its slug', async (t) => {
  const request = await start(t);
  const created = await upload(request, 'slug=team-deck&title=Team%20Deck&name=deck.pptx');
  assert.equal(created.status, 201);
  assert.equal((await created.json()).slug, 'team-deck');

  const file = await request('/files/team-deck');
  assert.equal(file.status, 200);
  assert.equal(file.headers.get('access-control-allow-origin'), '*');
  assert.match(file.headers.get('content-disposition'), /inline; filename="Team Deck.pptx"/);
  assert.deepEqual(Buffer.from(await file.arrayBuffer()), PPTX);

  assert.equal((await request('/p/team-deck')).status, 200);
  assert.equal((await request('/p/missing')).status, 404);
  assert.equal((await request('/files/missing')).status, 404);

  const list = await (await request('/admin/api/presentations', { headers: AUTH })).json();
  assert.equal(list.length, 1);
  assert.equal(list[0].title, 'Team Deck');
});

test('rejects bad slugs, duplicates, non-pptx files and CSRF', async (t) => {
  const request = await start(t);
  assert.equal((await upload(request, 'slug=Bad_Slug')).status, 400);
  assert.equal((await upload(request, 'slug=-x')).status, 400);
  assert.equal((await upload(request, 'slug=ok', Buffer.from('hello'))).status, 400);
  assert.equal((await upload(request, 'slug=ok', PPTX, AUTH)).status, 403);

  assert.equal((await upload(request, 'slug=ok')).status, 201);
  assert.equal((await upload(request, 'slug=ok')).status, 409);
  const replacement = Buffer.concat([PPTX, Buffer.from('v2')]);
  assert.equal((await upload(request, 'slug=ok&replace=1', replacement)).status, 200);
  assert.equal((await (await request('/files/ok')).arrayBuffer()).byteLength, replacement.length);
});

test('rejects files above the size limit', async (t) => {
  const request = await start(t, { maxBytes: 32 });
  assert.equal((await upload(request, 'slug=big')).status, 413);
  assert.equal((await request('/files/big')).status, 404);
});

test('renames and deletes presentations', async (t) => {
  const request = await start(t);
  await upload(request, 'slug=old-name');
  const renamed = await request('/admin/api/presentations/old-name', {
    method: 'PATCH',
    headers: { ...ADMIN, 'Content-Type': 'application/json' },
    body: JSON.stringify({ slug: 'new-name', title: 'New' }),
  });
  assert.equal(renamed.status, 200);
  assert.equal((await request('/files/old-name')).status, 404);
  assert.equal((await request('/files/new-name')).status, 200);

  const deleted = await request('/admin/api/presentations/new-name', { method: 'DELETE', headers: ADMIN });
  assert.equal(deleted.status, 200);
  assert.equal((await request('/files/new-name')).status, 404);
});

const FIXTURE = new URL('./fixtures/chapter-1-v9.0.pptx', import.meta.url);
// Smallest valid PNG header with a 1200 x 630 size (enough for type + size detection).
const PNG = Buffer.concat([
  Buffer.from('89504e470d0a1a0a0000000d49484452', 'hex'),
  Buffer.from([0, 0, 0x04, 0xb0, 0, 0, 0x02, 0x76]),
  Buffer.alloc(16),
]);

test('uses the thumbnail inside the .pptx as social media preview', async (t) => {
  const { readFile } = await import('node:fs/promises');
  const request = await start(t);
  const deck = await readFile(FIXTURE);
  const created = await (await upload(request, 'slug=net&title=Networking%20%26%20%22More%22&description=Chapter%201', deck)).json();
  assert.equal(created.cover.source, 'embedded');
  assert.equal(created.cover.mime, 'image/jpeg');
  assert.ok(created.cover.width > 0);

  const page = await (
    await request('/p/net', { headers: { 'X-Forwarded-Proto': 'https', 'X-Forwarded-Host': 'slides.example.com' } })
  ).text();
  assert.match(page, /<title>Networking &amp; &quot;More&quot;<\/title>/);
  assert.match(page, /<meta property="og:url" content="https:\/\/slides\.example\.com\/p\/net" \/>/);
  assert.match(page, /<meta property="og:image" content="https:\/\/slides\.example\.com\/covers\/net\?v=/);
  assert.match(page, /<meta property="og:description" content="Chapter 1" \/>/);
  assert.match(page, /<meta name="twitter:card" content="summary" \/>/);
  assert.equal((page.match(/name="description"/g) ?? []).length, 1);

  const cover = await request('/covers/net');
  assert.equal(cover.status, 200);
  assert.equal(cover.headers.get('content-type'), 'image/jpeg');
});

test('custom preview image, default image and rename', async (t) => {
  const request = await start(t, { publicUrl: 'https://slides.example.com/', siteName: 'My Slides' });
  await upload(request, 'slug=plain');

  // No thumbnail in the file: the default picture is used.
  let page = await (await request('/p/plain')).text();
  assert.match(page, /og:image" content="https:\/\/slides\.example\.com\/og-default\.png"/);
  assert.match(page, /og:site_name" content="My Slides"/);
  assert.match(page, /twitter:card" content="summary_large_image"/);

  const coverPath = '/admin/api/presentations/plain/cover';
  assert.equal((await request(coverPath, { method: 'PUT', headers: ADMIN, body: Buffer.from('nope') })).status, 400);
  const withCover = await (await request(coverPath, { method: 'PUT', headers: ADMIN, body: PNG })).json();
  assert.deepEqual([withCover.cover.source, withCover.cover.width, withCover.cover.height], ['custom', 1200, 630]);
  page = await (await request('/p/plain')).text();
  assert.match(page, /og:image" content="https:\/\/slides\.example\.com\/covers\/plain\?v=/);
  assert.match(page, /og:image:width" content="1200"/);

  const renamed = await request('/admin/api/presentations/plain', {
    method: 'PATCH',
    headers: { ...ADMIN, 'Content-Type': 'application/json' },
    body: JSON.stringify({ slug: 'renamed', description: 'Now with text' }),
  });
  assert.equal((await renamed.json()).description, 'Now with text');
  const moved = await request('/covers/renamed');
  assert.equal(moved.headers.get('content-type'), 'image/png');

  const removed = await (await request('/admin/api/presentations/renamed/cover', { method: 'DELETE', headers: ADMIN })).json();
  assert.equal(removed.cover, null);
  assert.equal((await request('/covers/renamed')).headers.get('content-type'), 'image/png');
});
