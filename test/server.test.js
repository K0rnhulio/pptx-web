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

test('shared editing with ONLYOFFICE: edit links, config and save callback', async (t) => {
  const http = await import('node:http');
  const { signJwt, verifyJwt } = await import('../server/jwt.js');
  const secret = 'oo-secret';
  const edited = Buffer.concat([PPTX, Buffer.from('edited by onlyoffice')]);

  // A fake ONLYOFFICE server that only hosts the "saved" file.
  const fake = http.createServer((req, res) => res.end(edited));
  await new Promise((resolve) => fake.listen(0, '127.0.0.1', resolve));
  t.after(() => fake.close());
  const onlyofficeUrl = `http://127.0.0.1:${fake.address().port}`;

  const request = await start(t, { onlyofficeUrl, onlyofficeSecret: secret, publicUrl: 'https://slides.example.com' });
  assert.deepEqual(await (await request('/admin/api/settings', { headers: AUTH })).json(), { editing: true });
  await upload(request, 'slug=team&title=Team');

  const linked = await (await request('/admin/api/presentations/team/edit-link', { method: 'POST', headers: ADMIN })).json();
  assert.match(linked.editToken, /^[A-Za-z0-9_-]{24}$/);
  const page = await request(`/edit/${linked.editToken}`);
  assert.equal(page.status, 200);
  assert.match(await page.text(), new RegExp(`${onlyofficeUrl}/web-apps/apps/api/documents/api.js`));
  assert.equal((await request('/edit/AAAAAAAAAAAAAAAAAAAAAAAA')).status, 404);

  const config = await (await request(`/edit/${linked.editToken}/config?name=Ana&uid=u1`)).json();
  assert.equal(config.documentType, 'slide');
  assert.equal(config.editorConfig.user.name, 'Ana');
  assert.equal(config.editorConfig.callbackUrl, 'https://slides.example.com/onlyoffice/callback/team');
  const signed = verifyJwt(config.token, secret);
  assert.equal(signed.document.key, config.document.key);
  assert.equal(verifyJwt(config.token, 'wrong'), null);

  const callback = (payload, tokenSecret = secret) =>
    request('/onlyoffice/callback/team', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: signJwt(payload, tokenSecret) }),
    });
  const key = config.document.key;

  assert.equal((await callback({ key, status: 2, url: `${onlyofficeUrl}/f.pptx` }, 'forged')).status, 403);
  assert.equal((await callback({ key, status: 2, url: 'https://evil.example.com/f.pptx' })).status, 400);
  assert.equal((await callback({ key: 'team-old', status: 2, url: `${onlyofficeUrl}/f.pptx` })).status, 409);
  assert.deepEqual(await (await callback({ key, status: 1 })).json(), { error: 0 });

  // Header style token (ONLYOFFICE puts the body under "payload").
  const viaHeader = await request('/onlyoffice/callback/team', {
    method: 'POST',
    headers: { Authorization: `Bearer ${signJwt({ payload: { key, status: 6, url: `${onlyofficeUrl}/f.pptx` } }, secret)}` },
    body: '{}',
  });
  assert.deepEqual(await viaHeader.json(), { error: 0 });
  assert.deepEqual(Buffer.from(await (await request('/files/team')).arrayBuffer()), edited);

  // Final save: the document key changes for the next editing session.
  assert.deepEqual(await (await callback({ key, status: 2, url: `${onlyofficeUrl}/f.pptx` })).json(), { error: 0 });
  const next = await (await request(`/edit/${linked.editToken}/config`)).json();
  assert.notEqual(next.document.key, key);

  await request('/admin/api/presentations/team/edit-link', { method: 'DELETE', headers: ADMIN });
  assert.equal((await request(`/edit/${linked.editToken}`)).status, 404);
});

test('editing is off without ONLYOFFICE settings', async (t) => {
  const request = await start(t);
  await upload(request, 'slug=x');
  assert.deepEqual(await (await request('/admin/api/settings', { headers: AUTH })).json(), { editing: false });
  assert.equal((await request('/admin/api/presentations/x/edit-link', { method: 'POST', headers: ADMIN })).status, 400);
  assert.equal((await request('/onlyoffice/callback/x', { method: 'POST', body: '{}' })).status, 404);
});

test('cover pages for desktop and mobile', async (t) => {
  const request = await start(t, { publicUrl: 'https://slides.example.com' });
  await upload(request, 'slug=launch&title=Launch%20%3C2026%3E');
  const put = (variant, body) =>
    request(`/admin/api/presentations/launch/page-cover/${variant}`, { method: 'PUT', headers: ADMIN, body });

  assert.equal((await put('desktop', Buffer.from('nope'))).status, 400);
  assert.equal((await put('tablet', PNG)).status, 405);
  assert.equal((await request('/admin/api/presentations/launch/page-cover/desktop', { method: 'PUT', headers: AUTH, body: PNG })).status, 403);
  const saved = await (await put('desktop', PNG)).json();
  assert.equal(saved.pageCovers.desktop.width, 1200);

  const page = await (await request('/p/launch')).text();
  const json = JSON.parse(/<script id="pptx-hosted" type="application\/json">(.*?)<\/script>/.exec(page)[1]);
  assert.equal(json.title, 'Launch <2026>');
  assert.match(json.covers.desktop, /^\/page-covers\/launch\/desktop\?v=/);
  assert.equal(json.covers.mobile, undefined);
  assert.ok(!page.includes('Launch <2026></script'), 'title must not break out of the script tag');
  // Without a custom social image, the desktop cover is used for link previews.
  assert.match(page, /og:image" content="https:\/\/slides\.example\.com\/page-covers\/launch\/desktop\?v=/);
  assert.match(page, /<link rel="preload" as="image" href="\/page-covers\/launch\/desktop/);

  const image = await request(json.covers.desktop);
  assert.equal(image.headers.get('content-type'), 'image/png');

  await put('mobile', PNG);
  await request('/admin/api/presentations/launch', {
    method: 'PATCH',
    headers: { ...ADMIN, 'Content-Type': 'application/json' },
    body: JSON.stringify({ slug: 'launch-2' }),
  });
  assert.equal((await request('/page-covers/launch-2/mobile')).status, 200);
  assert.equal((await request('/page-covers/launch/mobile')).status, 404);

  const removed = await (await request('/admin/api/presentations/launch-2/page-cover/mobile', { method: 'DELETE', headers: ADMIN })).json();
  assert.deepEqual(Object.keys(removed.pageCovers), ['desktop']);
  await request('/admin/api/presentations/launch-2', { method: 'DELETE', headers: ADMIN });
  assert.equal((await request('/page-covers/launch-2/desktop')).status, 404);
});

test('ONLYOFFICE inside docker-compose: internal addresses for download and save', async (t) => {
  const http = await import('node:http');
  const { signJwt } = await import('../server/jwt.js');
  const secret = 'oo-secret';
  const edited = Buffer.concat([PPTX, Buffer.from('saved internally')]);
  const fake = http.createServer((req, res) => res.end(edited));
  await new Promise((resolve) => fake.listen(0, '127.0.0.1', resolve));
  t.after(() => fake.close());

  const request = await start(t, {
    onlyofficeUrl: 'https://office.example.com',
    onlyofficeSecret: secret,
    onlyofficeAppUrl: 'http://pptx-web:3000',
    onlyofficeInternalUrl: `http://127.0.0.1:${fake.address().port}`,
  });
  await upload(request, 'slug=deck');
  const { editToken } = await (await request('/admin/api/presentations/deck/edit-link', { method: 'POST', headers: ADMIN })).json();
  const config = await (await request(`/edit/${editToken}/config`, { headers: { 'CF-Visitor': '{"scheme":"https"}', 'X-Forwarded-Proto': 'http', 'X-Forwarded-Host': 'slides.example.com' } })).json();
  assert.match(config.document.url, /^http:\/\/pptx-web:3000\/files\/deck\?v=/);
  assert.equal(config.editorConfig.callbackUrl, 'http://pptx-web:3000/onlyoffice/callback/deck');
  // The "back to presentation" link is still the public https address.
  assert.equal(config.editorConfig.customization.goback.url, 'https://slides.example.com/p/deck');

  // ONLYOFFICE reports its public URL; pptx-web fetches from the container instead.
  const saved = await request('/onlyoffice/callback/deck', {
    method: 'POST',
    body: JSON.stringify({ token: signJwt({ key: config.document.key, status: 2, url: 'https://office.example.com/cache/files/x/output.pptx?md5=1' }, secret) }),
  });
  assert.deepEqual(await saved.json(), { error: 0 });
  assert.deepEqual(Buffer.from(await (await request('/files/deck')).arrayBuffer()), edited);
});
