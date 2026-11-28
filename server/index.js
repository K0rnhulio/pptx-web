import { chown, mkdir, readdir } from 'node:fs/promises';
import path from 'node:path';

import { createApp } from './app.js';

const dataDir = process.env.DATA_DIR || '/data';

// In Docker the server starts as root only to make sure the data folder
// belongs to the unprivileged "node" user (a bind-mounted host folder is
// usually owned by root), then drops to that user before serving anything.
if (process.getuid?.() === 0 && process.env.RUN_AS_ROOT !== '1') {
  const uid = 1000;
  const gid = 1000;
  await mkdir(path.join(dataDir, 'files'), { recursive: true });
  for (const dir of [dataDir, path.join(dataDir, 'files')]) {
    await chown(dir, uid, gid);
    for (const name of await readdir(dir)) await chown(path.join(dir, name), uid, gid);
  }
  process.setgid(gid);
  process.setuid(uid);
}

const port = Number(process.env.PORT) || 3000;
const { server, ready } = createApp({
  dataDir,
  adminUser: process.env.ADMIN_USER || 'admin',
  adminPassword: process.env.ADMIN_PASSWORD || '',
  maxBytes: (Number(process.env.MAX_UPLOAD_MB) || 200) * 1024 * 1024,
  // Used in social media previews. PUBLIC_URL is optional: without it the
  // address is taken from the request (works behind Coolify's proxy).
  siteName: process.env.SITE_NAME || 'pptx-web',
  publicUrl: process.env.PUBLIC_URL || '',
  // Shared editing (optional): address of your ONLYOFFICE Docs server and
  // the same JWT secret that ONLYOFFICE uses (its JWT_SECRET).
  onlyofficeUrl: process.env.ONLYOFFICE_URL || '',
  onlyofficeSecret: process.env.ONLYOFFICE_JWT_SECRET || '',
  // Optional, for docker-compose: direct container-to-container addresses.
  onlyofficeAppUrl: process.env.ONLYOFFICE_APP_URL || '',
  onlyofficeInternalUrl: process.env.ONLYOFFICE_INTERNAL_URL || '',
});

await ready();
server.listen(port, () => {
  console.log(`pptx-web listening on port ${port}`);
  if (!process.env.ADMIN_PASSWORD) {
    console.warn('ADMIN_PASSWORD is not set: the admin panel at /admin is disabled.');
  }
});

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    server.close(() => process.exit(0));
    server.closeIdleConnections();
  });
}
