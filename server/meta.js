// Helpers for social media previews (Open Graph / Twitter cards):
// - read the preview picture PowerPoint stores inside every .pptx
// - recognise uploaded cover images and their size
// - build the <meta> tags for a /p/<slug> page

import { open } from 'node:fs/promises';
import { inflateRawSync } from 'node:zlib';

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;
const MAX_THUMBNAIL_BYTES = 5 * 1024 * 1024;

/**
 * Returns the embedded thumbnail of a .pptx (docProps/thumbnail.jpeg or .png)
 * as { buffer, type } or null. Only the ZIP directory and that one entry are
 * read, so this stays fast for large presentations.
 */
export async function extractPptxThumbnail(filePath) {
  const handle = await open(filePath, 'r');
  try {
    const { size } = await handle.stat();
    const tailLength = Math.min(size, 65_557);
    const tail = await readAt(handle, size - tailLength, tailLength);

    let eocd = -1;
    for (let i = tail.length - 22; i >= 0; i -= 1) {
      if (tail.readUInt32LE(i) === EOCD_SIGNATURE) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) return null;

    const entries = tail.readUInt16LE(eocd + 10);
    const directorySize = tail.readUInt32LE(eocd + 12);
    const directoryOffset = tail.readUInt32LE(eocd + 16);
    if (directoryOffset + directorySize > size) return null;
    const directory = await readAt(handle, directoryOffset, directorySize);

    let pos = 0;
    for (let i = 0; i < entries && pos + 46 <= directory.length; i += 1) {
      if (directory.readUInt32LE(pos) !== CENTRAL_SIGNATURE) return null;
      const method = directory.readUInt16LE(pos + 10);
      const compressedSize = directory.readUInt32LE(pos + 20);
      const uncompressedSize = directory.readUInt32LE(pos + 24);
      const nameLength = directory.readUInt16LE(pos + 28);
      const extraLength = directory.readUInt16LE(pos + 30);
      const commentLength = directory.readUInt16LE(pos + 32);
      const localOffset = directory.readUInt32LE(pos + 42);
      const name = directory.toString('utf8', pos + 46, pos + 46 + nameLength);
      pos += 46 + nameLength + extraLength + commentLength;

      if (!/^docProps\/thumbnail\.(jpe?g|png)$/i.test(name)) continue;
      if (compressedSize > MAX_THUMBNAIL_BYTES || uncompressedSize > MAX_THUMBNAIL_BYTES) return null;

      const local = await readAt(handle, localOffset, 30);
      if (local.readUInt32LE(0) !== LOCAL_SIGNATURE) return null;
      const dataStart = localOffset + 30 + local.readUInt16LE(26) + local.readUInt16LE(28);
      const raw = await readAt(handle, dataStart, compressedSize);
      let buffer;
      if (method === 0) buffer = raw;
      else if (method === 8) buffer = inflateRawSync(raw, { maxOutputLength: MAX_THUMBNAIL_BYTES });
      else return null;
      const type = detectImage(buffer);
      return type ? { buffer, type } : null;
    }
    return null;
  } catch {
    return null;
  } finally {
    await handle.close();
  }
}

async function readAt(handle, position, length) {
  const buffer = Buffer.alloc(length);
  const { bytesRead } = await handle.read(buffer, 0, length, position);
  return buffer.subarray(0, bytesRead);
}

/** Recognises JPEG, PNG and WebP by their first bytes. */
export function detectImage(buffer) {
  if (buffer.length >= 3 && buffer[0] === 0xff && buffer[1] === 0xd8 && buffer[2] === 0xff) {
    return { ext: 'jpg', mime: 'image/jpeg' };
  }
  if (buffer.length >= 8 && buffer.toString('hex', 0, 8) === '89504e470d0a1a0a') {
    return { ext: 'png', mime: 'image/png' };
  }
  if (buffer.length >= 12 && buffer.toString('ascii', 0, 4) === 'RIFF' && buffer.toString('ascii', 8, 12) === 'WEBP') {
    return { ext: 'webp', mime: 'image/webp' };
  }
  return null;
}

/** Width and height of a JPEG or PNG (null if unknown). */
export function imageSize(buffer) {
  try {
    if (buffer.toString('hex', 0, 8) === '89504e470d0a1a0a') {
      return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
    }
    if (buffer[0] === 0xff && buffer[1] === 0xd8) {
      let pos = 2;
      while (pos + 9 < buffer.length) {
        if (buffer[pos] !== 0xff) return null;
        const marker = buffer[pos + 1];
        const length = buffer.readUInt16BE(pos + 2);
        // SOF0..SOF15 except DHT (C4), JPG (C8) and DAC (CC) carry the size.
        if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
          return { width: buffer.readUInt16BE(pos + 7), height: buffer.readUInt16BE(pos + 5) };
        }
        pos += 2 + length;
      }
    }
  } catch {}
  return null;
}

export function escapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}

/**
 * Puts the page title, description, Open Graph and Twitter tags for one
 * presentation into the viewer's index.html.
 */
export function injectMetaTags(html, meta) {
  const title = meta.title;
  const description = meta.description || `${meta.title}: view the presentation in your browser.`;
  const tags = [
    ['name', 'description', description],
    ['property', 'og:type', 'website'],
    ['property', 'og:site_name', meta.siteName],
    ['property', 'og:title', title],
    ['property', 'og:description', description],
    ['property', 'og:url', meta.url],
    ['property', 'og:image', meta.image],
    ['property', 'og:image:alt', title],
    ...(meta.imageType ? [['property', 'og:image:type', meta.imageType]] : []),
    ...(meta.imageWidth ? [['property', 'og:image:width', String(meta.imageWidth)]] : []),
    ...(meta.imageHeight ? [['property', 'og:image:height', String(meta.imageHeight)]] : []),
    // Small embedded thumbnails look bad stretched, so use the small card for them.
    ['name', 'twitter:card', !meta.imageWidth || meta.imageWidth >= 600 ? 'summary_large_image' : 'summary'],
    ['name', 'twitter:title', title],
    ['name', 'twitter:description', description],
    ['name', 'twitter:image', meta.image],
  ];
  // Settings for the viewer (cover page images etc.), read by src/hosted.js.
  // "<" is escaped so the JSON can never close the script tag.
  const hostedJson = meta.hosted ? JSON.stringify(meta.hosted).replaceAll('<', '\\u003c') : '';
  const preloads = Object.entries(meta.hosted?.covers ?? {}).map(([variant, href]) => {
    const media = variant === 'mobile' ? '(orientation: portrait)' : '(orientation: landscape)';
    const single = Object.keys(meta.hosted.covers).length === 1;
    return `<link rel="preload" as="image" href="${escapeHtml(href)}"${single ? '' : ` media="${media}"`} />`;
  });
  const block = [
    `<title>${escapeHtml(title)}</title>`,
    `<link rel="canonical" href="${escapeHtml(meta.url)}" />`,
    ...tags.map(([attr, key, value]) => `<meta ${attr}="${key}" content="${escapeHtml(value)}" />`),
    ...preloads,
    ...(hostedJson ? [`<script id="pptx-hosted" type="application/json">${hostedJson}</script>`] : []),
  ].join('\n    ');

  return html
    .replace(/\s*<meta name="description"[^>]*>/i, '')
    .replace(/<title>[\s\S]*?<\/title>/i, block);
}
