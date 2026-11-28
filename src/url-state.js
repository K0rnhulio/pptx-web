export function createViewerUrl(pageUrl, presentationUrl) {
  const result = new URL(pageUrl);
  const params = new URLSearchParams(result.search);
  params.delete('url');

  const existingQuery = params.toString();
  if (!presentationUrl) {
    result.search = existingQuery;
    return result;
  }

  const encodedPresentationUrl = encodeURIComponent(presentationUrl)
    .replaceAll('%3A', ':')
    .replaceAll('%2F', '/');
  result.search = `${existingQuery ? `${existingQuery}&` : ''}url=${encodedPresentationUrl}`;
  return result;
}

// Hosted presentations live at /p/<slug>. The slug rules match the server.
const SLUG_PATH = /\/p\/([a-z0-9](?:[a-z0-9-]{0,62}[a-z0-9])?)\/?$/;

export function slugFromPath(pathname) {
  const match = SLUG_PATH.exec(String(pathname ?? ''));
  return match ? match[1] : null;
}

export function hostedFileUrl(slug) {
  return `/files/${encodeURIComponent(slug)}`;
}
