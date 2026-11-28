// Absolute URL without credentials, so fetch() also works if someone opened
// the panel as http://user:pass@host/admin/.
const API = `${location.origin}/admin/api/presentations`;
const $ = (id) => document.getElementById(id);

const form = $('upload-form');
const fileInput = $('file');
const titleInput = $('title');
const slugInput = $('slug');
const replaceInput = $('replace');
const button = $('upload-button');
const progress = $('progress');
const message = $('message');
let slugTouched = false;

for (const element of document.querySelectorAll('.origin')) element.textContent = location.origin;

export function slugify(value) {
  return String(value)
    .normalize('NFKD')
    .replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/ß/g, 'ss')
    .replace(/\.pptx$/i, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 64)
    .replace(/-+$/g, '');
}

function updatePreview() {
  $('slug-preview').textContent = slugInput.value || '…';
}

fileInput.addEventListener('change', () => {
  const file = fileInput.files?.[0];
  if (!file) return;
  const base = file.name.replace(/\.pptx$/i, '');
  if (!titleInput.value) titleInput.value = base;
  if (!slugTouched) slugInput.value = slugify(base);
  updatePreview();
});

titleInput.addEventListener('input', () => {
  if (!slugTouched) slugInput.value = slugify(titleInput.value);
  updatePreview();
});

slugInput.addEventListener('input', () => {
  slugTouched = true;
  slugInput.value = slugInput.value.toLowerCase().replace(/[^a-z0-9-]/g, '-');
  updatePreview();
});

function showMessage(text, isError = false) {
  message.textContent = text;
  message.classList.toggle('error', isError);
}

form.addEventListener('submit', (event) => {
  event.preventDefault();
  const file = fileInput.files?.[0];
  if (!file) return;
  const params = new URLSearchParams({
    slug: slugInput.value,
    title: titleInput.value || file.name.replace(/\.pptx$/i, ''),
    name: file.name,
  });
  if (replaceInput.checked) params.set('replace', '1');

  // XMLHttpRequest (not fetch) so we can show upload progress.
  const xhr = new XMLHttpRequest();
  xhr.open('POST', `${API}?${params}`);
  xhr.setRequestHeader('Content-Type', 'application/octet-stream');
  xhr.setRequestHeader('X-Pptx-Admin', '1');
  xhr.upload.onprogress = (e) => {
    if (e.lengthComputable) progress.value = e.loaded / e.total;
  };
  xhr.onloadend = () => {
    button.disabled = false;
    progress.hidden = true;
    let body = {};
    try {
      body = JSON.parse(xhr.responseText);
    } catch {}
    if (xhr.status === 200 || xhr.status === 201) {
      const link = `${location.origin}/p/${body.slug}`;
      showMessage(`Saved. Public link: ${link}`);
      form.reset();
      slugTouched = false;
      updatePreview();
      loadList();
    } else {
      showMessage(body.error || `Upload failed (HTTP ${xhr.status || 'network error'}).`, true);
    }
  };
  button.disabled = true;
  progress.hidden = false;
  progress.value = 0;
  showMessage('Uploading…');
  xhr.send(file);
});

function formatSize(bytes) {
  if (bytes > 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

async function api(path, options = {}) {
  const response = await fetch(path, {
    ...options,
    headers: { 'X-Pptx-Admin': '1', 'Content-Type': 'application/json', ...options.headers },
  });
  const body = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(body.error || `HTTP ${response.status}`);
  return body;
}

function cell(row, content) {
  const td = document.createElement('td');
  if (content instanceof Node) td.append(content);
  else td.textContent = content;
  row.append(td);
  return td;
}

function smallButton(label, onClick, extraClass = '') {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = `small ${extraClass}`.trim();
  b.textContent = label;
  b.addEventListener('click', onClick);
  return b;
}

async function loadList() {
  let items = [];
  try {
    items = await api(API);
  } catch (error) {
    showMessage(`Could not load the list: ${error.message}`, true);
    return;
  }
  const rows = $('rows');
  rows.replaceChildren();
  $('empty').hidden = items.length > 0;
  $('table').hidden = items.length === 0;

  for (const item of items) {
    const row = document.createElement('tr');
    const link = `${location.origin}/p/${item.slug}`;
    cell(row, item.title);
    const a = document.createElement('a');
    a.href = link;
    a.target = '_blank';
    a.rel = 'noopener';
    a.textContent = `/p/${item.slug}`;
    cell(row, a);
    cell(row, formatSize(item.size));
    cell(row, new Date(item.updatedAt).toLocaleString());
    const actions = cell(row, '');
    actions.className = 'actions';
    actions.append(
      smallButton('Copy link', async (e) => {
        await navigator.clipboard.writeText(link);
        e.target.textContent = 'Copied!';
        setTimeout(() => (e.target.textContent = 'Copy link'), 1500);
      }),
      smallButton('Download', () => {
        location.href = `/files/${item.slug}?download=1`;
      }),
      smallButton('Edit', async () => {
        const title = prompt('Title', item.title);
        if (title === null) return;
        const slug = prompt('Slug (changing it breaks the old link!)', item.slug);
        if (slug === null) return;
        try {
          await api(`${API}/${encodeURIComponent(item.slug)}`, {
            method: 'PATCH',
            body: JSON.stringify({ title, slug: slugify(slug) }),
          });
          loadList();
        } catch (error) {
          alert(error.message);
        }
      }),
      smallButton(
        'Delete',
        async () => {
          if (!confirm(`Delete "${item.title}"? The link /p/${item.slug} will stop working.`)) return;
          try {
            await api(`${API}/${encodeURIComponent(item.slug)}`, { method: 'DELETE' });
            loadList();
          } catch (error) {
            alert(error.message);
          }
        },
        'danger',
      ),
    );
    rows.append(row);
  }
}

updatePreview();
loadList();
