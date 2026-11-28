// Absolute URL without credentials, so fetch() also works if someone opened
// the panel as http://user:pass@host/admin/.
const API = `${location.origin}/admin/api/presentations`;
const $ = (id) => document.getElementById(id);

const form = $('upload-form');
const fileInput = $('file');
const titleInput = $('title');
const slugInput = $('slug');
const replaceInput = $('replace');
const descriptionInput = $('description');
const coverInput = $('cover');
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
    description: descriptionInput.value,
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
  xhr.onloadend = async () => {
    let body = {};
    try {
      body = JSON.parse(xhr.responseText);
    } catch {}
    if (xhr.status === 200 || xhr.status === 201) {
      const link = `${location.origin}/p/${body.slug}`;
      const cover = coverInput.files?.[0];
      let coverError = '';
      if (cover) {
        showMessage('Uploading preview image…');
        try {
          await uploadCover(body.slug, cover);
        } catch (error) {
          coverError = ` But the preview image failed: ${error.message}`;
        }
      }
      for (const variant of ['desktop', 'mobile']) {
        const image = $(`page-cover-${variant}`).files?.[0];
        if (!image) continue;
        showMessage(`Uploading ${variant} cover page…`);
        try {
          await uploadPageCover(body.slug, variant, image);
        } catch (error) {
          coverError += ` The ${variant} cover page failed: ${error.message}`;
        }
      }
      button.disabled = false;
      progress.hidden = true;
      showMessage(`Saved. Public link: ${link}.${coverError}`, Boolean(coverError));
      form.reset();
      slugTouched = false;
      updatePreview();
      loadList();
    } else {
      button.disabled = false;
      progress.hidden = true;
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

async function uploadCover(slug, file) {
  return api(`${API}/${encodeURIComponent(slug)}/cover`, {
    method: 'PUT',
    headers: { 'Content-Type': file.type || 'application/octet-stream' },
    body: file,
  });
}

async function uploadPageCover(slug, variant, file) {
  return api(`${API}/${encodeURIComponent(slug)}/page-cover/${variant}`, {
    method: 'PUT',
    headers: { 'Content-Type': file.type || 'application/octet-stream' },
    body: file,
  });
}

const coverUrl = (item) => `${location.origin}/covers/${item.slug}?v=${item.cover?.version ?? 'default'}`;

function coverInfo(item) {
  if (!item.cover) return 'No preview image: a default picture is used.';
  const size = item.cover.width ? ` (${item.cover.width} × ${item.cover.height})` : '';
  const source = item.cover.source === 'custom' ? 'Your uploaded image' : 'Picture saved inside the .pptx';
  const hint = item.cover.width && item.cover.width < 600 ? ' Small: upload a 1200 × 630 image for a big preview.' : '';
  return `${source}${size}.${hint}`;
}

// ------------------------------------------------------------- edit dialog

const dialog = $('edit-dialog');
const editForm = $('edit-form');
const editMessage = $('edit-message');
let editing = null;

function fillCover(item) {
  $('edit-cover-preview').src = coverUrl(item);
  $('edit-cover-info').textContent = coverInfo(item);
  $('edit-cover-remove').hidden = item.cover?.source !== 'custom';
}

let editingEnabled = false;
api(`${location.origin}/admin/api/settings`)
  .then((settings) => {
    editingEnabled = Boolean(settings.editing);
  })
  .catch(() => {});

function fillEditing(item) {
  $('editing').hidden = !editingEnabled;
  if (!editingEnabled) return;
  const link = item.editToken ? `${location.origin}/edit/${item.editToken}` : '';
  $('editing-info').textContent = link
    ? 'Everyone with this link can edit the presentation. Saved changes appear on the public link automatically.'
    : 'No edit link yet. Create one to let others edit this presentation together in the browser.';
  $('editing-link-row').hidden = !link;
  $('editing-link').value = link;
  $('editing-open').href = link || '#';
  $('editing-create').textContent = link ? 'New link (old one stops working)' : 'Create edit link';
  $('editing-revoke').hidden = !link;
}

async function editLinkAction(method) {
  try {
    editing = await api(`${API}/${encodeURIComponent(editing.slug)}/edit-link`, { method });
    fillEditing(editing);
    loadList();
  } catch (error) {
    editMessage.textContent = error.message;
  }
}

$('editing-create').addEventListener('click', () => {
  if (editing.editToken && !confirm('Create a new link? The current edit link will stop working.')) return;
  editLinkAction('POST');
});
$('editing-revoke').addEventListener('click', () => {
  if (confirm('Turn off the edit link? Nobody can open the editor with it anymore.')) editLinkAction('DELETE');
});
$('editing-copy').addEventListener('click', async (event) => {
  await navigator.clipboard.writeText($('editing-link').value);
  event.target.textContent = 'Copied!';
  setTimeout(() => (event.target.textContent = 'Copy'), 1500);
});

function fillPageCovers(item) {
  for (const slot of document.querySelectorAll('.page-cover')) {
    const variant = slot.dataset.variant;
    const cover = item.pageCovers?.[variant];
    const img = slot.querySelector('img');
    img.hidden = !cover;
    if (cover) img.src = `${location.origin}/page-covers/${item.slug}/${variant}?v=${cover.version}`;
    slot.querySelector('.page-cover-empty').hidden = Boolean(cover);
    slot.querySelector('button').hidden = !cover;
    slot.querySelector('input').value = '';
  }
}

for (const slot of document.querySelectorAll('.page-cover')) {
  const variant = slot.dataset.variant;
  slot.querySelector('input').addEventListener('change', async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    editMessage.textContent = '';
    try {
      editing = await uploadPageCover(editing.slug, variant, file);
      fillPageCovers(editing);
      loadList();
    } catch (error) {
      editMessage.textContent = error.message;
    }
  });
  slot.querySelector('button').addEventListener('click', async () => {
    try {
      editing = await api(`${API}/${encodeURIComponent(editing.slug)}/page-cover/${variant}`, { method: 'DELETE' });
      fillPageCovers(editing);
      loadList();
    } catch (error) {
      editMessage.textContent = error.message;
    }
  });
}

function openEdit(item) {
  editing = item;
  $('edit-title').value = item.title;
  $('edit-slug').value = item.slug;
  $('edit-description').value = item.description ?? '';
  $('edit-cover').value = '';
  editMessage.textContent = '';
  fillCover(item);
  fillEditing(item);
  fillPageCovers(item);
  dialog.showModal();
}

$('edit-cancel').addEventListener('click', () => dialog.close());

$('edit-cover-remove').addEventListener('click', async () => {
  try {
    editing = await api(`${API}/${encodeURIComponent(editing.slug)}/cover`, { method: 'DELETE' });
    fillCover(editing);
    loadList();
  } catch (error) {
    editMessage.textContent = error.message;
  }
});

editForm.addEventListener('submit', async (event) => {
  event.preventDefault();
  editMessage.textContent = '';
  $('edit-save').disabled = true;
  try {
    let item = await api(`${API}/${encodeURIComponent(editing.slug)}`, {
      method: 'PATCH',
      body: JSON.stringify({
        title: $('edit-title').value,
        slug: slugify($('edit-slug').value),
        description: $('edit-description').value,
      }),
    });
    const cover = $('edit-cover').files?.[0];
    if (cover) item = await uploadCover(item.slug, cover);
    dialog.close();
    loadList();
  } catch (error) {
    editMessage.textContent = error.message;
  } finally {
    $('edit-save').disabled = false;
  }
});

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
    const img = document.createElement('img');
    img.className = 'thumb';
    img.loading = 'lazy';
    img.alt = '';
    img.src = coverUrl(item);
    img.title = coverInfo(item);
    cell(row, img);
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
      smallButton('Edit', () => openEdit(item)),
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
