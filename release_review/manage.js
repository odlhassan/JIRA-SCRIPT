(() => {
  'use strict';

  const byId = id => document.getElementById(id);
  const base = '/api/release-review/manage';
  const form = byId('feature-form');
  const fields = form.elements;
  const filters = ['product-filter', 'visibility-filter', 'video-filter'].map(byId);
  const input = byId('video-file');
  const preview = byId('preview');
  const film = byId('active-video');
  const progress = byId('upload-progress');
  const attach = byId('attach');
  const cancel = byId('cancel');
  const remove = byId('remove');
  let inventory;
  let activeId;
  let previewUrl;
  let csrf;
  let upload;

  async function api(path, {body, method = 'GET', signal} = {}) {
    const headers = {};
    if (csrf && method !== 'GET') headers['X-EPR-CSRF'] = csrf;
    if (body && !(body instanceof Blob)) {
      headers['Content-Type'] = 'application/json';
      body = JSON.stringify(body);
    }
    const response = await fetch(base + path, {method, headers, body, signal});
    if (response.status === 204) return null;
    const result = await response.json().catch(() => ({}));
    if (!response.ok) {
      const error = new Error(result.error || (response.status === 503 ? 'Video storage is unavailable.' : 'EPR could not complete the request. Reload and try again.'));
      error.status = response.status;
      error.offset = result.offset;
      throw error;
    }
    return result;
  }

  function status(message) {
    byId('status').textContent = message;
  }

  function videoStatus(message) {
    byId('upload-status').textContent = message;
  }

  function drawList() {
    const [product, visibility, video] = filters.map(filter => filter.value);
    const list = byId('feature-list');
    list.replaceChildren();
    for (const row of inventory.features) {
      if ((product && row.product !== product) || (visibility && row.visibility !== visibility)) continue;
      if (video && Boolean(row.video_url) !== (video === 'with')) continue;
      const item = document.createElement('li');
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = row.title;
      button.setAttribute('aria-pressed', String(row.id === activeId));
      button.addEventListener('click', () => select(row.id));
      const detail = document.createElement('small');
      detail.textContent = [row.product, row.visibility, row.video_url ? 'Video attached' : 'No video'].join(' · ');
      item.append(button, detail);
      list.append(item);
    }
    if (!list.children.length) list.textContent = 'No matching features.';
  }

  function setVideo(video, url) {
    video.hidden = !url;
    if (url) video.src = url;
    else {
      video.removeAttribute('src');
      video.load();
    }
  }

  function clearPreview() {
    setVideo(preview, null);
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = null;
    input.value = '';
    attach.disabled = true;
  }

  function select(id, force = false) {
    if (upload && !force) {
      status('Finish or cancel the current video upload before choosing another feature.');
      return;
    }
    activeId = id;
    const row = inventory.features.find(feature => feature.id === id);
    const overview = id === 'overview';
    byId('edit-title').textContent = overview ? 'Achievements film' : row?.title || (id === 'new' ? 'Add feature' : 'Select a feature');
    form.hidden = overview || (!row && id !== 'new');
    if (!form.hidden) {
      fields.title.value = row?.title || '';
      fields.product.value = row?.product || inventory.products[0];
      fields.brief.value = row?.brief || '';
      fields.dates.value = (row?.recorded_date_ranges || []).map(range => range.join(' to ')).join('\n');
      fields.sort.value = row?.sort ?? 1000;
      fields.visibility.value = row?.visibility || 'draft';
    }
    byId('video-tools').hidden = !row && !overview;
    const url = overview ? inventory.overview_url : row?.video_url;
    setVideo(film, url);
    clearPreview();
    progress.hidden = true;
    videoStatus('');
    remove.hidden = !url;
    input.disabled = !inventory.storage_ready;
    byId('video-help').textContent = inventory.storage_ready
      ? 'Preview the full recording before attaching it. A replacement takes effect after validation. Maximum size ' + Math.floor(inventory.max_bytes / (1024 * 1024)) + ' MiB.'
      : 'Video storage is awaiting configuration.';
    drawList();
  }

  async function refresh(id) {
    inventory = await api('');
    select(id, true);
  }

  form.addEventListener('submit', async event => {
    event.preventDefault();
    const id = activeId;
    const row = inventory.features.find(feature => feature.id === id);
    const body = Object.fromEntries(new FormData(form));
    body.recorded_date_ranges = body.dates.split('\n').map(date => date.trim()).filter(Boolean).map(date => date.split(/\s+to\s+/));
    delete body.dates;
    body.sort = Number(body.sort);
    if (row) body.revision = row.revision;
    const save = form.querySelector('button');
    save.disabled = true;
    try {
      const updated = await api(row ? '/features/' + id : '/features', {method: row ? 'PUT' : 'POST', body});
      await refresh(updated.id);
      status('Feature saved.');
    } catch (error) {
      status(error.message);
    } finally {
      save.disabled = false;
    }
  });

  input.addEventListener('change', () => {
    const file = input.files[0];
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = file ? URL.createObjectURL(file) : null;
    attach.disabled = true;
    setVideo(preview, previewUrl);
    videoStatus(file && file.size > inventory.max_bytes ? 'The selected video exceeds the upload limit.' : '');
  });

  preview.addEventListener('loadedmetadata', () => {
    const file = input.files[0];
    attach.disabled = !file || file.size > inventory.max_bytes || !Number.isFinite(preview.duration);
  });

  preview.addEventListener('error', () => {
    attach.disabled = true;
    videoStatus('This file could not be previewed. Choose an H.264 MP4.');
  });

  attach.addEventListener('click', async () => {
    const file = input.files[0];
    const controller = new AbortController();
    const signal = controller.signal;
    const featureId = activeId;
    upload = {controller};
    attach.disabled = true;
    input.disabled = true;
    form.querySelector('button').disabled = true;
    remove.disabled = true;
    cancel.disabled = false;
    progress.hidden = false;
    progress.value = 0;
    videoStatus('Uploading video...');
    let path;
    try {
      const started = await api('/uploads', {method: 'POST', body: {feature_id: featureId, bytes: file.size}, signal});
      path = '/uploads/' + started.id;
      let offset = 0;
      let retries = 0;
      while (offset < file.size) {
        try {
          const next = await api(path + '?offset=' + offset, {method: 'PUT', body: file.slice(offset, offset + inventory.chunk_bytes), signal});
          offset = next.offset;
          retries = 0;
        } catch (error) {
          if (signal.aborted || retries >= 2 || (error.status && error.status < 500 && error.status !== 409)) throw error;
          retries += 1;
          offset = error.offset ?? (await api(path, {signal})).offset;
        }
        progress.value = (offset / file.size) * 100;
      }
      cancel.disabled = true;
      videoStatus('Validating the recording and saving it to the media library...');
      await api(path + '/finish', {method: 'POST', signal});
      await refresh(featureId);
      videoStatus('Video attached.');
    } catch (error) {
      if (path) await api(path, {method: 'DELETE'}).catch(() => {});
      videoStatus(signal.aborted ? 'Upload canceled.' : error.message + ' Select Attach video to retry.');
      attach.disabled = false;
    } finally {
      upload = null;
      cancel.disabled = true;
      input.disabled = !inventory.storage_ready;
      form.querySelector('button').disabled = false;
      remove.disabled = false;
    }
  });

  cancel.addEventListener('click', () => upload?.controller.abort());

  remove.addEventListener('click', async () => {
    const id = activeId;
    if (!window.confirm(id === 'overview' ? 'Remove the achievements film from the review?' : 'Remove the video? Published features move to More features.')) return;
    try {
      await api('/video/' + id, {method: 'DELETE'});
      await refresh(id);
      videoStatus('Video removed.');
    } catch (error) {
      videoStatus(error.message);
    }
  });

  async function start() {
    try {
      const identity = await fetch('/api/auth/me').then(response => response.json());
      csrf = identity.user.csrf_token;
      inventory = await api('');
      for (const product of inventory.products) {
        fields.product.add(new Option(product));
        filters[0].add(new Option(product));
      }
      filters.forEach(filter => filter.addEventListener('change', drawList));
      byId('new-feature').addEventListener('click', () => select('new'));
      byId('overview').addEventListener('click', () => select('overview'));
      select(null);
    } catch (error) {
      status(error.message);
    }
  }

  start();
})();
