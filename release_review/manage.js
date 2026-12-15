(() => {
  'use strict';

  const byId = id => document.getElementById(id);
  const base = '/api/release-review/manage';
  const form = byId('feature-form');
  const fields = form.elements;
  const search = byId('feature-search');
  const layout = byId('manager-layout');
  const editTitle = byId('edit-title');
  const filters = ['product-filter', 'visibility-filter', 'video-filter', 'ipp-filter'].map(byId);
  const input = byId('video-file');
  const preview = byId('preview');
  const film = byId('active-video');
  const progress = byId('upload-progress');
  const attach = byId('attach');
  const cancel = byId('cancel');
  const remove = byId('remove');
  const clearVideo = byId('clear-video');
  const save = form.querySelector('button');
  const formBody = form.querySelector('.manager-body');
  let inventory;
  let activeId;
  let activeRow;
  let savedFields = null;
  let currentView;
  let saving = false;
  let removing = false;
  let previewUrl;
  let csrf;
  let upload;
  let batchRunning = false;
  let stopBatch = false;

  async function api(path, {body, method = 'GET', signal} = {}) {
    const headers = {};
    if (csrf && method !== 'GET') headers['X-EPR-CSRF'] = csrf;
    if (body && !(body instanceof Blob) && !(body instanceof FormData)) {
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


  function announce(id, message, error = false) {
    const notice = byId(id);
    notice.toggleAttribute('data-error', error);
    notice.textContent = message;
  }

  function status(message, error) {
    announce('status', message, error);
  }

  function videoStatus(message, error) {
    announce('upload-status', message, error);
  }

  const visibilityLabels = {published: 'Published', public: 'Public', draft: 'Draft', archived: 'Archived'};

  function setBadge(badge, visibility) {
    badge.className = 'manager-badge';
    badge.dataset.visibility = visibility;
    badge.textContent = visibilityLabels[visibility];
  }

  function drawList() {
    const meetingFilter = byId('ipp-filter');
    const selectedDate = meetingFilter.value;
    const dates = [...new Set(inventory.features.map(row => row.ipp_meeting_date).filter(Boolean))].sort().reverse();
    meetingFilter.replaceChildren(new Option('All meetings', ''), ...dates.map(day => new Option(day, day)),
      new Option('Older IPP meetings', 'older'));
    if (dates.includes(selectedDate) || selectedDate === 'older') meetingFilter.value = selectedDate;
    const [product, visibility, video, meeting] = filters.map(filter => filter.value);
    const query = search.value.trim().toLowerCase();
    const terms = query ? query.split(/\s+/) : [];
    const list = byId('feature-list');
    const items = [];
    for (const row of inventory.features) {
      if ((product && row.product !== product) || (visibility && row.visibility !== visibility)) continue;
      if (meeting && (row.ipp_meeting_date || 'older') !== meeting) continue;
      if (video && Boolean(row.video_url) !== (video === 'with')) continue;
      const subject = [row.title, row.product, row.brief, row.legacy_key].join(' ').toLowerCase();
      if (!terms.every(term => subject.includes(term))) continue;
      const item = document.createElement('li');
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'catalog-row';
      button.dataset.featureId = row.id;
      button.setAttribute('aria-pressed', String(row.id === activeId));
      button.setAttribute('aria-controls', 'editor');
      const title = document.createElement('span');
      title.className = 'catalog-row-title';
      title.textContent = row.title;
      const detail = document.createElement('span');
      detail.className = 'catalog-row-meta';
      const productName = document.createElement('span');
      productName.textContent = row.product + ' · ' + (row.ipp_meeting_date || 'Older IPP meetings');
      const badge = document.createElement('span');
      setBadge(badge, row.visibility);
      const media = document.createElement('span');
      media.className = 'catalog-media';
      media.dataset.attached = String(Boolean(row.video_url));
      media.textContent = row.video_url ? 'Video attached' : 'No video';
      detail.append(productName, badge, media);
      button.append(title, detail);
      item.append(button);
      items.push(item);
    }
    const count = items.length;
    list.replaceChildren(...items);
    byId('result-count').textContent = count + ' of ' + inventory.features.length + ' features';
    const empty = byId('catalog-empty');
    empty.hidden = count > 0;
    empty.textContent = inventory.features.length ? 'No features match these filters.' : 'Add a feature to start your catalog.';
    byId('clear-filters').hidden = !search.value && !product && !visibility && !video && !meeting;
  }

  function drawSummary() {
    const rows = inventory.features;
    byId('total-count').textContent = rows.length;
    byId('published-count').textContent = rows.filter(row => ['published', 'public'].includes(row.visibility)).length;
    byId('attached-count').textContent = rows.filter(row => row.video_url).length;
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
    clearVideo.hidden = true;
    attach.disabled = true;
  }


  function formSnapshot() {
    return JSON.stringify([...new FormData(form)]);
  }

  function isDirty() {
    return savedFields !== null && formSnapshot() !== savedFields;
  }

  function updateDirty() {
    const dirty = isDirty();
    const state = byId('change-state');
    state.toggleAttribute('data-dirty', dirty);
    state.textContent = dirty ? 'Unsaved changes' : 'Changes apply when saved.';
  }

  function setView(view) {
    const hasFeature = activeRow || activeId === 'new';
    currentView = view;
    form.hidden = !hasFeature || view !== 'details';
    byId('video-tools').hidden = (!activeRow && activeId !== 'overview') || view !== 'video';
    byId('show-details').setAttribute('aria-pressed', String(view === 'details'));
    byId('show-video').setAttribute('aria-pressed', String(view === 'video'));
    if (view === 'details') {
      if (!film.paused) film.pause();
      if (!preview.paused) preview.pause();
    }
  }

  function select(id, view = id === 'overview' ? 'video' : 'details', keepPreview = false) {
    activeId = id;
    activeRow = inventory.features.find(feature => feature.id === id);
    const row = activeRow;
    const overview = id === 'overview';
    const creating = id === 'new';
    const url = overview ? inventory.overview_url : row?.video_url;
    editTitle.textContent = overview ? 'Achievements film' : row?.title || (creating ? 'Add feature' : 'Select a feature');
    byId('editor-hint').textContent = creating ? 'Save the feature before attaching a demo recording.' :
      overview ? 'Manage the overview recording shown at the top of the release review.' :
      row ? '' : 'Choose a feature from the catalog or add a new one.';
    byId('editor-meta').hidden = !row;
    if (row) {
      byId('editor-product').textContent = row.product;
      setBadge(byId('editor-publication'), row.visibility);
    }
    savedFields = null;
    if (row || creating) {
      fields.title.value = row?.title || '';
      fields.product.value = row?.product || filters[0].value || inventory.products[0];
      fields.brief.value = row?.brief || '';
      fields.ipp_meeting_date.value = row?.ipp_meeting_date || '';
      fields.release_date.value = row?.release_date || '';
      fields.dates.value = (row?.recorded_date_ranges || []).map(range => range.join(' to ')).join('\n');
      fields.sort.value = row?.sort ?? 1000;
      fields.visibility.value = row?.visibility || 'draft';
      savedFields = formSnapshot();
    }
    updateDirty();
    byId('editor-switch').hidden = !row;
    byId('new-feature').setAttribute('aria-pressed', String(creating));
    byId('overview').setAttribute('aria-pressed', String(overview));
    byId('video-indicator').hidden = !url;
    byId('video-state').textContent = url ? 'Recording attached' : 'No recording attached';
    byId('video-title').textContent = overview ? 'Overview recording' : 'Demo recording';
    setVideo(film, url);
    if (!keepPreview) clearPreview();
    progress.hidden = true;
    videoStatus('');
    announce('edit-status', '');
    remove.hidden = !url;
    input.disabled = !inventory.storage_ready;
    byId('video-help').textContent = inventory.storage_ready
      ? (url ? 'Choose an MP4 to replace the current recording.' : 'Choose and preview an MP4 before attaching it.') +
        ' Maximum size ' + Math.floor(inventory.max_bytes / (1024 * 1024)) + ' MiB.'
      : 'Video storage is awaiting configuration.';
    setView(view);
    drawSummary();
    drawList();
  }

  function busy() {
    return saving || upload || batchRunning || removing;
  }

  function lockDetails(locked) {
    save.disabled = locked;
    formBody.inert = locked;
  }

  function openEditor(id) {
    if (id !== activeId) {
      if (busy()) {
        status('Wait for the current action to finish before opening another item.', true);
        return;
      }
      if ((isDirty() || input.files.length) && !window.confirm('Discard unsaved changes or the selected recording?')) return;
      status('');
      select(id);
    }
    layout.dataset.editorOpen = '';
    editTitle.focus();
  }

  function resetResults() {
    byId('feature-list').scrollTop = 0;
    drawList();
  }

  async function refresh(id, view) {
    inventory = await api('');
    select(id, view);
  }

  form.addEventListener('input', updateDirty);
  window.addEventListener('beforeunload', event => {
    if (!isDirty() && !input.files.length && !busy()) return;
    event.preventDefault();
    event.returnValue = true;
  });
  byId('feature-list').addEventListener('click', event => {
    const button = event.target.closest('.catalog-row');
    if (button) openEditor(button.dataset.featureId);
  });
  byId('back-to-catalog').addEventListener('click', () => {
    if (busy()) {
      announce('edit-status', 'Wait for the current action to finish before returning to the catalog.', true);
      return;
    }
    delete layout.dataset.editorOpen;
    if (!film.paused) film.pause();
    if (!preview.paused) preview.pause();
    const selected = byId('feature-list').querySelector('[aria-pressed="true"]');
    (selected || search).focus();
  });
  byId('show-details').addEventListener('click', () => setView('details'));
  byId('show-video').addEventListener('click', () => setView('video'));
  byId('clear-filters').addEventListener('click', () => {
    search.value = '';
    for (const filter of filters) filter.value = '';
    resetResults();
    search.focus();
  });

  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (busy()) return;
    const body = Object.fromEntries(new FormData(form));
    body.recorded_date_ranges = body.dates.split('\n').map(date => date.trim()).filter(Boolean).map(date => date.split(/\s+to\s+/));
    delete body.dates;
    body.sort = Number(body.sort);
    if (activeRow) body.revision = activeRow.revision;
    saving = true;
    lockDetails(true);
    announce('edit-status', 'Saving feature…');
    try {
      const updated = await api(activeRow ? '/features/' + activeId : '/features', {method: activeRow ? 'PUT' : 'POST', body});
      inventory.features = inventory.features.filter(row => row.id !== updated.id);
      inventory.features.push(updated);
      inventory.features.sort((a, b) => a.sort - b.sort || a.title.localeCompare(b.title) || a.id.localeCompare(b.id));
      select(updated.id, currentView, true);
      announce('edit-status', 'Feature saved.');
    } catch (error) {
      announce('edit-status', error.message, true);
    } finally {
      saving = false;
      lockDetails(false);
    }
  });
  clearVideo.addEventListener('click', () => {
    clearPreview();
    videoStatus('');
    input.focus();
  });

  input.addEventListener('change', () => {
    const file = input.files[0];
    clearVideo.hidden = !file;
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = file ? URL.createObjectURL(file) : null;
    attach.disabled = true;
    setVideo(preview, previewUrl);
    const tooLarge = file && file.size > inventory.max_bytes;
    videoStatus(tooLarge ? 'The selected video exceeds the upload limit.' : '', Boolean(tooLarge));
  });

  preview.addEventListener('loadedmetadata', () => {
    const file = input.files[0];
    attach.disabled = !file || file.size > inventory.max_bytes || !Number.isFinite(preview.duration);
  });

  preview.addEventListener('error', () => {
    attach.disabled = true;
    videoStatus('This file could not be previewed. Choose an H.264 MP4.', true);
  });

  async function uploadFile(file, featureId, controller, onProgress, onValidate) {
    const signal = controller.signal;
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
        onProgress(Math.round((offset / file.size) * 100));
      }
      onValidate();
      await api(path + '/finish', {method: 'POST', signal});
    } catch (error) {
      if (path) await api(path, {method: 'DELETE'}).catch(() => {});
      throw error;
    }
  }

  attach.addEventListener('click', async () => {
    const file = input.files[0];
    if (!file || busy()) return;
    if (isDirty()) {
      videoStatus('Save your feature details before attaching a recording.', true);
      return;
    }
    const controller = new AbortController();
    const featureId = activeId;
    upload = {controller};
    attach.disabled = true;
    input.disabled = true;
    lockDetails(true);
    clearVideo.disabled = true;
    remove.disabled = true;
    cancel.disabled = false;
    progress.hidden = false;
    progress.value = 0;
    videoStatus('Uploading video...');
    try {
      await uploadFile(file, featureId, controller, percent => { progress.value = percent; }, () => {
        cancel.disabled = true;
        videoStatus('Validating the recording and saving it to the media library...');
      });
      await refresh(featureId, currentView);
      videoStatus('Video attached.');
    } catch (error) {
      videoStatus(controller.signal.aborted ? 'Upload canceled.' : error.message + ' Select Attach video to retry.', !controller.signal.aborted);
      attach.disabled = false;
    } finally {
      upload = null;
      cancel.disabled = true;
      input.disabled = !inventory.storage_ready;
      lockDetails(false);
      clearVideo.disabled = false;
      remove.disabled = false;
    }
  });

  const batchInput = byId('managed-files');
  const batchStart = byId('upload-managed');
  const batchCancel = byId('cancel-managed');
  const batchStatus = byId('batch-status');
  batchInput.addEventListener('change', () => {
    batchStart.disabled = !batchInput.files.length;
  });
  batchStart.addEventListener('click', async () => {
    if (busy()) return;
    if (isDirty() || input.files.length) {
      announce('batch-status', 'Save your feature details or clear the selected MP4 before starting a batch.', true);
      return;
    }
    batchStatus.removeAttribute('data-error');
    const files = [...batchInput.files];
    const byKey = new Map();
    const rows = new Map(inventory.features.map(row => [row.legacy_key, row]));
    for (const file of files) {
      if (!/\.mp4$/i.test(file.name)) continue;
      const match = /^(f[0-9]+) - /.exec(file.name);
      const key = file.webkitRelativePath.split('/').at(-2) === 'Overview' ? 'overview' : match?.[1];
      if (key === 'overview' && !inventory.overview_url) byKey.set('overview', file);
      else if (rows.get(key) && !rows.get(key).video_url) byKey.set(rows.get(key).id, file);
    }
    if (!byKey.size) {
      batchStatus.textContent = 'No new managed recordings match features awaiting video.';
      return;
    }
    batchRunning = true;
    stopBatch = false;
    batchStart.disabled = true;
    batchCancel.disabled = false;
    batchInput.disabled = true;
    input.disabled = true;
    lockDetails(true);
    let completed = 0;
    const failed = [];
    try {
      const bytes = [...byKey.values()].reduce((total, file) => total + file.size, 0);
      await api('/media-capacity', {method: 'POST', body: {bytes}});
      for (const [id, file] of byKey) {
        if (stopBatch) break;
        const label = `Recording ${completed + failed.length + 1} of ${byKey.size}`;
        batchStatus.textContent = label + ': ' + file.name;
        try {
          await uploadFile(file, id, new AbortController(),
            percent => { batchStatus.textContent = `${label}: ${percent}% uploaded`; },
            () => { batchStatus.textContent = label + ': validating MP4'; });
          completed += 1;
        } catch (error) {
          failed.push(`${file.name} (${error.message})`);
          if (error.status === 401 || error.status === 403 || error.status === 507) break;
        }
      }
      await refresh(activeId, currentView);
      const summary = `${completed} of ${byKey.size} recordings attached.`;
      batchStatus.textContent = failed.length ? summary + ' Failed: ' + failed.join('; ') : summary;
    } catch (error) {
      announce('batch-status', error.message, true);
    } finally {
      batchRunning = false;
      batchInput.disabled = false;
      input.disabled = !inventory.storage_ready;
      lockDetails(false);
      batchStart.disabled = !batchInput.files.length;
      batchCancel.disabled = true;
    }
  });
  batchCancel.addEventListener('click', () => {
    stopBatch = true;
    batchCancel.disabled = true;
  });

  cancel.addEventListener('click', () => upload?.controller.abort());

  remove.addEventListener('click', async () => {
    if (busy()) return;
    if (isDirty() || input.files.length) {
      videoStatus('Save your feature details or clear the selected MP4 before removing the recording.', true);
      return;
    }
    const id = activeId;
    if (!window.confirm(id === 'overview' ? 'Remove the achievements film from the review?' : 'Remove the video? Published features move to More features.')) return;
    removing = true;
    remove.disabled = true;
    input.disabled = true;
    lockDetails(true);
    try {
      await api('/video/' + id, {method: 'DELETE'});
      await refresh(id, currentView);
      videoStatus('Video removed.');
    } catch (error) {
      videoStatus(error.message, true);
    } finally {
      removing = false;
      input.disabled = !inventory.storage_ready;
      lockDetails(false);
      remove.disabled = false;
    }
  });

  async function start() {
    try {
      const identity = await fetch('/api/auth/me').then(response => response.json());
      if (!identity.user) throw new Error('Your session has expired. Sign in to EPR and reopen Manage features.');
      csrf = identity.user.csrf_token;
      inventory = await api('');
      status('');
      if (inventory.needs_bootstrap) {
        byId('bootstrap').hidden = false;
        return;
      }
      byId('manage-content').hidden = false;
      byId('manager-actions').hidden = false;
      byId('managed-upload').hidden = !inventory.storage_ready;
      for (const product of inventory.products) {
        fields.product.add(new Option(product));
        filters[0].add(new Option(product));
      }
      filters.forEach(filter => filter.addEventListener('change', resetResults));
      search.addEventListener('input', resetResults);
      byId('new-feature').addEventListener('click', () => openEditor('new'));
      byId('overview').addEventListener('click', () => openEditor('overview'));
      select(inventory.features[0]?.id);
    } catch (error) {
      status(error.message, true);
    }
  }

  byId('bootstrap-form').addEventListener('submit', async event => {
    event.preventDefault();
    const button = event.currentTarget.querySelector('button');
    button.disabled = true;
    try {
      await api('/bootstrap', {method: 'POST', body: new FormData(event.currentTarget)});
      location.reload();
    } catch (error) {
      status(error.message, true);
      button.disabled = false;
    }
  });

  start();
})();
