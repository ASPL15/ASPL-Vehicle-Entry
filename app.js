(() => {
  'use strict';

  const CFG = window.APP_CONFIG || {};
  const CONFIGURED = !!CFG.CLIENT_ID && !/^YOUR-/.test(CFG.CLIENT_ID) && !/^YOUR-/.test(CFG.TENANT_ID || '') && !/^yourcompany\./.test(CFG.SHAREPOINT_HOST || '');
  // Delegated permissions: the app can only reach what the signed-in guard can already reach in SharePoint.
  const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
  const SIDES = [
    ['front', 'Front', 'Front side'],
    ['back', 'Back', 'Back side'],
    ['top', 'Top', 'Top side'],
    ['left', 'Left', 'Left side'],
    ['right', 'Right', 'Right side'],
  ];
  const LABELS = { challan: 'Challan / Invoice', video: 'Video' };
  SIDES.forEach(([id, , label]) => (LABELS[id] = label));
  const CHECK_ORDER = [...SIDES.map((s) => s[0]), 'challan', 'video'];
  const REQUIRED = Array.isArray(CFG.REQUIRED_SLOTS) ? CFG.REQUIRED_SLOTS : SIDES.map((s) => s[0]);

  const $ = (id) => document.getElementById(id);
  const state = { files: {}, thumbs: {}, uploaded: {}, links: {}, entryId: null, received: null, busy: false, saved: false, user: null, store: null };

  /* ---------- small helpers ---------- */
  const cleanTruck = (s) => s.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const mb = (n) => (n / (1024 * 1024)).toFixed(1) + ' MB';
  const say = (text, isError = true) => {
    const m = $('msg');
    m.textContent = text || '';
    m.style.color = isError ? '' : '#146C43';
  };
  const initials = (name) => (name || '?').split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0].toUpperCase()).join('') || '?';
  const redirectUri = () => CFG.REDIRECT_URI || window.location.origin + window.location.pathname.replace(/index\.html$/, '');

  const ICON = {
    tick: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
    cross: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>',
    dash: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round" aria-hidden="true"><path d="M6 12h12"/></svg>',
    cam: '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#0B5A8A" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 8h3l2-3h6l2 3h3v11H4zM12 17a3.5 3.5 0 1 0 0-.01"/></svg>',
  };

  async function shrink(file, maxSide, quality) {
    if (!file.type.startsWith('image/')) return file;
    try {
      const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
      const scale = Math.min(1, maxSide / Math.max(bmp.width, bmp.height));
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(bmp.width * scale);
      canvas.height = Math.round(bmp.height * scale);
      canvas.getContext('2d').drawImage(bmp, 0, 0, canvas.width, canvas.height);
      const blob = await new Promise((r) => canvas.toBlob(r, 'image/jpeg', quality));
      return blob && blob.size < file.size ? new File([blob], 'photo.jpg', { type: 'image/jpeg' }) : file;
    } catch (e) {
      return file;
    }
  }

  /* ---------- connection status (header chip + account menu) ---------- */
  function setConn(kind, text, menuText) {
    const c = $('conn');
    c.classList.remove('conn-ok', 'conn-wait', 'conn-bad');
    c.classList.add('conn-' + kind);
    $('conn-text').textContent = text;
    const m = $('menu-store');
    m.textContent = menuText || text;
    m.className = kind === 'ok' ? 'ok' : kind === 'bad' ? 'bad' : '';
  }

  /* ---------- sign-in (Microsoft account) ---------- */
  let msalApp = null;
  let account = null;
  let signingIn = false;

  function setAvatar(el, name, photoUrl) {
    el.textContent = '';
    if (photoUrl) {
      const img = document.createElement('img');
      img.alt = '';
      img.src = photoUrl;
      img.onerror = () => { el.textContent = initials(name); };
      el.appendChild(img);
    } else {
      el.textContent = initials(name);
    }
  }

  function showUser(user) {
    state.user = user;
    const first = (user.name || '').split(/\s+/)[0] || user.name;
    $('user-name').textContent = first;
    $('user-btn').setAttribute('aria-label', 'Account: ' + user.name);
    setAvatar($('user-avatar'), user.name, user.photoUrl);
    setAvatar($('menu-avatar'), user.name, user.photoUrl);
    $('menu-name').textContent = user.name;
    $('menu-title').textContent = user.jobTitle || '';
    $('menu-email').textContent = user.email || '';
    $('submitter').textContent = 'Submitted by: ' + user.name;
  }

  function showSignin(message) {
    $('signin-msg').textContent = message || '';
    $('signin').hidden = false;
    $('user-name').textContent = 'Sign in';
    $('submitter').textContent = '';
  }

  // Connects to SharePoint and loads the guard's profile photo / job title. Safe to call again.
  async function connectStorage() {
    setConn('wait', 'Connecting…');
    try {
      const info = await store.connect();
      state.store = info;
      setConn('ok', 'SharePoint', info.siteName + ' · ' + info.libraryName);
      refresh();
    } catch (err) {
      state.store = null;
      setConn('bad', 'Not connected', err.message || 'Cannot reach SharePoint');
      say((err.message || 'Cannot reach SharePoint.') + ' You can still fill the form, but Save will not work until this is fixed.');
    }
  }

  async function loadProfile() {
    try {
      const prof = await store.profile();
      const user = { ...state.user };
      if (prof.name) user.name = prof.name;
      if (prof.email) user.email = prof.email;
      user.jobTitle = prof.jobTitle || '';
      if (prof.photo) user.photoUrl = URL.createObjectURL(prof.photo);
      showUser(user);
    } catch (e) { /* the sign-in name is enough */ }
  }

  async function initAuth() {
    if (!CONFIGURED) {
      setConn('bad', 'Not set up', 'Edit config.js first');
      return showSignin('This app is not set up yet. Open config.js and fill in CLIENT_ID, TENANT_ID, SHAREPOINT_HOST and SITE_PATH (see SETUP.md).');
    }
    if (!window.msal) return showSignin('The sign-in library did not load. Check the internet connection and reload.');
    msalApp = new window.msal.PublicClientApplication({
      auth: {
        clientId: CFG.CLIENT_ID,
        authority: 'https://login.microsoftonline.com/' + (CFG.TENANT_ID || 'organizations'),
        redirectUri: redirectUri(),
        postLogoutRedirectUri: redirectUri(),
      },
      cache: { cacheLocation: 'localStorage' },
    });
    await msalApp.initialize();
    let result = null;
    try { result = await msalApp.handleRedirectPromise(); } catch (err) { showSignin('Sign-in failed: ' + (err.errorMessage || err.message)); return; }
    account = (result && result.account) || msalApp.getAllAccounts()[0] || null;
    if (!account) return showSignin();
    msalApp.setActiveAccount(account);
    $('signin').hidden = true;
    showUser({ name: account.name || account.username, email: account.username });
    await connectStorage();
    loadProfile();
  }

  $('signin-btn').addEventListener('click', () => {
    if (!msalApp || signingIn) return;
    signingIn = true;
    msalApp.loginRedirect({ scopes: SCOPES, redirectUri: redirectUri(), prompt: 'select_account' }).catch((err) => {
      signingIn = false;
      showSignin('Sign-in failed: ' + (err.errorMessage || err.message));
    });
  });

  /** Microsoft Graph access token for the signed-in guard. A popup is used (not a redirect) if the guard must sign in again,
   *  so photos already taken on this screen are not lost. */
  async function getToken(force) {
    if (!msalApp || !account) { showSignin(); throw Object.assign(new Error('Please sign in'), { fatal: true }); }
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: SCOPES, account, forceRefresh: !!force });
      return r.accessToken;
    } catch (err) {
      try {
        const r = await msalApp.acquireTokenPopup({ scopes: SCOPES, account });
        return r.accessToken;
      } catch (err2) {
        showSignin('Your sign-in expired. Please sign in again.');
        throw Object.assign(new Error('Please sign in again'), { fatal: true });
      }
    }
  }

  function needSignIn() { showSignin('Your sign-in expired. Please sign in again.'); }

  const store = window.GraphStore.create({ cfg: CFG, getToken, template: window.WORKBOOK_TEMPLATE });

  // account menu
  $('user-btn').addEventListener('click', () => {
    if (!state.user) return showSignin();
    const open = $('user-menu').hidden;
    $('user-menu').hidden = !open;
    $('user-btn').setAttribute('aria-expanded', open ? 'true' : 'false');
  });
  document.addEventListener('click', (e) => {
    if (!$('user').contains(e.target)) { $('user-menu').hidden = true; $('user-btn').setAttribute('aria-expanded', 'false'); }
  });
  $('signout').addEventListener('click', () => {
    if (state.busy && !window.confirm('An entry is still uploading. Sign out anyway?')) return;
    if (msalApp) return msalApp.logoutRedirect({ account, postLogoutRedirectUri: redirectUri() });
    window.location.reload();
  });
  $('switch-account').addEventListener('click', () => {
    if (state.busy || !msalApp) return;
    if ((Object.keys(state.files).length || state.entryId) && !state.saved && !window.confirm('Switching account will clear the entry you are filling. Continue?')) return;
    msalApp.loginRedirect({ scopes: SCOPES, redirectUri: redirectUri(), prompt: 'select_account' });
  });

  /* ---------- upload retry ---------- */
  async function withRetry(fn) {
    for (let attempt = 1; ; attempt++) {
      try { return await fn(); } catch (err) {
        const clientError = err.status && err.status >= 400 && err.status < 500;
        if (clientError || err.fatal || attempt >= 3) throw err;
        await sleep(1000 * attempt);
      }
    }
  }

  /* ---------- files ---------- */
  function setFile(slot, file) {
    if (state.thumbs[slot]) URL.revokeObjectURL(state.thumbs[slot]);
    state.files[slot] = file;
    state.thumbs[slot] = file.type.startsWith('image/') ? URL.createObjectURL(file) : '';
    state.uploaded[slot] = false;
    $('success').hidden = true;
    say('');
    refresh();
  }

  function removeFile(slot) {
    if (state.thumbs[slot]) URL.revokeObjectURL(state.thumbs[slot]);
    delete state.files[slot];
    delete state.thumbs[slot];
    delete state.uploaded[slot];
    refresh();
  }

  // One hidden input for the phone's own camera app and for choosing files.
  const picker = document.createElement('input');
  picker.type = 'file';
  picker.hidden = true;
  document.body.appendChild(picker);
  let pickDone = null;
  function pickFile(accept, capture, done) {
    picker.accept = accept;
    if (capture) picker.setAttribute('capture', capture); else picker.removeAttribute('capture');
    pickDone = done;
    picker.value = '';
    picker.click();
  }
  picker.addEventListener('change', () => {
    const f = picker.files && picker.files[0];
    if (f && pickDone) pickDone(f);
  });

  async function takeFromPicker(slot, accept, capture, maxSide) {
    pickFile(accept, capture, async (f) => setFile(slot, maxSide ? await shrink(f, maxSide, 0.8) : f));
  }

  /* ---------- live camera ---------- */
  const cam = { stream: null, slot: null, guided: false, facing: 'environment', blob: null, previewUrl: '' };
  const camEl = $('camera');
  const hasCamera = !!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia);

  function stopStream() {
    if (cam.stream) cam.stream.getTracks().forEach((t) => t.stop());
    cam.stream = null;
    $('cam-video').srcObject = null;
  }
  function clearPreview() {
    if (cam.previewUrl) URL.revokeObjectURL(cam.previewUrl);
    cam.previewUrl = '';
    cam.blob = null;
  }
  function camTitle() {
    const done = SIDES.filter(([id]) => state.files[id]).length;
    $('cam-title').textContent = LABELS[cam.slot] + (cam.guided ? ` · ${done} of 5 done` : '');
  }
  function showLive() {
    clearPreview();
    $('cam-preview').hidden = true;
    $('cam-video').hidden = false;
    $('cam-live').hidden = false;
    $('cam-review').hidden = true;
    camTitle();
  }
  async function startStream() {
    stopStream();
    $('cam-msg').textContent = '';
    $('cam-native').hidden = true;
    try {
      cam.stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: cam.facing }, width: { ideal: 1920 }, height: { ideal: 1080 } },
        audio: false,
      });
      const v = $('cam-video');
      v.srcObject = cam.stream;
      await v.play().catch(() => {});
    } catch (err) {
      $('cam-msg').textContent = 'The camera could not be opened. Allow camera access in the browser, or use the phone camera app.';
      $('cam-native').hidden = false;
    }
  }
  async function openCamera(slot, guided) {
    cam.slot = slot;
    cam.guided = guided;
    if (!hasCamera) {
      // Browser has no live camera support: use the phone's camera app directly.
      return takeFromPicker(slot, 'image/*', 'environment', slot === 'challan' ? 2200 : 1920);
    }
    showLive();
    if (!camEl.open) camEl.showModal();
    await startStream();
  }
  function closeCamera() {
    stopStream();
    clearPreview();
    if (camEl.open) camEl.close();
  }
  function shoot() {
    const v = $('cam-video');
    if (!v.videoWidth) return;
    const maxSide = cam.slot === 'challan' ? 2200 : 1920;
    const scale = Math.min(1, maxSide / Math.max(v.videoWidth, v.videoHeight));
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(v.videoWidth * scale);
    canvas.height = Math.round(v.videoHeight * scale);
    canvas.getContext('2d').drawImage(v, 0, 0, canvas.width, canvas.height);
    canvas.toBlob((blob) => {
      if (!blob) return;
      clearPreview();
      cam.blob = blob;
      cam.previewUrl = URL.createObjectURL(blob);
      $('cam-preview').src = cam.previewUrl;
      $('cam-preview').hidden = false;
      $('cam-video').hidden = true;
      $('cam-live').hidden = true;
      $('cam-review').hidden = false;
    }, 'image/jpeg', 0.85);
  }
  function usePhoto() {
    if (!cam.blob) return;
    setFile(cam.slot, new File([cam.blob], cam.slot + '.jpg', { type: 'image/jpeg' }));
    if (cam.guided) {
      const next = SIDES.map((s) => s[0]).find((id) => !state.files[id]);
      if (next) { cam.slot = next; showLive(); return; }
    }
    closeCamera();
  }
  $('cam-shoot').addEventListener('click', shoot);
  $('cam-retake').addEventListener('click', showLive);
  $('cam-use').addEventListener('click', usePhoto);
  $('cam-close').addEventListener('click', closeCamera);
  $('cam-switch').addEventListener('click', async () => { cam.facing = cam.facing === 'environment' ? 'user' : 'environment'; await startStream(); });
  $('cam-native').addEventListener('click', () => {
    const slot = cam.slot;
    closeCamera();
    takeFromPicker(slot, 'image/*', 'environment', slot === 'challan' ? 2200 : 1920);
  });
  camEl.addEventListener('close', () => { stopStream(); clearPreview(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden && camEl.open) stopStream(); else if (!document.hidden && camEl.open && !cam.blob) startStream(); });

  /* ---------- build screen ---------- */
  const tiles = {};
  SIDES.forEach(([id, short, label]) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'tile';
    b.dataset.slot = id;
    b.innerHTML = '<img alt="" hidden><span class="tile-ico">' + ICON.cam + '</span><span class="tile-label">' + short + '</span><span class="tile-hint">Tap to photo</span><span class="tick">' + ICON.tick + '</span>';
    b.addEventListener('click', () => openCamera(id, false));
    $('tiles').appendChild(b);
    tiles[id] = { btn: b, img: b.querySelector('img'), label };
  });
  $('start-sides').addEventListener('click', () => {
    const first = SIDES.map((s) => s[0]).find((id) => !state.files[id]) || 'front';
    openCamera(first, true);
  });

  $('challan-camera').addEventListener('click', () => openCamera('challan', false));
  $('challan-file').addEventListener('click', () => takeFromPicker('challan', 'image/jpeg,image/webp,image/png,application/pdf', '', 2200));
  $('rm-challan').addEventListener('click', () => removeFile('challan'));
  $('video-record').addEventListener('click', () => takeFromPicker('video', 'video/*', 'environment', 0));
  $('video-file').addEventListener('click', () => takeFromPicker('video', 'video/mp4,video/quicktime,video/webm,video/*', '', 0));
  $('rm-video').addEventListener('click', () => removeFile('video'));

  function refresh() {
    const sideDone = SIDES.filter(([id]) => state.files[id]).length;

    SIDES.forEach(([id]) => {
      const t = tiles[id];
      const f = state.files[id];
      t.btn.setAttribute('aria-pressed', f ? 'true' : 'false');
      t.btn.setAttribute('aria-label', t.label + (f ? ', photo taken. Tap to retake' : ', no photo yet. Tap to take photo'));
      t.img.hidden = !f;
      if (f) t.img.src = state.thumbs[id];
    });
    $('img-count').textContent = sideDone + ' of 5';
    $('img-count').classList.toggle('ok', sideDone === 5);
    $('start-sides-label').textContent = sideDone === 0 ? 'Start camera, side by side' : sideDone === 5 ? 'Retake from the front' : 'Continue with next side';

    ['challan', 'video'].forEach((id) => {
      const f = state.files[id];
      $('at-' + id).hidden = !f;
      $('st-' + id).textContent = f ? 'Added' : 'Not added';
      $('st-' + id).classList.toggle('ok', !!f);
      if (f) $('name-' + id).textContent = id === 'video' ? f.name + ' · ' + mb(f.size) : f.type === 'application/pdf' ? 'PDF attached' : 'Photo attached';
    });
    const th = $('thumb-challan');
    th.onerror = () => { th.hidden = true; };
    th.hidden = !state.thumbs.challan;
    if (state.thumbs.challan) th.src = state.thumbs.challan;

    // side-wise check list
    const missing = REQUIRED.filter((id) => !state.files[id]);
    $('checks').innerHTML = CHECK_ORDER.map((id) => {
      const have = !!state.files[id];
      const need = REQUIRED.includes(id);
      const cls = have ? 'ok' : need ? 'miss' : 'opt';
      const mark = have ? ICON.tick : need ? ICON.cross : ICON.dash;
      const text = have ? 'Uploaded and checked' : need ? 'Missing (required)' : 'Not added';
      return '<li class="' + cls + '"><span class="mark">' + mark + '</span><span class="chk-label">' + LABELS[id] + '</span><span class="chk-state">' + text + '</span></li>';
    }).join('');
    const cs = $('checks-status');
    cs.textContent = missing.length ? sideDone + ' of 5 sides' : 'All checked';
    cs.classList.toggle('ok', missing.length === 0);

    const pending = [
      !!state.files.challan,
      cleanTruck($('truck').value).length >= 4,
      true,
      sideDone === 5,
      !!state.files.video,
      !!($('driver').value.trim() && $('license').value.trim()),
      !!$('desc').value.trim(),
    ];
    const nDone = pending.filter(Boolean).length;
    $('progress').textContent = nDone + ' of 7';
    $('bar-fill').style.width = Math.round(nDone / 7 * 100) + '%';
    [['challan', pending[0]], ['truck', pending[1]], ['time', pending[2]], ['sides', pending[3]], ['video', pending[4]], ['driver', pending[5]], ['desc', pending[6]]].forEach(([k, ok]) => {
      $('card-' + k).classList.toggle('done', !!ok);
      const chip = $('stp-' + k);
      if (chip && k !== 'time') { chip.textContent = ok ? 'Done' : 'Pending'; chip.classList.toggle('ok', !!ok); }
    });

    const t = cleanTruck($('truck').value) || 'TRUCK-NO';
    const d = state.received ? null : new Date();
    const lp = window.GraphStore.helpers.localParts(d || new Date(), CFG.TIME_ZONE || 'Asia/Kolkata');
    const site = state.store ? state.store.siteName : 'SharePoint';
    $('path').textContent = `SharePoint / ${site} / ${CFG.ROOT_FOLDER || 'Gate Entry'} / ${lp.yyyy} / ${lp.mm} / ${lp.dd} / ${state.entryId || t}`;

    $('form').inert = state.busy || state.saved;
    const save = $('save');
    save.disabled = state.busy;
    save.classList.toggle('done', state.saved);
    if (!state.busy) save.textContent = state.saved ? 'Start new entry' : 'Save entry';
  }

  ['truck', 'driver', 'license', 'desc'].forEach((id) => $(id).addEventListener('input', refresh));

  function tickClock() {
    const d = new Date();
    $('clock').textContent =
      d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) + ' · ' +
      d.toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: true }).toUpperCase();
  }
  setInterval(tickClock, 1000);
  tickClock();

  function reset() {
    Object.keys(state.thumbs).forEach((k) => state.thumbs[k] && URL.revokeObjectURL(state.thumbs[k]));
    state.files = {}; state.thumbs = {}; state.uploaded = {}; state.links = {}; state.entryId = null; state.received = null; state.saved = false;
    ['truck', 'driver', 'license', 'desc'].forEach((id) => { $(id).value = ''; });
    $('truck').readOnly = false;
    $('success').hidden = true;
    $('warn').textContent = '';
    say('');
    refresh();
    window.scrollTo({ top: 0 });
  }

  /* ---------- save ---------- */
  async function save() {
    if (state.busy) return;
    if (state.saved) return reset();
    const truck = $('truck').value.trim().replace(/\s+/g, ' ').toUpperCase();
    if (cleanTruck(truck).length < 4) {
      say('Enter the truck number (at least 4 letters or digits).');
      $('truck').focus();
      return;
    }
    const missing = REQUIRED.filter((id) => !state.files[id]);
    if (missing.length) {
      say('Missing required: ' + missing.map((id) => LABELS[id]).join(', ') + '.');
      $('checks-card').scrollIntoView({ behavior: 'smooth', block: 'center' });
      return;
    }
    if (!state.user) return needSignIn();

    state.busy = true;
    say('');
    $('warn').textContent = '';
    refresh();
    const btn = $('save');
    const H = window.GraphStore.helpers;
    try {
      btn.textContent = 'Checking sign-in…';
      await getToken(); // fail now, not half way through the uploads
      if (!state.entryId) {
        btn.textContent = 'Starting entry…';
        const entryId = H.newEntryId(truck, CFG.TIME_ZONE || 'Asia/Kolkata');
        const started = await withRetry(() => store.startEntry({ entryId, truck, user: state.user }));
        state.entryId = entryId;
        state.received = started;
        $('truck').readOnly = true;
        refresh();
      }
      const todo = CHECK_ORDER.filter((s) => state.files[s] && !state.uploaded[s]);
      for (let i = 0; i < todo.length; i++) {
        const slot = todo[i];
        const info = await withRetry(() =>
          store.uploadFile({
            entryId: state.entryId, slot, file: state.files[slot],
            onProgress: (p) => { btn.textContent = `Uploading ${i + 1} of ${todo.length} · ${Math.round(p * 100)}%`; },
          })
        );
        state.links[slot] = info;
        state.uploaded[slot] = true;
      }
      btn.textContent = 'Saving record…';
      const done = await withRetry(() =>
        store.finalizeEntry({
          entryId: state.entryId,
          fields: { truck, driverName: $('driver').value, licenseOrAadhar: $('license').value, description: $('desc').value },
          user: state.user,
          receivedLocal: state.received.receivedLocal,
          receivedUtc: state.received.receivedUtc,
          files: state.links,
        })
      );
      state.saved = true;
      $('success-detail').textContent = `Reference ${state.entryId} · Submitted by ${state.user.name}`;
      $('success').hidden = false;
      if (!done.excel.ok) {
        $('warn').textContent = 'Photos and details are saved in SharePoint, but the Excel log row could not be added (' + done.excel.message + '). Tell IT; the entry.json file in the entry folder has everything.';
      }
      window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (err) {
      say((err.message || 'Something went wrong.') + ' Tap Save to try again. Files already sent are kept.');
    } finally {
      state.busy = false;
      refresh();
    }
  }

  $('save').addEventListener('click', save);
  window.addEventListener('beforeunload', (e) => { if (state.busy) { e.preventDefault(); e.returnValue = ''; } });

  refresh();
  initAuth().catch((err) => showSignin('Could not start sign-in: ' + (err.message || err)));
})();
