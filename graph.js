/*
 * graph.js - saves gate entries straight from the browser into a SharePoint document library
 * through Microsoft Graph. There is no backend: every call is made with the signed-in guard's
 * own Microsoft token, so a guard can only do what SharePoint lets that person do.
 *
 * Works in the browser (window.GraphStore) and in Node (require) so it can be unit tested.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.GraphStore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const CHUNK = 320 * 1024 * 32; // 10 MiB, must be a multiple of 320 KiB
  const SIMPLE_LIMIT = 4 * 1024 * 1024; // Graph simple-upload limit
  const sleepReal = (ms) => new Promise((r) => setTimeout(r, ms));
  const enc = (p) => p.split('/').map(encodeURIComponent).join('/');

  /* ---------- pure helpers ---------- */

  function localParts(date, timeZone) {
    const f = new Intl.DateTimeFormat('en-GB', {
      timeZone, year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
    });
    const o = {};
    for (const p of f.formatToParts(date)) o[p.type] = p.value;
    return { yyyy: o.year, mm: o.month, dd: o.day, hh: o.hour, mi: o.minute, ss: o.second };
  }

  const cleanTruck = (s) => String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 15);

  function randomHex4() {
    const c = (typeof crypto !== 'undefined' && crypto.getRandomValues) ? crypto : require('crypto').webcrypto;
    const a = new Uint8Array(2);
    c.getRandomValues(a);
    return Array.from(a, (b) => b.toString(16).padStart(2, '0')).join('').toUpperCase();
  }

  /** Entry id = local date, local time, truck number, 4 random hex chars. */
  function newEntryId(truck, timeZone, now) {
    const t = cleanTruck(truck);
    if (t.length < 4) return null;
    const p = localParts(now || new Date(), timeZone);
    return `${p.yyyy}${p.mm}${p.dd}-${p.hh}${p.mi}${p.ss}-${t}-${randomHex4()}`;
  }

  const ENTRY_RE = /^(\d{4})(\d{2})(\d{2})-\d{6}-[A-Z0-9]{4,15}-[A-F0-9]{4}$/;
  function parseEntryId(id) {
    const m = ENTRY_RE.exec(String(id || ''));
    return m ? { yyyy: m[1], mm: m[2], dd: m[3] } : null;
  }

  /** Free text from guards: drop control characters, trim, limit length. */
  const text = (v, max) =>
    String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim().slice(0, max);

  /** Stop text from running as a formula when someone opens the Excel file. */
  const sheetSafe = (s) => {
    const v = String(s == null ? '' : s);
    return /^[=+\-@\t\r]/.test(v) ? `'${v}` : v;
  };

  /** What the first bytes of a file say it is. Never trusts the file name or the browser's type. */
  function sniffType(b) {
    const at = (i) => b[i];
    const ascii = (from, to) => String.fromCharCode.apply(null, Array.from(b.slice(from, to)));
    if (b.length >= 3 && at(0) === 0xff && at(1) === 0xd8 && at(2) === 0xff) return 'jpeg';
    if (b.length >= 8 && at(0) === 0x89 && ascii(1, 4) === 'PNG') return 'png';
    if (b.length >= 12 && ascii(0, 4) === 'RIFF' && ascii(8, 12) === 'WEBP') return 'webp';
    if (b.length >= 4 && ascii(0, 4) === '%PDF') return 'pdf';
    if (b.length >= 12 && ascii(4, 8) === 'ftyp') return ascii(8, 12) === 'qt  ' ? 'mov' : 'mp4';
    if (b.length >= 4 && at(0) === 0x1a && at(1) === 0x45 && at(2) === 0xdf && at(3) === 0xa3) return 'webm';
    return null;
  }

  const IMAGE_TYPES = ['jpeg', 'png', 'webp'];
  const ALLOWED = {
    front: IMAGE_TYPES, back: IMAGE_TYPES, top: IMAGE_TYPES, left: IMAGE_TYPES, right: IMAGE_TYPES,
    challan: [...IMAGE_TYPES, 'pdf'],
    video: ['mp4', 'mov', 'webm'],
  };
  const EXT = { jpeg: 'jpg', png: 'png', webp: 'webp', pdf: 'pdf', mp4: 'mp4', mov: 'mov', webm: 'webm' };

  /** Column order of the "Entries" table in the SharePoint workbook. */
  const HEADERS = [
    'Entry ID', 'Received (local)', 'Truck No.', 'Driver name', 'License / Aadhar No.', 'Description',
    'Challan / Invoice', 'Front', 'Back', 'Top', 'Left', 'Right', 'Video', 'Folder',
    'Saved at (UTC)', 'Submitted by', 'Submitted by (email)',
  ];
  const LINK_COLS = [6, 7, 8, 9, 10, 11, 12, 13];

  const linkCell = (url) => (url ? `=HYPERLINK("${String(url).replace(/"/g, '%22')}","Open")` : '');

  /** One table row. withFormulas=false puts plain URLs in the link columns (safe first write). */
  function buildRow(rec, links, folderUrl, withFormulas) {
    const link = (u) => (withFormulas ? linkCell(u) : u || '');
    return [
      rec.entryId, rec.receivedLocal, sheetSafe(rec.truck), sheetSafe(rec.driver), sheetSafe(rec.license),
      sheetSafe(rec.description),
      link(links.challan), link(links.front), link(links.back), link(links.top), link(links.left), link(links.right),
      link(links.video), link(folderUrl),
      rec.savedAtUtc, sheetSafe(rec.submittedBy), sheetSafe(rec.submittedByEmail),
    ];
  }

  /* ---------- browser transport (XMLHttpRequest, for upload progress) ---------- */

  function xhrTransport(o) {
    return new Promise((resolve, reject) => {
      const x = new XMLHttpRequest();
      x.open(o.method, o.url);
      Object.keys(o.headers || {}).forEach((k) => x.setRequestHeader(k, o.headers[k]));
      if (o.responseType) x.responseType = o.responseType;
      if (o.onProgress && x.upload) x.upload.onprogress = (e) => e.lengthComputable && o.onProgress(e.loaded);
      x.onload = () => resolve({
        status: x.status,
        header: (n) => x.getResponseHeader(n),
        body: o.responseType ? x.response : x.responseText,
      });
      x.onerror = () => reject(Object.assign(new Error('Network problem. Check the connection.'), { network: true }));
      x.ontimeout = x.onerror;
      x.send(o.body);
    });
  }

  /* ---------- errors ---------- */

  class GraphError extends Error {
    constructor(status, body) {
      let code = '';
      let detail = String(body || '');
      try {
        const j = JSON.parse(body);
        code = (j.error && j.error.code) || '';
        detail = (j.error && j.error.message) || detail;
      } catch (e) { /* not json */ }
      super(GraphError.friendly(status, code, detail));
      this.status = status;
      this.code = code;
      this.detail = detail.slice(0, 300);
    }

    static friendly(status, code, detail) {
      if (status === 401) return 'Your sign-in expired. Please sign in again.';
      if (status === 403) return 'You do not have permission on the Gate Entry SharePoint site. Ask IT to add you to it.';
      if (status === 404) return 'The SharePoint site or folder was not found. Check the settings with IT.';
      if (status === 413 || status === 507 || code === 'quotaLimitReached') return 'SharePoint storage is full. Tell IT.';
      if (status === 423) return 'The Excel log is busy. Try again in a moment.';
      if (status === 429) return 'Microsoft is busy. Try again in a minute.';
      return `Microsoft Graph error ${status}${code ? ' (' + code + ')' : ''}: ${detail.slice(0, 160)}`;
    }
  }

  /* ---------- the store ---------- */

  /**
   * @param cfg        window.APP_CONFIG
   * @param getToken   async (force?) => Microsoft Graph access token of the signed-in user
   * @param http       transport, defaults to XMLHttpRequest
   * @param sleep      defaults to setTimeout (replaced in tests)
   * @param template   async () => Blob/Uint8Array with an empty workbook (header row + table "Entries")
   */
  function create({ cfg, getToken, http = xhrTransport, sleep = sleepReal, template }) {
    const ROOT = (cfg.ROOT_FOLDER || 'Gate Entry').replace(/^\/+|\/+$/g, '');
    const WB = cfg.WORKBOOK_NAME || 'ASPL_Vehicle_Entries.xlsx';
    const TABLE = cfg.TABLE_NAME || 'Entries';
    const TZ = cfg.TIME_ZONE || 'Asia/Kolkata';
    const MAX_IMAGE = (cfg.MAX_IMAGE_MB || 15) * 1024 * 1024;
    const MAX_VIDEO = (cfg.MAX_VIDEO_MB || 300) * 1024 * 1024;

    let site = null;
    let drive = null; // { id, name, webUrl }

    async function call(method, url, o = {}) {
      const retryable = new Set([429, 500, 502, 503, 504, ...(o.retryOn || [])]);
      let refreshed = false;
      for (let attempt = 0; ; attempt++) {
        const headers = { ...(o.headers || {}) };
        if (o.auth !== false) headers.Authorization = 'Bearer ' + (await getToken(refreshed));
        let body = o.body;
        if (o.json !== undefined) { body = JSON.stringify(o.json); headers['Content-Type'] = 'application/json'; }
        let res;
        try {
          res = await http({ method, url, headers, body, responseType: o.responseType, onProgress: o.onProgress });
        } catch (err) {
          if (attempt < 3) { await sleep(700 * 2 ** attempt); continue; }
          throw err;
        }
        if (res.status >= 200 && res.status < 300) return res;
        if (res.status === 401 && o.auth !== false && !refreshed) { refreshed = true; continue; }
        if (retryable.has(res.status) && attempt < 4) {
          const ra = Number(res.header && res.header('retry-after')) * 1000;
          await sleep(Math.min(ra || 600 * 2 ** attempt, 15000));
          continue;
        }
        const err = new GraphError(res.status, typeof res.body === 'string' ? res.body : '');
        if (res.status === 401) err.fatal = true;
        throw err;
      }
    }

    async function json(method, url, o) {
      const res = await call(method, url, o);
      if (res.status === 204 || !res.body) return null;
      return JSON.parse(res.body);
    }

    const D = () => `${GRAPH}/drives/${drive.id}`;
    const itemUrl = (path) => `${D()}/root:/${enc(path)}`;

    /** Find the SharePoint site and document library. Throws a friendly error if the guard has no access. */
    async function connect() {
      if (drive) return { siteName: site.displayName, libraryName: drive.name, siteUrl: site.webUrl };
      const host = String(cfg.SHAREPOINT_HOST || '').trim();
      let path = String(cfg.SITE_PATH || '').trim();
      if (!host || !path) throw new Error('SharePoint address is not set in config.js (SHAREPOINT_HOST and SITE_PATH).');
      if (!path.startsWith('/')) path = '/' + path;
      path = path.replace(/\/+$/, '');
      site = await json('GET', `${GRAPH}/sites/${host}:${enc(path)}?$select=id,displayName,webUrl`);
      if (cfg.LIBRARY) {
        const all = await json('GET', `${GRAPH}/sites/${site.id}/drives?$select=id,name,webUrl`);
        drive = (all.value || []).find((d) => d.name.toLowerCase() === String(cfg.LIBRARY).toLowerCase());
        if (!drive) throw new Error(`The document library "${cfg.LIBRARY}" was not found on the SharePoint site.`);
      } else {
        drive = await json('GET', `${GRAPH}/sites/${site.id}/drive?$select=id,name,webUrl`);
      }
      return { siteName: site.displayName, libraryName: drive.name, siteUrl: site.webUrl };
    }

    const folderFor = (entryId) => {
      const p = parseEntryId(entryId);
      if (!p) throw new Error('Bad entry id');
      return `${ROOT}/${p.yyyy}/${p.mm}/${p.dd}/${entryId}`;
    };

    /** Small JSON file in the entry folder. The first write also creates the date folders. */
    async function putJson(entryId, obj) {
      const item = await json('PUT', `${itemUrl(folderFor(entryId) + '/entry.json')}:/content?@microsoft.graph.conflictBehavior=replace`, {
        body: new Blob([JSON.stringify(obj, null, 2)], { type: 'application/json' }),
        headers: { 'Content-Type': 'application/json' },
      });
      return item;
    }

    /**
     * Starts an entry. SharePoint stamps the file creation time on ITS clock, so the receiving time
     * saved with the entry cannot be changed by setting the phone's clock.
     */
    async function startEntry({ entryId, truck, user }) {
      await connect();
      const item = await putJson(entryId, { entryId, status: 'in-progress', truck, submittedBy: user.name, submittedByEmail: user.email });
      const created = item && item.createdDateTime ? new Date(item.createdDateTime) : new Date();
      const p = localParts(created, TZ);
      return {
        receivedUtc: created.toISOString(),
        receivedLocal: `${p.yyyy}-${p.mm}-${p.dd} ${p.hh}:${p.mi}:${p.ss}`,
      };
    }

    async function readHead(file, n) {
      const buf = await file.slice(0, n).arrayBuffer();
      return new Uint8Array(buf);
    }

    /** Uploads one file. Photos and PDFs up to 4 MB go in one call, bigger files in 10 MB pieces. */
    async function uploadFile({ entryId, slot, file, onProgress }) {
      await connect();
      const allowed = ALLOWED[slot];
      if (!allowed) throw new Error('Unknown item: ' + slot);
      const kind = sniffType(await readHead(file, 16));
      if (!kind || !allowed.includes(kind)) {
        const what = slot === 'video' ? 'a video (MP4, MOV or WebM)' : slot === 'challan' ? 'a photo or PDF' : 'a photo';
        throw Object.assign(new Error(`The file for ${slot} is not ${what}. Please choose it again.`), { status: 400 });
      }
      const isVideo = slot === 'video';
      if (file.size > (isVideo ? MAX_VIDEO : MAX_IMAGE)) {
        throw Object.assign(new Error(`The ${slot} file is too large (limit ${isVideo ? MAX_VIDEO : MAX_IMAGE} bytes).`), { status: 413 });
      }
      const name = `${slot}.${EXT[kind]}`;
      const path = `${folderFor(entryId)}/${name}`;
      let item;
      if (file.size <= SIMPLE_LIMIT) {
        item = await json('PUT', `${itemUrl(path)}:/content?@microsoft.graph.conflictBehavior=replace`, {
          body: file,
          headers: { 'Content-Type': 'application/octet-stream' },
          onProgress: (loaded) => onProgress && onProgress(Math.min(1, loaded / file.size)),
        });
      } else {
        item = await uploadInPieces(path, file, onProgress);
      }
      return { name, size: file.size, webUrl: item.webUrl, id: item.id };
    }

    async function uploadInPieces(path, file, onProgress) {
      const session = await json('POST', `${itemUrl(path)}:/createUploadSession`, {
        json: { item: { '@microsoft.graph.conflictBehavior': 'replace' } },
      });
      try {
        let start = 0;
        while (start < file.size) {
          const end = Math.min(start + CHUNK, file.size) - 1;
          const len = end - start + 1;
          const piece = file.slice(start, end + 1);
          // The upload address is pre-authorised: no Authorization header.
          const res = await call('PUT', session.uploadUrl, {
            auth: false,
            body: piece,
            headers: { 'Content-Range': `bytes ${start}-${end}/${file.size}` },
            onProgress: (loaded) => onProgress && onProgress(Math.min(1, (start + loaded) / file.size)),
          });
          if (res.status === 200 || res.status === 201) return JSON.parse(res.body);
          start = end + 1;
        }
      } catch (err) {
        try { await call('DELETE', session.uploadUrl, { auth: false }); } catch (e) { /* ignore */ }
        throw err;
      }
      throw new Error('SharePoint upload ended without completing');
    }

    async function folderUrl(entryId) {
      try {
        const it = await json('GET', `${itemUrl(folderFor(entryId))}?$select=webUrl`);
        return (it && it.webUrl) || '';
      } catch (e) { return ''; }
    }

    async function createWorkbook() {
      if (!template) throw new Error('No workbook template available');
      const body = await template();
      await call('PUT', `${itemUrl(`${ROOT}/${WB}`)}:/content?@microsoft.graph.conflictBehavior=fail`, {
        body,
        headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
      }).catch((e) => { if (e.status !== 409) throw e; }); // 409 = another guard created it a moment ago
    }

    /**
     * Adds the Excel row. Table "rows/add" appends atomically, so two guards saving at the same time
     * never overwrite each other. Never throws: files and entry.json are already safe at this point.
     */
    async function appendExcelRow(rec, links, folder) {
      const wb = `${itemUrl(`${ROOT}/${WB}`)}:/workbook/tables/${encodeURIComponent(TABLE)}`;
      const retry = { retryOn: [409, 423] };
      try {
        let added;
        try {
          added = await json('POST', `${wb}/rows/add`, { json: { values: [buildRow(rec, links, folder, false)] }, ...retry });
        } catch (e) {
          if (e.status !== 404) throw e;
          await createWorkbook();
          // The new workbook's table holds one blank row (Excel needs at least one). Use it for the first entry.
          const first = await json('GET', `${wb}/rows/itemAt(index=0)/range?$select=values`, retry);
          const blank = first && first.values && first.values[0] && first.values[0].every((v) => v === '' || v == null);
          if (blank) {
            await json('PATCH', `${wb}/rows/itemAt(index=0)/range`, { json: { values: [buildRow(rec, links, folder, false)] }, ...retry });
            added = { index: 0 };
          } else {
            added = await json('POST', `${wb}/rows/add`, { json: { values: [buildRow(rec, links, folder, false)] }, ...retry });
          }
        }
        // Turn the plain URLs into clickable "Open" links. If this step fails the URLs are still there.
        try {
          if (added && typeof added.index === 'number') {
            await json('PATCH', `${wb}/rows/itemAt(index=${added.index})/range`, {
              json: { formulas: [buildRow(rec, links, folder, true)] }, ...retry,
            });
          }
        } catch (e) { /* plain links are fine */ }
        return { ok: true };
      } catch (e) {
        return { ok: false, message: e.message };
      }
    }

    /** Writes the final entry.json, then the Excel row. */
    async function finalizeEntry({ entryId, fields, user, receivedLocal, receivedUtc, files }) {
      await connect();
      const links = {};
      Object.keys(files).forEach((k) => { links[k] = files[k].webUrl; });
      const rec = {
        entryId,
        receivedLocal,
        truck: text(fields.truck, 20),
        driver: text(fields.driverName, 80),
        license: text(fields.licenseOrAadhar, 40),
        description: text(fields.description, 1000),
        savedAtUtc: new Date().toISOString(),
        submittedBy: text(user.name, 120),
        submittedByEmail: text(user.email, 120),
      };
      await putJson(entryId, {
        ...rec, status: 'saved', receivedUtc, timeZone: TZ,
        files: Object.fromEntries(Object.keys(files).map((k) => [k, { name: files[k].name, size: files[k].size }])),
      });
      const folder = await folderUrl(entryId);
      const excel = await appendExcelRow(rec, links, folder);
      return { folderUrl: folder, excel };
    }

    /** The signed-in guard's profile. Photo is optional; many accounts have none. */
    async function profile() {
      let me = {};
      try { me = await json('GET', `${GRAPH}/me?$select=displayName,mail,userPrincipalName,jobTitle`); } catch (e) { /* ignore */ }
      let photo = null;
      try {
        const r = await call('GET', `${GRAPH}/me/photos/96x96/$value`, { responseType: 'blob' });
        photo = r.body;
      } catch (e) { /* no photo */ }
      return { name: me.displayName, email: me.mail || me.userPrincipalName, jobTitle: me.jobTitle, photo };
    }

    return { connect, startEntry, uploadFile, finalizeEntry, profile, folderFor };
  }

  return {
    create, xhrTransport, GraphError,
    helpers: { localParts, cleanTruck, newEntryId, parseEntryId, text, sheetSafe, sniffType, buildRow, HEADERS, LINK_COLS, EXT, ALLOWED },
  };
});
