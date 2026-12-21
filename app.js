/* Webcam Overlay — a Teams video filter that composites a PNG, GIF, video
 * or name banner over your outgoing camera.
 * Runs inside the Teams "Video effects" panel. Everything stays on this
 * computer: chosen files are kept in this page's IndexedDB, nothing is uploaded.
 */
(() => {
  'use strict';

  // Bump together with the ?v= query strings in index.html.
  const APP_VERSION = '1.3.0';

  // Must match the filter ids in the Teams app manifest.
  const TEST_ID = '90d94a25-889f-47f8-89cd-cc1b2dc91862';
  const CUSTOM_ID = '2e8f343f-7adb-454e-bfcd-500d3deba560';

  // Teams wants at least 22 fps at 720p; above this average we warn and cut quality.
  const SLOW_MS = 30;

  const $ = (id) => document.getElementById(id);

  // ---------- logging -------------------------------------------------------
  const logLines = [];
  function log(...parts) {
    const text = parts.map((p) => {
      if (p instanceof Error) return p.message;
      if (p && typeof p === 'object') { try { return JSON.stringify(p); } catch { return String(p); } }
      return String(p);
    }).join(' ');
    const line = new Date().toLocaleTimeString() + '  ' + text;
    console.log('[overlay]', line);
    logLines.unshift(line);
    logLines.length = Math.min(logLines.length, 60);
    const el = $('log');
    if (el) el.textContent = logLines.join('\n');
  }
  const seenErrors = new Set();
  function logOnce(err) {
    const msg = (err && err.message) || String(err);
    if (!seenErrors.has(msg)) { seenErrors.add(msg); log('Error:', msg); }
  }
  window.addEventListener('error', (e) => log('JS error:', e.message));
  window.addEventListener('unhandledrejection', (e) => log('Promise error:', (e.reason && e.reason.message) || e.reason));

  // Short messages the person needs to see. The log is hidden inside "Status and diagnostics".
  let noticeTimer = 0;
  function hideNotice() { clearTimeout(noticeTimer); $('notice').hidden = true; }
  function notice(text, { action, onAction, ms = 7000 } = {}) {
    log(text);
    $('notice-text').textContent = text;
    const btn = $('notice-action');
    btn.hidden = !action;
    btn.textContent = action || '';
    btn.onclick = action ? () => { hideNotice(); onAction(); } : null;
    $('notice').hidden = false;
    clearTimeout(noticeTimer);
    noticeTimer = setTimeout(hideNotice, ms);
  }
  const reason = (e) => (e && e.message) || String(e);

  // ---------- state ---------------------------------------------------------
  const DEFAULT_SETTINGS = {
    fit: 'fill',          // fill | contain | cover | tl | tc | tr | bl | bc | br | free
    x: 50, y: 50,         // % of the free space, 'free' (dragged) placement only
    size: 30,             // % of frame width (banners: text size)
    margin: 3,            // % of frame width, corner and edge modes only
    opacity: 100,         // %
    chroma: false,
    keyColor: '#00ff00',
    similarity: 35,       // %
    smoothness: 10,       // %
  };
  const BANNER_SETTINGS = { ...DEFAULT_SETTINGS, fit: 'bl', size: 45, margin: 4 };
  const DEFAULT_BANNER = { name: '', title: '', style: 'bar', color: '#5b5fc7', logoPos: 'left', logoSize: 100 };

  const state = {
    inTeams: false,
    supported: null,      // videoEffects.isSupported() in Teams
    handshake: 'not started',
    selected: undefined,  // effect id currently applied
    pending: null,        // effect id (or 'off') chosen here but not yet applied by Teams
    items: [],            // the overlay library (metadata only; blobs live in IndexedDB)
    activeId: null,
    source: null,         // decoded overlay
    sourceFor: null,      // id of the item that source belongs to (the previous item while a new one loads)
    companion: null,      // { id, src }: the name banner drawn on top of a file overlay
    sourceSerial: 0,      // bumped whenever the decoded source object changes
    version: 0,           // bumped whenever source or settings change
    frame: { path: '—', w: 0, h: 0, first: null, errors: 0 },
    fps: 0, ms: 0, slow: false,
  };
  const bump = () => { state.version++; };
  const isActive = () => state.selected === TEST_ID || state.selected === CUSTOM_ID;
  const activeItem = () => state.items.find((i) => i.id === state.activeId) || null;
  const itemById = (id) => (id && state.items.find((i) => i.id === id)) || null;
  const newId = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));

  // ---------- storage (IndexedDB, best effort, one shared connection) ----------
  const DB_NAME = 'teams-overlay', STORE = 'kv';
  let dbPromise = null;
  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        const req = indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = () => req.result.createObjectStore(STORE);
        req.onsuccess = () => {
          const conn = req.result;
          conn.onclose = () => { dbPromise = null; };
          conn.onversionchange = () => { conn.close(); dbPromise = null; };
          resolve(conn);
        };
        req.onerror = () => reject(req.error);
      });
      dbPromise.catch(() => { dbPromise = null; });
    }
    return dbPromise;
  }
  async function dbOp(mode, fn) {
    const conn = await db();
    return new Promise((resolve, reject) => {
      const tx = conn.transaction(STORE, mode);
      const req = fn(tx.objectStore(STORE));
      if (mode === 'readwrite' && tx.commit) tx.commit(); // don't wait a turn: the page may be closing
      tx.oncomplete = () => resolve(req && req.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  }
  async function dbSet(key, value) {
    try { await dbOp('readwrite', (s) => s.put(value, key)); return true; }
    catch (e) { logOnce(new Error('Could not save to storage (it may be blocked here): ' + reason(e))); return false; }
  }
  async function dbDel(key) { try { await dbOp('readwrite', (s) => s.delete(key)); } catch { /* ignore */ } }
  async function dbGet(key) { try { return await dbOp('readonly', (s) => s.get(key)); } catch { return undefined; } }

  // Overlay and logo files. If storage is full or blocked they stay usable until the panel closes.
  const memFiles = new Map();
  async function saveFile(key, blob) {
    if (await dbSet(key, blob)) return true;
    memFiles.set(key, blob);
    notice('This computer would not save the file, so it will be gone when the panel closes. Storage may be full or blocked.');
    return false;
  }
  const loadFile = async (key) => memFiles.get(key) || dbGet(key);
  function deleteFile(key) { memFiles.delete(key); return dbDel(key); }

  // Deletes stored files that no saved overlay uses, such as when the panel closed right after a removal.
  async function cleanStorage() {
    const saved = await dbGet('items');
    if (!Array.isArray(saved)) return;
    const used = new Set([...saved, ...state.items].map((i) => i.id));
    if (removed) used.add(removed.item.id);
    let keys = [];
    try { keys = await dbOp('readonly', (s) => s.getAllKeys()); } catch { return; }
    for (const key of keys) {
      const m = /^(?:blob|logo):(.+)$/.exec(key);
      if (m && !used.has(m[1])) await dbDel(key);
    }
  }

  let saveTimer = 0;
  function saveLibrarySoon() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveLibraryNow, 300);
  }
  // Teams can close the panel at any moment, so don't leave an edit waiting for the timer.
  // An IndexedDB write may not finish while the page closes. localStorage is written on the spot,
  // so it holds the edit until IndexedDB has it (see loadLibrary).
  const UNSAVED = 'teams-overlay-unsaved';
  function flushSave() {
    if (!saveTimer) return;
    try { localStorage.setItem(UNSAVED, JSON.stringify({ items: state.items, active: state.activeId })); } catch { /* blocked or full */ }
    saveLibraryNow();
  }
  function takeUnsaved() {
    try { const u = JSON.parse(localStorage.getItem(UNSAVED)); return u && Array.isArray(u.items) ? u : null; } catch { return null; }
  }
  window.addEventListener('pagehide', flushSave);
  document.addEventListener('visibilitychange', () => { if (document.hidden) flushSave(); });
  function saveLibraryNow() {
    clearTimeout(saveTimer);
    saveTimer = 0;
    return Promise.all([
      dbSet('items', state.items.map((i) => ({ ...i }))),
      dbSet('active', state.activeId),
    ]).then((ok) => { if (ok.every(Boolean)) try { localStorage.removeItem(UNSAVED); } catch { /* blocked */ } });
  }

  // ---------- file types ------------------------------------------------------
  const EXT_TYPES = {
    png: 'image/png', apng: 'image/apng', gif: 'image/gif', webp: 'image/webp', jpg: 'image/jpeg', jpeg: 'image/jpeg',
    mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm', mov: 'video/quicktime', mkv: 'video/webm',
  };
  function guessType(name, type) {
    if (type) return type;
    const ext = (name.split('.').pop() || '').toLowerCase();
    return EXT_TYPES[ext] || '';
  }
  const baseName = (name) => name.replace(/\.[^.]+$/, '') || name;

  // ---------- overlay sources -------------------------------------------------
  function disposeSourceObj(s) {
    if (!s) return;
    try {
      if (s.kind === 'image' && s.bitmap) s.bitmap.close();
      if (s.kind === 'anim') s.frames.forEach((f) => f.close());
      if (s.kind === 'video') { s.el.pause(); URL.revokeObjectURL(s.el.src); s.el.remove(); }
    } catch { /* ignore */ }
  }

  // Decodes every frame up front so playback follows the clock, not a timer.
  // Timers and requestAnimationFrame get throttled when the Teams panel is hidden.
  const ANIM_BYTES_CAP = 300e6;
  const PREMULTIPLY = { premultiplyAlpha: 'premultiply' }; // the WebGL shader expects this
  const VIDEO_LOAD_MS = 15000;
  async function decodeImage(blob, type) {
    const mayAnimate = /^image\/(gif|webp|png|apng)$/.test(type) && 'ImageDecoder' in window;
    if (mayAnimate) {
      let dec = null;
      try {
        dec = new ImageDecoder({ data: await blob.arrayBuffer(), type: type === 'image/apng' ? 'image/png' : type });
        await dec.tracks.ready;
        await dec.completed.catch(() => {});
        const track = dec.tracks.selectedTrack;
        const count = track ? track.frameCount : 1;
        if (count > 1) {
          const first = (await dec.decode({ frameIndex: 0 })).image;
          const w = first.displayWidth, h = first.displayHeight;
          first.close();
          const bytes = w * h * 4 * count;
          const scale = bytes > ANIM_BYTES_CAP ? Math.sqrt(ANIM_BYTES_CAP / bytes) : 1;
          const opts = scale < 1 ? { resizeWidth: Math.max(1, Math.round(w * scale)), resizeHeight: Math.max(1, Math.round(h * scale)), resizeQuality: 'medium', ...PREMULTIPLY } : PREMULTIPLY;
          const frames = [], ends = [];
          let total = 0;
          for (let i = 0; i < count; i++) {
            const im = (await dec.decode({ frameIndex: i })).image;
            let dur = im.duration ? im.duration / 1000 : 100;
            if (dur < 11) dur = 100; // browsers treat 0-10 ms GIF delays as 100 ms
            frames.push(await createImageBitmap(im, opts));
            im.close();
            total += dur; ends.push(total);
          }
          dec.close();
          if (scale < 1) log('Large animation scaled to', Math.round(scale * 100) + '% to save memory');
          return { kind: 'anim', frames, ends, total, w, h };
        }
        dec.close();
      } catch (e) {
        if (dec) try { dec.close(); } catch { /* ignore */ }
        log('Animated decode failed, showing it as a still:', e);
      }
    }
    const bitmap = await createImageBitmap(blob, PREMULTIPLY);
    return { kind: 'image', bitmap, w: bitmap.width, h: bitmap.height };
  }

  async function decodeVideo(blob) {
    const el = document.createElement('video');
    el.muted = true; el.loop = true; el.playsInline = true; el.autoplay = true;
    el.setAttribute('aria-hidden', 'true');
    el.className = 'hidden-media';
    el.src = URL.createObjectURL(blob);
    document.body.appendChild(el); // kept in the page so the browser keeps decoding it
    try {
      await new Promise((resolve, reject) => {
        el.onloadeddata = resolve;
        el.onerror = () => reject(new Error('This video format could not be played. MP4 (H.264) or WebM works best.'));
        setTimeout(() => reject(new Error('The video took too long to open.')), VIDEO_LOAD_MS);
      });
    } catch (e) {
      URL.revokeObjectURL(el.src); el.remove();
      throw e;
    }
    await el.play().catch((e) => log('Video autoplay was blocked:', e));
    return { kind: 'video', el, w: el.videoWidth, h: el.videoHeight, lastT: -1, lastMove: performance.now(), stalls: 0 };
  }

  async function decodeBlob(blob, type) {
    if (type.startsWith('video/')) return decodeVideo(blob);
    if (type.startsWith('image/')) return decodeImage(blob, type);
    throw new Error('Pick a PNG, GIF, JPG, WebP or a video file.');
  }

  // ---------- name banner -----------------------------------------------------
  // Drawn at a nominal 1080p scale; the Size slider scales it with the camera height.
  const BANNER_FONT = '"Segoe UI", system-ui, -apple-system, sans-serif';
  function luminance(hex) {
    const [r, g, b] = hexToRgb(hex).map((v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); });
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }
  function roundRect(ctx, x, y, w, h, r) {
    ctx.beginPath();
    ctx.moveTo(x + r, y); ctx.arcTo(x + w, y, x + w, y + h, r); ctx.arcTo(x + w, y + h, x, y + h, r);
    ctx.arcTo(x, y + h, x, y, r); ctx.arcTo(x, y, x + w, y, r); ctx.closePath();
  }
  // Logo placement inside the banner. Its size follows the banner: at 100% a logo beside the name
  // is exactly as tall as the name and title together (above the name: as tall as the name line),
  // and it keeps its shape. Very wide logos are capped at LOGO_MAX_ASPECT times their height.
  const LOGO_MAX_ASPECT = 3, LOGO_MAX_ASPECT_ABOVE = 5, LOGO_GAP = 22, LOGO_GAP_ABOVE = 14;
  const LOGO_POSITIONS = ['left', 'right', 'above'];
  function renderBanner(b, logo) {
    const name = (b.name || '').trim() || 'Your name';
    const title = (b.title || '').trim();
    const nameFont = '600 56px ' + BANNER_FONT, titleFont = '400 34px ' + BANNER_FONT;
    const m = document.createElement('canvas').getContext('2d');
    m.font = nameFont; const nw = m.measureText(name).width;
    m.font = titleFont; const tw = title ? m.measureText(title).width : 0;
    const pad = b.style === 'text' ? 12 : 28, bar = b.style === 'bar' || b.style === 'light' ? 10 : 0, gap = bar ? 22 : 0;
    const textW = Math.max(nw, tw), textH = 64 + (title ? 44 : 0);
    const pos = LOGO_POSITIONS.includes(b.logoPos) ? b.logoPos : 'left';
    const scale = Math.min(150, Math.max(50, +b.logoSize || 100)) / 100;
    let lw = 0, lh = 0;
    if (logo) {
      const above = pos === 'above', cap = above ? LOGO_MAX_ASPECT_ABOVE : LOGO_MAX_ASPECT;
      lh = (above ? 64 : textH) * scale; lw = lh * logo.w / logo.h;
      if (lw > lh * cap) { lw = lh * cap; lh = lw * logo.h / logo.w; }
    }
    // Content box (inside padding and color bar) holding the logo and the text block.
    let cw = textW, ch = textH, lx = 0, ly = 0, txo = 0, tyo = 0;
    if (logo && pos === 'above') {
      cw = Math.max(textW, lw); ch = lh + LOGO_GAP_ABOVE + textH; tyo = lh + LOGO_GAP_ABOVE;
    } else if (logo) {
      cw = lw + LOGO_GAP + textW; ch = Math.max(lh, textH);
      ly = (ch - lh) / 2; tyo = (ch - textH) / 2;
      if (pos === 'left') txo = lw + LOGO_GAP; else lx = textW + LOGO_GAP;
    }
    const x0 = pad + bar + gap;
    const w = Math.ceil(x0 + cw + pad + 8);
    const h = Math.ceil(pad + ch + pad);
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d');
    let fg = '#ffffff', sub = 'rgba(255,255,255,0.85)';
    if (b.style === 'bar') {
      ctx.fillStyle = 'rgba(24,24,28,0.82)'; roundRect(ctx, 0, 0, w, h, 14); ctx.fill();
      ctx.fillStyle = b.color; roundRect(ctx, pad, pad, bar, h - pad * 2, 5); ctx.fill();
    } else if (b.style === 'solid') {
      ctx.fillStyle = b.color; roundRect(ctx, 0, 0, w, h, 14); ctx.fill();
      if (luminance(b.color) > 0.45) { fg = '#1b1b1b'; sub = 'rgba(27,27,27,0.8)'; }
    } else if (b.style === 'light') {
      ctx.fillStyle = 'rgba(255,255,255,0.94)'; roundRect(ctx, 0, 0, w, h, 14); ctx.fill();
      ctx.fillStyle = b.color; roundRect(ctx, pad, pad, bar, h - pad * 2, 5); ctx.fill();
      fg = '#1b1b1b'; sub = '#505050';
    } else {
      ctx.shadowColor = 'rgba(0,0,0,0.85)'; ctx.shadowBlur = 10; ctx.shadowOffsetY = 2;
    }
    if (logo) {
      ctx.save();
      if (b.style !== 'text') { ctx.shadowColor = 'transparent'; }
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(logo.canvas, x0 + lx, pad + ly, lw, lh);
      ctx.restore();
    }
    const tx = x0 + txo, ty = pad + tyo;
    ctx.textBaseline = 'top';
    ctx.font = nameFont; ctx.fillStyle = fg; ctx.fillText(name, tx, ty - 2);
    if (title) { ctx.font = titleFont; ctx.fillStyle = sub; ctx.fillText(title, tx, ty + 64); }
    return { kind: 'banner', canvas: c, w, h, byHeight: true, rev: Math.random() };
  }

  // ---------- banner logo -------------------------------------------------------
  // Decoded once into a canvas and kept in memory per banner; the file itself lives in IndexedDB.
  // The banner is re-drawn only when its settings change, so the logo costs nothing per video frame.
  const LOGO_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp', svg: 'image/svg+xml', gif: 'image/gif' };
  const LOGO_MAX_BYTES = 10e6, LOGO_PX = 256; // rasterized height, about 2x its largest drawn size
  const logos = new Map(); // item id -> { canvas, w, h }
  function logoType(file) {
    const ext = ((file.name || '').split('.').pop() || '').toLowerCase();
    const t = file.type || LOGO_TYPES[ext] || '';
    return Object.values(LOGO_TYPES).includes(t) ? t : '';
  }
  async function decodeLogo(blob) {
    const url = URL.createObjectURL(blob);
    try {
      const img = new Image();
      img.src = url;
      try { await img.decode(); } catch { throw new Error('This logo file could not be read. Try a PNG, JPG, WebP or SVG.'); }
      let w = img.naturalWidth || 300, h = img.naturalHeight || 150;
      const s = LOGO_PX / h; w = Math.max(1, Math.round(Math.min(w * s, LOGO_PX * LOGO_MAX_ASPECT * 2))); h = LOGO_PX;
      const c = document.createElement('canvas');
      c.width = w; c.height = h;
      const ctx = c.getContext('2d');
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(img, 0, 0, w, h);
      return { canvas: c, w, h };
    } finally { URL.revokeObjectURL(url); }
  }
  async function ensureLogo(item) {
    if (!item.banner || !item.banner.logo) return null;
    if (logos.has(item.id)) return logos.get(item.id);
    const blob = await loadFile('logo:' + item.id);
    if (!blob) { notice('The saved logo for "' + item.name + '" is missing. Add it again.'); return null; }
    try { const l = await decodeLogo(blob); logos.set(item.id, l); return l; }
    catch (e) { notice('Could not open the logo: ' + reason(e)); return null; }
  }
  const bannerSource = (item) => renderBanner(item.banner, item.banner.logo ? logos.get(item.id) : null);

  // ---------- library -----------------------------------------------------------
  let loadToken = 0;

  function makeThumb(img, w, h) {
    try {
      const c = document.createElement('canvas');
      c.width = 160; c.height = 90;
      const ctx = c.getContext('2d');
      const s = Math.min(160 / w, 90 / h);
      ctx.drawImage(img, (160 - w * s) / 2, (90 - h * s) / 2, w * s, h * s);
      return c.toDataURL('image/png');
    } catch { return ''; }
  }

  function setSource(src, id = state.activeId) {
    const old = state.source;
    state.source = src;
    state.sourceFor = src ? id : null;
    state.sourceSerial++;
    resetCaches();
    disposeSourceObj(old);
    bump();
  }

  // The name banner chosen to go on top of the active file overlay.
  let companionToken = 0;
  async function refreshCompanion() {
    const token = ++companionToken;
    const item = activeItem();
    const banner = item && item.kind === 'file' ? itemById(item.bannerId) : null;
    if (banner) await ensureLogo(banner);
    if (token !== companionToken) return;
    state.companion = banner ? { id: banner.id, src: bannerSource(banner) } : null;
    resetCaches();
    bump();
  }

  // Where a new file starts. Only frame-shaped files fill the picture; a logo stretched over
  // the whole camera is never what someone wants.
  function startingPlacement(w, h, type) {
    const ar = w / h;
    if (ar >= 1.6 && ar <= 1.95) return { fit: 'fill' };
    if (type.startsWith('video/') || (w >= 1000 && ar >= 1.25 && ar < 1.6)) return { fit: 'contain' };
    // 20% of the width, or less when that would be taller than about a third of the picture.
    return { fit: 'br', size: Math.max(5, Math.round(Math.min(20, 35 * ar * 9 / 16))) };
  }

  async function buildSource(item) {
    if (item.kind === 'banner') { await ensureLogo(item); return bannerSource(item); }
    const blob = await loadFile('blob:' + item.id);
    if (!blob) throw new Error('The saved file for "' + item.name + '" is missing. Add it again.');
    return decodeBlob(blob, item.type);
  }

  // "Latest pick wins": a slower load never replaces a newer choice.
  async function activate(id) {
    const token = ++loadToken;
    state.activeId = id;
    const item = activeItem();
    renderAll();
    if (!item) { setSource(null); refreshCompanion(); renderAll(); return; }
    try {
      const src = await buildSource(item);
      if (token !== loadToken) { disposeSourceObj(src); return; }
      setSource(src, id);
      await refreshCompanion();
      if (!item.thumb) { const d = drawableOf(src); if (d) { item.thumb = makeThumb(d.img, d.w, d.h); saveLibrarySoon(); } }
      log('Using overlay:', item.name, describeSource(src));
    } catch (e) {
      if (token === loadToken) { setSource(null); notice('Could not open "' + item.name + '": ' + reason(e)); }
    }
    saveLibrarySoon();
    renderAll();
  }

  function describeSource(s) {
    if (!s) return '';
    if (s.kind === 'video') return '(video ' + s.w + '×' + s.h + ', ' + Math.round(s.el.duration * 10) / 10 + ' s, looping)';
    if (s.kind === 'anim') return '(animation ' + s.w + '×' + s.h + ', ' + s.frames.length + ' frames)';
    if (s.kind === 'banner') return '(name banner)';
    return '(image ' + s.w + '×' + s.h + ')';
  }

  async function addFiles(fileList) {
    const files = Array.from(fileList || []);
    await libraryLoaded;
    let added = 0;
    for (const file of files) {
      const type = guessType(file.name, file.type);
      log('Loading', file.name, '(' + (type || 'unknown type') + ', ' + Math.round(file.size / 1024) + ' KB)');
      const token = ++loadToken;
      let src;
      try {
        if (!type.startsWith('image/') && !type.startsWith('video/')) throw new Error('Pick a PNG, GIF, JPG, WebP or a video file.');
        src = await decodeBlob(file, type);
      } catch (e) {
        notice('Could not add ' + file.name + '. ' + reason(e));
        // This attempt cancelled any overlay that was still loading, so load that one again.
        if (token === loadToken && state.activeId && state.sourceFor !== state.activeId) await activate(state.activeId);
        continue;
      }
      const settings = { ...DEFAULT_SETTINGS, ...startingPlacement(src.w, src.h, type) };
      const item = { id: newId(), name: baseName(file.name), kind: 'file', type, settings, thumb: '' };
      const d = drawableOf(src);
      if (d) {
        item.thumb = makeThumb(d.img, d.w, d.h);
        const k = detectKey(d.img, d.w, d.h);
        if (k && k.confident) {
          item.settings.chroma = true; item.settings.keyColor = k.hex;
          log('Green screen detected, removing', k.hex, '(' + Math.round(k.frac * 100) + '% of the border)');
        }
      }
      await saveFile('blob:' + item.id, file);
      state.items.push(item);
      added++;
      if (token !== loadToken) { disposeSourceObj(src); saveLibrarySoon(); continue; }
      state.activeId = item.id;
      setSource(src);
      refreshCompanion();
      log('Added overlay:', item.name, describeSource(src));
      await saveLibraryNow();
    }
    renderAll();
    if (added) keepStorage();
    if (added && state.activeId && state.selected !== CUSTOM_ID) selectEffect(CUSTOM_ID);
  }

  // Asks the browser not to clear the saved overlays when the disk gets full.
  function keepStorage() {
    try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {}); } catch { /* optional */ }
  }

  async function addBanner() {
    await libraryLoaded;
    const item = {
      id: newId(), name: 'Name banner', kind: 'banner', type: 'banner',
      settings: { ...BANNER_SETTINGS }, banner: { ...DEFAULT_BANNER }, thumb: '',
    };
    state.items.push(item);
    loadToken++;
    state.activeId = item.id;
    setSource(bannerSource(item));
    refreshCompanion();
    item.thumb = makeThumb(state.source.canvas, state.source.w, state.source.h);
    saveLibraryNow();
    keepStorage();
    renderAll();
    if (state.selected !== CUSTOM_ID) selectEffect(CUSTOM_ID);
    const input = $('banner-name');
    if (input) input.focus();
  }

  // Removing is undoable for a few seconds; the stored file is deleted only after that.
  const UNDO_MS = 8000;
  let removed = null;
  function finishRemoval() {
    if (!removed) return;
    const { item, timer } = removed;
    clearTimeout(timer);
    removed = null;
    deleteFile('blob:' + item.id);
    if (item.kind === 'banner') { deleteFile('logo:' + item.id); logos.delete(item.id); }
  }
  async function removeItem(id) {
    const idx = state.items.findIndex((i) => i.id === id);
    if (idx < 0) return;
    finishRemoval();
    const [item] = state.items.splice(idx, 1);
    const wasActive = state.activeId === id;
    removed = { item, idx, wasActive, timer: setTimeout(finishRemoval, UNDO_MS) };
    notice('Removed "' + item.name + '".', { action: 'Undo', onAction: undoRemove, ms: UNDO_MS - 500 });
    if (wasActive) {
      const next = state.items[Math.min(idx, state.items.length - 1)];
      state.activeId = next ? next.id : null;
    }
    saveLibraryNow();
    if (wasActive) await activate(state.activeId);
    else { await refreshCompanion(); renderAll(); }
  }
  async function undoRemove() {
    if (!removed) return;
    const { item, idx, wasActive, timer } = removed;
    clearTimeout(timer);
    removed = null;
    state.items.splice(Math.min(idx, state.items.length), 0, item);
    log('Restored overlay:', item.name);
    if (wasActive) await activate(item.id);
    else { await refreshCompanion(); renderAll(); }
    saveLibraryNow();
  }

  async function duplicateItem() {
    const item = activeItem();
    if (!item) return;
    const copy = { ...item, id: newId(), name: (item.name + ' copy').slice(0, 60), autoName: undefined, settings: { ...item.settings } };
    if (item.banner) copy.banner = { ...item.banner };
    const prefix = item.kind === 'banner' ? 'logo:' : 'blob:';
    const file = await loadFile(prefix + item.id);
    if (file) await saveFile(prefix + copy.id, file);
    state.items.splice(state.items.indexOf(item) + 1, 0, copy);
    log('Duplicated overlay:', item.name);
    await activate(copy.id);
    saveLibraryNow();
  }

  async function loadLibrary() {
    let items = await dbGet('items');
    let active = await dbGet('active');
    const unsaved = takeUnsaved();
    if (unsaved) { items = unsaved.items; active = unsaved.active; saveLibrarySoon(); }
    if (!Array.isArray(items)) {
      items = [];
      // Migrate the single saved file from version 1.0.
      const old = await dbGet('file');
      const oldSettings = await dbGet('settings');
      if (old && old.blob) {
        const id = newId();
        const type = guessType(old.name || '', old.type || '');
        await dbSet('blob:' + id, old.blob);
        items.push({ id, name: baseName(old.name || 'My overlay'), kind: 'file', type, settings: { ...DEFAULT_SETTINGS, ...(oldSettings || {}) }, thumb: '' });
        active = id;
        log('Moved your saved overlay into the new library.');
      }
      state.items = items; state.activeId = active || null;
      await saveLibraryNow();
      if (old) { dbDel('file'); dbDel('settings'); }
    } else {
      state.items = items.map((i) => ({ ...i, settings: { ...(i.kind === 'banner' ? BANNER_SETTINGS : DEFAULT_SETTINGS), ...i.settings } }));
      state.activeId = items.some((i) => i.id === active) ? active : (items[0] ? items[0].id : null);
    }
  }

  // ---------- drawables ---------------------------------------------------------
  function drawableOf(s) {
    if (!s) return null;
    if (s.kind === 'image') return { img: s.bitmap, w: s.w, h: s.h, key: 'i' };
    if (s.kind === 'banner') return { img: s.canvas, w: s.w, h: s.h, key: 'b' + s.rev, byHeight: true };
    if (s.kind === 'anim') {
      const t = performance.now() % s.total;
      let i = 0;
      while (i < s.ends.length - 1 && s.ends[i] <= t) i++;
      const f = s.frames[i];
      return { img: f, w: f.width, h: f.height, key: 'a' + i };
    }
    if (s.kind === 'video') {
      const el = s.el;
      // A video has no picture for a moment each time it loops. Show the last one, or the overlay blinks.
      if (!hasPicture(s)) return s.held ? { img: s.held, w: s.held.width, h: s.held.height, key: 'h' + s.heldT } : null;
      holdVideoFrame(s);
      return { img: el, w: el.videoWidth, h: el.videoHeight, key: 'v' + el.currentTime };
    }
    return null;
  }

  // Just after a loop a video can say it is ready before it has a picture to draw. Making a
  // VideoFrame from it (a reference, not a copy) fails in that case.
  function hasPicture(s) {
    const el = s.el;
    if (el.readyState < 2 || el.seeking || !el.videoWidth) return false;
    if (!s.held || el.currentTime > 0.5) return true;
    try { new VideoFrame(el).close(); return true; } catch { return false; }
  }

  // Keeps a copy of a recent picture. Copying every frame would be wasteful, so it is once a
  // second, and every new frame just before the end so that the loop looks seamless.
  function holdVideoFrame(s) {
    const el = s.el, t = el.currentTime, now = performance.now();
    if (s.held && (t === s.heldT || (now - s.heldAt < 1000 && el.duration - t > 0.25))) return;
    if (!s.held) s.held = new OffscreenCanvas(el.videoWidth, el.videoHeight);
    const ctx = s.held.getContext('2d');
    ctx.clearRect(0, 0, s.held.width, s.held.height);
    ctx.drawImage(el, 0, 0, s.held.width, s.held.height);
    s.heldT = t; s.heldAt = now;
  }

  // Keeps the hidden overlay video moving even if the browser pauses or throttles it.
  function videoWatchdog(s) {
    const el = s.el, now = performance.now();
    if (el.paused) { el.play().catch(() => {}); }
    if (el.currentTime !== s.lastT) { s.lastT = el.currentTime; s.lastMove = now; return; }
    if (now - s.lastMove > 1500) {
      s.lastMove = now; s.stalls++;
      if (s.stalls <= 3) log('Overlay video stalled, restarting playback');
      if (s.stalls % 2 === 0) { try { el.currentTime = (el.currentTime + 0.05) % (el.duration || 1); } catch { /* ignore */ } }
      el.play().catch(() => {});
    }
  }

  function getDrawable() {
    const s = state.source;
    if (s && s.kind === 'video') videoWatchdog(s);
    return drawableOf(s);
  }

  // ---------- layout --------------------------------------------------------------
  const isMovable = (st) => st.fit !== 'fill' && st.fit !== 'cover';
  function placeRect(d, W, H, st) {
    if (st.fit === 'fill') return { x: 0, y: 0, w: W, h: H };
    if (st.fit === 'contain' || st.fit === 'cover') {
      const scale = st.fit === 'contain' ? Math.min(W / d.w, H / d.h) : Math.max(W / d.w, H / d.h);
      const w = d.w * scale, h = d.h * scale;
      return { x: (W - w) / 2, y: (H - h) / 2, w, h };
    }
    let w, h;
    if (d.byHeight) { const sc = (H / 1080) * (st.size / 45); w = d.w * sc; h = d.h * sc; }
    else { w = W * st.size / 100; h = w * d.h / d.w; }
    if (st.fit === 'free') return { x: (W - w) * st.x / 100, y: (H - h) * st.y / 100, w, h };
    const m = W * st.margin / 100;
    const col = st.fit[1], row = st.fit[0];
    const x = col === 'l' ? m : col === 'r' ? W - w - m : (W - w) / 2;
    const y = row === 't' ? m : H - h - m;
    return { x, y, w, h };
  }

  function hexToRgb(hex) {
    const n = parseInt(String(hex).replace('#', ''), 16) || 0;
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  const toHex = (r, g, b) => '#' + [r, g, b].map((v) => Math.round(v).toString(16).padStart(2, '0')).join('');

  function keyParams(st) {
    const [kr, kg, kb] = hexToRgb(st.keyColor);
    const greenKey = kg >= kr && kg >= kb;
    const blueKey = !greenKey && kb >= kr;
    return {
      cb: -0.168736 * kr - 0.331264 * kg + 0.5 * kb,
      cr: 0.5 * kr - 0.418688 * kg - 0.081312 * kb,
      sim: st.similarity / 100,
      smooth: Math.max(st.smoothness / 100, 0.001),
      spill: greenKey ? 1 : blueKey ? 2 : 0,
    };
  }

  // ---------- test frame ------------------------------------------------------------
  const testLayer = { canvas: null, ctx: null, sec: -1 };
  function testDrawable(W, H) {
    if (!testLayer.canvas || testLayer.canvas.width !== W || testLayer.canvas.height !== H) {
      testLayer.canvas = new OffscreenCanvas(W, H);
      testLayer.ctx = testLayer.canvas.getContext('2d');
      testLayer.sec = -1;
    }
    const sec = Math.floor(Date.now() / 1000);
    if (sec !== testLayer.sec) {
      testLayer.sec = sec;
      const ctx = testLayer.ctx;
      ctx.clearRect(0, 0, W, H);
      const b = Math.max(4, Math.round(H * 0.025));
      const g = ctx.createLinearGradient(0, 0, W, H);
      g.addColorStop(0, '#7b61ff'); g.addColorStop(0.5, '#00c2ff'); g.addColorStop(1, '#ff4fa3');
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, W, b); ctx.fillRect(0, H - b, W, b);
      ctx.fillRect(0, 0, b, H); ctx.fillRect(W - b, 0, b, H);
      const fs = Math.round(H * 0.055);
      ctx.font = '600 ' + fs + 'px "Segoe UI", system-ui, sans-serif';
      const label = 'Overlay test ✓  ' + new Date().toLocaleTimeString();
      const tw = ctx.measureText(label).width;
      const pad = fs * 0.5, bx = b * 2, by = H - b * 2 - fs - pad * 2;
      ctx.fillStyle = 'rgba(0,0,0,0.55)';
      ctx.fillRect(bx, by, tw + pad * 2, fs + pad * 2);
      ctx.fillStyle = '#fff';
      ctx.textBaseline = 'top';
      ctx.fillText(label, bx + pad, by + pad);
    }
    return { img: testLayer.canvas, w: W, h: H, key: 't' + sec };
  }

  // What to draw over the camera this frame, bottom to top, or null for a pass-through.
  // Each layer has a slot so its texture and pixel caches survive changes in the other layer.
  function currentLayers(W, H) {
    if (state.selected === TEST_ID) {
      const d = testDrawable(W, H);
      return [{ slot: 0, d, rect: { x: 0, y: 0, w: W, h: H }, key: null, opacity: 1, contentKey: 'test:' + d.key, layerKey: 'test:' + d.key + '|' + W + 'x' + H }];
    }
    return state.selected === CUSTOM_ID ? overlayLayers(W, H) : null;
  }
  function overlayLayers(W, H) {
    const layers = [];
    const add = (slot, item, d, contentKey) => {
      if (!item || !d || item.settings.opacity <= 0) return;
      const st = item.settings;
      layers.push({
        slot, item, d,
        rect: placeRect(d, W, H, st),
        key: st.chroma && item.kind !== 'banner' ? keyParams(st) : null,
        opacity: st.opacity / 100,
        contentKey,
        layerKey: contentKey + '|' + state.version + '|' + W + 'x' + H,
      });
    };
    const d = getDrawable();
    // sourceFor, not activeId: while a new overlay loads, the old one keeps its own settings.
    if (d) add(0, itemById(state.sourceFor), d, state.sourceSerial + ':' + d.key);
    if (state.companion && state.companion.id !== state.sourceFor) {
      const cd = drawableOf(state.companion.src);
      add(1, itemById(state.companion.id), cd, cd.key);
    }
    return layers.length ? layers : null;
  }

  // ---------- WebGL2 compositor -----------------------------------------------------
  const VS = `#version 300 es
in vec2 aPos;
uniform vec4 uRect;
uniform vec2 uRes;
out vec2 vUv;
void main() {
  vec2 p = uRect.xy + aPos * uRect.zw;
  vec2 c = p / uRes * 2.0 - 1.0;
  gl_Position = vec4(c.x, -c.y, 0.0, 1.0);
  vUv = aPos;
}`;
  const FS_CAM = `#version 300 es
precision mediump float;
in vec2 vUv;
uniform sampler2D uTex;
out vec4 o;
void main() { o = vec4(texture(uTex, vUv).rgb, 1.0); }`;
  const FS_OV = `#version 300 es
precision highp float;
in vec2 vUv;
uniform sampler2D uTex;
uniform float uOpacity;
uniform int uKey;
uniform vec2 uKeyCbCr;
uniform float uSim;
uniform float uSmooth;
uniform int uSpill;
out vec4 o;
void main() {
  // The texture is premultiplied so that soft edges blend without a dark fringe.
  vec4 c = texture(uTex, vUv);
  float a = c.a;
  if (a > 0.0) c.rgb = min(c.rgb / a, 1.0);
  if (uKey == 1 && a > 0.0) {
    vec3 p = c.rgb * 255.0;
    float cb = -0.168736 * p.r - 0.331264 * p.g + 0.5 * p.b;
    float cr = 0.5 * p.r - 0.418688 * p.g - 0.081312 * p.b;
    float k = clamp((distance(vec2(cb, cr), uKeyCbCr) / 180.0 - uSim) / uSmooth, 0.0, 1.0);
    if (k < 1.0) {
      if (uSpill == 1) c.g = min(c.g, max(c.r, c.b));
      else if (uSpill == 2) c.b = min(c.b, max(c.r, c.g));
    }
    a *= k;
  }
  o = vec4(c.rgb, a * uOpacity);
}`;

  const R = { mode: 'webgl', gl: null, canvas: null, cam: null, ov: null, camTex: null, ovTex: [], ovKey: ['', ''], vao: null, info: '—', losses: 0, errors: 0 };

  function compile(gl, vs, fs) {
    const prog = gl.createProgram();
    for (const [type, src] of [[gl.VERTEX_SHADER, vs], [gl.FRAGMENT_SHADER, fs]]) {
      const sh = gl.createShader(type);
      gl.shaderSource(sh, src); gl.compileShader(sh);
      if (!gl.getShaderParameter(sh, gl.COMPILE_STATUS)) throw new Error('Shader: ' + gl.getShaderInfoLog(sh));
      gl.attachShader(prog, sh);
    }
    gl.bindAttribLocation(prog, 0, 'aPos');
    gl.linkProgram(prog);
    if (!gl.getProgramParameter(prog, gl.LINK_STATUS)) throw new Error('Link: ' + gl.getProgramInfoLog(prog));
    const u = {};
    const n = gl.getProgramParameter(prog, gl.ACTIVE_UNIFORMS);
    for (let i = 0; i < n; i++) { const name = gl.getActiveUniform(prog, i).name; u[name] = gl.getUniformLocation(prog, name); }
    return { prog, u };
  }

  function makeTex(gl, mip) {
    const t = gl.createTexture();
    gl.bindTexture(gl.TEXTURE_2D, t);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, mip ? gl.LINEAR_MIPMAP_LINEAR : gl.LINEAR);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
    return t;
  }

  function glReady(W, H) {
    if (R.mode !== 'webgl') return false;
    if (!R.gl) {
      try {
        const canvas = new OffscreenCanvas(W, H);
        const gl = canvas.getContext('webgl2', { alpha: true, premultipliedAlpha: false, antialias: false, depth: false, stencil: false, preserveDrawingBuffer: false });
        if (!gl) throw new Error('WebGL2 is not available');
        canvas.addEventListener('webglcontextlost', (e) => {
          e.preventDefault();
          R.gl = null; R.ovKey = ['', '']; R.losses++;
          log('Graphics context lost' + (R.losses >= 3 ? ', switching to the 2D renderer' : ', rebuilding'));
          if (R.losses >= 3) R.mode = '2d';
        });
        R.cam = compile(gl, VS, FS_CAM);
        R.ov = compile(gl, VS, FS_OV);
        R.vao = gl.createVertexArray();
        gl.bindVertexArray(R.vao);
        const buf = gl.createBuffer();
        gl.bindBuffer(gl.ARRAY_BUFFER, buf);
        gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([0, 0, 1, 0, 0, 1, 1, 1]), gl.STATIC_DRAW);
        gl.enableVertexAttribArray(0);
        gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0);
        R.camTex = makeTex(gl, false);
        R.ovTex = [makeTex(gl, true), makeTex(gl, true)];
        gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, false);
        gl.pixelStorei(gl.UNPACK_PREMULTIPLY_ALPHA_WEBGL, false);
        const dbg = gl.getExtension('WEBGL_debug_renderer_info');
        const name = dbg ? String(gl.getParameter(dbg.UNMASKED_RENDERER_WEBGL)) : '';
        R.info = 'WebGL2' + (name ? ' (' + name + ')' : '');
        // Software WebGL (no GPU, e.g. some virtual desktops) is slower than the 2D canvas.
        if (/swiftshader|llvmpipe|software|basic render/i.test(name) && !R.allowSoftware) {
          throw new Error('only software WebGL is available (' + name + ')');
        }
        R.canvas = canvas; R.gl = gl; R.ovKey = ['', ''];
        log('Renderer:', R.info);
      } catch (e) {
        R.mode = '2d'; R.gl = null;
        log('WebGL unavailable, using the 2D renderer:', e);
        return false;
      }
    }
    if (R.canvas.width !== W || R.canvas.height !== H) { R.canvas.width = W; R.canvas.height = H; }
    return true;
  }

  function glFailed(e) {
    R.errors++;
    logOnce(e);
    if (R.errors >= 5) { R.mode = '2d'; R.gl = null; log('Too many WebGL errors, switching to the 2D renderer'); }
  }

  function glDrawOverlay(gl, layer, W, H) {
    const tex = R.ovTex[layer.slot];
    if (R.ovKey[layer.slot] !== layer.contentKey) {
      gl.bindTexture(gl.TEXTURE_2D, tex);
      // Ignored for ImageBitmaps, which are created premultiplied (see PREMULTIPLY).
      gl.pixelStorei(gl.UNPACK_PREMULTIPLY_ALPHA_WEBGL, true);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, layer.d.img);
      gl.pixelStorei(gl.UNPACK_PREMULTIPLY_ALPHA_WEBGL, false);
      gl.generateMipmap(gl.TEXTURE_2D);
      R.ovKey[layer.slot] = layer.contentKey;
    }
    const p = R.ov;
    gl.useProgram(p.prog);
    gl.activeTexture(gl.TEXTURE0);
    gl.bindTexture(gl.TEXTURE_2D, tex);
    gl.uniform1i(p.u.uTex, 0);
    gl.uniform2f(p.u.uRes, W, H);
    const r = layer.rect;
    gl.uniform4f(p.u.uRect, r.x, r.y, r.w, r.h);
    gl.uniform1f(p.u.uOpacity, layer.opacity);
    const k = layer.key;
    gl.uniform1i(p.u.uKey, k ? 1 : 0);
    if (k) {
      gl.uniform2f(p.u.uKeyCbCr, k.cb, k.cr);
      gl.uniform1f(p.u.uSim, k.sim);
      gl.uniform1f(p.u.uSmooth, k.smooth);
      gl.uniform1i(p.u.uSpill, k.spill);
    }
    gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
  }

  function glComposite(frame, layers, W, H) {
    const gl = R.gl;
    gl.viewport(0, 0, W, H);
    gl.bindVertexArray(R.vao);
    gl.disable(gl.BLEND);
    gl.activeTexture(gl.TEXTURE0);
    gl.bindTexture(gl.TEXTURE_2D, R.camTex);
    gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, frame);
    gl.useProgram(R.cam.prog);
    gl.uniform1i(R.cam.u.uTex, 0);
    gl.uniform2f(R.cam.u.uRes, W, H);
    gl.uniform4f(R.cam.u.uRect, 0, 0, W, H);
    gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
    gl.enable(gl.BLEND);
    gl.blendFuncSeparate(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA, gl.ONE, gl.ONE_MINUS_SRC_ALPHA);
    for (const layer of layers) glDrawOverlay(gl, layer, W, H);
    const bitmap = R.canvas.transferToImageBitmap();
    const out = new VideoFrame(bitmap, { timestamp: frame.timestamp });
    bitmap.close();
    return out;
  }

  // The keyed overlay alone, as RGBA rows (top-down) inside box b.
  function glLayerPixels(layer, W, H, b) {
    const gl = R.gl;
    gl.viewport(0, 0, W, H);
    gl.bindVertexArray(R.vao);
    gl.disable(gl.BLEND);
    gl.clearColor(0, 0, 0, 0);
    gl.clear(gl.COLOR_BUFFER_BIT);
    glDrawOverlay(gl, layer, W, H);
    const raw = new Uint8Array(b.w * b.h * 4);
    gl.readPixels(b.x, H - b.y - b.h, b.w, b.h, gl.RGBA, gl.UNSIGNED_BYTE, raw);
    const out = new Uint8ClampedArray(raw.length), row = b.w * 4;
    for (let r = 0; r < b.h; r++) out.set(raw.subarray((b.h - 1 - r) * row, (b.h - r) * row), r * row);
    return out;
  }

  // ---------- 2D fallback compositor ----------------------------------------------------
  let keyScale = 1; // lowered when frames are slow
  const keyedCache = { key: '', canvas: null };
  function resetCaches() { keyedCache.key = ''; for (const c of yuvCaches) c.key = ''; }

  function chromaKeyCpu(px, k) {
    for (let i = 0; i < px.length; i += 4) {
      if (px[i + 3] === 0) continue;
      const r = px[i], g = px[i + 1], b = px[i + 2];
      const cb = -0.168736 * r - 0.331264 * g + 0.5 * b;
      const cr = 0.5 * r - 0.418688 * g - 0.081312 * b;
      const dist = Math.sqrt((cb - k.cb) * (cb - k.cb) + (cr - k.cr) * (cr - k.cr)) / 180;
      let a = (dist - k.sim) / k.smooth;
      if (a >= 1) continue;
      if (a < 0) a = 0;
      px[i + 3] = px[i + 3] * a;
      if (k.spill === 1) { const m = Math.max(r, b); if (g > m) px[i + 1] = m; }
      else if (k.spill === 2) { const m = Math.max(r, g); if (b > m) px[i + 2] = m; }
    }
  }

  // Keys the overlay at the size it is drawn (never bigger than the source), not at camera size.
  function keyed2d(layer, cache = keyedCache, scale = keyScale) {
    const d = layer.d;
    const w = Math.max(1, Math.round(Math.min(d.w, Math.abs(layer.rect.w)) * scale));
    const h = Math.max(1, Math.round(Math.min(d.h, Math.abs(layer.rect.h)) * scale));
    const key = layer.contentKey + '|' + state.version + '|' + w + 'x' + h;
    if (cache.key === key) return cache.canvas;
    let c = cache.canvas;
    if (!c || c.width !== w || c.height !== h) { c = new OffscreenCanvas(w, h); cache.canvas = c; }
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.clearRect(0, 0, w, h);
    ctx.drawImage(d.img, 0, 0, w, h);
    const img = ctx.getImageData(0, 0, w, h);
    chromaKeyCpu(img.data, layer.key);
    ctx.putImageData(img, 0, 0);
    cache.key = key;
    return c;
  }

  function draw2dLayer(ctx, layer, cache, scale) {
    const img = layer.key ? keyed2d(layer, cache, scale) : layer.d.img;
    const r = layer.rect;
    ctx.globalAlpha = layer.opacity;
    ctx.drawImage(img, r.x, r.y, r.w, r.h);
    ctx.globalAlpha = 1;
  }

  const c2d = { canvas: null, ctx: null, layerCanvas: null, layerCtx: null };
  function composite2d(frame, layers, W, H) {
    if (!c2d.canvas || c2d.canvas.width !== W || c2d.canvas.height !== H) {
      c2d.canvas = new OffscreenCanvas(W, H);
      c2d.ctx = c2d.canvas.getContext('2d');
    }
    c2d.ctx.drawImage(frame, 0, 0, W, H);
    for (const layer of layers) draw2dLayer(c2d.ctx, layer);
    return new VideoFrame(c2d.canvas, { timestamp: frame.timestamp });
  }

  function layerPixels2d(layer, W, H, b) {
    if (!c2d.layerCanvas || c2d.layerCanvas.width !== W || c2d.layerCanvas.height !== H) {
      c2d.layerCanvas = new OffscreenCanvas(W, H);
      c2d.layerCtx = c2d.layerCanvas.getContext('2d', { willReadFrequently: true });
    }
    const ctx = c2d.layerCtx;
    ctx.clearRect(0, 0, W, H);
    draw2dLayer(ctx, layer);
    return ctx.getImageData(b.x, b.y, b.w, b.h).data;
  }

  // ---------- NV12 path ---------------------------------------------------------------
  // The overlay's box, clamped to the frame and aligned to the 2×2 chroma grid.
  function evenBox(rect, W, H) {
    const x0 = Math.max(0, Math.floor(rect.x)) & ~1;
    const y0 = Math.max(0, Math.floor(rect.y)) & ~1;
    const x1 = Math.min(W & ~1, (Math.ceil(rect.x + rect.w) + 1) & ~1);
    const y1 = Math.min(H & ~1, (Math.ceil(rect.y + rect.h) + 1) & ~1);
    if (x1 <= x0 || y1 <= y0) return null;
    return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
  }

  // RGBA -> per-pixel Y + alpha, and per-2×2-block U, V + alpha (BT.601 limited range).
  function buildYuva(px, W, H) {
    const y = new Uint8Array(W * H), a = new Uint8Array(W * H);
    const cw = W >> 1, ch = H >> 1;
    const u = new Uint8Array(cw * ch), v = new Uint8Array(cw * ch), ca = new Uint8Array(cw * ch);
    let any = false;
    for (let i = 0, p = 0; i < W * H; i++, p += 4) {
      const al = px[p + 3];
      a[i] = al;
      if (al) { any = true; y[i] = ((66 * px[p] + 129 * px[p + 1] + 25 * px[p + 2] + 128) >> 8) + 16; }
    }
    if (!any) return null;
    for (let cy = 0; cy < ch; cy++) {
      for (let cx = 0; cx < cw; cx++) {
        let sa = 0, sr = 0, sg = 0, sb = 0;
        for (let dy = 0; dy < 2; dy++) {
          for (let dx = 0; dx < 2; dx++) {
            const p = (((cy * 2 + dy) * W) + cx * 2 + dx) * 4;
            const al = px[p + 3];
            sa += al; sr += px[p] * al; sg += px[p + 1] * al; sb += px[p + 2] * al;
          }
        }
        const k = cy * cw + cx;
        ca[k] = sa >> 2;
        if (sa) {
          const r = sr / sa, g = sg / sa, b = sb / sa;
          u[k] = ((-38 * r - 74 * g + 112 * b + 128) >> 8) + 128;
          v[k] = ((112 * r - 94 * g - 18 * b + 128) >> 8) + 128;
        }
      }
    }
    return { y, a, u, v, ca };
  }

  function blendNV12(buf, frameH, lumaStride, chromaStride, b, o) {
    for (let row = 0; row < b.h; row++) {
      const base = (b.y + row) * lumaStride + b.x, ob = row * b.w;
      for (let x = 0; x < b.w; x++) {
        const al = o.a[ob + x];
        if (al === 0) continue;
        const i = base + x;
        buf[i] = al === 255 ? o.y[ob + x] : buf[i] + ((o.y[ob + x] - buf[i]) * al) / 255;
      }
    }
    const uvBase = lumaStride * frameH, cw = b.w >> 1, ch = b.h >> 1;
    for (let cy = 0; cy < ch; cy++) {
      const rowBase = uvBase + ((b.y >> 1) + cy) * chromaStride + b.x, ob = cy * cw;
      for (let cx = 0; cx < cw; cx++) {
        const al = o.ca[ob + cx];
        if (al === 0) continue;
        const i = rowBase + cx * 2;
        if (al === 255) { buf[i] = o.u[ob + cx]; buf[i + 1] = o.v[ob + cx]; }
        else {
          buf[i] = buf[i] + ((o.u[ob + cx] - buf[i]) * al) / 255;
          buf[i + 1] = buf[i + 1] + ((o.v[ob + cx] - buf[i + 1]) * al) / 255;
        }
      }
    }
  }

  const yuvCaches = [0, 1].map(() => ({ key: '', box: null, yuva: null }));
  function layerYuva(layer, W, H) {
    const yuvCache = yuvCaches[layer.slot];
    if (yuvCache.key === layer.layerKey) return yuvCache;
    const b = evenBox(layer.rect, W, H);
    let yuva = null;
    if (b) {
      let px = null;
      if (glReady(W, H)) { try { px = glLayerPixels(layer, W, H, b); } catch (e) { glFailed(e); } }
      if (!px) px = layerPixels2d(layer, W, H, b);
      yuva = buildYuva(px, b.w, b.h);
    }
    yuvCache.key = layer.layerKey; yuvCache.box = b; yuvCache.yuva = yuva;
    return yuvCache;
  }

  // ---------- frame handlers ----------------------------------------------------
  let perSecond = 0, msSum = 0, slowSecs = 0;
  function noteFrame(path, W, H) {
    const f = state.frame;
    if (!f.first) { f.first = new Date(); log('First frame from Teams:', path, W + '×' + H); }
    f.path = path; f.w = W; f.h = H;
  }
  function stat(t0) { perSecond++; msSum += performance.now() - t0; }

  async function onVideoFrame(data) {
    const frame = data.videoFrame;
    const t0 = performance.now();
    try {
      const W = frame.displayWidth, H = frame.displayHeight;
      noteFrame('VideoFrame', W, H);
      const layers = isActive() ? currentLayers(W, H) : null;
      if (!layers) { stat(t0); return frame; }
      let out = null;
      if (glReady(W, H)) { try { out = glComposite(frame, layers, W, H); } catch (e) { glFailed(e); } }
      if (!out) out = composite2d(frame, layers, W, H);
      frame.close();
      stat(t0);
      return out;
    } catch (e) {
      state.frame.errors++;
      logOnce(e);
      return frame; // pass the camera through untouched rather than freezing
    }
  }

  function onVideoBuffer(buf, notifyProcessed /* , notifyError */) {
    const t0 = performance.now();
    try {
      const W = buf.width, H = buf.height;
      noteFrame('NV12 buffer', W, H);
      const layers = isActive() ? currentLayers(W, H) : null;
      for (const layer of layers || []) {
        const c = layerYuva(layer, W, H);
        if (c.yuva) blendNV12(buf.videoFrameBuffer, H, buf.lumaStride || W, buf.chromaStride || W, c.box, c.yuva);
      }
      stat(t0);
    } catch (e) {
      state.frame.errors++;
      logOnce(e);
    }
    notifyProcessed();
  }

  setInterval(() => {
    state.fps = perSecond;
    state.ms = perSecond ? msSum / perSecond : 0;
    if (isActive() && state.ms > SLOW_MS) slowSecs++; else slowSecs = 0;
    const wasSlow = state.slow;
    state.slow = slowSecs >= 3;
    if (state.slow && !wasSlow) {
      if (R.mode === 'webgl') {
        log('Frames are slow (' + state.ms.toFixed(1) + ' ms each) with WebGL. Trying the 2D renderer.');
        R.mode = '2d'; R.gl = null; resetCaches();
        slowSecs = 0; state.slow = false;
      } else {
        log('Frames are slow (' + state.ms.toFixed(1) + ' ms each). Lowering green-screen quality.');
        if (keyScale > 0.5) { keyScale = 0.5; keyedCache.key = ''; }
      }
    }
    perSecond = 0; msSum = 0;
    renderStatus();
  }, 1000);

  // ---------- key color detection ----------------------------------------------
  // Looks at the outer ring of the overlay and finds the dominant saturated color.
  function detectKey(img, w, h) {
    try {
      const cw = 160, ch = Math.max(8, Math.round(160 * h / w));
      const c = new OffscreenCanvas(cw, ch);
      const ctx = c.getContext('2d', { willReadFrequently: true });
      ctx.drawImage(img, 0, 0, cw, ch);
      const px = ctx.getImageData(0, 0, cw, ch).data;
      const bx = Math.max(2, Math.round(cw * 0.08)), by = Math.max(2, Math.round(ch * 0.08));
      const bins = new Array(18).fill(0), members = Array.from({ length: 18 }, () => []);
      let ring = 0;
      for (let y = 0; y < ch; y++) {
        for (let x = 0; x < cw; x++) {
          if (x >= bx && x < cw - bx && y >= by && y < ch - by) continue;
          ring++;
          const p = (y * cw + x) * 4;
          if (px[p + 3] < 128) continue;
          const r = px[p], g = px[p + 1], b = px[p + 2];
          const mx = Math.max(r, g, b), mn = Math.min(r, g, b);
          if (mx < 40 || (mx - mn) / mx < 0.25) continue;
          let hue;
          if (mx === r) hue = ((g - b) / (mx - mn)) % 6;
          else if (mx === g) hue = (b - r) / (mx - mn) + 2;
          else hue = (r - g) / (mx - mn) + 4;
          hue = (hue * 60 + 360) % 360;
          const bin = Math.floor(hue / 20) % 18;
          bins[bin]++; members[bin].push(r, g, b);
        }
      }
      let best = 0;
      for (let i = 1; i < 18; i++) if (bins[i] > bins[best]) best = i;
      const near = [best, (best + 1) % 18, (best + 17) % 18];
      const rs = [], gs = [], bs = [];
      let count = 0;
      for (const i of near) {
        const m = members[i];
        for (let j = 0; j < m.length; j += 3) { rs.push(m[j]); gs.push(m[j + 1]); bs.push(m[j + 2]); }
        count += bins[i];
      }
      if (!count) return null;
      const med = (a) => { a.sort((p, q) => p - q); return a[a.length >> 1]; };
      const hex = toHex(med(rs), med(gs), med(bs));
      const hue = best * 20 + 10;
      const frac = count / ring;
      const keyish = (hue >= 70 && hue <= 170) || (hue >= 190 && hue <= 260);
      return { hex, frac, hue, confident: keyish && frac >= 0.5 };
    } catch (e) { logOnce(e); return null; }
  }

  // ---------- UI ----------------------------------------------------------------------
  function setVal(el, v) { if (document.activeElement !== el && el.value !== String(v)) el.value = v; }

  function renderEffects() {
    const sel = state.selected, pend = state.pending;
    const map = [['btn-test', TEST_ID], ['btn-custom', CUSTOM_ID], ['btn-off', 'off']];
    for (const [id, eff] of map) {
      const on = eff === 'off' ? (!isActive() && state.inTeams) : sel === eff;
      const b = $(id);
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', String(on));
      b.classList.toggle('pending-pick', pend === eff);
    }
    $('btn-off').disabled = !isActive() && !state.inTeams;
    $('pending').hidden = !state.pending;
  }

  function renderLibrary() {
    const ul = $('library');
    // The list is rebuilt, so put keyboard focus back where it was (or on the overlay in use).
    const held = ul.contains(document.activeElement) ? document.activeElement : null;
    const focus = held && { id: held.closest('.lib-item').dataset.id, cls: held.className };
    ul.textContent = '';
    for (const item of state.items) {
      const li = document.createElement('li');
      li.className = 'lib-item';
      li.dataset.id = item.id;
      const pick = document.createElement('button');
      pick.type = 'button';
      pick.className = 'lib-pick';
      pick.setAttribute('aria-pressed', String(item.id === state.activeId));
      pick.title = item.name;
      const img = document.createElement('img');
      img.className = 'lib-thumb'; img.alt = '';
      if (item.thumb) img.src = item.thumb;
      const label = document.createElement('span');
      label.className = 'lib-label';
      label.textContent = item.name;
      pick.append(img, label);
      pick.addEventListener('click', () => {
        if (item.id !== state.activeId) activate(item.id);
        if (state.selected !== CUSTOM_ID) selectEffect(CUSTOM_ID);
      });
      const rm = document.createElement('button');
      rm.type = 'button';
      rm.className = 'lib-remove';
      rm.textContent = '×';
      rm.setAttribute('aria-label', 'Remove ' + item.name);
      rm.title = 'Remove';
      rm.addEventListener('click', (e) => { e.stopPropagation(); removeItem(item.id); });
      li.append(pick, rm);
      ul.append(li);
    }
    if (focus) {
      const same = Array.from(ul.children).find((li) => li.dataset.id === focus.id);
      const el = same ? same.querySelector('.' + focus.cls) : ul.querySelector('[aria-pressed="true"]') || $('file');
      el.focus({ preventScroll: true });
    }
  }

  function renderEditor() {
    const item = activeItem();
    $('editor').hidden = !item;
    if (!item) return;
    const s = item.settings, banner = item.kind === 'banner';
    setVal($('item-name'), item.name);
    $('banner-opts').hidden = !banner;
    $('chroma-group').hidden = banner;
    if (banner) {
      const b = item.banner;
      setVal($('banner-name'), b.name); setVal($('banner-title'), b.title);
      setVal($('banner-style'), b.style); setVal($('banner-color'), b.color);
      $('logo-name').textContent = b.logo ? b.logo.name : 'None';
      $('logo-remove').hidden = !b.logo;
      $('logo-pos-row').hidden = $('logo-size-row').hidden = !b.logo;
      setVal($('logo-pos'), b.logoPos || 'left');
      const ls = b.logoSize || 100;
      setVal($('logo-size'), ls); $('logo-size-out').textContent = ls + '%';
      $('logo-pick').textContent = b.logo ? 'Change…' : 'Add logo…';
    }
    renderCompanionPicker(item);
    setVal($('fit'), s.fit);
    $('stage').classList.toggle('movable', isMovable(s) || !!state.companion);
    $('stage-hint').textContent = isMovable(s) ? 'Drag it to move it, or use the arrow keys.' : 'This overlay fills the picture. To move it, pick another placement below.';
    const edge = !['fill', 'contain', 'cover'].includes(s.fit);
    $('size-row').hidden = !edge;
    $('margin-row').hidden = !edge || s.fit === 'free';
    $('size').min = banner ? 15 : 5;
    $('size').max = banner ? 120 : 100;
    setVal($('size'), s.size); $('size-out').textContent = s.size + '%';
    setVal($('margin'), s.margin); $('margin-out').textContent = s.margin + '%';
    setVal($('opacity'), s.opacity); $('opacity-out').textContent = s.opacity + '%';
    $('chroma').checked = s.chroma;
    $('chroma-opts').hidden = !s.chroma;
    setVal($('key-color'), s.keyColor);
    setVal($('similarity'), s.similarity); $('similarity-out').textContent = s.similarity + '%';
    setVal($('smoothness'), s.smoothness); $('smoothness-out').textContent = s.smoothness + '%';
  }

  function renderCompanionPicker(item) {
    $('with-banner-row').hidden = item.kind === 'banner';
    const banners = state.items.filter((i) => i.kind === 'banner');
    const sel = $('with-banner');
    const options = [['', banners.length ? 'None' : 'Add a name banner first'], ...banners.map((b) => [b.id, b.name])];
    const sig = JSON.stringify(options);
    if (sel.dataset.sig !== sig) {
      sel.dataset.sig = sig;
      sel.replaceChildren(...options.map(([value, text]) => new Option(text, value)));
    }
    sel.disabled = !banners.length;
    sel.value = banners.some((b) => b.id === item.bannerId) ? item.bannerId : '';
  }

  function renderAll() { renderEffects(); renderLibrary(); renderEditor(); renderStatus(); }

  function setStatusLine(cls, text) {
    const el = $('status-line');
    el.className = 'status-line' + (cls ? ' ' + cls : '');
    if (el.textContent !== text) el.textContent = text;
  }

  let handshakeError = '';
  function renderStatus() {
    if (handshakeError) setStatusLine('err', handshakeError);
    else if (state.inTeams && state.supported === false) setStatusLine('err', 'Teams says video filters are not supported here.');
    else if (isActive() && state.fps) {
      const what = state.selected === TEST_ID ? 'Test frame on' : (activeItem() ? 'Overlay on' : 'No overlay chosen');
      if (state.slow) setStatusLine('warn', what + ', but slow: ' + state.ms.toFixed(0) + ' ms per frame. Try a smaller overlay.');
      else setStatusLine('ok', what + ' · ' + state.fps + ' fps');
    } else if (isActive() && state.inTeams) setStatusLine('', 'Effect applied. Waiting for video from Teams…');
    else if (state.inTeams) setStatusLine('', 'Connected to Teams. No effect applied.');
    else if (previewOn) setStatusLine('', 'Previewing with your webcam.');
    else setStatusLine('', 'Not in Teams. Use Preview below to try overlays with your webcam.');

    const stats = $('stats');
    if (state.fps) {
      stats.textContent = state.fps + ' fps via ' + state.frame.path + ', ' + state.ms.toFixed(1) + ' ms per frame' +
        (state.frame.errors ? ', ' + state.frame.errors + ' errors' : '');
    } else stats.textContent = isActive() ? 'Waiting for frames…' : 'No effect applied';
    renderDiag();
  }

  function diagRows() {
    const mt = window.microsoftTeams;
    const f = state.frame;
    return [
      ['App version', APP_VERSION],
      ['Teams SDK', (mt && mt.version) || 'not loaded'],
      ['Host', hostInfo || (state.inTeams ? 'Teams' : 'browser')],
      ['Filters supported', state.supported === null ? '—' : state.supported ? 'yes' : 'no'],
      ['Handshake', state.handshake],
      ['Frame path', f.path],
      ['Camera', f.w ? f.w + '×' + f.h : '—'],
      ['Renderer', R.mode === 'webgl' ? (R.gl ? R.info : 'WebGL2 (not started)') : '2D canvas' + (keyScale < 1 ? ', reduced quality' : '')],
      ['Speed', state.fps ? state.fps + ' fps, ' + state.ms.toFixed(1) + ' ms/frame' : '—'],
      ['First frame', f.first ? f.first.toLocaleTimeString() : '—'],
      ['Effect', state.selected === TEST_ID ? 'Test frame' : state.selected === CUSTOM_ID ? 'My overlay' : 'off'],
      ['Name banner on top', state.companion ? 'yes' : 'no'],
      ['Overlay', (activeItem() ? activeItem().name + ' ' : '') + describeSource(state.source) || '—'],
      ['Errors', String(f.errors)],
    ];
  }
  let lastDiag = '';
  function renderDiag() {
    if (!$('details').open) return;
    const rows = diagRows();
    const sig = JSON.stringify(rows);
    if (sig === lastDiag) return;
    lastDiag = sig;
    const dl = $('diag');
    dl.textContent = '';
    for (const [k, v] of rows) {
      const dt = document.createElement('dt'); dt.textContent = k;
      const dd = document.createElement('dd'); dd.textContent = v;
      dl.append(dt, dd);
    }
  }

  async function copyDiagnostics() {
    const text = diagRows().map(([k, v]) => k + ': ' + v).join('\n') + '\n\nLog:\n' + logLines.join('\n');
    let ok = false;
    try { await navigator.clipboard.writeText(text); ok = true; } catch { /* clipboard may be blocked in Teams */ }
    if (!ok) {
      const ta = document.createElement('textarea');
      ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.append(ta); ta.select();
      try { ok = document.execCommand('copy'); } catch { /* ignore */ }
      ta.remove();
    }
    $('copy-diag').textContent = ok ? 'Copied' : 'Copy failed: select the log text instead';
    setTimeout(() => { $('copy-diag').textContent = 'Copy diagnostics'; }, 2500);
  }

  // Shows the overlay without keying so you can click the screen color.
  function renderSourceView() {
    const item = activeItem();
    const cv = $('source-view');
    if (!item || item.kind === 'banner' || !item.settings.chroma || $('editor').hidden) return;
    const d = drawableOf(state.source);
    const ctx = cv.getContext('2d', { willReadFrequently: true });
    ctx.clearRect(0, 0, cv.width, cv.height);
    if (!d) return;
    const s = Math.min(cv.width / d.w, cv.height / d.h);
    try { ctx.drawImage(d.img, (cv.width - d.w * s) / 2, (cv.height - d.h * s) / 2, d.w * s, d.h * s); } catch { /* frame not ready */ }
  }
  setInterval(renderSourceView, 300);

  // ---------- layout preview ------------------------------------------------------------
  // Shows where the overlay sits, on a stand-in person rather than your camera, and lets you
  // drag it. It is the picture other people get, so it is not mirrored.
  const stageCache = { key: '', canvas: null };
  let stageSig = '', stageBackdrop = null;
  function drawBackdrop(W, H) {
    const c = new OffscreenCanvas(W, H), ctx = c.getContext('2d');
    const g = ctx.createLinearGradient(0, 0, 0, H);
    g.addColorStop(0, '#5c6474'); g.addColorStop(1, '#3a404c');
    ctx.fillStyle = g; ctx.fillRect(0, 0, W, H);
    ctx.fillStyle = '#8b93a5';
    ctx.beginPath(); ctx.ellipse(W / 2, H * 0.4, H * 0.15, H * 0.19, 0, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.ellipse(W / 2, H * 1.04, H * 0.42, H * 0.38, 0, 0, Math.PI * 2); ctx.fill();
    return c;
  }
  function renderStage() {
    if (document.hidden || $('editor').hidden) return;
    const cv = $('stage'), W = cv.width, H = cv.height;
    const layers = overlayLayers(W, H) || [];
    const sig = layers.map((l) => l.layerKey).join('~') + '#' + state.version + (drag && drag.snapX ? 'x' : '') + (drag && drag.snapY ? 'y' : '');
    if (sig === stageSig) return;
    stageSig = sig;
    const ctx = cv.getContext('2d');
    ctx.drawImage(stageBackdrop || (stageBackdrop = drawBackdrop(W, H)), 0, 0);
    try { for (const l of layers) draw2dLayer(ctx, l, stageCache, 0.5); } catch { stageSig = ''; /* frame not ready */ }
    ctx.fillStyle = '#ffd400';
    if (drag && drag.snapX) ctx.fillRect(W / 2 - 1, 0, 2, H);
    if (drag && drag.snapY) ctx.fillRect(0, H / 2 - 1, W, 2);
  }
  setInterval(renderStage, 200);

  let drag = null;
  const layerAt = (x, y) => (overlayLayers($('stage').width, $('stage').height) || []).reverse()
    .find((l) => isMovable(l.item.settings) && x >= l.rect.x && x <= l.rect.x + l.rect.w && y >= l.rect.y && y <= l.rect.y + l.rect.h);
  function stagePoint(ev) {
    const cv = $('stage'), r = cv.getBoundingClientRect();
    return [(ev.clientX - r.left) * cv.width / r.width, (ev.clientY - r.top) * cv.height / r.height];
  }
  // Puts a layer's top left corner at x, y (stage pixels), kept inside the picture.
  function moveLayer(layer, x, y) {
    const { width: W, height: H } = $('stage');
    const { rect, d, item } = layer, s = item.settings;
    if (s.fit === 'contain') {
      const size = d.byHeight ? (rect.h / d.h) * (1080 / H) * 45 : rect.w / W * 100;
      s.size = Math.round(Math.min(size, d.byHeight ? 120 : 100));
    }
    const share = (v, room) => Math.abs(room) < 1 ? 50 : Math.min(100, Math.max(0, v / room * 100));
    s.fit = 'free';
    s.x = share(x, W - rect.w); s.y = share(y, H - rect.h);
    settingsUpdated();
    renderStage();
  }
  function wireStage() {
    const cv = $('stage');
    cv.addEventListener('pointerdown', (ev) => {
      const [px, py] = stagePoint(ev), layer = layerAt(px, py);
      if (!layer || ev.button) return;
      drag = { layer, dx: px - layer.rect.x, dy: py - layer.rect.y, px, py, moved: false, snapX: false, snapY: false };
      cv.setPointerCapture(ev.pointerId);
      cv.classList.add('dragging');
    });
    cv.addEventListener('pointermove', (ev) => {
      const [px, py] = stagePoint(ev);
      if (!drag) { cv.style.cursor = layerAt(px, py) ? 'grab' : ''; return; }
      if (!drag.moved && Math.hypot(px - drag.px, py - drag.py) < 4) return; // a click, not a drag
      drag.moved = true;
      const { rect } = drag.layer, W = cv.width, H = cv.height;
      let x = px - drag.dx, y = py - drag.dy;
      const cx = (W - rect.w) / 2, cy = (H - rect.h) / 2;
      drag.snapX = Math.abs(x - cx) < W * 0.015; drag.snapY = Math.abs(y - cy) < W * 0.015;
      if (drag.snapX) x = cx;
      if (drag.snapY) y = cy;
      moveLayer(drag.layer, x, y);
    });
    const end = () => { drag = null; cv.classList.remove('dragging'); renderStage(); };
    cv.addEventListener('pointerup', end);
    cv.addEventListener('pointercancel', end);
    cv.addEventListener('keydown', (ev) => {
      const dir = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[ev.key];
      const layer = dir && (overlayLayers(cv.width, cv.height) || []).find((l) => l.slot === 0);
      if (!layer || !isMovable(layer.item.settings)) return;
      ev.preventDefault();
      const step = cv.width * (ev.shiftKey ? 0.05 : 0.01);
      moveLayer(layer, layer.rect.x + dir[0] * step, layer.rect.y + dir[1] * step);
    });
  }

  function pickKeyAt(ev) {
    const item = activeItem();
    if (!item) return;
    const cv = $('source-view');
    const r = cv.getBoundingClientRect();
    const x = Math.floor((ev.clientX - r.left) * cv.width / r.width), y = Math.floor((ev.clientY - r.top) * cv.height / r.height);
    const ctx = cv.getContext('2d', { willReadFrequently: true });
    const x0 = Math.max(0, x - 1), y0 = Math.max(0, y - 1);
    const px = ctx.getImageData(x0, y0, 3, 3).data;
    let n = 0, sr = 0, sg = 0, sb = 0;
    for (let i = 0; i < px.length; i += 4) { if (px[i + 3] < 128) continue; n++; sr += px[i]; sg += px[i + 1]; sb += px[i + 2]; }
    if (!n) return;
    item.settings.keyColor = toHex(sr / n, sg / n, sb / n);
    item.settings.chroma = true;
    log('Key color picked:', item.settings.keyColor);
    settingsUpdated();
  }

  function autoKey() {
    const item = activeItem();
    const d = drawableOf(state.source);
    if (!item || !d) return;
    const k = detectKey(d.img, d.w, d.h);
    if (!k) { notice('No clear background color found at the edges. Click the color in the picture instead.'); return; }
    item.settings.keyColor = k.hex; item.settings.chroma = true;
    log('Auto key color:', k.hex, '(' + Math.round(k.frac * 100) + '% of the border)');
    settingsUpdated();
  }

  function settingsUpdated() {
    bump(); resetCaches();
    renderEditor();
    saveLibrarySoon();
  }

  function selectEffect(id) {
    if (state.inTeams) {
      // Teams calls our registerForVideoEffect callback: straight away before a meeting,
      // or when you press Apply during one.
      try {
        window.microsoftTeams.videoEffects.notifySelectedVideoEffectChanged(
          window.microsoftTeams.videoEffects.EffectChangeType.EffectChanged, id);
        state.pending = id;
      } catch (e) { notice('Teams did not accept the effect change: ' + reason(e)); }
    } else {
      state.selected = id; bump();
    }
    renderAll();
  }

  function turnOff() {
    if (state.inTeams) {
      try {
        window.microsoftTeams.videoEffects.notifySelectedVideoEffectChanged(
          window.microsoftTeams.videoEffects.EffectChangeType.EffectDisabled, undefined);
        state.pending = 'off';
      } catch (e) { notice('Teams did not accept turning the effect off: ' + reason(e)); }
    } else {
      state.selected = undefined; bump();
    }
    renderAll();
  }

  function settingChanged() {
    const item = activeItem();
    if (!item) return;
    const s = item.settings;
    s.fit = $('fit').value;
    s.size = +$('size').value;
    s.margin = +$('margin').value;
    s.opacity = +$('opacity').value;
    s.chroma = $('chroma').checked;
    s.keyColor = $('key-color').value;
    s.similarity = +$('similarity').value;
    s.smoothness = +$('smoothness').value;
    settingsUpdated();
  }

  function bannerChanged() {
    const item = activeItem();
    if (!item || item.kind !== 'banner') return;
    const b = item.banner;
    b.name = $('banner-name').value;
    b.title = $('banner-title').value;
    b.style = $('banner-style').value;
    b.color = $('banner-color').value;
    b.logoPos = $('logo-pos').value;
    b.logoSize = +$('logo-size').value;
    if (item.name === 'Name banner' || item.name === item.autoName) { item.autoName = b.name.trim() || 'Name banner'; item.name = item.autoName; }
    redrawBanner(item);
  }
  function redrawBanner(item) {
    if (item !== activeItem()) { const src = bannerSource(item); item.thumb = makeThumb(src.canvas, src.w, src.h); saveLibrarySoon(); renderLibrary(); return; }
    setSource(bannerSource(item));
    item.thumb = makeThumb(state.source.canvas, state.source.w, state.source.h);
    renderLibrary();
    settingsUpdated();
  }

  async function setLogo(file) {
    const item = activeItem();
    if (!item || item.kind !== 'banner' || !file) return;
    const type = logoType(file);
    if (!type) { notice('Pick a PNG, JPG, WebP or SVG file for the logo.'); return; }
    if (file.size > LOGO_MAX_BYTES) { notice('That logo file is over 10 MB. Pick a smaller one.'); return; }
    let logo;
    try { logo = await decodeLogo(file.type ? file : new Blob([file], { type })); }
    catch (e) { notice('Could not add ' + file.name + '. ' + reason(e)); return; }
    await saveFile('logo:' + item.id, file.type ? file : new Blob([file], { type }));
    logos.set(item.id, logo);
    item.banner.logo = { name: file.name };
    log('Logo added to', item.name + ':', file.name);
    redrawBanner(item);
    renderEditor();
  }
  function removeLogo() {
    const item = activeItem();
    if (!item || item.kind !== 'banner' || !item.banner.logo) return;
    delete item.banner.logo;
    logos.delete(item.id);
    deleteFile('logo:' + item.id);
    log('Logo removed from', item.name);
    redrawBanner(item);
    renderEditor();
  }

  function wireUi() {
    $('btn-test').addEventListener('click', () => selectEffect(TEST_ID));
    $('btn-custom').addEventListener('click', () => selectEffect(CUSTOM_ID));
    $('btn-off').addEventListener('click', turnOff);
    $('file').addEventListener('change', async (e) => {
      await addFiles(e.target.files);
      e.target.value = '';
    });
    $('add-banner').addEventListener('click', addBanner);
    $('logo-file').addEventListener('change', async (e) => {
      await setLogo(e.target.files && e.target.files[0]);
      e.target.value = '';
    });
    $('logo-remove').addEventListener('click', removeLogo);
    for (const id of ['fit', 'size', 'margin', 'opacity', 'chroma', 'key-color', 'similarity', 'smoothness']) {
      $(id).addEventListener('input', settingChanged);
    }
    for (const id of ['banner-name', 'banner-title', 'banner-style', 'banner-color', 'logo-pos', 'logo-size']) {
      $(id).addEventListener('input', bannerChanged);
    }
    $('item-name').addEventListener('input', () => {
      const item = activeItem();
      if (!item) return;
      item.name = $('item-name').value.trim() || 'Overlay';
      item.autoName = undefined;
      renderLibrary(); saveLibrarySoon();
    });
    $('reset').addEventListener('click', () => {
      const item = activeItem();
      if (!item) return;
      const src = state.sourceFor === item.id ? state.source : null;
      item.settings = item.kind === 'banner' ? { ...BANNER_SETTINGS } : { ...DEFAULT_SETTINGS, ...(src ? startingPlacement(src.w, src.h, item.type) : {}) };
      settingsUpdated();
    });
    $('with-banner').addEventListener('change', async () => {
      const item = activeItem();
      if (!item) return;
      item.bannerId = $('with-banner').value || undefined;
      await refreshCompanion();
      settingsUpdated();
    });
    $('duplicate').addEventListener('click', duplicateItem);
    $('notice-close').addEventListener('click', hideNotice);
    wireStage();
    $('source-view').addEventListener('click', pickKeyAt);
    $('auto-key').addEventListener('click', autoKey);
    $('btn-preview').addEventListener('click', toggleBrowserPreview);
    $('copy-diag').addEventListener('click', copyDiagnostics);
    $('details').addEventListener('toggle', () => { lastDiag = ''; renderDiag(); });

    // Drag and drop files anywhere on the panel.
    let dragDepth = 0;
    const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
    document.addEventListener('dragenter', (e) => { if (!hasFiles(e)) return; e.preventDefault(); dragDepth++; $('drop-hint').hidden = false; });
    document.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
    document.addEventListener('dragleave', () => { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) $('drop-hint').hidden = true; });
    document.addEventListener('drop', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault(); dragDepth = 0; $('drop-hint').hidden = true;
      addFiles(e.dataTransfer.files);
    });
  }

  // ---------- browser preview (outside Teams) -----------------------------------------
  // Runs the same VideoFrame path on your own webcam so overlays can be tuned in a browser.
  let previewOn = false, previewStream = null;
  function stopBrowserPreview() {
    previewOn = false;
    if (previewStream) previewStream.getTracks().forEach((t) => t.stop());
    previewStream = null;
    $('preview').hidden = true;
    $('btn-preview').textContent = 'Preview in this browser';
    log('Browser preview stopped');
    renderStatus();
  }
  async function toggleBrowserPreview() {
    if (previewOn) { stopBrowserPreview(); return; }
    $('btn-preview').disabled = true;
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ video: { width: 1280, height: 720 } });
      const cam = document.createElement('video');
      previewStream = stream;
      cam.muted = true; cam.playsInline = true; cam.srcObject = stream;
      await cam.play();
      previewOn = true;
      $('btn-preview').textContent = 'Stop preview';
      if (!isActive()) { state.selected = state.activeId ? CUSTOM_ID : TEST_ID; bump(); renderAll(); }
      const out = $('preview');
      out.hidden = false;
      const octx = out.getContext('2d');
      log('Browser preview started:', cam.videoWidth + '×' + cam.videoHeight);
      const loop = async () => {
        if (previewStream !== stream) return;
        if (cam.readyState >= 2) {
          const frame = new VideoFrame(cam, { timestamp: performance.now() * 1000 });
          const result = await onVideoFrame({ videoFrame: frame });
          if (out.width !== result.displayWidth) { out.width = result.displayWidth; out.height = result.displayHeight; }
          octx.drawImage(result, 0, 0);
          result.close();
          if (frame !== result) frame.close();
        }
        requestAnimationFrame(loop);
      };
      requestAnimationFrame(loop);
    } catch (e) {
      stopBrowserPreview();
      notice(e && e.name === 'NotAllowedError' ? 'The browser blocked the camera. Allow it in the address bar, then try again.'
        : e && e.name === 'NotFoundError' ? 'No camera was found.' : 'The preview could not start: ' + reason(e));
    }
    $('btn-preview').disabled = false;
  }

  // ---------- startup -------------------------------------------------------------------
  const libraryLoaded = loadLibrary().catch((e) => { notice('Your saved overlays could not be loaded: ' + reason(e)); });
  const restored = (async () => {
    await libraryLoaded;
    if (state.activeId && !state.source) await activate(state.activeId);
    renderAll();
    setTimeout(cleanStorage, 5000);
  })();

  let hostInfo = '';
  async function startTeams() {
    const mt = window.microsoftTeams;
    if (!mt) { handshakeError = 'The Teams SDK did not load. Reload the page.'; state.handshake = 'SDK missing'; renderStatus(); return; }
    const inFrame = window.parent !== window;
    if (!inFrame) {
      state.handshake = 'not in Teams';
      log('Opened outside Teams. Use "Preview in this browser" to try overlays with your webcam.');
      document.body.classList.add('standalone');
      renderAll();
      return;
    }
    state.handshake = 'initializing';
    try {
      await Promise.race([mt.app.initialize(), new Promise((_, rej) => setTimeout(() => rej(new Error('Teams did not answer within 8 s')), 8000))]);
    } catch (e) {
      state.handshake = 'init failed';
      handshakeError = 'Could not connect to Teams: ' + ((e && e.message) || e);
      log('Teams SDK init failed:', e); renderAll(); return;
    }
    state.inTeams = true;
    document.body.classList.add('in-teams');
    log('Connected to Teams (app ' + APP_VERSION + ', SDK ' + (mt.version || '?') + ')');
    try {
      const ctx = await mt.app.getContext();
      if (ctx && ctx.app && ctx.app.host) {
        hostInfo = [ctx.app.host.name, ctx.app.host.clientType, ctx.app.host.ringId].filter(Boolean).join(' ');
        log('Host:', hostInfo);
      }
      if (ctx && ctx.page && ctx.page.frameContext) log('Frame context:', ctx.page.frameContext);
      if (ctx && ctx.app && ctx.app.theme) document.body.dataset.theme = ctx.app.theme;
      mt.app.registerOnThemeChangeHandler((t) => { document.body.dataset.theme = t; });
    } catch { /* context is optional */ }

    const ve = mt.videoEffects;
    try { state.supported = !!ve.isSupported(); } catch (e) { state.supported = false; log('isSupported() threw:', e); }
    log('videoEffects supported by this Teams:', state.supported);

    try {
      ve.registerForVideoEffect(async (effectId) => {
        log('Teams applied effect:', effectId === TEST_ID ? 'Overlay test' : effectId === CUSTOM_ID ? 'My overlay' : (effectId || 'none'));
        state.pending = null;
        if (effectId && effectId !== TEST_ID && effectId !== CUSTOM_ID) {
          renderAll();
          throw ve.EffectFailureReason.InvalidEffectId;
        }
        // Wait for the overlay, but never keep Teams waiting on a file that is slow to open.
        if (effectId === CUSTOM_ID) await Promise.race([restored, new Promise((ok) => setTimeout(ok, 4000))]);
        state.selected = effectId || undefined;
        bump(); renderAll();
      });
    } catch (e) {
      state.handshake = 'effect callback refused';
      handshakeError = 'Teams refused the effect callback: ' + ((e && e.message) || e);
      log(handshakeError); renderAll(); return;
    }

    try {
      ve.registerForVideoFrame({
        videoFrameHandler: onVideoFrame,
        videoBufferHandler: onVideoBuffer,
        config: { format: ve.VideoFrameFormat.NV12 },
      });
      state.handshake = 'ready';
      log('Frame handlers registered.');
    } catch (e) {
      state.handshake = 'frame handler refused';
      handshakeError = "This Teams didn't let the filter process video (" + ((e && e.message) || e) + '). Check the Teams version or ask IT whether video filter apps are allowed.';
      log(handshakeError);
    }
    try { mt.app.notifySuccess(); } catch { /* not required on every host */ }
    renderAll();
  }

  // Handle for automated tests and for debugging from the browser console.
  window.__overlay = {
    APP_VERSION, state, onVideoFrame, onVideoBuffer, addFiles, addBanner, activate, removeItem,
    detectKey, drawableOf, renderer: R, restored, placeRect, cleanStorage, undoRemove, duplicateItem, TEST_ID, CUSTOM_ID, bump,
    select(id) { state.selected = id; bump(); renderAll(); },
    settings() { const i = activeItem(); return i && i.settings; },
    updateSettings(p) { const i = activeItem(); Object.assign(i.settings, p); settingsUpdated(); },
    updateBanner(p) { const i = activeItem(); Object.assign(i.banner, p); setSource(bannerSource(i)); settingsUpdated(); },
    setLogo, removeLogo, logos,
    useRenderer(mode) { R.mode = mode; R.gl = null; R.allowSoftware = true; resetCaches(); },
  };

  wireUi();
  renderAll();
  startTeams();
})();
