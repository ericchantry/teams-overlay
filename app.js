/* Webcam Overlay — a Teams video filter that composites a PNG, GIF or
 * green-screen video over your outgoing camera.
 * Runs inside the Teams "Video effects" panel. Everything stays on this
 * computer: chosen files are kept in this page's IndexedDB, nothing is uploaded.
 */
(() => {
  'use strict';

  // Must match the filter ids in the Teams app manifest.
  const TEST_ID = '90d94a25-889f-47f8-89cd-cc1b2dc91862';
  const CUSTOM_ID = '2e8f343f-7adb-454e-bfcd-500d3deba560';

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
    logLines.length = Math.min(logLines.length, 40);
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

  // ---------- state ---------------------------------------------------------
  const DEFAULT_SETTINGS = {
    fit: 'fill',          // fill | contain | cover | br | bl | tr | tl
    size: 30,             // % of frame width, corner modes only
    opacity: 100,         // %
    chroma: false,
    keyColor: '#00ff00',
    similarity: 35,       // %
    smoothness: 10,       // %
  };
  const state = {
    inTeams: false,
    selected: undefined,  // effect id currently applied
    settings: { ...DEFAULT_SETTINGS },
    source: null,         // { kind: 'image'|'gif'|'video', ... }
    sourceName: '',
    version: 0,           // bumped whenever source or settings change
    stats: { frames: 0, path: '—', ms: 0, errors: 0 },
  };
  const bump = () => { state.version++; };
  const isActive = () => state.selected === TEST_ID || state.selected === CUSTOM_ID;

  // ---------- storage (IndexedDB, best effort) -------------------------------
  const DB_NAME = 'teams-overlay', STORE = 'kv';
  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function dbSet(key, value) {
    try {
      const db = await openDb();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE, 'readwrite');
        tx.objectStore(STORE).put(value, key);
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error);
      });
    } catch (e) { log('Could not save to storage (it may be blocked here):', e); }
  }
  async function dbGet(key) {
    try {
      const db = await openDb();
      return await new Promise((resolve, reject) => {
        const req = db.transaction(STORE, 'readonly').objectStore(STORE).get(key);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    } catch { return undefined; }
  }

  // ---------- overlay sources -------------------------------------------------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function disposeSource() {
    const s = state.source;
    state.source = null;
    if (!s) return;
    try {
      if (s.kind === 'image' && s.bitmap) s.bitmap.close();
      if (s.kind === 'video') { s.el.pause(); URL.revokeObjectURL(s.el.src); s.el.remove(); }
      if (s.kind === 'gif') { s.stop = true; if (s.current) s.current.close(); s.dec.close(); }
    } catch { /* ignore */ }
  }

  async function startGif(file) {
    const dec = new ImageDecoder({ data: await file.arrayBuffer(), type: file.type });
    await dec.tracks.ready;
    await dec.completed.catch(() => {});
    const count = dec.tracks.selectedTrack ? dec.tracks.selectedTrack.frameCount : 1;
    const s = { kind: 'gif', dec, count, frameNo: 0, current: null, w: 0, h: 0, stop: false };
    const first = await dec.decode({ frameIndex: 0 });
    s.current = first.image; s.w = first.image.displayWidth; s.h = first.image.displayHeight;
    if (count > 1) {
      (async () => {
        let i = 0;
        while (!s.stop) {
          const dur = (s.current && s.current.duration) ? s.current.duration / 1000 : 100;
          await sleep(Math.max(20, dur));
          if (s.stop) break;
          i = (i + 1) % s.count;
          try {
            const r = await dec.decode({ frameIndex: i });
            if (s.stop) { r.image.close(); break; }
            const old = s.current;
            s.current = r.image; s.frameNo++;
            if (old) old.close();
          } catch (e) { logOnce(e); await sleep(250); }
        }
      })();
    }
    return s;
  }

  async function loadFile(file, persist) {
    const type = file.type || '';
    log('Loading', file.name, '(' + (type || 'unknown type') + ', ' + Math.round(file.size / 1024) + ' KB)');
    let src;
    if (type.startsWith('video/')) {
      const el = document.createElement('video');
      el.muted = true; el.loop = true; el.playsInline = true; el.autoplay = true;
      el.setAttribute('aria-hidden', 'true');
      el.className = 'hidden-media';
      el.src = URL.createObjectURL(file);
      document.body.appendChild(el); // kept in the page so the browser keeps decoding it
      await new Promise((resolve, reject) => {
        el.onloadeddata = resolve;
        el.onerror = () => reject(new Error('This video format could not be played. MP4 (H.264) or WebM works best.'));
      });
      await el.play().catch((e) => log('Video autoplay was blocked:', e));
      src = { kind: 'video', el };
      log('Video ready:', el.videoWidth + '×' + el.videoHeight, Math.round(el.duration * 10) / 10 + 's, looping');
    } else if (type === 'image/gif' && 'ImageDecoder' in window) {
      src = await startGif(file);
      log('GIF ready:', src.w + '×' + src.h, src.count + ' frame(s)');
    } else if (type.startsWith('image/')) {
      const bitmap = await createImageBitmap(file);
      src = { kind: 'image', bitmap, w: bitmap.width, h: bitmap.height };
      log('Image ready:', bitmap.width + '×' + bitmap.height);
    } else {
      throw new Error('Pick a PNG, GIF, JPG, WebP or a video file.');
    }
    disposeSource();
    state.source = src;
    state.sourceName = file.name;
    bump();
    renderUi();
    if (persist) await dbSet('file', { blob: file, name: file.name, type });
  }

  function getDrawable() {
    const s = state.source;
    if (!s) return null;
    if (s.kind === 'image') return { img: s.bitmap, w: s.w, h: s.h, key: 'i' };
    if (s.kind === 'gif') return s.current ? { img: s.current, w: s.current.displayWidth, h: s.current.displayHeight, key: 'g' + s.frameNo } : null;
    if (s.kind === 'video') {
      const el = s.el;
      if (el.readyState < 2 || !el.videoWidth) return null;
      if (el.paused) el.play().catch(() => {});
      return { img: el, w: el.videoWidth, h: el.videoHeight, key: 'v' + el.currentTime };
    }
    return null;
  }

  // ---------- compositing -----------------------------------------------------
  function drawFitted(ctx, d, W, H) {
    const st = state.settings;
    let x = 0, y = 0, w = W, h = H;
    const ar = d.w / d.h;
    if (st.fit === 'contain' || st.fit === 'cover') {
      const scale = st.fit === 'contain' ? Math.min(W / d.w, H / d.h) : Math.max(W / d.w, H / d.h);
      w = d.w * scale; h = d.h * scale; x = (W - w) / 2; y = (H - h) / 2;
    } else if (st.fit !== 'fill') {
      w = W * st.size / 100; h = w / ar;
      const m = Math.round(W * 0.03);
      x = st.fit.endsWith('r') ? W - w - m : m;
      y = st.fit.startsWith('b') ? H - h - m : m;
    }
    ctx.drawImage(d.img, x, y, w, h);
  }

  function drawTestFrame(ctx, W, H) {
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

  function hexToRgb(hex) {
    const n = parseInt(hex.replace('#', ''), 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }

  // Chroma key in Cb/Cr space so shadows and highlights on the screen key out too.
  function chromaKey(px, settings) {
    const [kr, kg, kb] = hexToRgb(settings.keyColor);
    const kcb = -0.168736 * kr - 0.331264 * kg + 0.5 * kb;
    const kcr = 0.5 * kr - 0.418688 * kg - 0.081312 * kb;
    const sim = settings.similarity / 100;
    const smooth = Math.max(settings.smoothness / 100, 0.001);
    const greenKey = kg >= kr && kg >= kb;
    const blueKey = !greenKey && kb >= kr;
    for (let i = 0; i < px.length; i += 4) {
      if (px[i + 3] === 0) continue;
      const r = px[i], g = px[i + 1], b = px[i + 2];
      const cb = -0.168736 * r - 0.331264 * g + 0.5 * b;
      const cr = 0.5 * r - 0.418688 * g - 0.081312 * b;
      const dist = Math.sqrt((cb - kcb) * (cb - kcb) + (cr - kcr) * (cr - kcr)) / 180;
      let a = (dist - sim) / smooth;
      if (a >= 1) continue;
      if (a < 0) a = 0;
      px[i + 3] = px[i + 3] * a;
      // Remove the coloured spill on semi-transparent edges.
      if (greenKey) { const m = Math.max(r, b); if (g > m) px[i + 1] = m; }
      else if (blueKey) { const m = Math.max(r, g); if (b > m) px[i + 2] = m; }
    }
  }

  // RGBA overlay -> per-pixel Y + alpha, and per-2×2-block U, V + alpha (BT.601 limited range).
  function buildYuva(px, W, H) {
    const y = new Uint8Array(W * H), a = new Uint8Array(W * H);
    const cw = W >> 1, ch = H >> 1;
    const u = new Uint8Array(cw * ch), v = new Uint8Array(cw * ch), ca = new Uint8Array(cw * ch);
    for (let i = 0, p = 0; i < W * H; i++, p += 4) {
      const al = px[p + 3];
      a[i] = al;
      if (al) y[i] = ((66 * px[p] + 129 * px[p + 1] + 25 * px[p + 2] + 128) >> 8) + 16;
    }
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
    return { y, a, u, v, ca, W, H };
  }

  function blendNV12(buf, W, H, lumaStride, chromaStride, o) {
    for (let row = 0; row < H; row++) {
      const base = row * lumaStride, ob = row * W;
      for (let x = 0; x < W; x++) {
        const al = o.a[ob + x];
        if (al === 0) continue;
        const i = base + x;
        buf[i] = al === 255 ? o.y[ob + x] : buf[i] + ((o.y[ob + x] - buf[i]) * al) / 255;
      }
    }
    const uvBase = lumaStride * H, cw = W >> 1, ch = H >> 1;
    for (let cy = 0; cy < ch; cy++) {
      const rowBase = uvBase + cy * chromaStride, ob = cy * cw;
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

  // The overlay layer, rebuilt only when something visible changed.
  const ov = { canvas: null, ctx: null, w: 0, h: 0, key: '', empty: true, yuva: null };
  function updateOverlay(W, H, needYuv) {
    if (!ov.canvas || ov.w !== W || ov.h !== H) {
      ov.canvas = new OffscreenCanvas(W, H);
      ov.ctx = ov.canvas.getContext('2d', { willReadFrequently: true });
      ov.w = W; ov.h = H; ov.key = '';
    }
    let d = null, contentKey;
    if (state.selected === TEST_ID) contentKey = 't' + Math.floor(Date.now() / 1000);
    else if (state.selected === CUSTOM_ID) { d = getDrawable(); contentKey = d ? d.key : 'none'; }
    else contentKey = 'off';
    const key = state.selected + '|' + state.version + '|' + contentKey;
    if (key === ov.key && (!needYuv || ov.yuva || ov.empty)) return;
    ov.key = key; ov.yuva = null;

    const ctx = ov.ctx;
    ctx.clearRect(0, 0, W, H);
    if (state.selected === TEST_ID) {
      drawTestFrame(ctx, W, H);
    } else if (d) {
      ctx.globalAlpha = state.settings.opacity / 100;
      drawFitted(ctx, d, W, H);
      ctx.globalAlpha = 1;
    } else { ov.empty = true; return; }
    ov.empty = false;

    const keyIt = state.selected === CUSTOM_ID && state.settings.chroma;
    if (keyIt || needYuv) {
      const img = ctx.getImageData(0, 0, W, H);
      if (keyIt) { chromaKey(img.data, state.settings); ctx.putImageData(img, 0, 0); }
      if (needYuv) ov.yuva = buildYuva(img.data, W, H);
    }
  }

  // ---------- frame handlers ----------------------------------------------------
  let perSecond = 0, msSum = 0;
  function stat(path, t0) {
    state.stats.path = path;
    perSecond++;
    msSum += performance.now() - t0;
  }

  let fc = null, fctx = null;
  async function onVideoFrame(data) {
    const frame = data.videoFrame;
    if (!isActive()) return frame;
    const t0 = performance.now();
    try {
      const W = frame.displayWidth, H = frame.displayHeight;
      if (!fc || fc.width !== W || fc.height !== H) { fc = new OffscreenCanvas(W, H); fctx = fc.getContext('2d'); }
      updateOverlay(W, H, false);
      fctx.drawImage(frame, 0, 0, W, H);
      if (!ov.empty) fctx.drawImage(ov.canvas, 0, 0);
      const out = new VideoFrame(fc, { timestamp: frame.timestamp });
      frame.close();
      stat('VideoFrame', t0);
      return out;
    } catch (e) {
      state.stats.errors++;
      logOnce(e);
      return frame; // pass the camera through untouched rather than freezing
    }
  }

  function onVideoBuffer(buf, notifyProcessed, notifyError) {
    const t0 = performance.now();
    try {
      if (isActive()) {
        const W = buf.width, H = buf.height;
        updateOverlay(W, H, true);
        if (!ov.empty && ov.yuva) blendNV12(buf.videoFrameBuffer, W, H, buf.lumaStride || W, buf.chromaStride || W, ov.yuva);
        stat('NV12 buffer', t0);
      }
      notifyProcessed();
    } catch (e) {
      state.stats.errors++;
      logOnce(e);
      notifyProcessed();
    }
  }

  setInterval(() => {
    const el = $('stats');
    if (!el) return;
    if (perSecond) {
      el.textContent = perSecond + ' fps via ' + state.stats.path + ', ' + (msSum / perSecond).toFixed(1) + ' ms per frame' +
        (state.stats.errors ? ', ' + state.stats.errors + ' errors' : '');
    } else {
      el.textContent = isActive() ? 'Waiting for frames from Teams…' : 'No effect applied';
    }
    perSecond = 0; msSum = 0;
  }, 1000);

  // ---------- UI ----------------------------------------------------------------------
  function renderUi() {
    $('btn-test').classList.toggle('on', state.selected === TEST_ID);
    $('btn-custom').classList.toggle('on', state.selected === CUSTOM_ID);
    $('file-name').textContent = state.sourceName || 'No file chosen';
    const s = state.settings;
    $('fit').value = s.fit;
    $('size').value = s.size; $('size-out').textContent = s.size + '%';
    $('size-row').hidden = ['fill', 'contain', 'cover'].includes(s.fit);
    $('opacity').value = s.opacity; $('opacity-out').textContent = s.opacity + '%';
    $('chroma').checked = s.chroma;
    $('chroma-opts').hidden = !s.chroma;
    $('key-color').value = s.keyColor;
    $('similarity').value = s.similarity; $('similarity-out').textContent = s.similarity + '%';
    $('smoothness').value = s.smoothness; $('smoothness-out').textContent = s.smoothness + '%';
  }

  function selectEffect(id) {
    if (state.inTeams) {
      // Teams calls our registerForVideoEffect callback (immediately before a meeting,
      // or when you press Apply/Preview during one).
      window.microsoftTeams.videoEffects.notifySelectedVideoEffectChanged(
        window.microsoftTeams.videoEffects.EffectChangeType.EffectChanged, id);
    } else {
      state.selected = id; bump(); renderUi();
    }
  }

  function settingChanged() {
    const s = state.settings;
    s.fit = $('fit').value;
    s.size = +$('size').value;
    s.opacity = +$('opacity').value;
    s.chroma = $('chroma').checked;
    s.keyColor = $('key-color').value;
    s.similarity = +$('similarity').value;
    s.smoothness = +$('smoothness').value;
    bump(); renderUi();
    dbSet('settings', { ...s });
  }

  function wireUi() {
    $('btn-test').addEventListener('click', () => selectEffect(TEST_ID));
    $('btn-custom').addEventListener('click', () => selectEffect(CUSTOM_ID));
    $('file').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        await loadFile(file, true);
        if (state.selected !== CUSTOM_ID) selectEffect(CUSTOM_ID);
      } catch (err) { log('Could not load file:', err); }
      e.target.value = '';
    });
    for (const id of ['fit', 'size', 'opacity', 'chroma', 'key-color', 'similarity', 'smoothness']) {
      $(id).addEventListener('input', settingChanged);
    }
    $('reset').addEventListener('click', () => {
      state.settings = { ...DEFAULT_SETTINGS }; bump(); renderUi(); dbSet('settings', { ...state.settings });
    });
    $('btn-preview').addEventListener('click', startBrowserPreview);
  }

  // ---------- browser preview (outside Teams) -----------------------------------------
  // Runs the same VideoFrame path on your own webcam so overlays can be tuned in a browser.
  let previewOn = false;
  async function startBrowserPreview() {
    if (previewOn) return;
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ video: { width: 1280, height: 720 } });
      const cam = document.createElement('video');
      cam.muted = true; cam.playsInline = true; cam.srcObject = stream;
      await cam.play();
      previewOn = true;
      if (!isActive()) { state.selected = state.source ? CUSTOM_ID : TEST_ID; bump(); renderUi(); }
      const out = $('preview');
      out.hidden = false;
      const octx = out.getContext('2d');
      log('Browser preview started:', cam.videoWidth + '×' + cam.videoHeight);
      const loop = async () => {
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
    } catch (e) { log('Browser preview failed:', e); }
  }

  // ---------- startup -------------------------------------------------------------------
  const restored = (async () => {
    const saved = await dbGet('settings');
    if (saved) state.settings = { ...DEFAULT_SETTINGS, ...saved };
    const f = await dbGet('file');
    if (f && f.blob) {
      try { await loadFile(new File([f.blob], f.name, { type: f.type }), false); }
      catch (e) { log('Saved overlay could not be reopened:', e); }
    }
    renderUi();
  })();

  async function startTeams() {
    const mt = window.microsoftTeams;
    if (!mt) { log('Teams SDK did not load.'); return; }
    const inFrame = window.parent !== window;
    if (!inFrame) {
      log('Opened outside Teams. Use "Preview in this browser" to try overlays with your webcam.');
      document.body.classList.add('standalone');
      return;
    }
    try {
      await Promise.race([mt.app.initialize(), sleep(8000).then(() => { throw new Error('Teams did not answer within 8 s'); })]);
    } catch (e) { log('Teams SDK init failed:', e); return; }
    state.inTeams = true;
    document.body.classList.add('in-teams');
    log('Connected to Teams (SDK ' + (mt.version || '?') + ')');
    try {
      const ctx = await mt.app.getContext();
      if (ctx && ctx.app && ctx.app.host) log('Host:', ctx.app.host.name, ctx.app.host.clientType || '');
      if (ctx && ctx.app && ctx.app.theme) document.body.dataset.theme = ctx.app.theme;
      mt.app.registerOnThemeChangeHandler((t) => { document.body.dataset.theme = t; });
    } catch { /* context is optional */ }

    const ve = mt.videoEffects;
    let supported = false;
    try { supported = ve.isSupported(); } catch (e) { log('isSupported() threw:', e); }
    log('videoEffects supported by this Teams:', supported);

    ve.registerForVideoEffect(async (effectId) => {
      log('Teams applied effect:', effectId === TEST_ID ? 'Overlay test' : effectId === CUSTOM_ID ? 'My overlay' : (effectId || 'none'));
      if (effectId && effectId !== TEST_ID && effectId !== CUSTOM_ID) {
        throw ve.EffectFailureReason.InvalidEffectId;
      }
      if (effectId === CUSTOM_ID) await restored;
      state.selected = effectId;
      bump(); renderUi();
    });

    ve.registerForVideoFrame({
      videoFrameHandler: onVideoFrame,
      videoBufferHandler: onVideoBuffer,
      config: { format: ve.VideoFrameFormat.NV12 },
    });
    log('Frame handlers registered.');
    try { mt.app.notifySuccess(); } catch { /* not required on every host */ }
  }

  // Handle for automated tests and for debugging from the browser console.
  window.__overlay = { state, onVideoFrame, onVideoBuffer, loadFile, TEST_ID, CUSTOM_ID, bump };

  wireUi();
  renderUi();
  startTeams();
})();
