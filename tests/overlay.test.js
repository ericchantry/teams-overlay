const { chromium } = require('playwright');
const path = require('path');
const BASE = 'http://127.0.0.1:' + (process.env.PORT || 8765) + '/';
const A = path.join(__dirname, 'fixtures') + '/';
let fails = 0;
const check = (name, cond, extra = '') => { console.log((cond ? 'PASS ' : 'FAIL ') + name + (extra ? '  ' + extra : '')); if (!cond) fails++; };

(async () => {
  const browser = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--autoplay-policy=no-user-gesture-required'] });
  const ctx = await browser.newContext();
  const page = await ctx.newPage();
  const errs = [];
  page.on('pageerror', (e) => errs.push(e.message));
  page.on('console', (m) => { if (process.env.V) console.log('  console:', m.text()); });
  await page.goto(BASE);
  await page.waitForFunction(() => window.__overlay);
  await page.evaluate(() => window.__overlay.restored);
  check('version shown', (await page.evaluate(() => window.__overlay.APP_VERSION)) === '1.3.0');
  check('status line standalone', (await page.textContent('#status-line')).includes('Not in Teams'));

  // helpers in page
  await page.evaluate(() => {
    window.T = {
      camFrame(W, H, color = '#808080') {
        const c = new OffscreenCanvas(W, H); const x = c.getContext('2d'); x.fillStyle = color; x.fillRect(0, 0, W, H);
        return new VideoFrame(c, { timestamp: 1000 });
      },
      async run(W, H) {
        const f = T.camFrame(W, H);
        const t0 = performance.now();
        const out = await window.__overlay.onVideoFrame({ videoFrame: f });
        const ms = performance.now() - t0;
        const c = new OffscreenCanvas(W, H); const x = c.getContext('2d', { willReadFrequently: true });
        x.drawImage(out, 0, 0); out.close();
        return { ms, px: (px, py) => Array.from(x.getImageData(px, py, 1, 1).data) , x };
      },
      async sample(W, H, pts) { const r = await T.run(W, H); return { ms: r.ms, pts: pts.map(([a, b]) => r.px(a, b)) }; },
      async time(W, H, n) { let s = 0; for (let i = 0; i < n; i++) { const f = T.camFrame(W, H); const t0 = performance.now(); const o = await window.__overlay.onVideoFrame({ videoFrame: f }); s += performance.now() - t0; o.close(); f.close(); await new Promise(r => setTimeout(r, 35)); } return s / n; },
      nv12(W, H) {
        const buf = new Uint8ClampedArray(W * H * 3 / 2).fill(128);
        for (let i = 0; i < W * H; i++) buf[i] = 128;
        let done = false;
        window.__overlay.onVideoBuffer({ width: W, height: H, lumaStride: W, chromaStride: W, videoFrameBuffer: buf, timestamp: 1 }, () => { done = true; }, () => {});
        return { done, y: (x, y) => buf[y * W + x], uv: (x, y) => [buf[W * H + (y >> 1) * W + (x & ~1)], buf[W * H + (y >> 1) * W + (x & ~1) + 1]] };
      },
    };
  });

  // 1. PNG with transparency, both renderers
  await page.setInputFiles('#file', A + 'half-red.png');
  await page.waitForFunction(() => window.__overlay.state.items.length === 1 && window.__overlay.state.source);
  check('png added + active + thumb', await page.evaluate(() => { const s = window.__overlay.state; return s.activeId === s.items[0].id && s.items[0].thumb.startsWith('data:image/png'); }));
  check('selecting file switched to My overlay', await page.evaluate(() => window.__overlay.state.selected === window.__overlay.CUSTOM_ID));
  await page.evaluate(() => window.__overlay.updateSettings({ fit: 'fill' }));
  for (const mode of ['webgl', '2d']) {
    await page.evaluate((m) => window.__overlay.useRenderer(m), mode);
    const r = await page.evaluate(async () => { const s = await T.sample(1280, 720, [[100, 360], [1100, 360]]); return s; });
    check(`[${mode}] left half red`, r.pts[0][0] > 240 && r.pts[0][1] < 15, JSON.stringify(r.pts[0]));
    check(`[${mode}] right half camera`, Math.abs(r.pts[1][0] - 128) < 4, JSON.stringify(r.pts[1]));
    const info = await page.evaluate(() => window.__overlay.renderer.mode + ' ' + window.__overlay.renderer.info);
    console.log('   renderer:', info);
  }
  // corner placement, bottom-center
  await page.evaluate(() => window.__overlay.useRenderer('webgl'));
  await page.evaluate(() => window.__overlay.updateSettings({ fit: 'bc', size: 20, margin: 5 }));
  {
    // overlay 256x128 (20% of 1280) centerd, bottom margin 64 → spans y 528..656, x 512..768; left half red = x 512..640
    const r = await page.evaluate(async () => (await T.sample(1280, 720, [[560, 600], [700, 600], [560, 400]])).pts);
    check('bottom-center placement', r[0][0] > 240 && r[0][1] < 20 && Math.abs(r[1][0] - 128) < 4 && Math.abs(r[2][0] - 128) < 4, JSON.stringify(r));
  }
  // NV12 path both renderers
  for (const mode of ['webgl', '2d']) {
    await page.evaluate((m) => window.__overlay.useRenderer(m), mode);
    const r = await page.evaluate(() => { const n = T.nv12(1280, 720); return { done: n.done, red: n.y(560, 600), redUV: n.uv(560, 600), cam: n.y(700, 600), far: n.y(10, 10) }; });
    check(`[${mode}] NV12 blend`, r.done && Math.abs(r.red - 82) <= 3 && r.redUV[1] > 230 && r.cam === 128 && r.far === 128, JSON.stringify(r));
  }
  await page.evaluate(() => window.__overlay.useRenderer('webgl'));

  // 2. Green screen video: auto-detect
  await page.setInputFiles('#file', A + 'greenscreen.webm');
  await page.waitForFunction(() => window.__overlay.state.items.length === 2 && window.__overlay.state.source && window.__overlay.state.source.kind === 'video');
  const gs = await page.evaluate(() => window.__overlay.settings());
  check('green screen auto-detected', gs.chroma === true && gs.keyColor !== '#00ff00', gs.keyColor);
  for (const mode of ['webgl', '2d']) {
    await page.evaluate((m) => window.__overlay.useRenderer(m), mode);
    for (const [W, H] of [[1280, 720], [1920, 1080]]) {
      const r = await page.evaluate(async ([W, H]) => {
        const res = await T.run(W, H);
        // keyed fraction across a grid outside the subject box
        let keyed = 0, n = 0;
        const sx = W / 1280, sy = H / 720;
        for (let y = 10; y < 720; y += 40) for (let x = 10; x < 1280; x += 40) {
          if (x > 420 && x < 860 && y > 140 && y < 580) continue;
          const p = res.px(Math.floor(x * sx), Math.floor(y * sy)); n++;
          if (Math.abs(p[0] - 128) < 12 && Math.abs(p[1] - 128) < 12 && Math.abs(p[2] - 128) < 12) keyed++;
        }
        const c = res.px(Math.floor(640 * sx), Math.floor(360 * sy));
        return { frac: keyed / n, center: c };
      }, [W, H]);
      const ms = await page.evaluate(([W, H]) => T.time(W, H, 15), [W, H]);
      check(`[${mode}] ${H}p background keyed`, r.frac > 0.97, 'keyed ' + (r.frac * 100).toFixed(1) + '%');
      check(`[${mode}] ${H}p subject kept`, r.center[0] > 180 && r.center[1] < 60, JSON.stringify(r.center));
      console.log(`   [${mode}] ${H}p avg ${ms.toFixed(1)} ms/frame (headless, software rendering)`);
    }
  }
  await page.evaluate(() => window.__overlay.useRenderer('webgl'));

  // 3. GIF animation from the clock
  await page.setInputFiles('#file', A + 'anim.gif');
  await page.waitForFunction(() => window.__overlay.state.items.length === 3 && window.__overlay.state.source && window.__overlay.state.source.kind !== 'video');
  const gif = await page.evaluate(async () => {
    const s = window.__overlay.state.source;
    const keys = new Set();
    for (let i = 0; i < 12; i++) { keys.add(window.__overlay.drawableOf(s).key); await new Promise(r => setTimeout(r, 90)); }
    return { kind: s.kind, frames: s.frames && s.frames.length, distinct: keys.size };
  });
  check('GIF decoded to frames, advances by clock', gif.kind === 'anim' && gif.frames === 4 && gif.distinct >= 3, JSON.stringify(gif));

  // 4. Name banner
  await page.click('#add-banner');
  await page.fill('#banner-name', 'Eric Example');
  await page.fill('#banner-title', 'Engineer');
  const ban = await page.evaluate(async () => {
    const s = window.__overlay.state; const it = s.items.find(i => i.id === s.activeId);
    const r = await T.sample(1280, 720, [[90, 650], [1200, 100]]);
    return { kind: it.kind, name: it.name, b: it.banner, pts: r.pts, chroma: !!document.getElementById('chroma-group').hidden };
  });
  check('banner item created and named', ban.kind === 'banner' && ban.name === 'Eric Example' && ban.b.title === 'Engineer', JSON.stringify({ n: ban.name }));
  check('banner drawn bottom-left', Math.abs(ban.pts[0][0] - 128) > 30 || Math.abs(ban.pts[0][2] - 128) > 30, JSON.stringify(ban.pts));
  check('banner leaves rest of frame', Math.abs(ban.pts[1][0] - 128) < 4, JSON.stringify(ban.pts[1]));

  // 4b. Banner logo (SVG), drawn left of the text, persisted with the banner
  const wNoLogo = await page.evaluate(() => window.__overlay.state.source.w);
  check('logo button says Add logo', (await page.textContent('#logo-pick')).trim() === 'Add logo…' && await page.isHidden('#logo-remove'));
  await page.setInputFiles('#logo-file', A + 'logo.svg');
  await page.waitForFunction(() => { const s = window.__overlay.state; const it = s.items.find(i => i.id === s.activeId); return it.banner.logo; });
  const lg = await page.evaluate(async () => {
    const s = window.__overlay.state; const src = s.source;
    const x = src.canvas.getContext('2d');
    // bar style: pad 28 + bar 10 + gap 22 = logo starts at x 60; text block is y 28..136, a 2:1 logo is 216x108
    const inLogo = Array.from(x.getImageData(150, 80, 1, 1).data);
    const r = await T.run(1280, 720);
    return { w: src.w, inLogo, name: document.getElementById('logo-name').textContent, ms: r.ms };
  });
  check('logo widens banner', lg.w - wNoLogo > 200, lg.w + ' vs ' + wNoLogo);
  check('logo drawn in banner', lg.inLogo[2] > 230 && lg.inLogo[0] < 20, JSON.stringify(lg.inLogo));
  check('logo file name shown + Remove visible', lg.name === 'logo.svg' && !(await page.isHidden('#logo-remove')));
  // Logo position and size (through the real controls)
  check('logo position/size rows shown with a logo', !(await page.isHidden('#logo-pos-row')) && !(await page.isHidden('#logo-size-row')));
  const geo = async () => page.evaluate(() => {
    const src = window.__overlay.state.source, x = src.canvas.getContext('2d');
    const blue = (px, py) => { const d = x.getImageData(px, py, 1, 1).data; return d[2] > 230 && d[0] < 20; };
    return { w: src.w, h: src.h, leftBlue: blue(150, 80), rightBlue: blue(src.w - 36 - 40, Math.round(src.h / 2)), aboveBlue: blue(100, 50), belowAbove: blue(100, 140) };
  });
  const gLeft = await geo();
  await page.selectOption('#logo-pos', 'right');
  const gRight = await geo();
  await page.selectOption('#logo-pos', 'above');
  const gAbove = await geo();
  await page.selectOption('#logo-pos', 'left');
  await page.$eval('#logo-size', (el) => { el.value = '150'; el.dispatchEvent(new Event('input', { bubbles: true })); });
  const gBig = await geo();
  const sizeOut = await page.textContent('#logo-size-out');
  await page.$eval('#logo-size', (el) => { el.value = '100'; el.dispatchEvent(new Event('input', { bubbles: true })); });
  check('logo left of name', gLeft.leftBlue && !gLeft.rightBlue, JSON.stringify(gLeft));
  check('logo right of name', gRight.rightBlue && !gRight.leftBlue && gRight.w === gLeft.w, JSON.stringify(gRight));
  check('logo above name (taller banner)', gAbove.aboveBlue && !gAbove.belowAbove && gAbove.h > gLeft.h + 60, JSON.stringify(gAbove));
  check('logo size 150% grows logo and banner', gBig.h > gLeft.h + 40 && gBig.w > gLeft.w + 100 && sizeOut === '150%', JSON.stringify({ gBig, sizeOut }));
  check('logo position/size saved on banner', await page.evaluate(() => { const s = window.__overlay.state; const b = s.items.find(i => i.id === s.activeId).banner; return b.logoPos === 'left' && b.logoSize === 100; }));
  // SVG with only a viewBox (no width/height) and a PNG with transparency also load
  const more = await page.evaluate(async () => {
    const o = window.__overlay;
    await o.setLogo(new File(['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><circle cx="5" cy="5" r="5" fill="red"/></svg>'], 'vb.svg', { type: 'image/svg+xml' }));
    const it = o.state.items.find(i => i.id === o.state.activeId); const a = it.banner.logo && it.banner.logo.name;
    await o.setLogo(new File([await (await fetch('/tests/fixtures/half-red.png')).blob()], 'p.png', { type: 'image/png' }));
    const b = it.banner.logo && it.banner.logo.name;
    await o.setLogo(new File(['hello'], 'notes.txt', { type: 'text/plain' }));
    const c = it.banner.logo && it.banner.logo.name;
    await o.setLogo(new File(['<svg'], 'broken.svg', { type: 'image/svg+xml' }));
    const d = it.banner.logo && it.banner.logo.name;
    return [a, b, c, d];
  });
  check('viewBox-only SVG and PNG logos load; bad files are refused and keep the old logo', JSON.stringify(more) === '["vb.svg","p.png","p.png","p.png"]', JSON.stringify(more));
  await page.setInputFiles('#logo-file', A + 'logo.svg');
  await page.waitForFunction(() => { const s = window.__overlay.state; return s.items.find(i => i.id === s.activeId).banner.logo.name === 'logo.svg'; });
  for (const mode of ['webgl', '2d']) {
    await page.evaluate((m) => window.__overlay.useRenderer(m), mode);
    for (const [W, H] of [[1280, 720], [1920, 1080]]) {
      const ms = await page.evaluate(([w, h]) => T.time(w, h, 10), [W, H]);
      console.log(`   [${mode}] banner+logo ${H}p avg ${ms.toFixed(1)} ms/frame (software GL)`);
    }
  }
  await page.evaluate(() => window.__overlay.useRenderer('webgl'));
  
  // 5. Remove + persistence
  check('library has 4', (await page.$$('.lib-item')).length === 4);
  await page.evaluate(() => window.__overlay.removeItem(window.__overlay.state.items[2].id)); // the GIF
  await page.waitForTimeout(500);
  const before = await page.evaluate(() => ({ n: window.__overlay.state.items.length, active: window.__overlay.state.activeId }));
  await page.reload();
  await page.waitForFunction(() => window.__overlay);
  await page.evaluate(() => window.__overlay.restored);
  const after = await page.evaluate(() => ({ n: window.__overlay.state.items.length, active: window.__overlay.state.activeId, kinds: window.__overlay.state.items.map(i => i.kind), src: !!window.__overlay.state.source }));
  check('library persists across reload', after.n === 3 && before.n === 3 && after.active === before.active && after.src, JSON.stringify(after));
  const kept = await page.evaluate(async () => {
    const o = window.__overlay, s = o.state, it = s.items.find(i => i.id === s.activeId);
    const px = Array.from(s.source.canvas.getContext('2d').getImageData(150, 80, 1, 1).data);
    return { kind: it.kind, logo: it.banner && it.banner.logo, px, w: s.source.w };
  });
  check('banner logo persists across reload', kept.kind === 'banner' && kept.logo && kept.logo.name === 'logo.svg' && kept.px[2] > 230, JSON.stringify(kept));
  await page.click('#logo-remove');
  const gone = await page.evaluate(() => { const s = window.__overlay.state; const it = s.items.find(i => i.id === s.activeId); return { logo: it.banner.logo || null, w: s.source.w }; });
  check('remove logo restores plain banner', gone.logo === null && gone.w < kept.w - 200, JSON.stringify(gone));

  // 6. Latest pick wins
  await page.evaluate(async () => {
    const mk = async (u, n, t) => new File([await (await fetch(u)).blob()], n, { type: t });
    window.__vid = await mk('/tests/fixtures/greenscreen.webm', 'slow.webm', 'video/webm');
    window.__png = await mk('/tests/fixtures/half-red.png', 'fast.png', '');  // no type: sniff by extension
  });
  await page.evaluate(() => { window.__overlay.addFiles([window.__vid]); window.__overlay.addFiles([window.__png]); });
  await page.waitForFunction(() => window.__overlay.state.items.length === 5, null, { timeout: 15000 });
  await page.waitForTimeout(500);
  const race = await page.evaluate(() => { const s = window.__overlay.state; return { active: s.items.find(i => i.id === s.activeId).name, kind: s.source && s.source.kind }; });
  check('latest pick wins + extension sniffing', race.active === 'fast' && race.kind === 'image', JSON.stringify(race));

  // 7. Migration from 1.0 storage
  const ctx2 = await browser.newContext();
  const p2 = await ctx2.newPage();
  await p2.goto(BASE + 'privacy.html');
  await p2.evaluate(async () => {
    const blob = await (await fetch('/tests/fixtures/half-red.png')).blob();
    await new Promise((res, rej) => { const r = indexedDB.open('teams-overlay', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => { const tx = r.result.transaction('kv', 'readwrite'); tx.objectStore('kv').put({ blob, name: 'old.png', type: 'image/png' }, 'file'); tx.objectStore('kv').put({ fit: 'br', size: 40, opacity: 80 }, 'settings'); tx.oncomplete = () => { r.result.close(); res(); }; }; r.onerror = rej; });
  });
  await p2.goto(BASE);
  await p2.waitForFunction(() => window.__overlay);
  await p2.evaluate(() => window.__overlay.restored);
  const mig = await p2.evaluate(() => { const s = window.__overlay.state; const i = s.items[0]; return i && { n: s.items.length, name: i.name, fit: i.settings.fit, op: i.settings.opacity, margin: i.settings.margin, src: !!s.source }; });
  check('1.0 storage migrated', mig && mig.n === 1 && mig.name === 'old' && mig.fit === 'br' && mig.op === 80 && mig.margin === 3 && mig.src, JSON.stringify(mig));

  const sw = await p2.evaluate(async () => { window.__overlay.select(window.__overlay.CUSTOM_ID); const c = new OffscreenCanvas(640, 360); c.getContext('2d').fillRect(0,0,640,360); const f = new VideoFrame(c, { timestamp: 1 }); const o = await window.__overlay.onVideoFrame({ videoFrame: f }); o.close(); return window.__overlay.renderer.mode; });
  check('software-only WebGL falls back to 2D', sw === '2d', sw);
  // 8. Turn off outside Teams
  await page.click('#btn-off');
  check('turn off clears effect', await page.evaluate(() => window.__overlay.state.selected === undefined));

  check('no page errors', errs.length === 0, errs.join(' | '));
  console.log(fails ? `\n${fails} FAILED` : '\nALL PASSED');
  await browser.close();
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(2); });
