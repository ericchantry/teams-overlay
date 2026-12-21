// Layout preview and dragging, banner on top of an overlay, undo, duplicate, visible errors,
// soft-edge blending and storage clean-up. See overlay.test.js for the compositor basics.
const { chromium } = require('playwright');
const path = require('path');
const BASE = 'http://127.0.0.1:' + (process.env.PORT || 8765) + '/';
const A = path.join(__dirname, 'fixtures') + '/';
let fails = 0;
const check = (name, cond, extra = '') => { console.log((cond ? 'PASS ' : 'FAIL ') + name + (extra ? '  ' + extra : '')); if (!cond) fails++; };
const near = (a, b, tol = 4) => Math.abs(a - b) <= tol;

(async () => {
  const browser = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--autoplay-policy=no-user-gesture-required', '--use-fake-device-for-media-stream', '--use-fake-ui-for-media-stream'] });
  const page = await (await browser.newContext({ viewport: { width: 420, height: 1100 } })).newPage();
  const errs = [];
  page.on('pageerror', (e) => errs.push(e.message));
  const open = async () => {
    await page.goto(BASE);
    await page.waitForFunction(() => window.__overlay);
    await page.evaluate(() => window.__overlay.restored);
    await page.evaluate(() => {
      window.T = {
        // One gray camera frame through the VideoFrame path; returns the pixels at pts.
        async frame(pts, W = 1280, H = 720) {
          const c = new OffscreenCanvas(W, H), x = c.getContext('2d'); x.fillStyle = '#808080'; x.fillRect(0, 0, W, H);
          const out = await window.__overlay.onVideoFrame({ videoFrame: new VideoFrame(c, { timestamp: 1 }) });
          x.drawImage(out, 0, 0); out.close();
          return pts.map(([a, b]) => Array.from(x.getImageData(a, b, 1, 1).data).slice(0, 3));
        },
        // Luma of one gray camera frame through the NV12 path.
        nv12(pts, W = 1280, H = 720) {
          const buf = new Uint8ClampedArray(W * H * 3 / 2).fill(128);
          window.__overlay.onVideoBuffer({ width: W, height: H, lumaStride: W, chromaStride: W, videoFrameBuffer: buf }, () => {});
          return pts.map(([a, b]) => buf[b * W + a]);
        },
        // Draws a PNG file: draw(ctx) on a transparent w x h canvas.
        async png(name, w, h, draw) {
          const c = new OffscreenCanvas(w, h); draw(c.getContext('2d'));
          return new File([await c.convertToBlob({ type: 'image/png' })], name, { type: 'image/png' });
        },
        active() { const s = window.__overlay.state; return s.items.find((i) => i.id === s.activeId); },
        async keys() {
          const db = await new Promise((ok) => { const r = indexedDB.open('teams-overlay', 1); r.onsuccess = () => ok(r.result); });
          const keys = await new Promise((ok) => { const r = db.transaction('kv').objectStore('kv').getAllKeys(); r.onsuccess = () => ok(r.result); });
          db.close(); return keys;
        },
      };
    });
  };
  await open();

  // 1. Errors are visible, not only in the log
  await page.setInputFiles('#file', { name: 'notes.txt', mimeType: 'text/plain', buffer: Buffer.from('x') });
  await page.waitForSelector('#notice:not([hidden])');
  check('unsupported file shows a message', /notes\.txt.*PNG/.test(await page.textContent('#notice-text')), await page.textContent('#notice-text'));
  check('a failed file does not switch the effect on', await page.evaluate(() => window.__overlay.state.selected === undefined));
  await page.click('#notice-close');
  check('message can be dismissed', await page.isHidden('#notice'));

  // 2. Half-transparent and soft-edged pictures blend the same in every renderer
  await page.evaluate(async () => window.__overlay.addFiles([await T.png('glass.png', 1280, 720, (x) => {
    x.fillStyle = 'rgba(255,255,255,0.5)'; x.fillRect(0, 0, 640, 720);
    x.fillStyle = '#fff'; x.beginPath(); x.arc(960, 360, 200, 0, 7); x.fill();
  })]));
  for (const mode of ['webgl', '2d']) {
    const r = await page.evaluate(async (m) => {
      window.__overlay.useRenderer(m);
      const [glass] = await T.frame([[300, 300]]);
      const [y] = T.nv12([[300, 300]]);
      window.__overlay.updateSettings({ fit: 'bc', size: 37, margin: 0 });
      const row = await T.frame(Array.from({ length: 300 }, (_, i) => [640 + i, 620]));
      window.__overlay.updateSettings({ fit: 'fill' });
      return { glass, y, darkest: Math.min(...row.map((p) => p[0])) };
    }, mode);
    check(`[${mode}] 50% white over gray is light gray`, near(r.glass[0], 192), JSON.stringify(r.glass));
    check(`[${mode}] same through NV12`, near(r.y, 182, 5), String(r.y));
    check(`[${mode}] no dark fringe on a white shape`, r.darkest >= 126, String(r.darkest));
  }

  // 3. Starting placement follows the shape of the file
  const fits = await page.evaluate(async () => {
    const out = {};
    for (const [n, w, h] of [['frame', 1920, 1080], ['logo', 400, 400], ['tall', 200, 800], ['slide', 1600, 1200]]) {
      await window.__overlay.addFiles([await T.png(n + '.png', w, h, (x) => { x.fillStyle = '#00f'; x.fillRect(0, 0, w, h); })]);
      const s = T.active().settings; out[n] = [s.fit, s.size];
      await window.__overlay.removeItem(T.active().id);
    }
    return out;
  });
  check('16:9 fills, logos go to a corner, 4:3 fits inside', fits.frame[0] === 'fill' && fits.logo[0] === 'br' && fits.logo[1] === 20 && fits.tall[0] === 'br' && fits.tall[1] === 5 && fits.slide[0] === 'contain', JSON.stringify(fits));

  // 4. Name banner on top of an overlay, in both frame paths and renderers
  await page.evaluate(async () => { // a solid red full-frame overlay
    await window.__overlay.addFiles([await T.png('red.png', 1280, 720, (x) => { x.fillStyle = '#f00'; x.fillRect(0, 0, 1280, 720); })]);
  });
  await page.click('#add-banner');
  await page.fill('#banner-name', 'Alex Example');
  await page.selectOption('#banner-style', 'light');
  check('banner picker is only for file overlays', await page.isHidden('#with-banner-row'));
  await page.click('.lib-pick[title="red"]');
  await page.selectOption('#with-banner', { label: 'Alex Example' });
  await page.waitForFunction(() => window.__overlay.state.companion && window.__overlay.state.sourceFor === T.active().id);
  // The banner is 4% in from the bottom left: about x 51 to 330, y 589 to 669. Sample the empty strip above the name.
  for (const mode of ['webgl', '2d']) {
    const r = await page.evaluate(async (m) => {
      window.__overlay.useRenderer(m);
      const pts = [[120, 597], [1000, 200]];
      return { rgb: await T.frame(pts), y: T.nv12(pts) };
    }, mode);
    check(`[${mode}] banner on top of overlay`, r.rgb[0][1] > 220 && r.rgb[1][0] > 240 && r.rgb[1][1] < 15, JSON.stringify(r.rgb));
    check(`[${mode}] banner on top of overlay, NV12`, r.y[0] > 210 && near(r.y[1], 82), JSON.stringify(r.y));
  }
  await page.waitForTimeout(400);
  await open();
  await page.evaluate(() => window.__overlay.select(window.__overlay.CUSTOM_ID));
  check('banner choice survives a reload', await page.evaluate(() => !!window.__overlay.state.companion && T.active().name === 'red'));

  // 5. Dragging in the layout preview
  await page.waitForTimeout(300);
  check('full-frame overlay says why it cannot move', /fills the picture/.test(await page.textContent('#stage-hint')));
  const dragTo = async (from, to) => {
    const box = await page.locator('#stage').boundingBox(); // it moves down as the library grows
    const at = (fx, fy) => [box.x + box.width * fx, box.y + box.height * fy];
    await page.mouse.move(...at(...from)); await page.mouse.down(); await page.mouse.move(...at(...to), { steps: 6 }); await page.mouse.up();
  };
  await dragTo([0.1, 0.89], [0.1, 0.5]); // the banner on top of it
  const b1 = await page.evaluate(() => { const s = window.__overlay.state; return { b: s.items.find((i) => i.kind === 'banner').settings, red: T.active().settings.fit }; });
  check('dragging the banner on top moves only the banner', b1.b.fit === 'free' && b1.b.y > 40 && b1.b.y < 60 && b1.red === 'fill', JSON.stringify([b1.b.fit, b1.b.x, b1.b.y, b1.red]));

  await page.setInputFiles('#file', A + 'half-red.png'); // 2:1, starts bottom right at 20%
  await page.waitForFunction(() => T.active().name === 'half-red' && window.__overlay.state.sourceFor === T.active().id);
  await dragTo([0.87, 0.85], [-0.5, -0.5]);
  const p1 = await page.evaluate(async () => ({ s: T.active().settings, px: await T.frame([[20, 20], [1200, 650]]) }));
  check('drag to the top left corner, kept inside the picture', p1.s.fit === 'free' && p1.s.x === 0 && p1.s.y === 0 && p1.px[0][0] > 240 && p1.px[1][0] === 128, JSON.stringify(p1));
  check('placement list shows the dragged spot, margin hidden', (await page.inputValue('#fit')) === 'free' && await page.isHidden('#margin-row'));
  await dragTo([0.1, 0.08], [0.505, 0.4]);
  check('snaps to the middle', await page.evaluate(() => { const s = T.active().settings; return s.fit === 'free' && s.y > 20 && Math.abs(s.x - 50) < 0.01; }));
  await page.focus('#stage');
  await page.keyboard.press('ArrowRight');
  const nudged = await page.evaluate(() => T.active().settings.x);
  check('arrow keys nudge it', nudged > 50.5 && nudged < 53, String(nudged));

  // 6. Duplicate, remove, undo
  await page.click('#duplicate');
  await page.waitForFunction(() => T.active().name === 'half-red copy' && window.__overlay.state.sourceFor === T.active().id);
  const copyId = await page.evaluate(() => T.active().id);
  check('duplicate has its own file and settings', (await page.evaluate(() => T.keys())).includes('blob:' + copyId) && await page.evaluate((x) => { const o = window.__overlay; o.updateSettings({ size: 11 }); return o.state.items.find((i) => i.name === 'half-red').settings.size !== 11; }));
  await page.focus('.lib-item[data-id="' + copyId + '"] .lib-remove');
  await page.keyboard.press('Enter');
  await page.waitForSelector('#notice-action:not([hidden])');
  await page.waitForFunction((id) => !window.__overlay.state.items.some((i) => i.id === id) && window.__overlay.state.source, copyId);
  check('keyboard focus stays in the library after a removal', await page.evaluate(() => !!document.activeElement.closest('#library')));
  await page.click('#notice-action');
  await page.waitForFunction((id) => window.__overlay.state.activeId === id && window.__overlay.state.sourceFor === id, copyId);
  check('undo brings it back with its settings', await page.evaluate(() => T.active().settings.size === 11));

  // 7. Left-over files are cleaned up; files in use are kept
  const gc = await page.evaluate(async (id) => {
    const db = await new Promise((ok) => { const r = indexedDB.open('teams-overlay', 1); r.onsuccess = () => ok(r.result); });
    await new Promise((ok) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').put(new Blob(['x']), 'blob:orphan'); tx.oncomplete = ok; }); db.close();
    await window.__overlay.removeItem(id); // still undoable, so its file must survive
    await window.__overlay.cleanStorage();
    const keys = await T.keys();
    await window.__overlay.undoRemove();
    return { orphan: keys.includes('blob:orphan'), undoable: keys.includes('blob:' + id), files: keys.filter((k) => k.startsWith('blob:')).length };
  }, copyId);
  check('storage clean-up removes only unused files', !gc.orphan && gc.undoable && gc.files >= 3, JSON.stringify(gc));

  // 8. A bad file must not cancel an overlay that is still loading
  const race = await page.evaluate(async () => {
    const o = window.__overlay, target = o.state.items.find((i) => i.name === 'red');
    const loading = o.activate(target.id);
    await Promise.all([loading, o.addFiles([new File(['x'], 'bad.txt', { type: 'text/plain' })])]);
    return o.state.sourceFor === target.id && o.state.activeId === target.id && !!o.state.source;
  });
  check('a bad file does not cancel an overlay that is loading', race);

  // 9. An edit made just before the panel closes is saved
  await page.evaluate(() => window.__overlay.updateSettings({ opacity: 42 }));
  await open();
  check('last edit saved when the panel closes at once', await page.evaluate(() => T.active().settings.opacity === 42));

  // 10. A looping video never blinks out, even while the browser jumps back to its start
  await page.setInputFiles('#file', A + 'greenscreen.webm');
  await page.waitForFunction(() => T.active().name === 'greenscreen' && window.__overlay.state.sourceFor === T.active().id);
  const loop = await page.evaluate(async () => {
    window.__overlay.useRenderer('2d');
    const el = window.__overlay.state.source.el;
    let loops = 0, gaps = 0, missed = 0, last = 0;
    const end = performance.now() + 15000;
    while (performance.now() < end && (loops < 5 || !gaps)) {
      if (el.currentTime < last) loops++;
      last = el.currentTime;
      if (el.readyState < 2) gaps++;
      const [p] = await T.frame([[160, 90]], 320, 180);
      if (near128(p)) missed++;
      await new Promise((r) => setTimeout(r, 5));
    }
    function near128(p) { return p.every((v) => Math.abs(v - 128) < 6); }
    return { loops, gaps, missed };
  });
  check('looping video never blinks out', loop.loops >= 5 && loop.missed === 0, JSON.stringify(loop));

  // 11. Browser preview starts and stops
  await page.click('#btn-preview');
  await page.waitForFunction(() => document.getElementById('btn-preview').textContent === 'Stop preview');
  await page.waitForFunction(() => window.__overlay.state.fps > 0);
  await page.click('#btn-preview');
  check('preview stops', await page.isHidden('#preview') && (await page.textContent('#btn-preview')) === 'Preview in this browser');

  check('no page errors', errs.length === 0, errs.join(' | '));
  console.log(fails ? `\n${fails} FAILED` : '\nALL PASSED');
  await browser.close();
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(2); });
