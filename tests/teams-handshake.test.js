const { chromium } = require('playwright');
let fails = 0;
const check = (n, c, x = '') => { console.log((c ? 'PASS ' : 'FAIL ') + n + (x ? '  ' + x : '')); if (!c) fails++; };
const fake = (throwFrames) => `
window.microsoftTeams = (() => {
  const calls = []; let effectCb = null;
  const ve = {
    EffectChangeType: { EffectChanged: 'EffectChanged', EffectDisabled: 'EffectDisabled' },
    EffectFailureReason: { InvalidEffectId: 'InvalidEffectId', InitializationFailure: 'InitializationFailure' },
    VideoFrameFormat: { NV12: 'NV12' },
    isSupported: () => true,
    registerForVideoEffect: (cb) => { effectCb = cb; },
    registerForVideoFrame: (p) => { ${throwFrames ? "throw new Error('Not supported');" : ''} window.__fake.handlers = p; },
    notifySelectedVideoEffectChanged: (type, id) => { calls.push([type, id]); window.__fake.lastCall = [type, id]; },
  };
  window.__fake = { calls, apply: (id) => effectCb(id) };
  return { version: 'fake', videoEffects: ve, app: {
    initialize: async () => {}, getContext: async () => ({ app: { host: { name: 'Teams', clientType: 'desktop' }, theme: 'dark' }, page: { frameContext: 'sidePanel' } }),
    registerOnThemeChangeHandler: () => {}, notifySuccess: () => {} } };
})();`;
(async () => {
  const browser = await chromium.launch();
  for (const throwFrames of [false, true]) {
    const ctx = await browser.newContext();
    await ctx.route('**/MicrosoftTeams.min.js*', (r) => r.fulfill({ contentType: 'text/javascript', body: fake(throwFrames) }));
    const page = await ctx.newPage();
    const errs = []; page.on('pageerror', (e) => errs.push(e.message));
    await page.goto('http://127.0.0.1:' + (process.env.PORT || 8765) + '/tests/fixtures/teams-harness.html');
    const fr = await (await page.waitForSelector('#f')).contentFrame();
    await fr.waitForFunction(() => window.__overlay && window.__overlay.state.handshake !== 'initializing' && window.__overlay.state.handshake !== 'not started');
    await fr.evaluate(() => window.__overlay.restored);
    if (throwFrames) {
      const st = await fr.textContent('#status-line');
      check('refused frame handler shows a clear error', /didn't let the filter process video/.test(st) && (await fr.getAttribute('#status-line', 'class')).includes('err'), st);
    } else {
      check('handshake ready', await fr.evaluate(() => window.__overlay.state.handshake === 'ready' && !!window.__fake.handlers));
      check('theme applied', await fr.evaluate(() => document.body.dataset.theme === 'dark'));
      await fr.click('#btn-test');
      check('pending note shown after click', await fr.isVisible('#pending'));
      check('sent EffectChanged', await fr.evaluate(() => JSON.stringify(window.__fake.lastCall) === JSON.stringify(['EffectChanged', window.__overlay.TEST_ID])));
      await fr.evaluate(() => window.__fake.apply(window.__overlay.TEST_ID));
      check('applied clears pending', !(await fr.isVisible('#pending')) && await fr.evaluate(() => window.__overlay.state.selected === window.__overlay.TEST_ID));
      const px = await fr.evaluate(async () => {
        const c = new OffscreenCanvas(1280, 720); const x = c.getContext('2d'); x.fillStyle = '#808080'; x.fillRect(0, 0, 1280, 720);
        const out = await window.__fake.handlers.videoFrameHandler({ videoFrame: new VideoFrame(c, { timestamp: 5 }) });
        const d = new OffscreenCanvas(1280, 720).getContext('2d'); d.drawImage(out, 0, 0); out.close();
        return [Array.from(d.getImageData(3, 360, 1, 1).data), Array.from(d.getImageData(640, 360, 1, 1).data)];
      });
      check('test frame border drawn via registered handler', px[0][0] !== 128 && px[1][0] === 128, JSON.stringify(px));
      await new Promise(r => setTimeout(r, 1200));
      const st = await fr.textContent('#status-line');
      check('status line shows fps', /Test frame on · \d+ fps/.test(st), st);
      await fr.click('#btn-off');
      check('sent EffectDisabled', await fr.evaluate(() => window.__fake.lastCall[0] === 'EffectDisabled'));
      await fr.evaluate(() => window.__fake.apply(undefined));
      check('off after Teams confirms', await fr.evaluate(() => window.__overlay.state.selected === undefined && document.getElementById('btn-off').getAttribute('aria-pressed') === 'true'));
      let threw = null; try { await fr.evaluate(() => window.__fake.apply('bogus')); } catch (e) { threw = e.message; }
      check('unknown effect id rejected', threw && threw.includes('InvalidEffectId'), threw);
      await fr.click('#details summary');
      const diag = await fr.textContent('#diag');
      check('diagnostics panel', diag.includes('App version1.3.0') && diag.includes('Handshakeready') && diag.includes('Frame pathVideoFrame'), diag.slice(0, 160));
    }
    check('no page errors', errs.length === 0, errs.join(' | '));
    await ctx.close();
  }
  await browser.close();
  console.log(fails ? fails + ' FAILED' : 'ALL PASSED'); process.exit(fails ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(2); });
