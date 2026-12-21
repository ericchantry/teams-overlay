// Checks the Teams app package in teams-app/: every file the manifest names is
// there and in the build script, filter thumbnails match the format of
// Microsoft's teams-videoapp-sample (74x42 RGBA PNG), and Chromium can draw them.
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const { chromium } = require('playwright');
let fails = 0;
const check = (n, c, x = '') => { console.log((c ? 'PASS ' : 'FAIL ') + n + (x ? '  ' + x : '')); if (!c) fails++; };
const root = path.join(__dirname, '..');
const dir = path.join(root, 'teams-app');
const manifest = JSON.parse(fs.readFileSync(path.join(dir, 'manifest.json'), 'utf8'));
const build = fs.readFileSync(path.join(root, 'scripts', 'build-teams-package.sh'), 'utf8');
const appJs = fs.readFileSync(path.join(root, 'app.js'), 'utf8');

function pngInfo(buf) {
  if (buf.slice(0, 8).toString('hex') !== '89504e470d0a1a0a') return null;
  const chunks = []; let i = 8, crcOk = true;
  while (i < buf.length) {
    const len = buf.readUInt32BE(i), type = buf.slice(i + 4, i + 8).toString('latin1');
    const crc = buf.readUInt32BE(i + 8 + len);
    if (zlib.crc32 && zlib.crc32(buf.slice(i + 4, i + 8 + len)) !== crc) crcOk = false;
    chunks.push(type); i += 12 + len;
  }
  return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20), colorType: buf[25], chunks, crcOk, trailing: i !== buf.length };
}

const filters = (manifest.meetingExtensionDefinition || {}).videoFilters || [];
const files = [manifest.icons.color, manifest.icons.outline, ...filters.map((f) => f.thumbnail)];
check('manifest names two filters', filters.length === 2);
for (const f of files) {
  check(`${f} exists in teams-app/`, fs.existsSync(path.join(dir, f)));
  check(`${f} is zipped by the build script`, build.includes(f));
}
for (const f of filters) {
  check(`filter "${f.name}" id is a GUID`, /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(f.id));
  check(`filter "${f.name}" id is handled in app.js`, appJs.includes(f.id));
  check(`filter "${f.name}" thumbnail is a relative path`, !/^[a-z]+:|^\//i.test(f.thumbnail));
  const info = pngInfo(fs.readFileSync(path.join(dir, f.thumbnail)));
  check(`${f.thumbnail} is a 74x42 RGBA PNG with sRGB`, info && info.w === 74 && info.h === 42 && info.colorType === 6 && info.chunks.includes('sRGB'),
    info ? `${info.w}x${info.h} colorType=${info.colorType} chunks=${info.chunks.join(',')}` : 'not a PNG');
  check(`${f.thumbnail} has valid chunk CRCs and no trailing bytes`, info && info.crcOk && !info.trailing);
}
const color = pngInfo(fs.readFileSync(path.join(dir, manifest.icons.color)));
const outline = pngInfo(fs.readFileSync(path.join(dir, manifest.icons.outline)));
check('color icon is 192x192', color && color.w === 192 && color.h === 192);
check('outline icon is 32x32 with alpha', outline && outline.w === 32 && outline.h === 32 && (outline.colorType === 6 || outline.chunks.includes('tRNS')));

// The download page serves download/webcam-overlay-teams-app.zip. It must hold exactly
// what teams-app/ holds now (rebuild with scripts/build-teams-package.sh), and the
// version shown on the page must match the manifest.
function readZip(buf) {
  const out = {};
  let e = buf.length - 22;
  while (e >= 0 && buf.readUInt32LE(e) !== 0x06054b50) e--;
  if (e < 0) return null;
  let p = buf.readUInt32LE(e + 16);
  for (let n = buf.readUInt16LE(e + 10); n > 0; n--) {
    const method = buf.readUInt16LE(p + 10), size = buf.readUInt32LE(p + 20);
    const nameLen = buf.readUInt16LE(p + 28), extraLen = buf.readUInt16LE(p + 30), commentLen = buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42), name = buf.slice(p + 46, p + 46 + nameLen).toString('utf8');
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.slice(start, start + size);
    out[name] = method === 8 ? zlib.inflateRawSync(raw) : raw;
    p += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}
const dlZipPath = path.join(root, 'download', 'webcam-overlay-teams-app.zip');
const dlZip = fs.existsSync(dlZipPath) ? readZip(fs.readFileSync(dlZipPath)) : null;
check('download/webcam-overlay-teams-app.zip exists and is a zip', !!dlZip);
if (dlZip) {
  const want = ['manifest.json', ...files].sort();
  check('download zip holds exactly the package files at its top level', JSON.stringify(Object.keys(dlZip).sort()) === JSON.stringify(want), Object.keys(dlZip).join(','));
  for (const f of want) {
    check(`download zip ${f} matches teams-app/ (rebuild if not)`, !!dlZip[f] && dlZip[f].equals(fs.readFileSync(path.join(dir, f))));
  }
}
check('build script copies the zip to download/', build.includes('download/webcam-overlay-teams-app.zip'));
const dlPage = fs.readFileSync(path.join(root, 'download', 'index.html'), 'utf8');
const shown = (dlPage.match(/id="package-version">([^<]+)</) || [])[1];
check('download page shows the manifest version', shown === manifest.version, `page=${shown} manifest=${manifest.version}`);
check('download page links the zip', dlPage.includes('href="webcam-overlay-teams-app.zip"'));

// Teams caches the page, so index.html must ask for the new files whenever the version changes.
const appVersion = (appJs.match(/APP_VERSION = '([^']+)'/) || [])[1];
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
for (const f of ['app.js', 'style.css']) check(`index.html loads ${f} with ?v=${appVersion}`, indexHtml.includes(`"${f}?v=${appVersion}"`));

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  for (const f of files) {
    const b64 = fs.readFileSync(path.join(dir, f)).toString('base64');
    const ok = await page.evaluate((src) => new Promise((res) => {
      const img = new Image(); img.onload = () => res(img.naturalWidth > 0); img.onerror = () => res(false); img.src = src;
    }), 'data:image/png;base64,' + b64);
    check(`Chromium draws ${f}`, ok);
  }
  await browser.close();
  console.log(fails ? `${fails} FAILED` : 'ALL PASS');
  process.exit(fails ? 1 : 0);
})();
