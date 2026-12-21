// Runs every tests/*.test.js side by side against one local server: npm test
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const PORT = process.env.PORT || '8765';
const server = spawn('python3', [path.join(__dirname, 'serve.py'), PORT], { stdio: 'inherit' });

async function waitForServer() {
  for (let i = 0; i < 50; i++) {
    if (server.exitCode !== null) throw new Error('The test server stopped. Is port ' + PORT + ' in use?');
    try { await fetch('http://127.0.0.1:' + PORT + '/index.html'); return; } catch { await new Promise((r) => setTimeout(r, 100)); }
  }
  throw new Error('The test server did not start');
}

function run(file) {
  return new Promise((resolve) => {
    let out = '';
    const p = spawn(process.execPath, [path.join(__dirname, file)], { env: { ...process.env, PORT } });
    p.stdout.on('data', (d) => { out += d; });
    p.stderr.on('data', (d) => { out += d; });
    p.on('close', (code) => { console.log('\n=== ' + file + (code ? ' FAILED' : ' passed') + '\n' + out.trim()); resolve(code === 0); });
  });
}

(async () => {
  let ok = false;
  try {
    await waitForServer();
    const files = fs.readdirSync(__dirname).filter((f) => f.endsWith('.test.js'));
    ok = (await Promise.all(files.map(run))).every(Boolean);
  } catch (e) { console.error(e.message); }
  server.kill();
  console.log(ok ? '\nEvery test file passed' : '\nTests failed');
  process.exit(ok ? 0 : 1);
})();
