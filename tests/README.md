# Browser tests

Playwright scripts that run the filter page in headless Chromium, with no Teams needed.

| Script | What it checks |
| --- | --- |
| `overlay.test.js` | Compositing through both Teams frame paths (VideoFrame and NV12) with the WebGL and 2D renderers, placement, green-screen auto-detection and keying, GIF animation, name banner and banner logo (SVG, PNG, left/right/above, size, bad files refused, persists across reload, remove), the overlay library (add, remove, persist across reload), "latest pick wins", migration from 1.0 storage, and the software-WebGL fallback |
| `teams-package.test.js` | The Teams app package in `teams-app/`: every icon and thumbnail the manifest names exists and is zipped by the build script, filter ids match `app.js`, thumbnails are 74x42 RGBA PNGs like Microsoft's sample, the zip on the download page matches `teams-app/` and the version it shows matches the manifest, and Chromium can draw every image. Needs no server |
| `teams-handshake.test.js` | The Teams handshake against a fake SDK: effect selection, the "Press Apply" pending note, Turn off, rejecting unknown effect ids, the diagnostics panel, and the error shown when Teams refuses the frame handler |

## Running

```sh
python3 tests/serve.py 8765 &      # serves the repo root
PORT=8765 node tests/overlay.test.js
PORT=8765 node tests/teams-handshake.test.js
node tests/teams-package.test.js
```

Needs Node and the `playwright` package with Chromium. Each script prints PASS/FAIL lines and exits non-zero on failure.

The ms-per-frame numbers it prints come from software rendering in headless Chromium, so they say little about speed on a real GPU.
