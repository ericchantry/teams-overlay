# Teams Overlay (Webcam Overlay for Microsoft Teams)

A Teams video-filter app that puts a PNG, GIF or green-screen video over your outgoing camera.
Overlay files you choose stay on your computer; nothing is uploaded.

**Get it:** send people to https://ericchantry.github.io/teams-overlay/download/ to download the Teams app and follow the install steps.

The app has two parts, both in this repo:

| Part | Where | What it is |
| --- | --- | --- |
| Filter page | repo root (`index.html`, `app.js`, `style.css`, `privacy.html`, `MicrosoftTeams.min.js`) | The page Teams loads in the Video effects panel. Served by GitHub Pages at https://ericchantry.github.io/teams-overlay/ |
| Teams app package | `teams-app/` (`manifest.json`, icons, filter thumbnails) | What you zip and upload to Teams so the filters show up |

## Features

- Two filters in Teams: **Overlay test** (a test frame) and **My overlay** (your own overlay), plus a **Turn off** button.
- **Overlay library:** keep several overlays and switch with one click. Add files with the picker or by dropping them on the panel.
- Overlay a PNG, GIF, animated WebP/APNG, JPEG, MP4, WebM or MOV file. Videos loop silently.
- **Name banner:** type your name and title and get a lower-third banner in one of four styles, no image needed. You can add a logo (PNG, JPG, WebP or SVG) and choose whether it sits left of, right of or above your name, and how big it is.
- **Banner on top of an overlay:** each file overlay can carry one of your name banners, so a logo or frame and your name show together.
- **Layout preview:** a small picture shows where everything sits. Drag an overlay or banner to move it (it snaps to the middle), or use the arrow keys.
- Placement: stretch, fit inside, fill and crop, a corner or edge (top/bottom left, center, right) with size and margin sliders, or free. New files start with a placement that suits their shape.
- **Duplicate** an overlay to make a variant, and **Undo** a removal.
- Opacity control.
- Green-screen removal: the key color is detected automatically when you add a video, you can click the screen color in a preview to pick it, and similarity and edge softness are adjustable.
- GPU (WebGL2) compositing, with an automatic fallback to a 2D canvas when only software WebGL is available or frames are slow.
- In a meeting, the panel tells you to press **Apply** in Teams after you pick an effect.
- **Status and diagnostics** shows the app and SDK versions, which frame path Teams uses, camera size, renderer, frame rate and errors, with a Copy button for bug reports.
- "Preview in this browser" mode to try overlays with your webcam outside Teams.

Your own preview in Teams is mirrored, so text in an overlay looks backwards to you. Everyone else sees it the right way round.

## Hosting (GitHub Pages)

1. In the repo, go to **Settings > Pages**.
2. Set **Source** to *Deploy from a branch*, branch `main`, folder `/ (root)`.
3. The page is served at `https://<user>.github.io/teams-overlay/`.

`.nojekyll` is there so Pages serves the files as-is.

If you host it somewhere else, update these fields in `teams-app/manifest.json` to match:
`developer.websiteUrl`, `developer.privacyUrl`, `developer.termsOfUseUrl`, `validDomains`, and
`meetingExtensionDefinition.videoFiltersConfigurationUrl`.

## Building the Teams app package

```sh
./scripts/build-teams-package.sh
```

This writes `dist/webcam-overlay-teams-app.zip` and copies it to `download/webcam-overlay-teams-app.zip`, which the [download page](https://ericchantry.github.io/teams-overlay/download/) serves. Commit the copy in `download/` whenever `teams-app/` changes, and update the version shown in `download/index.html` (`id="package-version"`) to match the manifest. `tests/teams-package.test.js` fails if either is out of date. The manifest and images must be at the top level of the zip, not inside a folder. To do it by hand, select the five files inside `teams-app/` and zip them directly.

When you change the manifest or any image in `teams-app/`, bump `version` (for example `1.0.1` to `1.0.2`) so Teams picks up the update.

Filter thumbnails are 74x42 RGBA PNGs, the same size and format as Microsoft's [teams-videoapp-sample](https://github.com/microsoft/teams-videoapp-sample/tree/main/manifest). `tests/teams-package.test.js` checks this.

## Installing in Teams

The [download page](https://ericchantry.github.io/teams-overlay/download/) has the same steps written for people who aren't developers.

1. Make sure your Teams account is allowed to upload custom apps. In a work or school tenant an admin may need to allow it ([Manage custom app policies](https://learn.microsoft.com/en-us/microsoftteams/upload-custom-apps)).
2. Video filter apps use the developer preview manifest, so you may need to turn on [Public developer preview](https://learn.microsoft.com/en-us/microsoftteams/platform/resources/dev-preview/developer-preview-intro) in Teams.
3. In Teams, open **Apps > Manage your apps > Upload an app > Upload a custom app**, and pick `webcam-overlay-teams-app.zip` ([Upload your custom app](https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/deploy-and-publish/apps-upload)).
4. Join or start a meeting, open **Video effects**, and pick **Overlay test** or **My overlay**.
5. With **My overlay** selected, choose your file and adjust placement, opacity and green-screen settings in the panel.

### Updating the package

To replace an installed copy, upload the new zip the same way (**Apps > Manage your apps > Upload an app > Upload a custom app**). If Teams offers **Update** or **Replace**, take it. If the filter tile in **Video effects** still shows a broken image, remove the app (**Apps > Manage your apps**, find Webcam Overlay, **...** > **Remove**), fully quit Teams from the tray icon, open it again and upload the zip. Neither step needs admin rights on the laptop.

## Trying it without Teams

Open https://ericchantry.github.io/teams-overlay/ in a normal browser and use **Preview in this browser**.

## Releasing a change

Bump `APP_VERSION` in `app.js` and the `?v=` query strings in `index.html` together. That makes Teams and the GitHub Pages cache load the new code, and the version shows under **Status and diagnostics** so you can confirm it.

## Tests

`npm install`, `npx playwright install chromium`, then `npm test`. GitHub runs the same tests on every pull request. See [tests/README.md](tests/README.md).

## License

MIT, see [LICENSE](LICENSE).
