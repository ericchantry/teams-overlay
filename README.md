# Teams Overlay (Webcam Overlay for Microsoft Teams)

A Teams video-filter app that puts a PNG, GIF or green-screen video over your outgoing camera.
Overlay files you choose stay on your computer; nothing is uploaded.

The app has two parts, both in this repo:

| Part | Where | What it is |
| --- | --- | --- |
| Filter page | repo root (`index.html`, `app.js`, `style.css`, `privacy.html`, `MicrosoftTeams.min.js`) | The page Teams loads in the Video effects panel. Served by GitHub Pages at https://ericchantry.github.io/teams-overlay/ |
| Teams app package | `teams-app/` (`manifest.json`, icons, filter thumbnails) | What you zip and upload to Teams so the filters show up |

## Features

- Two filters in Teams: **Overlay test** (a test frame) and **My overlay** (your own file).
- Overlay a PNG, GIF, WebP, JPEG, MP4, WebM or MOV file. Videos loop silently.
- Placement: stretch, fit inside, fill and crop, or a corner (with a size slider).
- Opacity control.
- Green-screen removal with key color, similarity and edge softness.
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

This writes `dist/webcam-overlay-teams-app.zip`. The manifest and images must be at the top level of the zip, not inside a folder. To do it by hand, select the five files inside `teams-app/` and zip them directly.

When you change the manifest, bump `version` (for example `1.0.0` to `1.0.1`) so Teams picks up the update.

## Installing in Teams

1. Make sure your Teams account is allowed to upload custom apps. In a work or school tenant an admin may need to allow it ([Manage custom app policies](https://learn.microsoft.com/en-us/microsoftteams/upload-custom-apps)).
2. Video filter apps use the developer preview manifest, so you may need to turn on [Public developer preview](https://learn.microsoft.com/en-us/microsoftteams/platform/resources/dev-preview/developer-preview-intro) in Teams.
3. In Teams, open **Apps > Manage your apps > Upload an app > Upload a custom app**, and pick `webcam-overlay-teams-app.zip` ([Upload your custom app](https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/deploy-and-publish/apps-upload)).
4. Join or start a meeting, open **Video effects**, and pick **Overlay test** or **My overlay**.
5. With **My overlay** selected, choose your file and adjust placement, opacity and green-screen settings in the panel.

## Trying it without Teams

Open https://ericchantry.github.io/teams-overlay/ in a normal browser and use **Preview in this browser**.

## License

MIT, see [LICENSE](LICENSE).
