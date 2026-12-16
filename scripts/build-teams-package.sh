#!/usr/bin/env sh
# Zips teams-app/ into dist/webcam-overlay-teams-app.zip for upload to Teams,
# and copies it to download/ so the GitHub Pages download page serves it.
# The files must sit at the root of the zip, not inside a folder.
set -e
cd "$(dirname "$0")/.."
mkdir -p dist download
rm -f dist/webcam-overlay-teams-app.zip
(cd teams-app && zip -q -X ../dist/webcam-overlay-teams-app.zip manifest.json icon-color.png icon-outline.png thumb-test.png thumb-custom.png)
cp dist/webcam-overlay-teams-app.zip download/webcam-overlay-teams-app.zip
echo "Built dist/webcam-overlay-teams-app.zip and copied it to download/"
