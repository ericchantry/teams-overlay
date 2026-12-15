#!/usr/bin/env sh
# Zips teams-app/ into dist/webcam-overlay-teams-app.zip for upload to Teams.
# The files must sit at the root of the zip, not inside a folder.
set -e
cd "$(dirname "$0")/.."
mkdir -p dist
rm -f dist/webcam-overlay-teams-app.zip
(cd teams-app && zip -q -X ../dist/webcam-overlay-teams-app.zip manifest.json icon-color.png icon-outline.png thumb-test.png thumb-custom.png)
echo "Built dist/webcam-overlay-teams-app.zip"
