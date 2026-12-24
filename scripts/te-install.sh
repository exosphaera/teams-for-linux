#!/bin/sh
# Build the fork's .deb from this checkout and install it. Run again to update.
# Everything comes from the source tree and the npm registry: nothing is
# downloaded from this repository's releases.
set -e
cd "$(dirname "$0")/.."
git pull --ff-only
# --ignore-scripts and npmRebuild=false skip recompiling cbor-extract, an
# optional accelerator whose build needs g++ 13 or newer (Electron 45's V8
# headers); the prebuilt N-API binary from its npm package is used instead.
npm ci --ignore-scripts
npm run generate-release-info
rm -f dist/*.deb
npx electron-builder --x64 -l deb --publish never -c.npmRebuild=false
sudo apt install ./dist/teams-for-linux_*_amd64.deb
