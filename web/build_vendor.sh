#!/usr/bin/env bash
# Rebuilds web/vendor/anthropic-sdk.mjs: the official Anthropic SDK as ONE browser file, so the
# worksheets page (web/worksheets.html) loads nothing from a third-party server next to the API key.
# Run it only to move to a newer SDK: change SDK_VERSION, run, then `node web/worksheets_e2e_test.js`.
# Needs Node + npm (build time only; the site itself needs neither).
set -euo pipefail
SDK_VERSION="1.20.0"
ESBUILD_VERSION="0.25.12"

HERE="$(cd "$(dirname "$0")" && pwd)"
WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT
cd "$WORK"
npm init -y > /dev/null
npm install --silent --no-audit --no-fund "@anthropic-ai/sdk@$SDK_VERSION" "esbuild@$ESBUILD_VERSION"
echo 'export { default } from "@anthropic-ai/sdk"; export * from "@anthropic-ai/sdk";' > entry.mjs
npx esbuild entry.mjs --bundle --format=esm --platform=browser --target=es2022 --minify \
    --legal-comments=none \
    --banner:js="/* @anthropic-ai/sdk $SDK_VERSION (MIT License, Anthropic PBC), bundled by web/build_vendor.sh. Generated: do not edit. */" \
    --outfile="$HERE/vendor/anthropic-sdk.mjs"
echo "✓ web/vendor/anthropic-sdk.mjs  (@anthropic-ai/sdk $SDK_VERSION)"
