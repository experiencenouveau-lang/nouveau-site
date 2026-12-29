#!/usr/bin/env bash
# Puts the website together when Cloudflare Pages deploys it (council Reviews 22 and 23, approved 29 Dec 2026).
#   1. The app: the build named in app-source.txt is fetched from nouveau-app into /app/.
#      main uses app-live (built from the app's release branch); a preview names an app-preview-* build.
#   2. Pages from the content-data snapshot: not built yet (the generator starts with the February book page).
#   3. Sitemap: still kept by hand in sitemap.xml until the generator exists.
# If anything fails the build stops, so the live site keeps its last good version and never ships without the app.
set -euo pipefail
cd "$(dirname "$0")/.."

LIVE_ID="AKfycbzKDMGCG0GwRc_ql7lI3rtB5hRdDd1UUR1Y4uxx65oL_WmMrgIN527SpT4FGCQPa2XA"
TEST_ID="AKfycbyHqyNiN8V2MnDRMbAQAFdnoxeKtlfJMYnVF7j6ifou-Q0Bd7Isu1qQGAOSqIKAFzFpPA"

SRC="$(tr -d ' \r\n' < app-source.txt)"
case "$SRC" in
  app-live|app-preview-[A-Za-z0-9]*) ;;
  *) echo "app-source.txt names '$SRC', which is not an app build branch." >&2; exit 1 ;;
esac

rm -rf app.tmp && mkdir app.tmp
curl -fsSL --retry 3 --retry-delay 5 --max-time 90 \
  "https://codeload.github.com/experiencenouveau-lang/nouveau-app/tar.gz/refs/heads/$SRC" \
  | tar -xz --strip-components=1 -C app.tmp

for f in index.html sw.js manifest.webmanifest BUILD_SOURCE; do
  [ -f "app.tmp/$f" ] || { echo "The app build $SRC is missing $f." >&2; exit 1; }
done

# The live site must carry the live app; a preview must never point at the live script.
if [ "$SRC" = "app-live" ]; then
  if grep -q 'PREVIEW-BANNER' app.tmp/index.html || grep -rqs "$TEST_ID" app.tmp/assets; then
    echo "app-live looks like a preview build: stopping." >&2; exit 1
  fi
else
  if grep -rqs "$LIVE_ID" app.tmp/assets; then
    echo "$SRC uses the live script: a preview must not. Stopping." >&2; exit 1
  fi
fi

rm -rf app && mv app.tmp app
echo "App: $SRC, $(cat app/BUILD_SOURCE)"
