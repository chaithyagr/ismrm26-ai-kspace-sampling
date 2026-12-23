#!/usr/bin/env bash
# Render the talk, gather the site into _site/ and password-protect every HTML page
# with staticrypt (same approach as the master_atsi course).
#
#   DECK_PASSWORD=... bash scripts/build_site.sh
#
# In CI the password comes from the repository secret DECK_PASSWORD; it is never stored in the repo.
set -euo pipefail
cd "$(dirname "$0")/.."
: "${DECK_PASSWORD:?set DECK_PASSWORD}"
# One salt for all pages, so "Remember me" on one page unlocks the other. Not a secret.
SALT="${STATICRYPT_SALT:-b7e3a91c4d2f6058e1a9c3d7f2b4e6a8}"

# 1. render
quarto render talk.qmd

# 2. gather: landing page, slides with their Quarto libs, CSS, assets, downloads
rm -rf _site _encrypted
mkdir -p _site
cp talk.html _site/slides.html
cp -r talk_files _site/
cp talk.css _site/
cp -r assets downloads _site/
cp site/index.html _site/index.html
touch _site/.nojekyll

# 3. encrypt the HTML pages, then put them back in place
PAGES="index.html slides.html"
FILES=""; for p in $PAGES; do FILES="$FILES _site/$p"; done
# shellcheck disable=SC2086
STATICRYPT_PASSWORD="$DECK_PASSWORD" npx --yes staticrypt@3.5.4 $FILES -d _encrypted \
  --salt "$SALT" --config false --short --remember 30 \
  --template-title "AI-Driven k-space Sampling · ISMRM 2026" \
  --template-instructions "This talk is password-protected." \
  --template-color-primary "#E50019" --template-color-secondary "#F2F2F2"
for p in $PAGES; do cp "_encrypted/$p" "_site/$p"; done
rm -rf _encrypted

echo "Deploy folder: _site"
