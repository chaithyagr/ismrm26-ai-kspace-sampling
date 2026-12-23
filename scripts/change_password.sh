#!/usr/bin/env bash
# Change the slide password and republish. Run from your own terminal (uses your gh login).
set -euo pipefail
REPO=chaithyagr/ismrm26-ai-kspace-sampling
echo "Type the new slide password:"
gh secret set DECK_PASSWORD --repo "$REPO"
gh workflow run publish.yml --repo "$REPO"
echo "Republishing with the new password: https://github.com/$REPO/actions (live in ~2 min)"
