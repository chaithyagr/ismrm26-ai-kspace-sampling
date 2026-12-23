#!/usr/bin/env bash
# One-time setup, run from your own terminal (uses your gh login and GitLab SSH key).
# After this, the GitHub workflow rebuilds on every push to main.
# To change the password later:  bash scripts/change_password.sh
set -euo pipefail
cd "$(dirname "$0")"
REPO=chaithyagr/ismrm26-ai-kspace-sampling

# 1. Create the repo (no push yet, so the first workflow run already has the secret)
gh repo view "$REPO" >/dev/null 2>&1 || gh repo create "$REPO" --public \
  --description "ISMRM 2026 talk: AI-driven k-space sampling (password-protected slides)"
git remote get-url origin >/dev/null 2>&1 || git remote add origin "https://github.com/$REPO.git"

# 2. Password secret (you type it; input hidden; never stored in the repo)
echo "Type the slide password:"
gh secret set DECK_PASSWORD --repo "$REPO"

# 3. Pages served from GitHub Actions (needs admin rights, so it can't live in the workflow)
gh api -X POST "repos/$REPO/pages" -f build_type=workflow >/dev/null 2>&1 \
  || gh api -X PUT "repos/$REPO/pages" -f build_type=workflow >/dev/null

# 4. Push: this triggers the workflow, which builds, encrypts and deploys
git push -u origin main
echo "Build running: https://github.com/$REPO/actions"

# 5. Personal webpage (GitLab): add the talk and push
cd /volatile/Chaithya/Codes/personal-webpage
git push origin master

echo "Done. Talk (in ~2 min): https://chaithyagr.github.io/ismrm26-ai-kspace-sampling/"
