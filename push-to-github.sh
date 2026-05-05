#!/usr/bin/env bash
# Initialize the MLOPS repo, commit everything (respecting .gitignore),
# and push to git@github.com:fbenites/ml_ops_template.git over SSH.
#
# Run from WSL (where your SSH key is configured):
#   cd "/mnt/c/Users/fernando.benites/OneDrive - OST/Projekte/SFS/MLOPS"
#   bash push-to-github.sh

set -euo pipefail

REMOTE_URL="git@github.com:fbenites/ml_ops_template.git"
REPO_SLUG="fbenites/ml_ops_template"
COMMIT_MSG="Initial commit: MLOps demo stack (mlflow + airflow + minio + serving + dashboard)"

cd "$(dirname "$0")"
echo "[+] Working directory: $(pwd)"

# 1. Verify SSH access to GitHub up front so we fail loudly here, not later.
echo "[+] Checking GitHub SSH auth..."
ssh_out=$(ssh -vvv -T -o BatchMode=yes -o StrictHostKeyChecking=accept-new git@github.com 2>&1 || true)
if ! grep -q "successfully authenticated" <<<"$ssh_out"; then
    echo "[!] SSH to github.com did not authenticate. Output:"
    echo "$ssh_out"
    echo "[!] Fix: ensure ~/.ssh/id_* is loaded and the public key is added to your GitHub account."
    exit 1
fi
echo "[+] SSH OK."

# 2. Init repo if needed (default branch: main).
if [ ! -d .git ]; then
    echo "[+] git init -b main"
    git init -b main
else
    echo "[+] .git already exists, reusing."
fi

# 3. Stage and commit (only if there's something to commit).
git add -A
if git diff --cached --quiet; then
    echo "[+] Nothing new to commit."
else
    echo "[+] Creating commit."
    git commit -m "$COMMIT_MSG

Co-Authored-By: Claude Opus 4.7 (1M context) <noreply@anthropic.com>"
fi

# 4. Ensure the remote exists on GitHub. Use gh if available; otherwise
#    fall back to assuming the user already created it via the website.
if command -v gh >/dev/null 2>&1; then
    if ! gh repo view "$REPO_SLUG" >/dev/null 2>&1; then
        echo "[+] Creating GitHub repo $REPO_SLUG (public)..."
        gh repo create "$REPO_SLUG" --public --description "MLOps demo: MLflow + Airflow + MinIO + FastAPI + Streamlit"
    else
        echo "[+] GitHub repo $REPO_SLUG already exists."
    fi
else
    echo "[!] 'gh' not found; assuming the repo already exists on GitHub."
fi

# 5. Wire the SSH remote and push.
if git remote get-url origin >/dev/null 2>&1; then
    current=$(git remote get-url origin)
    if [ "$current" != "$REMOTE_URL" ]; then
        echo "[+] Updating origin: $current -> $REMOTE_URL"
        git remote set-url origin "$REMOTE_URL"
    fi
else
    echo "[+] Adding origin -> $REMOTE_URL"
    git remote add origin "$REMOTE_URL"
fi

echo "[+] Pushing to origin/main..."
git push -u origin main
echo "[+] Done. Repo: https://github.com/$REPO_SLUG"
