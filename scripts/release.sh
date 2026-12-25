#!/usr/bin/env bash
# Usage: scripts/release.sh 0.3.0
# Sets the version, runs the tests, commits, tags and pushes. GitHub Actions
# then builds the .xpi, publishes the release and updates update.json.
set -euo pipefail
cd "$(dirname "$0")/.."
version="${1:?Usage: scripts/release.sh <version, e.g. 0.3.0>}"
[[ "$version" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || { echo "Version must look like 1.2.3"; exit 1; }
[ "$(git branch --show-current)" = "main" ] || { echo "Switch to the main branch first"; exit 1; }
[ -z "$(git status --porcelain)" ] || { echo "Commit or stash your changes first"; exit 1; }
git pull --ff-only
git rev-parse "v$version" >/dev/null 2>&1 && { echo "Tag v$version already exists"; exit 1; }

node -e "
const fs = require('fs');
const p = 'addon/manifest.json';
const m = JSON.parse(fs.readFileSync(p, 'utf8'));
m.version = '$version';
fs.writeFileSync(p, JSON.stringify(m, null, '\t') + '\n');
"
node --test tests/*.test.js
git add addon/manifest.json
# The manifest may already carry this version, so there may be nothing to commit
git diff --cached --quiet || git commit -m "Release $version"
git tag "v$version"
git push origin main "v$version"
echo "Pushed v$version. Follow the build under the Actions tab on GitHub."
