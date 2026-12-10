#!/usr/bin/env bash
# Packages addon/ into build/word-collections-<version>.xpi
set -euo pipefail
cd "$(dirname "$0")/.."
version=$(node -p "require('./addon/manifest.json').version")
mkdir -p build
out="build/word-collections-${version}.xpi"
rm -f "$out"
(cd addon && zip -qr -X "../$out" . -x '.*')
echo "$out"
