#!/usr/bin/env bash
# Puts together the web version in _site/ (the same steps the GitHub Pages workflow runs).
set -euo pipefail
cd "$(dirname "$0")/.."
rm -rf _site && mkdir -p _site
cp -r web/. _site/
cp tidy.py _site/
cp samples/customers_messy.xlsx _site/
touch _site/.nojekyll
echo "Built _site/ - serve it with: python -m http.server -d _site"
