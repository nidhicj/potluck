#!/bin/sh
# Publish the edited page (live ~1 min later). Dishes live in your Google Sheet, never in this repo.
set -e
cd "$(dirname "$0")"
git add index.html
git commit -m "${1:-Update page}" || { echo "Nothing changed."; exit 0; }
git pull --rebase -q
git push -q
echo "Published."
