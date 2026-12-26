#!/usr/bin/env bash
set -eu
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
cd "$tmp"
git init -q -b main
git config user.name 'Learning demo (AI)'
git config user.email 'demo@example.invalid'
echo 'csv_encoding=UTF-8' > config.txt
git add config.txt
git commit -qm 'base: CSV contract'
git switch -qc feature/a
echo 'csv_encoding=UTF-8 BOM' > config.txt
git commit -qam 'change: add BOM'
git switch -qc feature/b main
echo 'csv_encoding=CP1251' > config.txt
git commit -qam 'change: legacy encoding'
echo '$ git merge feature/a'
if git merge feature/a; then echo 'Unexpected: merge succeeded'; exit 1; fi
echo '$ git status --short'; git status --short
echo '$ cat config.txt'; cat config.txt
echo '$ printf "csv_encoding=UTF-8" > config.txt'
echo 'csv_encoding=UTF-8' > config.txt
git add config.txt
git commit -m 'resolve: preserve UTF-8 per FR-09'
echo '$ git log --graph --oneline --all'; git log --graph --oneline --all
echo '$ cat config.txt'; cat config.txt
