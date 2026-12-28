#!/usr/bin/env bash
# Reads tag names on stdin and prints the next v0.0.8-activescott.N, N being
# one more than the highest N among them.
set -euo pipefail

prefix='v0.0.8-activescott.'
last=$(grep -E "^${prefix//./\\.}[0-9]+\$" | sed "s/^${prefix//./\\.}//" | sort -n | tail -n 1 || true)

if [ -z "$last" ]; then
  echo "no ${prefix}N tag found to count from" >&2
  exit 1
fi

echo "${prefix}$((last + 1))"
