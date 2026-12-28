#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."

if (( $# == 0 )); then
    root=$(mktemp -d "${TMPDIR:-/tmp}/mt-marathon.XXXXXXXX")
    trap 'rm -rf "$root"' EXIT
    output="$root/mt-marathon"
elif [[ $# -eq 1 && $1 == /* ]]; then
    output=$1
else
    echo 'Usage: bash website/site.sh [/absolute/path/to/new-directory]' >&2
    exit 2
fi

mkdir "$output"
mkdir "$output/assets"
cp website/index.html website/styles.css website/main.js "$output/"
cp assets/mt-marathon-banner.webp assets/mt-marathon-results.csv "$output/assets/"

if (( $# == 0 )); then
    python3 -m http.server "${PORT:-8000}" --bind 127.0.0.1 --directory "$root" &
    server_pid=$!
    trap 'kill "$server_pid" 2>/dev/null || true; wait' INT TERM HUP
    printf 'http://127.0.0.1:%s/mt-marathon/\n' "${PORT:-8000}"
    wait "$server_pid"
fi
