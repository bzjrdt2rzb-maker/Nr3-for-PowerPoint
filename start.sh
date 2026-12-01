#!/usr/bin/env sh
cd "$(dirname "$0")" || exit 1
if ! command -v node >/dev/null 2>&1; then
  echo "Node.js wurde nicht gefunden. Bitte installieren: https://nodejs.org"
  exit 1
fi
OPEN_BROWSER=1 exec node server.js
