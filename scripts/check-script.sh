#!/usr/bin/env bash
# Delivery check: node --check (syntax) + eslint no-undef (real bugs like the
# "openB is not defined" block-scoping bug, Project Pipeline v1208) on a tool's
# inline <script> block.
#
# A tool's own `window.foo = ...` assignments (common in this repo to expose a
# function across <script> blocks or for later `typeof window.foo` checks) make
# `foo` a real global the moment that line runs, but ESLint can't see that — so
# this script finds every `window.X = ` in the file first and declares those X
# as known globals before linting, same as eslint.config.js already does for
# lib/*.js and CDN globals (SherpaAuth, d3, msal, ...). That keeps this check
# about catching real bugs, not flagging this repo's own working patterns.
#
# Usage: scripts/check-script.sh <tool.html>

set -euo pipefail
cd "$(dirname "$0")/.."

FILE="${1:?Usage: scripts/check-script.sh <tool.html>}"
TMP=".tmp-eslint-check.js"
trap 'rm -f "$TMP"' EXIT

python3 - "$FILE" "$TMP" <<'PYEOF'
import re, sys
src = open(sys.argv[1]).read()
# A page can carry several inline <script> blocks (e.g. one early for
# pre-auth setup, one later for the app itself) alongside <script src=...>
# tags for libraries, and non-JS <script type="application/json"> data
# blocks or templates — only real inline JS (no src=, and no non-JS type=)
# is this page's own code, concatenated in document order, the rest skipped.
def is_js(tag):
    tag = tag or ''
    if 'src=' in tag:
        return False
    m = re.search(r'type\s*=\s*["\']([^"\']*)["\']', tag)
    if not m:
        return True
    t = m.group(1).strip().lower()
    return t in ('', 'text/javascript', 'application/javascript', 'module')
blocks = [b for tag, b in re.findall(r'<script(\s[^>]*)?>(.*?)</script>', src, re.S) if is_js(tag)]
if not blocks:
    sys.exit(f"No inline <script>...</script> block found in {sys.argv[1]}")
body = '\n'.join(blocks)
win_globals = sorted(set(re.findall(r'window\.([A-Za-z_$][A-Za-z0-9_$]*)\s*=(?!=)', body)))
header = ('/* global ' + ', '.join(win_globals) + ' */\n') if win_globals else ''
open(sys.argv[2], 'w').write(header + body)
PYEOF

echo "== node --check ($FILE) =="
node --check "$TMP"

echo "== eslint no-undef ($FILE) =="
eslint --config eslint.config.js "$TMP"

echo "OK — $FILE"
