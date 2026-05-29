#!/bin/bash
# SessionStart hook for Claude Code on the web.
#
# Installs the dev tooling (test runner deps + ESLint) so that `npm test`
# and `npm run lint` work in remote sessions. The container filesystem is
# cached after this hook completes, so installs are only slow on the first
# session.
#
# Runs synchronously (no "async" output) so dependencies are guaranteed to
# be present before the agent starts working.
set -euo pipefail

# Only run in the remote (Claude Code on the web) environment. Local
# machines manage their own dependencies.
if [ "${CLAUDE_CODE_REMOTE:-}" != "true" ]; then
  exit 0
fi

cd "$CLAUDE_PROJECT_DIR"

# Idempotent: npm install is a no-op when node_modules is already in sync
# with package-lock.json, and benefits from the cached container state.
if [ -f package.json ]; then
  echo "[session-start] Installing npm dev dependencies..."
  npm install --no-audit --no-fund
  echo "[session-start] Dependencies ready. Run 'npm test' and 'npm run lint'."
fi
