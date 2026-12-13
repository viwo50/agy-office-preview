#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PLUGIN_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"

find_node() {
  if command -v node >/dev/null 2>&1; then
    command -v node
    return 0
  fi

  local candidates=(
    "/opt/homebrew/bin/node"
    "/usr/local/bin/node"
    "$HOME/.volta/bin/node"
    "$HOME/.asdf/shims/node"
    "$HOME/.fnm/current/bin/node"
  )

  for c in "${candidates[@]}"; do
    if [ -x "$c" ]; then
      echo "$c"
      return 0
    fi
  done

  # Fallback: check nvm installed versions (latest first)
  if [ -d "$HOME/.nvm/versions/node" ]; then
    local nvm_node
    nvm_node="$(ls -d "$HOME/.nvm/versions/node"/*/bin/node 2>/dev/null | sort -V | tail -n 1 || true)"
    if [ -n "$nvm_node" ] && [ -x "$nvm_node" ]; then
      echo "$nvm_node"
      return 0
    fi
  fi

  return 1
}

NODE_BIN="$(find_node || true)"
if [ -z "$NODE_BIN" ]; then
  echo "Error: Node.js not found. Please install Node.js 18+ (e.g. brew install node)." >&2
  exit 1
fi

exec "$NODE_BIN" "${PLUGIN_ROOT}/src/server.mjs" "$@"
