#!/usr/bin/env bash
set -euo pipefail
project_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
node_version="$(tr -d '\r\n' < "$project_dir/.nvmrc")"
node_bin=""
for candidate in "${MS365_NODE_BIN:-}" \
  "${NVM_DIR:-$HOME/.nvm}/versions/node/v${node_version}/bin/node" \
  "$(command -v node || true)" \
  /opt/homebrew/opt/node@22/bin/node /usr/local/opt/node@22/bin/node \
  /opt/homebrew/bin/node /usr/local/bin/node; do
  if [[ -x "$candidate" ]] && "$candidate" -e 'process.exit(Number(process.versions.node.split(".")[0]) >= 22 ? 0 : 1)'; then
    node_bin="$candidate"
    break
  fi
done
if [[ -z "$node_bin" ]]; then
  printf 'Node.js 22+ is required. Install Node.js or set MS365_NODE_BIN to its absolute path.\n' >&2
  exit 1
fi
export PATH="$(dirname "$node_bin"):$PATH"
if [[ -z "${NODE_EXTRA_CA_CERTS:-}" && -f /etc/ssl/certs/ca-certificates.crt ]]; then
  export NODE_EXTRA_CA_CERTS=/etc/ssl/certs/ca-certificates.crt
fi
exec "$node_bin" "$project_dir/launch.mjs" "$@"
