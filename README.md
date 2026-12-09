# Microsoft 365 MCP Wrapper

A local wrapper that supplies a Microsoft Graph access token to [Softeria MCP](https://github.com/Softeria/ms-365-mcp-server). It runs on macOS and Linux, including Ubuntu on WSL. Codex launches the wrapper over standard input and output and the wrapper starts the pinned Softeria dependency when you connect.

In manual token mode, sign in to [Graph Explorer](https://developer.microsoft.com/en-us/graph/graph-explorer) and paste its access token into the wrapper’s local renewal page. The wrapper verifies the account with Microsoft Graph and keeps the token in memory until it expires, is replaced, or the service stops. Your token retains its delegated permissions, and the wrapper exposes only the tools configured in your local profile.

## Set up a fresh clone

Use Node.js 22 or newer and npm. The version in `.nvmrc` is suitable with nvm. Use a short clone path on macOS because the local Unix socket path has a length limit.

```bash
mkdir -p "$HOME/src"
git clone https://github.com/hmaldonadovilla/microsoft365-mcp-wrapper.git "$HOME/src/microsoft365-mcp-wrapper"
cd "$HOME/src/microsoft365-mcp-wrapper"
npm ci --ignore-scripts
mkdir -p -m 700 .local
cp -n config.example.json .local/config.json
chmod 600 .local/config.json
```

Set `account` in `.local/config.json` to your Microsoft 365 sign-in email, then run:

```bash
npm test
bash run.sh check
bash run.sh session-start
```

Open the `renewalUrl` printed by `session-start` on the same laptop. In Graph Explorer, use **Consent to permissions** for the delegated scopes your profile needs, then copy the token from the **Access token** tab and paste it into the local page. Keep tokens out of chats, command arguments, and Git. The default profile exposes read tools for mail, calendars, SharePoint and files. [Optional Microsoft To Do setup](SESSION.md#microsoft-to-do).

The launcher finds the pinned nvm runtime, a suitable Node on `PATH`, or a standard Homebrew installation. Set `MS365_NODE_BIN` to an absolute executable path if Codex starts with a different environment. On Ubuntu, if npm reports a certificate-chain error, use the system trust bundle with `NODE_EXTRA_CA_CERTS=/etc/ssl/certs/ca-certificates.crt npm ci --ignore-scripts`.

## Register in Codex

Run the command from the clone directory. If `microsoft365` already exists, inspect it with `codex mcp get microsoft365` and update that entry only if it should point to this clone.

**macOS or native Linux**

```bash
codex mcp add microsoft365 -- /bin/bash "$(pwd -P)/run.sh" session-stdio
```

If the desktop app needs a specific Node executable, add `--env "MS365_NODE_BIN=$(command -v node)"` before the `--` separator. Without the CLI, set `/bin/bash` as the STDIO command in Codex and pass the absolute `run.sh` path and `session-stdio` as separate arguments.

**Windows Codex launching Ubuntu on WSL**

```powershell
codex.exe mcp add microsoft365 -- wsl.exe -d Ubuntu --cd /home/your-user/src/microsoft365-mcp-wrapper -- bash ./run.sh session-stdio
```

Use the actual WSL clone path. Reload Codex’s MCP servers to pick up the entry. Ask Codex to call `microsoft365`’s `connection-status`, or verify from the clone with `bash run.sh check --live --session`. The check reads mail and calendar and reports counts without displaying their content. The wrapper starts Softeria itself, so Codex only needs the single `microsoft365` entry. [Codex MCP configuration](https://learn.chatgpt.com/docs/extend/mcp).

If you’re using Codex to set up a new laptop, ask it to follow this README, configure the local profile and MCP entry, and verify `connection-status` after you enter the token.

## Renew or stop the session

`bash run.sh session-status` shows the current state and renewal link. Use that link to replace an expired token. The live token belongs to this laptop’s running service, so start a fresh session and enter a token separately on each laptop. `bash run.sh session-stop` ends the local session. Git ignores `.local/`, which contains the account profile, generated catalog and runtime state. [Session commands and tool options](SESSION.md).

## Use an approved Entra app registration

Configure the approved registration’s `clientId`, `tenantId`, and `authentication` in the local profile. The example Graph request body in `app-registration.example.json` shows a single-tenant public client with a Mobile/Desktop `http://localhost` redirect and delegated read permissions. Pick scopes that match your profile and obtain any required tenant consent.

Run `bash run.sh login`, `bash run.sh verify`, and `bash run.sh check --live`. Once this route works, stop the manual session and change the Codex command’s last argument from `session-stdio` to `serve`. Remove `connection-status` from a Codex tool allowlist if you set one. [Microsoft redirect URI guidance](https://learn.microsoft.com/en-us/entra/identity-platform/reply-url).
