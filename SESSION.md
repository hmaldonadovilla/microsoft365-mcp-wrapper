# Manual-token Microsoft 365 MCP session

The current connection keeps a manually supplied Graph Explorer access token in
memory for mail, calendar, SharePoint and file reads, plus selected Microsoft To Do operations through Softeria MCP.
Use the same local page to replace the token when needed. An approved app
registration in the organization's tenant remains the future authentication plan.

## Start and renew

```bash
bash run.sh session-start
bash run.sh session-status
```

Open the renewal URL returned by either command. Copy the Graph Explorer Access
token with its copy button, paste it into the local masked field, and click
Connect or Replace token. The page stays available while the service runs.
Do not paste bearer tokens into chat, source files, command arguments or Codex
configuration.

The supplied token is checked through a real Graph profile request and must match
the configured account. A wrong-account or rejected replacement leaves a working
connection intact. Replacing an accepted token closes the previous Softeria worker.

## Microsoft To Do

To enable To Do in a local profile, add the delegated Graph scope
`Tasks.ReadWrite` and these tools to the profile's allowlist and Codex's
`enabled_tools`:

- `list-todo-task-lists`, `list-todo-tasks`, `get-todo-task`
- `create-todo-task-list`, `create-todo-task`, `update-todo-task`

Run `bash run.sh check` to rebuild and validate the catalog. Restart the local
session and reload the MCP server in Codex. For a read-only To Do profile, use
`Tasks.Read` and the three list and get tools.

In [Graph Explorer](https://developer.microsoft.com/en-us/graph/graph-explorer),
sign in to the configured account, open **Consent to permissions**, and grant
delegated `Tasks.ReadWrite` if your tenant permits it. Copy the resulting token
from the **Access token** tab to the local renewal page. Consent is specific to
Graph Explorer. A permanent client registration needs its own delegated grant.

The integration limits writes to creating To Do lists and creating or updating
tasks, including completing and reopening them. The OAuth scope itself also
permits other task mutations in Graph. Use `confirm: true` when invoking an
authorized write in Softeria. If a write times out, look up the task or list
before retrying.

## Validation

```bash
bash run.sh check --live --session
bash run.sh session-call connection-status
bash run.sh session-call list-mail-messages '{"top":5,"select":"id,subject,from,receivedDateTime","orderby":"receivedDateTime desc"}'
npm test
```

The live check reads the expected profile, one email body, one calendar event
and, when configured, To Do list and task metadata. It reports counts and
success flags instead of contents. It closes its MCP client
afterward while the shared session and token stay available for later requests.
The session tests cover renewal, repeated reads, wrong-account rejection,
expiry, permission versus authentication errors, and concurrent replacement
while reads or writes are in progress.

## Codex connection

The `microsoft365` entry runs `bash ./run.sh session-stdio`. Codex starts it
directly on macOS and Linux or through Ubuntu WSL with the Windows setup. It
exposes the configured Graph tools and `connection-status`.
The bridge forwards requests through an owner-only Unix socket to a shared local
service, which calls the actual Softeria MCP worker. The tool catalog remains
available even when a token is missing.

On TOKEN_REQUIRED or TOKEN_EXPIRED, give the renewal URL to the user and ask them
to replace the token on the local page. Retry a read after renewal. Verify an uncertain
write before retrying. Do not start
the blocked OAuth flow or discard the token after each request. A Graph permission
error for one resource does not by itself mean the token needs replacement.

Reload MCP servers if the desktop tool catalog does not yet show the new entry.
The session-call CLI uses the same live Softeria MCP connection without requiring
a desktop catalog reload.

## Lifetime and storage

- Closing or restarting an MCP client preserves the shared session.
- Token expiry or a Graph authentication failure releases the expired worker.
- A service or machine restart loses the in-memory token and requires a new one.
- `bash run.sh session-stop` closes the worker and local listeners.
- No refresh token or automatic Graph Explorer sign-in is used.
- The token retains its existing Graph Explorer permissions; the bridge exposes
  only the configured read tools and the selected To Do operations.

The browser entry binds to 127.0.0.1, checks its Host and random path, requires an
unpredictable form verification key, and sends no-store headers. It accepts
embedded-browser form submissions with absent or null Origin headers.

The ignored `.local/` directory is mode 0700. The Unix socket and runtime
descriptor are mode 0600. The descriptor stores only the process ID, socket path,
renewal URL and start time. Logs record lifecycle events, not bearer tokens or
mail contents. The Softeria worker receives the token in its process environment
using the upstream MS365_MCP_OAUTH_TOKEN mode. Store the checkout on the native
filesystem, including the native Ubuntu filesystem when using WSL.

Optional private-profile settings are `sessionPort`, `sessionPath`, and `timezone`.
Without an explicit port and path, the service selects an available port and a
random path. Account, scopes and tool selection stay in the existing profile.

## Future permanent registration

The normal delegated route is retained as `run.sh login`, `run.sh verify`, and
`run.sh serve`. Once IT provides an approved public-client registration with the
appropriate localhost reply URI and delegated permissions, configure its
client ID and tenant ID in the private profile and validate that route. Then stop
the manual session and switch the Codex command to `run.sh serve`, removing the
bridge-only connection-status tool from enabled_tools.

No tenant registration, consent policy or Conditional Access policy was changed
by this local setup.

## SharePoint and shared files

The read scope allowlist also accepts delegated `Sites.Read.All` and
`Files.Read.All`. Consent to these in Graph Explorer before copying a replacement
token. Graph still enforces the signed-in user's existing content permissions.
The connector does not create sharing grants or add access to inaccessible sites.

The tool surface includes site lookup by path, site searches, site libraries,
lists and expanded list fields, list-item versions, drive/folder browsing,
drive-scoped file searches, file metadata and byte downloads. Generic mutation
tools remain excluded.

For a bounded file-content smoke check against a supplied site, run
`node check-files.mjs 'https://tenant.sharepoint.com/sites/site'` after selecting
the project's Node runtime. It inspects at most eight folders to depth two and
reads at most 128 bytes from one accessible file. It saves only a technical
success/count report, not the file bytes or its pre-authenticated download URL.

Read a SharePoint display-form link with:

```bash
bash run.sh read-sharepoint 'https://tenant.sharepoint.com/sites/site/Lists/Requests/DispForm.aspx?ID=114'
# Include the actual field values when needed:
bash run.sh read-sharepoint 'https://tenant.sharepoint.com/sites/site/Lists/Requests/DispForm.aspx?ID=114' --full
```

The reusable reader resolves the site, locates the list from its URL, and reads
the requested item with expanded fields. Its default output reports the title
and number of fields; it does not save business content to the technical project.

For files, use get-drive-item and list-folder-files for metadata and remoteItem
shortcuts, search-onedrive-files within an identified drive, and download-bytes
or get-download-url for file contents. Put requested business-facing downloads
in the relevant OneDrive project; keep temporary technical validation in WSL.

Discovery uses accessible sites and drives, search, and canonical links. It can
find a subset of shared items. Opaque sharing links may require redemption.
The Graph sharing-link API documents write permissions and potential durable
sharing grants, which are outside the enabled tool set.

Softeria's bundled cross-workload search-query tool requests unrelated People
and Teams permissions as well. It remains excluded; drive-scoped file searches
and site searches are available without those extra scopes.

References: [list-item fields](https://learn.microsoft.com/en-us/graph/api/listitem-get?view=graph-rest-1.0),
[sharedWithMe retirement](https://learn.microsoft.com/en-us/graph/api/drive-sharedwithme?view=graph-rest-1.0),
[sharing-link API permissions](https://learn.microsoft.com/en-us/graph/api/shares-get?view=graph-rest-1.0).
