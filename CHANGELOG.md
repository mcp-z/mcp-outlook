# Changelog

## [2.8.1] - 2027-01-01

### Fixed

- Agents chose `all` for a general request such as "download my email". The tools now tell them to use the inbox unless the user names another folder.

## [2.8.0] - 2027-01-01

### Added

- `message-search` and `messages-export-csv` have a `folder` option: `inbox`, `sent`, `drafts`, `spam`, `trash`, `all` (the whole mailbox except spam and trash), or the name of an Outlook folder. The result names the folder that was read.

### Changed

- Both tools read only the inbox unless `folder` is set. Before, they read the whole mailbox.

### Fixed

- A text search combined with `isRead`, `hasAttachment`, `importance`, `categories` or `label` found nothing, because those fields were not requested from Microsoft Graph.
- The `labels` column of a CSV export was always empty.
- An export could stop early when a page had no messages and more pages came after it.

## [2.7.2] - 2027-01-01

### Security

- A request body that could not be read (broken JSON, too large, unknown encoding) was answered with an error page that showed the server's file paths, and the body could be written to the log, without sign-in. The answer is now a short JSON-RPC error with the same status, and the body is not logged.

### Documentation

- The README says that the server listens on `127.0.0.1` only, and what a public address needs.

## [2.7.1] - 2026-12-31

### Security

- An empty `RESOURCE_STORE_URI` or `--resource-store-uri` made the folder the server was started in the file store. Over HTTP, `/files` then gave out any file directly in that folder, such as `.env`, without sign-in. The empty variable is now taken as not set, and the empty argument is refused.

### Fixed

- Empty `LOG_LEVEL` and `BASE_URL` are taken as not set.
- `--log-level` and `--resource-store-uri` without a value are refused. Before, a following option could be taken as the value.

## [2.7.0] - 2026-12-31

### Breaking

- The built-in sign-in server is gone: `--auth=dcr`, `--dcr-mode`, `--dcr-store-uri` and `--dcr-verify-url` (`DCR_MODE`, `DCR_STORE_URI`, `DCR_VERIFY_URL`). Each now stops the server, in every auth mode, with a message pointing to `--auth=authorization-server`.
- `--redirect-uri` and `REDIRECT_URI` now stop a server that runs over stdio, where they never had an effect.
- The settings listed under Added stop the server when they are set without `--auth=authorization-server` (with `@mcp-z/oauth` 3.0.1 or older, also when they are set to an empty value). `--auth` and `--base-url` without a value now stop it too, in every mode.
- For programs that import this package: `ServerConfig` is a union on `auth` and has no `dcrConfig`; `createDcrStore`, `dcrStore` and `dcrRouter` are gone.
- Requires `@mcp-z/oauth` and `@mcp-z/oauth-microsoft` 3.

### Added

- `--auth=authorization-server` (HTTP only): your own authorization server signs people in, and each person's tools run with their own Microsoft access. Settings: `--authorization-server-url`, `--authorization-server-client-id`, `AUTHORIZATION_SERVER_CLIENT_SECRET` (environment only), and optionally `--authorization-server-audience`, `--token-exchange-url`, `--token-exchange-params` and `--token-exchange-token-field`. The README has the setup. CSV export and `/files` stay off in this mode, as they were with `--auth=dcr`.

## [2.6.0] - 2026-12-31

### Fixed

- **Security:** `@mcp-z/email` 1.1.9 is now required (`^1.1.9`), preventing a crafted email body from holding the server in cubic backtracking during message extraction (`message-get`, `message-search`, `messages-export-csv`).
- **Security:** a caller could stop the server with an export filename too long for the file system (`messages-export-csv`): the failed file open was an unhandled error. Now the call fails with `Error exporting messages to CSV: ENAMETOOLONG` (over HTTP any file system or path-validation error reports its code only, including `ERR_INVALID_ARG_VALUE` for NUL bytes, without the store path) and the server keeps running. A query that fails during an export now closes the file and removes the partial file.
- **Security:** with `@mcp-z/server` before 2.5.0, a `filename` given to `messages-export-csv` that contained enough `../` segments (for example `x/../../escape.csv`) wrote the export outside the file store, and a name containing `#`, `?` or `%` produced a link that did not download. `@mcp-z/server` 2.5.0 is now required (`^2.5.0`). Directory parts are dropped from `filename`, so `x/../../escape.csv` is stored as `<id>~escape.csv` inside the store.
- **Security:** `message-search` no longer follows a `pageToken` link it did not issue. A caller could hand back a token whose link named another host or another Graph path, and the server would send that request. Such a token is now refused as `Invalid pageToken` (InvalidParams) before any request is sent.
- **Security:** a message or category id of `.` or `..` is now refused as InvalidParams before any request is sent. It was passed to Microsoft Graph unchanged, and the request URL then dropped a path segment (id `..` sent `DELETE /me/` from `message-move-to-trash` and `DELETE /me/outlook/` from `label-delete`, `POST /me/reply` from `message-respond`). Applies to `message-get`, `message-mark-read`, `message-respond`, `message-move-to-trash`, `label-add` and `label-delete`, which answer InvalidParams, and to the `email` resource, which answers an error. An id that cannot be encoded (an unpaired surrogate) is refused the same way, as `Invalid id`; before, `message-move-to-trash` reported it as a failed id inside a normal result and the other tools answered `URI malformed`. Ids containing `/`, `=`, `+` or `-` are unchanged.

### Changed

- Running a server with `--auth=dcr` on the internet is not advised yet: a coming release strengthens its sign-in.
- Over HTTP, a server given a non-loopback address (not localhost, 127.0.0.0/8 or ::1) by `--base-url`, `BASE_URL`, `--redirect-uri` or `REDIRECT_URI` no longer starts without `--auth=dcr`; the error says to use `--auth=dcr`. `messages-export-csv` is not available with `--auth=dcr`, so CSV export links can no longer be served from such an address. CSV export on localhost and over stdio is unchanged.

## [2.5.4] - 2026-12-29

### Fixed

- `message-get` follows the next-page links of a message's attachment list, so a list returned in several pages is no longer cut short.

## [2.5.3] - 2026-12-29

### Fixed

- A token store that fails to close is now logged as a warning instead of ignored.

## [2.5.2] - 2026-12-29

### Fixed

- Importing the ES module build from node -e, node -p or a script piped to Node no longer resolves files and dependencies from the current directory (or crashes); it now behaves as it does from a script file.

## [2.5.1] - 2026-12-28

### Added

- `message-get` lists a message's attachments (`id`, `filename`, `mimeType`, `size`) and returns `hasAttachments` and `attachmentCount`, as `mcp-gmail` does. Inline attachments are included; attachment content is never downloaded.

## [2.5.0] - 2026-12-28

### Fixed

- `account-switch` can add a second account. It now asks the provider to sign in, which opens the browser for the new account. With `--headless` the error includes the sign-in URL.

### Removed

- `authAdapter` from the `OAuthAdapters` object that `setup.createOAuthAdapters` returns. Use `primary`.

## [2.4.3] - 2026-11-21

### Fixed

- `message-search` without a query now returns a `nextPageToken` and pages, and `messages-export-csv` continues past the first page. Both stopped after 50 messages (or after page 1 at a smaller page size) because Microsoft Graph pages these requests with a `$skip` link that was not followed. The export now stops at `maxItems` instead of overshooting it, and reports `truncated` when it cut rows or more remain. A search resumed from a fallback-filter page token now continues the filter instead of starting the search again. A next-page link that is not on `https://graph.microsoft.com/v1.0/me/messages` fails with an error instead of ending the results early.

### Changed

- A `pageToken` from an earlier version fails with an invalid-parameters error: drop it and repeat the search. A `pageSize` or `fields` changed alongside a `pageToken` has no effect, because the link in the token governs the page.

## [2.4.2] - 2026-11-20

### Security

- In `--auth=dcr` mode every MCP request now needs a valid bearer token. Before, `/mcp` answered `initialize`, `tools/list` and the other methods with 200 and no token, and only tool calls were refused. Requests without a valid token now get 401 with a `WWW-Authenticate` challenge naming the server's resource metadata; this changes behaviour for anyone who relied on the open endpoint. Clients that sign in through the server's OAuth flow are unaffected. Requires `@mcp-z/server` 2.4.0 and `@mcp-z/oauth-microsoft` 2.4.3.

### Removed

- The external DCR mode settings `--dcr-mode=external`, `DCR_MODE=external`, `--dcr-verify-url` and `DCR_VERIFY_URL` are gone from the help text and `server.json`. They never had an effect: the server always ran its own sign-in endpoints. With `--auth=dcr`, a server started with external mode, or with a verify URL, now stops at start with an error saying so instead of ignoring the setting; in other auth modes the settings are still ignored and nothing stops. `--dcr-mode=self-hosted` and `DCR_MODE=self-hosted` still work.

### Fixed

- Two mcp-z servers, or two sessions of one server, sharing `.mcp-z/tokens.json` no longer undo each other's sign-ins and sign-outs, and each sees the others' changes without restarting. Existing sign-ins are kept. The file is now written with mode 0600 on macOS and Linux. Upgrade every mcp-z server and the cli together: an older one running beside this one still rewrites the file. A damaged `tokens.json` or `dcr.json` now stops the server at start with an error naming the file, instead of being overwritten. Requires `keyv-registry` 3.1.0.
- A failed start in stdio mode no longer prints a second `sonic boom is not ready yet` error after the real one, and the log keeps its last lines.
- `--dcr-store-uri` is honoured. It was documented but ignored, so only `DCR_STORE_URI` chose where DCR registrations were stored; the flag now wins over the variable.
- The `DCR_STORE_URI` entry in `server.json` no longer carries a fixed default with a wrong path, so `mcp-z` manifest generation does not write one into a configuration. The server's own default is `.mcp-z/dcr.json`.
- The `RESOURCE_STORE_URI` entry in `server.json` no longer carries a fixed value, so `mcp-z` manifest generation no longer pins the resource folder to the home directory in a generated configuration. A configuration generated earlier keeps its line and is unaffected.

## [2.4.1]

### Fixed

- `label-delete` now returns an error naming each failed category when every delete failed, instead of `type: 'success'` with `failureCount` equal to the total. When only some deletes fail, the result is unchanged.
- An invalid category (or an unparseable or invalid query) in `message-search` and `messages-export-csv` is now reported as an invalid-parameters error instead of an internal error. The message is unchanged apart from that.

## [2.4.0]

### Changed

- On first start, sign-ins saved by earlier versions (`TOKEN_STORE_URI` and `DCR_STORE_URI`, default namespace only) are moved to the keyv 6 storage format, and the server logs "Moved N saved sign-in entries to the keyv 6 format" when it moves any. Nothing is moved on later starts.
- Upgrade servers that share one token file together: once one has moved the entries, an earlier version no longer finds them and asks you to sign in again.
- With a `sqlite://` token store opened by several servers at once on the first start after upgrading, one of them may fail once with "database is locked". Start it again.
- Old `duckdb://` data in `~/.keyv-duckdb/store.duckdb` is not moved (keyv 5 wrote it there whatever the URI said), so those sign-ins are lost and you sign in again. That file holds tokens; delete it.
- Storage adapters you install yourself for `TOKEN_STORE_URI` / `DCR_STORE_URI` (for example `@keyv/redis`) should be keyv 6 releases.

## [2.3.1] - 2026-11-16

### Fixed

- A corrupt `v2:` page token is rejected with `Invalid pageToken` (an invalid-parameters error) instead of being sent to Microsoft Graph. Unprefixed legacy tokens are unchanged.

## [2.3.0] - 2026-11-15

### Added

- Private settings such as the OAuth client ID and secret can live in a file instead of the shell: the first file found of `<baseDir>/mcp-outlook/.env` (the `.mcp-z` folder beside the nearest `.mcp.json`, else in the home folder) and `~/.config/mcp-z/mcp-outlook/.env`. Non-empty environment values win over the file. On macOS and Linux a file readable by other accounts is refused. Requires `@mcp-z/server` 2.3.0.

## [2.2.0] - 2026-09-07

### Changed

- Clients speaking the 2026-07-28 protocol revision now receive cache hints on list results: `tools/list`, `prompts/list`, `resources/templates/list` and `server/discover` carry a five-minute TTL and `cacheScope: 'public'`, while `resources/list` and `resources/read` stay `private` with no TTL because they vary by account. Previously every cacheable result used the SDK's conservative `ttlMs: 0` / `private` default, which caches nothing. 2025-era clients are unaffected — the fields do not exist on that revision.
- Tools, resources and prompts are now registered in name order, so `tools/list` returns the same order from every connection and a client can keep a cached catalog valid across a reconnect. The listed order differs from previous releases; no tool is added, removed or renamed.

## [2.1.0] - 2026-09-06

### Added

- Serves the 2026-07-28 MCP protocol revision alongside the existing 2025 revision, over both HTTP and stdio. A client speaking either one reaches the same tools; the 2026 revision is stateless, so such a client sends no `initialize` handshake. Legacy 2025 clients are unaffected.

### Fixed

- The MCP server is now built per request (HTTP) and per connection (stdio) rather than shared. The SDK caches the negotiated protocol revision on the server instance, so a shared one pinned itself to whichever revision arrived first and answered the other with `-32601 Method not found`.

## [2.0.0] - 2026-09-06

### Changed

- Migrated to the v2 MCP SDK by way of `@mcp-z/server` 2.x. `McpError`/`ErrorCode` become `ProtocolError`/`ProtocolErrorCode` (the wire codes are unchanged), and `RequestHandlerExtra` becomes `ServerContext`. The MCP surface (`McpServer`, `ResourceTemplate`, etc.) is imported from `@mcp-z/server` rather than `@modelcontextprotocol/sdk` directly.
- The 1.x line is now maintained on `support/1.x`, cut at v1.1.3; releases from that branch publish under the `support-1` dist-tag rather than `latest`.

## [1.1.4] - 2026-09-06

Release infrastructure only, on the `support/1.x` line; nothing a consumer notices. Publishing from that line now requires its `support-1` dist-tag, so a release there can no longer move `latest` onto it.

## [1.1.3] - 2026-09-05

### Fixed

- **Security:** the HTTP transport's Origin check never actually ran. An app-level `cors()` middleware was mounted ahead of `/mcp` and answered its CORS preflight first, so a page loaded from any origin could reach the tools that hold the user's Outlook credentials; the server also bound every network interface instead of loopback-only. `/mcp` now validates Origin and binds to loopback, deriving the allowed origin/host from `BASE_URL` for public deployments. Requires `@mcp-z/server` ^1.2.0 — against older versions the new options are silently ignored and the protection is lost with no error.

## [1.1.2] - 2026-08-31

Documentation formatting only; no functional changes.

## [1.1.1] - 2026-08-30

### Added

- README "Storage backends" section documenting `TOKEN_STORE_URI`/`DCR_STORE_URI` adapter resolution (e.g. installing `@keyv/redis` alongside the server for `redis://`).
- `-v`/`-h` short flags for `--version`/`--help`.

### Fixed

- `keyv-file` is now a direct dependency, so the default `file://` token/DCR store resolves reliably for a globally installed server.

### Removed

- The `version` subcommand added in 1.0.17. Use `--version`/`-v` instead.

## [1.1.0] - 2026-08-29

Internal test and tooling changes only; no consumer-visible effect.

## [1.0.17] - 2026-08-29

### Changed

- `--version`, `--help`, and the `version` subcommand now resolve before the OAuth/MCP SDK dependency graph loads, so they return instantly instead of paying full server-startup cost.

## [1.0.16] - 2026-08-28

Dependency updates only.

## [1.0.15] - 2026-08-23

### Fixed

- Removed two debug `console.log` calls (added in 1.0.13, in `message-search` and its underlying search execution) that wrote to stdout, corrupting the JSON-RPC stream for stdio-transport clients. HTTP transport was unaffected.
- A query requiring multiple search terms (a `$all` clause) no longer builds a `(A AND B)` Microsoft Graph `$search` expression, which Graph silently ignores. Only the first term is now sent to `$search`; the rest are enforced by the client-side filter added in 1.0.12.

## [1.0.14] - 2026-08-23

Internal only: added an MCP registry publish workflow step and refactored internal query-filter typing. No consumer-visible changes.

## [1.0.13] - 2026-01-06

### Changed

- Full-text search terms across `subject`, `text`, and `body` are now combined with `OR` instead of `AND` when built into a Microsoft Graph `$search` query, so a query naming multiple fields matches messages hitting any of them rather than requiring all.

## [1.0.12] - 2026-01-06

### Added

- `message-search` and `messages-export-csv` can now combine full-text search (`subject`, `text`, `body`, `exactPhrase`, `kqlQuery`) with structured filters (`from`, `to`, `cc`, `bcc`, `categories`, `label`, `hasAttachment`, `importance`, `date`) in the same query. Structured filters are applied client-side against the Graph `$search` results, since Graph cannot combine `$search` with those `$filter` fields itself.

## [1.0.11] - 2026-01-06

### Added

- The `query` parameter on `message-search` and `messages-export-csv` now also accepts a JSON string, in addition to a structured object, and a `kqlQuery` field for raw Microsoft Graph KQL search syntax.

## [1.0.10] - 2026-01-04

### Removed

- The `ttl`/`ttlSeconds` store-URI query parameters added in 1.0.9.

## [1.0.9] - 2026-01-04

### Added

- Store URIs (`TOKEN_STORE_URI`, `DCR_STORE_URI`) accept `ttl`/`ttlSeconds` query parameters to set a default expiry for stored entries. (Removed again in 1.0.10.)

## [1.0.8] - 2026-01-04

### Changed

- CSV export and `/files` file serving are now disabled entirely in DCR (self-hosted) mode, so exported mail is never written to disk in that shared-deployment mode; `resourceStoreUri` is ignored when set.

## [1.0.7] - 2026-01-04

### Changed

- **Breaking:** the `--storage-dir`/`STORAGE_DIR` option for CSV export storage is renamed to `--resource-store-uri`/`RESOURCE_STORE_URI` and now takes a `file://` URI (a bare filesystem path is still accepted and normalized to one). `TOKEN_STORE_URI` is now also documented as a supported environment variable.

## [1.0.6] - 2026-01-03

Dependency updates only.

## [1.0.5] - 2026-01-03

### Changed

- Clarified that `BASE_URL` is used for OAuth/DCR callback endpoints as well as file links, not just HTTP file serving (documentation and `server.json` wording only).

## [1.0.4] - 2026-01-02

### Added

- Tool input schemas and `Input` types for `categories-list` and `labels-list` are now exported from the package root, along with the `AuthMiddleware`, `OAuthAdapters`, and `OAuthRuntimeDeps` types.

## [1.0.3] - 2026-01-02

### Added

- Storage location (`~/.mcp-z` by default) is now resolved by searching upward from the current working directory for a `.mcp.json` file, instead of always using the process's working directory.
- The HTTP transport now mounts a loopback OAuth callback router when a redirect URI is configured.

## [1.0.2] - 2025-12-29

Dependency updates only.

## [1.0.1] - 2025-12-29

Version bump only; no code changes.

## [1.0.0] - 2025-12-29

First stable release, published to npm via the MCP registry publish workflow.

## [0.0.0] - 2025-12-28

Initial scaffold: OAuth2 (loopback, device code, and self-hosted DCR modes), stdio and HTTP transport, and the message search/get/send, label/category, and CSV export toolset for Outlook.
