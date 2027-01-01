# @mcp-z/mcp-outlook

MCP server for Outlook integration with OAuth authentication, message search, and batch operations

Requires Node.js >=20. The examples use `npx`, included with npm, to run this server and `@mcp-z/cli`.

## Common uses

- Search and read messages
- Send and reply to emails
- Manage categories and export messages to CSV

## Transports

MCP supports stdio and HTTP.

Both the 2025 and 2026-07-28 protocol revisions are served, over either transport, from the same
server. Your client negotiates whichever it speaks. A 2025 client keeps working with no change,
and support for it is not being dropped. The 2026-07-28 revision is stateless, so a client speaking
it sends no `initialize` handshake and carries no session id.

**Stdio**
```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-outlook"]
    }
  }
}
```

**HTTP**
```json
{
  "mcpServers": {
    "outlook": {
      "type": "http",
      "url": "http://localhost:9003/mcp",
      "start": {
        "command": "npx",
        "args": ["-y", "@mcp-z/mcp-outlook", "--port=9003"]
      }
    }
  }
}
```

`start` is an extension used by `npx @mcp-z/cli up` to launch HTTP servers for you. The HTTP endpoint is `/mcp`.

## Create a Microsoft app

1. Go to [Azure Portal](https://portal.azure.com/).
2. Navigate to Azure Active Directory > App registrations.
3. Click New registration.
4. Choose a name and select a supported account type.
5. Copy the Application (client) ID and Directory (tenant) ID.
6. Select the credential platform that matches your transport:
   - For stdio, choose "Mobile and desktop applications" under Authentication and add the loopback redirect URI.
   - For HTTP, choose "Web" and add your public `/oauth/callback` URL. Local HTTP uses the port configured with `--port` or `PORT`.
   - For local hosting, add `http://localhost` for the [ephemeral redirect URL](https://en.wikipedia.org/wiki/Ephemeral_port).
7. Enable OAuth2 scopes in API Permissions: openid profile offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/MailboxSettings.ReadWrite

## OAuth modes

Configure via environment variables or the `env` block in `.mcp.json`. See `server.json` for the full list of options.

### Configuration file

Keep the client secret out of your shell and out of `.mcp.json` by putting it in a private file the server reads at startup, `~/.config/mcp-z/mcp-outlook/.env`:

```bash
mkdir -p ~/.config/mcp-z/mcp-outlook && chmod 700 ~/.config/mcp-z/mcp-outlook
printf 'MS_CLIENT_ID=your-client-id\nMS_TENANT_ID=common\nMS_CLIENT_SECRET=your-client-secret\n' > ~/.config/mcp-z/mcp-outlook/.env
chmod 600 ~/.config/mcp-z/mcp-outlook/.env
```

The server uses the first of `.mcp-z/mcp-outlook/.env` beside the nearest `.mcp.json` (else `~/.mcp-z/mcp-outlook/.env`) and `~/.config/mcp-z/mcp-outlook/.env` that exists. Anything set in the environment or in the `.mcp.json` `env` block overrides the file. On macOS and Linux the server refuses a file that other users can read.

### Loopback OAuth (default)

Environment variables:

```bash
MS_CLIENT_ID=your-client-id
MS_TENANT_ID=common
MS_CLIENT_SECRET=your-client-secret
```

Example (stdio) - Create .mcp.json:
```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-outlook"],
      "env": {
        "MS_CLIENT_ID": "your-client-id",
        "MS_TENANT_ID": "common"
      }
    }
  }
}
```

Example (http) - Create .mcp.json:
```json
{
  "mcpServers": {
    "outlook": {
      "type": "http",
      "url": "http://localhost:3000/mcp",
      "start": {
        "command": "npx",
        "args": ["-y", "@mcp-z/mcp-outlook", "--port=3000"],
        "env": {
          "MS_CLIENT_ID": "your-client-id",
          "MS_TENANT_ID": "common"
        }
      }
    }
  }
}
```

Local (default): omit REDIRECT_URI → ephemeral loopback, no sign-in is asked for on localhost. Cloud: use `--auth=authorization-server` (see [Authorization server](#authorization-server---authauthorization-server)). Over HTTP without `--auth=authorization-server`, the server refuses to start when `--base-url`, `BASE_URL`, `--redirect-uri` or `REDIRECT_URI` names a host that is not loopback (localhost, 127.0.0.0/8, ::1). This includes device-code mode. CSV export (`messages-export-csv`) works on localhost and over stdio, and is not available with `--auth=authorization-server`.

A server without sign-in gives every caller that can reach it the saved Microsoft account. If a proxy or tunnel reaches such a server, anyone who can reach the proxy or tunnel can use the saved account, so put `--auth=authorization-server` on any server a proxy or tunnel can reach.

Note: the `start` block is a helper in `npx @mcp-z/cli up` for starting an HTTP server from your `.mcp.json`. See [@mcp-z/cli](https://github.com/mcp-z/cli) for details.

### Device code

Useful for headless or remote environments.

```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-outlook", "--auth=device-code"],
      "env": {
        "MS_CLIENT_ID": "your-client-id",
        "MS_TENANT_ID": "common"
      }
    }
  }
}
```

### Authorization server (`--auth=authorization-server`)

HTTP only. Delegates sign-in to a separate RFC 8414 authorization server (CIMD or DCR happens at that service). The MCP server publishes RFC 9728 protected resource metadata, verifies every bearer token for this server's `resource` (RFC 8707), and exchanges it for the signed-in person's Microsoft Graph access. No `MS_CLIENT_ID` or `MS_TENANT_ID` is needed on the MCP server in this mode. CSV export and `/files` are disabled; `resourceStoreUri` is ignored.

For a tested authorization server you can run yourself, see the [Better Auth example in `@mcp-z/oauth`](https://github.com/mcp-z/oauth#example-service-better-auth).

**Better Auth:**

```bash
AUTHORIZATION_SERVER_CLIENT_SECRET=... \
  npx -y @mcp-z/mcp-outlook --port=3456 --base-url=https://outlook.example.com \
  --auth=authorization-server \
  --authorization-server-url=https://auth.example.com/api/auth \
  --authorization-server-client-id=mcp-outlook \
  --token-exchange-url=https://auth.example.com/exchange
```

**Microsoft Entra ID (On-Behalf-Of):**

Written from Microsoft's documentation and not run against Entra. MCP clients that register themselves (CIMD or DCR) need more than Entra: see [the notes in `@mcp-z/oauth`](https://github.com/mcp-z/oauth#sign-in-by-an-authorization-server).

```bash
AUTHORIZATION_SERVER_CLIENT_SECRET=... \
  npx -y @mcp-z/mcp-outlook --port=3456 --base-url=https://outlook.example.com \
  --auth=authorization-server \
  --authorization-server-url=https://login.microsoftonline.com/YOUR_TENANT_ID/v2.0 \
  --authorization-server-client-id=YOUR_API_APP_ID \
  --authorization-server-audience=YOUR_API_APP_ID \
  --token-exchange-token-field=assertion \
  --token-exchange-params="grant_type=urn:ietf:params:oauth:grant-type:jwt-bearer&requested_token_use=on_behalf_of&scope=https://graph.microsoft.com/User.Read%20https://graph.microsoft.com/Mail.ReadWrite%20https://graph.microsoft.com/Mail.Send%20https://graph.microsoft.com/MailboxSettings.ReadWrite%20offline_access&subject_token_type=&requested_token_type="
```

The server listens on `127.0.0.1` only. For a public address, run a reverse proxy or tunnel on the same machine (or in the same container) that serves HTTPS at the `--base-url` address and forwards every path to `http://127.0.0.1:<port>`.

`AUTHORIZATION_SERVER_CLIENT_SECRET` must be passed via the environment (refused as a CLI argument). Every request to `/mcp` without a valid bearer token for this server gets `401` with a `WWW-Authenticate` challenge pointing to `/.well-known/oauth-protected-resource/mcp`.

## How to use

```bash
# List tools
npx -y @mcp-z/cli inspect --servers outlook --tools

# Call a tool
npx -y @mcp-z/cli call-tool outlook message-search '{"query":{"from":"alice@example.com"}}'
```

`message-search` and `messages-export-csv` read only the inbox unless you set `folder` to `sent`, `drafts`, `spam`, `trash`, `all` (the whole mailbox except spam and trash) or the name of an Outlook folder:

```bash
npx -y @mcp-z/cli call-tool outlook message-search '{"folder":"sent","query":{"to":"alice@example.com"}}'
```

## Tools

1. categories-list
2. label-add
3. label-delete
4. labels-list
5. message-get
6. message-mark-read
7. message-move-to-trash
8. message-respond
9. message-search
10. message-send
11. messages-export-csv

## Resources

1. email

## Prompts

1. draft-email
2. query-syntax

## Configuration reference

See [`server.json`](https://github.com/mcp-z/mcp-outlook/blob/master/server.json) for all supported environment variables, CLI arguments, and defaults.

## Storage backends

OAuth tokens (`TOKEN_STORE_URI`) are stored through [keyv-registry](https://www.npmjs.com/package/keyv-registry), which picks an adapter from the URI protocol.

The default is a JSON file under `~/.mcp-z/` (`file+shared://`), written under a lock so several mcp-z servers and the cli can share `.mcp-z/tokens.json` without undoing each other's sign-ins; upgrade them together, because an older one still rewrites the whole file. `file://` (keyv-file) and `memory://` also work with no extra setup.

Any other backend needs its adapter installed alongside this server. Adapters are resolved with `require()`, so a globally installed server finds a globally installed adapter:

```bash
npm install -g @mcp-z/mcp-outlook @keyv/redis@6

TOKEN_STORE_URI=redis://localhost:6379 mcp-outlook
```

A protocol whose adapter is missing fails at startup naming the package to install. Adapters you install should be keyv 6 versions.

Saved sign-ins from earlier versions are moved to the new storage format on first start.

## Documentation

[API Docs](https://mcp-z.github.io/mcp-outlook)
