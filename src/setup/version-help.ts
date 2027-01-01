import * as fs from 'fs';
import moduleRoot from 'module-root-sync';
import * as path from 'path';
import * as url from 'url';
import { parseArgs } from 'util';

// Kept dependency-free (fs/path/url/module-root-sync only) so `--version`/`--help`
// resolve nothing beyond Node startup: config.ts's parseConfig pulls in @mcp-z/oauth-microsoft
// and @mcp-z/server, which this path must not touch.
const pkg = JSON.parse(fs.readFileSync(path.join(moduleRoot(url.fileURLToPath(import.meta.url)), 'package.json'), 'utf-8'));

const HELP_TEXT = `
Usage: mcp-outlook [options]

MCP server for Outlook/Microsoft email management with OAuth authentication.

Options:
  --version              Show version number
  --help                 Show this help message
  --auth=<mode>          Authentication mode (default: loopback-oauth)
                         Modes: loopback-oauth, device-code, authorization-server
  --headless             Disable browser auto-open, return auth URL instead
  --redirect-uri=<uri>   OAuth redirect URI (default: ephemeral loopback). Over HTTP a non-loopback address needs --auth=authorization-server.
  --tenant-id=<id>       Microsoft tenant ID (overrides MS_TENANT_ID env var)
  --authorization-server-url=<url>       Authorization server RFC 8414 issuer URL (required for --auth=authorization-server)
  --authorization-server-client-id=<id>  This server's client ID at the authorization server (required for --auth=authorization-server)
  --authorization-server-audience=<aud>  Expected aud claim when it differs from this server's URL (optional)
  --token-exchange-url=<url>             Token exchange endpoint override (optional)
  --token-exchange-params=<params>       Form-encoded token exchange parameters (optional)
  --token-exchange-token-field=<name>    Form field carrying the MCP token (optional, default: subject_token)
  --port=<port>          Enable HTTP transport on specified port
  --stdio                Enable stdio transport (default if no port)
  --log-level=<level>    Logging level (default: info)
  --resource-store-uri=<uri>    Resource store URI for CSV file storage (default: .mcp-z/mcp-outlook/files beside the nearest .mcp.json, else ~/.mcp-z/mcp-outlook/files)
  --base-url=<url>       Base URL for HTTP file serving (default: http://localhost for HTTP transports). Over HTTP a non-loopback address needs --auth=authorization-server.

Environment Variables:
  MS_CLIENT_ID           OAuth client ID (REQUIRED for loopback-oauth / device-code)
  MS_TENANT_ID           Microsoft tenant ID (REQUIRED for loopback-oauth / device-code)
  MS_CLIENT_SECRET       OAuth client secret (optional)
  AUTH_MODE              Default authentication mode (optional)
  HEADLESS               Disable browser auto-open (optional)
  AUTHORIZATION_SERVER_URL           Authorization server issuer URL (for --auth=authorization-server)
  AUTHORIZATION_SERVER_CLIENT_ID     Client ID at the authorization server (for --auth=authorization-server)
  AUTHORIZATION_SERVER_CLIENT_SECRET Client secret at the authorization server (REQUIRED for --auth=authorization-server; env only)
  AUTHORIZATION_SERVER_AUDIENCE      Optional expected aud claim
  TOKEN_EXCHANGE_URL                 Optional token exchange endpoint override
  TOKEN_EXCHANGE_PARAMS              Optional form-encoded token exchange parameters
  TOKEN_EXCHANGE_TOKEN_FIELD         Optional form field carrying the MCP token
  TOKEN_STORE_URI        Token storage URI (optional)
  PORT                   Default HTTP port (optional)
  LOG_LEVEL              Default logging level (optional)
  RESOURCE_STORE_URI            Resource store URI (optional, file://)
  REDIRECT_URI           Default OAuth redirect URI (optional, same as --redirect-uri). Over HTTP a non-loopback address needs --auth=authorization-server.
  BASE_URL               Base URL for HTTP file serving (optional). Over HTTP a non-loopback address needs --auth=authorization-server.

Configuration Files:
  Variables may also be set in the first of these files that exists:
    1. .mcp-z/mcp-outlook/.env beside the nearest .mcp.json (else ~/.mcp-z/mcp-outlook/.env)
    2. ~/.config/mcp-z/mcp-outlook/.env   (~ is your home directory, on every OS)
  Values already in the environment, including .mcp.json "env", take precedence.
  On macOS and Linux the file must be private (chmod 600), or the server will not start.

Storage Backends:
  TOKEN_STORE_URI accepts any keyv-registry protocol.
  file+shared:// (the default), file:// and memory:// work out of the box. Any other backend
  needs its adapter installed alongside this server:
    npm install -g @keyv/redis@6
    TOKEN_STORE_URI=redis://localhost:6379 mcp-outlook

OAuth Scopes:
  openid profile offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/MailboxSettings.ReadWrite

Examples:
  mcp-outlook                           # Use default settings
  mcp-outlook --auth=device-code        # Use device code auth
  mcp-outlook --port=3000               # HTTP transport on port 3000
  mcp-outlook --tenant-id=xxx           # Set tenant ID
  mcp-outlook --resource-store-uri=file:///tmp/emails    # Custom resource store URI
  MS_CLIENT_ID=xxx mcp-outlook          # Set client ID via env var
`.trim();

/** Package metadata read from package.json, resolved relative to this file. */
export function readPkg(): { name: string; version: string; repository?: string | { url?: string } } {
  return pkg;
}

/**
 * Handle --version/--help flags before config parsing.
 * These must work without requiring any configuration or heavy dependency.
 */
export function handleVersionHelp(args: string[]): { handled: boolean; output?: string } {
  const { values } = parseArgs({
    args,
    options: {
      version: { type: 'boolean', short: 'v' },
      help: { type: 'boolean', short: 'h' },
    },
    strict: false,
    allowPositionals: true,
  });

  if (values.version) return { handled: true, output: pkg.version };
  if (values.help) return { handled: true, output: HELP_TEXT };
  return { handled: false };
}
