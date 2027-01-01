import '../../lib/env-loader.ts';
import type { ServerConfig } from '@mcp-z/mcp-outlook';
import { setup } from '@mcp-z/mcp-outlook';
import assert from 'assert';
import * as fs from 'fs';
import * as path from 'path';
import { pathToFileURL } from 'url';

type LocalServerConfig = Extract<ServerConfig, { auth: 'loopback-oauth' | 'device-code' }>;
const local = (config: ServerConfig): LocalServerConfig => {
  assert.notStrictEqual(config.auth, 'authorization-server');
  return config as LocalServerConfig;
};

describe('setup.parseConfig', () => {
  const baseEnv = {
    MS_CLIENT_ID: 'test-client-id',
    MS_TENANT_ID: 'common',
  };

  describe('Basic OAuth configuration', () => {
    it('parses config with all OAuth environment variables', () => {
      const env = {
        ...baseEnv,
        MS_CLIENT_SECRET: 'test-client-secret',
      };

      const config = local(setup.parseConfig([], env));

      assert.strictEqual(config.clientId, 'test-client-id');
      assert.strictEqual(config.clientSecret, 'test-client-secret');
      assert.strictEqual(config.tenantId, 'common');
      assert.strictEqual(config.auth, 'loopback-oauth');
    });

    it('parses config with optional client secret omitted', () => {
      const config = local(setup.parseConfig([], baseEnv));

      assert.strictEqual(config.clientId, 'test-client-id');
      assert.strictEqual(config.clientSecret, undefined);
      assert.strictEqual(config.tenantId, 'common');
    });
  });

  describe('Authentication modes', () => {
    it('parses --auth=loopback-oauth', () => {
      const config = setup.parseConfig(['--auth=loopback-oauth'], baseEnv);

      assert.strictEqual(config.auth, 'loopback-oauth');
    });

    it('parses --auth=device-code', () => {
      const config = setup.parseConfig(['--auth=device-code'], baseEnv);

      assert.strictEqual(config.auth, 'device-code');
    });
  });

  describe('Server configuration', () => {
    it('includes server metadata', () => {
      const config = setup.parseConfig([], baseEnv);

      assert.ok(config.name);
      assert.ok(config.version);
      assert.ok(config.repositoryUrl);
      assert.ok(config.baseDir);
      assert.ok(config.resourceStoreUri);
    });

    it('parses transport configuration', () => {
      const config = setup.parseConfig([], baseEnv);

      assert.ok(config.transport);
      assert.strictEqual(config.transport.type, 'stdio');
    });

    it('parses --port for HTTP transport', () => {
      const config = setup.parseConfig(['--port=3456'], baseEnv);

      assert.strictEqual(config.transport.type, 'http');
      assert.strictEqual(config.transport.port, 3456);
    });
  });

  it('defaults to stdio transport with no args or env', () => {
    const config = setup.parseConfig([], baseEnv);

    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('defaults headless to true for tests', () => {
    const env = {
      ...baseEnv,
      HEADLESS: 'true', // Explicit HEADLESS env var (no NODE_ENV magic)
    };

    const config = local(setup.parseConfig([], env));

    assert.strictEqual(config.headless, true);
  });

  it('uses --headless CLI arg to override env var', () => {
    const env = {
      ...baseEnv,
      HEADLESS: 'false', // Env says false, but CLI arg overrides
    };

    const config = local(setup.parseConfig(['--headless'], env));

    // CLI arg --headless should override HEADLESS env var
    assert.strictEqual(config.headless, true);
  });

  it('parses config from env object parameter', () => {
    const testEnv = {
      MS_CLIENT_ID: 'test-client-id',
      MS_CLIENT_SECRET: 'test-client-secret',
      MS_TENANT_ID: 'test-tenant-id',
    };

    const config = local(setup.parseConfig([], testEnv));

    assert.strictEqual(config.clientId, 'test-client-id');
    assert.strictEqual(config.tenantId, 'test-tenant-id');
  });

  it('uses empty array for args when args parameter is undefined', () => {
    const config = setup.parseConfig([], baseEnv);

    // Should parse successfully without CLI args
    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('parses HTTP port from env in test config', () => {
    const testPort = 5568; // Explicit test port
    const env = {
      ...baseEnv,
      PORT: testPort.toString(),
    };

    const config = local(setup.parseConfig([], env));

    assert.strictEqual(config.transport.type, 'http');
    assert.strictEqual(config.transport.port, testPort);
    // redirectUri is only set when explicitly provided via --redirect-uri
    assert.strictEqual(config.redirectUri, undefined);
  });

  it('parses HTTP port from CLI --port flag (overrides env)', () => {
    const envPort = 5568;
    const cliPort = 5569;
    const env = {
      ...baseEnv,
      PORT: envPort.toString(), // Env var should be overridden by CLI flag
    };

    const config = local(setup.parseConfig([`--port=${cliPort}`], env));

    assert.strictEqual(config.transport.type, 'http');
    assert.strictEqual(config.transport.port, cliPort); // CLI flag wins
    // redirectUri is only set when explicitly provided via --redirect-uri
    assert.strictEqual(config.redirectUri, undefined);
  });

  it('parses --redirect-uri when explicitly provided over HTTP', () => {
    const config = local(setup.parseConfig(['--port=4000', '--redirect-uri=https://example.com/callback'], baseEnv));

    assert.strictEqual(config.redirectUri, 'https://example.com/callback');
  });

  it('parses --auth=authorization-server without the Microsoft ids', () => {
    const config = setup.parseConfig(['--port=4000', '--base-url=https://mcp.example.com', '--auth=authorization-server', '--authorization-server-url=https://auth.example.com', '--authorization-server-client-id=mcp-outlook'], { AUTHORIZATION_SERVER_CLIENT_SECRET: 'test-secret' });

    assert.ok(config.auth === 'authorization-server');
    assert.strictEqual(config.authorizationServer.issuer, 'https://auth.example.com');
    assert.strictEqual(config.authorizationServer.resource, 'https://mcp.example.com/mcp');
    assert.strictEqual(config.authorizationServer.clientId, 'mcp-outlook');
  });

  it('parses --stdio explicitly', () => {
    const config = setup.parseConfig(['--stdio'], baseEnv);

    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('defaults to loopback-oauth auth mode', () => {
    const config = setup.parseConfig([], baseEnv);

    assert.strictEqual(config.auth, 'loopback-oauth');
  });

  it('defaults to loopback-oauth auth mode', () => {
    const config = setup.parseConfig([], baseEnv);

    assert.strictEqual(config.auth, 'loopback-oauth');
  });

  it('defaults logLevel to info', () => {
    const config = setup.parseConfig([], baseEnv);

    assert.strictEqual(config.logLevel, 'info');
  });

  it('refuses an argument without a value', () => {
    for (const name of ['log-level', 'resource-store-uri', 'base-url']) {
      for (const args of [[`--${name}=`], [`--${name}`], [`--${name}`, '--headless']]) assert.throws(() => setup.parseConfig(args, baseEnv), new RegExp(`--${name} is empty or has no value`));
    }
  });

  it('takes empty environment variables as not set', () => {
    const env = baseEnv;
    assert.deepStrictEqual(setup.parseConfig(['--port=3000'], { ...env, LOG_LEVEL: '', RESOURCE_STORE_URI: '', BASE_URL: '' }), setup.parseConfig(['--port=3000'], env));
  });

  it('parses LOG_LEVEL from env', () => {
    const env = {
      ...baseEnv,
      LOG_LEVEL: 'debug',
    };

    const config = setup.parseConfig([], env);

    assert.strictEqual(config.logLevel, 'debug');
  });

  it('parses --log-level from CLI', () => {
    const config = setup.parseConfig(['--log-level=error'], baseEnv);

    assert.strictEqual(config.logLevel, 'error');
  });

  it('CLI --log-level overrides LOG_LEVEL env var', () => {
    const env = {
      ...baseEnv,
      LOG_LEVEL: 'debug',
    };

    const config = setup.parseConfig(['--log-level=warn'], env);

    assert.strictEqual(config.logLevel, 'warn');
  });

  describe('server.json store entries', () => {
    type Entry = { name?: string; value?: string; default?: string; placeholder?: string; description?: string };
    const manifest = JSON.parse(fs.readFileSync(path.resolve('server.json'), 'utf8')) as { packages: { transport: { type: string }; environmentVariables: Entry[]; packageArguments: Entry[] }[] };
    const entries = (names: string[]) => manifest.packages.flatMap((p) => [...p.environmentVariables, ...p.packageArguments].filter((e) => names.includes(e.name ?? '')).map((e) => ({ transport: p.transport.type, ...e })));

    it('lists no token store entry whose value could pin a path', () => {
      for (const entry of entries(['TOKEN_STORE_URI', '--token-store-uri'])) {
        assert.strictEqual(entry.value, undefined);
        assert.strictEqual(entry.default, undefined);
      }
    });

    describe('resource store', () => {
      const resourceEntries = entries(['RESOURCE_STORE_URI', '--resource-store-uri']);

      it('lists the entries in both transports', () => {
        assert.strictEqual(resourceEntries.filter((e) => e.name === 'RESOURCE_STORE_URI').length, 2);
        assert.strictEqual(resourceEntries.filter((e) => e.name === '--resource-store-uri').length, 2);
      });

      it('carries no fixed value or default, so a generated configuration keeps the server default', () => {
        for (const entry of resourceEntries) {
          assert.strictEqual(entry.value, undefined, `${entry.transport} ${entry.name} has a value`);
          assert.strictEqual(entry.default, undefined, `${entry.transport} ${entry.name} has a default`);
        }
      });

      it('describes both cases of the default in the description', () => {
        for (const entry of resourceEntries.filter((e) => e.name === 'RESOURCE_STORE_URI')) assert.ok(entry.description?.includes('.mcp-z/mcp-outlook/files beside the nearest .mcp.json, else ~/.mcp-z/mcp-outlook/files'), `${entry.transport}: ${entry.description}`);
      });

      it('shows the home form of the server default as the placeholder, and the code builds that default from the data directory', () => {
        const config = setup.parseConfig([], baseEnv);
        for (const entry of resourceEntries.filter((e) => e.name === 'RESOURCE_STORE_URI')) assert.strictEqual(entry.placeholder, `file://~/.mcp-z/${config.name}/files`);
        assert.strictEqual(config.resourceStoreUri, pathToFileURL(path.join(config.baseDir, config.name, 'files')).href);
      });
    });
  });
});
