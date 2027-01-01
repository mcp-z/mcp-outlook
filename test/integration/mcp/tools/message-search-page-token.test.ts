import '../../../lib/env-loader.ts';
import { mcp } from '@mcp-z/mcp-outlook';
import type { MicrosoftAuthProvider } from '@mcp-z/oauth-microsoft';
import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import assert from 'assert';
import * as http from 'http';
import type { AddressInfo } from 'net';
import type { Input } from '../../../../src/mcp/tools/message-search.ts';
import { createExtra } from '../../../lib/create-extra.ts';

// No account: a page token is refused before any request. The auth provider counts every request the Graph client prepares,
// and a local listener counts connections for a link that names its host (an https link to this http port still connects).
describe('message-search page token from the caller', () => {
  let listener: http.Server;
  let connections = 0;
  let tokenRequests = 0;
  let port = 0;

  before(async () => {
    listener = http.createServer((_req, res) => res.end('{"value":[]}'));
    listener.on('connection', () => {
      connections += 1;
    });
    await new Promise<void>((resolve) => listener.listen(0, '127.0.0.1', resolve));
    port = (listener.address() as AddressInfo).port;
  });
  after(async () => {
    listener.closeAllConnections();
    await new Promise<void>((resolve) => listener.close(() => resolve()));
  });
  beforeEach(() => {
    connections = 0;
    tokenRequests = 0;
  });

  const forge = (link: string, mode?: string) => `v3:${Buffer.from(JSON.stringify({ v: 3, link, offset: 0, ...(mode && { mode }) }), 'utf8').toString('base64url')}`;

  async function search(pageToken: string, query?: Input['query']): Promise<unknown> {
    const extra = createExtra();
    extra.authContext.auth = {
      getAccessToken: async () => {
        tokenRequests += 1;
        return 'not-a-real-token';
      },
    } as unknown as MicrosoftAuthProvider;
    const input = { ...(query && { query }), pageSize: 3, pageToken, fields: 'id', shape: 'objects', contentType: 'text', excludeThreadHistory: false } as Input;
    return mcp.toolFactories.messageSearch().handler(input, extra);
  }

  const refused = (): Array<[string, string]> => [
    ['another host', `https://127.0.0.1:${port}/v1.0/me/mailFolders/inbox/messages?$skip=3`],
    ['another host, bare', `https://127.0.0.1:${port}/steal`],
    ['a private address', 'https://10.0.0.1/v1.0/me/mailFolders/inbox/messages?$skip=3'],
    ['a cloud metadata address', 'https://169.254.169.254/latest/meta-data'],
    ['another Graph path', '/me/drafts?$top=3'],
    ['the whole mailbox instead of the folder', '/me/messages?$skip=3'],
    ['another folder', "/me/mailFolders('sentitems')/messages?$skip=3"],
    ['another Graph user', '/users?$top=3'],
    ['a dot-dot segment', '/me/mailFolders/inbox/messages/../../me/mailFolders'],
    ['an encoded dot-dot segment', '/me/mailFolders/inbox/messages/%2e%2e/%2e%2e/users'],
    ['a backslash', '/me/mailFolders/inbox/messages\\..\\users'],
    ['a scheme-relative host', `//127.0.0.1:${port}/me/mailFolders/inbox/messages`],
    ['a link with a fragment', '/me/mailFolders/inbox/messages?x=a#b'],
    ['a link with a raw space', '/me/mailFolders/inbox/messages?x=a b'],
    ['a link with a non-ASCII letter', '/me/mailFolders/inbox/messages?u=\u00fc'],
    ['a link with a raw tab', '/me/mailFolders/inbox/messages?x=a\tb'],
    ['an http link', `http://127.0.0.1:${port}/me/mailFolders/inbox/messages?$skip=3`],
  ];

  for (const mode of [undefined, 'search', 'filter']) {
    for (const query of [undefined, { subject: 'test' }]) {
      for (const [label, link] of refused()) {
        it(`refuses a token carrying ${label} (mode ${mode ?? 'none'}${query ? ', with a query' : ''}) and sends nothing`, async () => {
          await assert.rejects(search(forge(link, mode), query), (error: unknown) => {
            assert.ok(error instanceof ProtocolError, String(error));
            assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
            assert.match(error.message, /Invalid pageToken/);
            return true;
          });
          assert.strictEqual(tokenRequests, 0, 'no request was prepared');
          assert.strictEqual(connections, 0, 'the listener was never reached');
        });
      }
    }
  }
});
