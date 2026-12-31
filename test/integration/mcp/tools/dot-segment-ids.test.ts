import '../../../lib/env-loader.ts';
import { mcp } from '@mcp-z/mcp-outlook';
import type { MicrosoftAuthProvider } from '@mcp-z/oauth-microsoft';
import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import { Client } from '@microsoft/microsoft-graph-client';
import assert from 'assert';
import { fetchOutlookMessage } from '../../../../src/email/parsing/message-extraction.ts';
import { createExtra } from '../../../lib/create-extra.ts';

// No account. The auth provider counts every request the Graph client prepares, so a count of 0 means nothing was sent.
// An id of "." or ".." is not changed by encodeURIComponent, and the request URL then drops a path segment (".." -> /v1.0/me/).
describe('outlook ids that are a dot segment', () => {
  let tokenRequests = 0;
  const auth = {
    getAccessToken: async () => {
      tokenRequests += 1;
      return 'not-a-real-token';
    },
  } as unknown as MicrosoftAuthProvider;

  beforeEach(() => {
    tokenRequests = 0;
  });

  function extraWithAuth() {
    const extra = createExtra();
    extra.authContext.auth = auth;
    return extra;
  }

  // The server parses input with the tool's schema first, which trims.
  type AnyTool = { config: { inputSchema: { parse: (v: unknown) => unknown } }; handler: (input: never, extra: never) => Promise<unknown> };
  async function call(tool: AnyTool, input: Record<string, unknown>): Promise<unknown> {
    return tool.handler(tool.config.inputSchema.parse(input) as never, extraWithAuth() as never);
  }

  function assertInvalidParams(error: unknown): boolean {
    assert.ok(error instanceof ProtocolError, String(error));
    assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
    return true;
  }

  // Ids encodeURIComponent cannot encode answer like a dot segment.
  const dots = ['.', '..', ' .. ', ' . ', '\ud800', 'a\udc00b'];

  const tools: Array<[string, () => AnyTool, (id: string) => Record<string, unknown>]> = [
    ['label-add', () => mcp.toolFactories.labelAdd() as unknown as AnyTool, (id) => ({ id, labels: ['Red category'] })],
    ['message-get', () => mcp.toolFactories.messageGet() as unknown as AnyTool, (id) => ({ id })],
    ['message-mark-read', () => mcp.toolFactories.messageMarkRead() as unknown as AnyTool, (id) => ({ id })],
    ['message-respond', () => mcp.toolFactories.messageRespond() as unknown as AnyTool, (id) => ({ id, body: 'hello' })],
    ['message-move-to-trash', () => mcp.toolFactories.messageMoveToTrash() as unknown as AnyTool, (id) => ({ ids: [id] })],
    ['label-delete', () => mcp.toolFactories.labelDelete() as unknown as AnyTool, (id) => ({ ids: [id] })],
  ];

  for (const [name, make, input] of tools) {
    for (const id of dots) {
      it(`${name} refuses ${JSON.stringify(id)} as InvalidParams and sends nothing`, async () => {
        await assert.rejects(call(make(), input(id)), assertInvalidParams);
        assert.strictEqual(tokenRequests, 0, 'no request was prepared');
      });
    }
  }

  for (const name of ['message-move-to-trash', 'label-delete'] as const) {
    it(`${name} refuses the whole call before the first request when one id is a dot segment`, async () => {
      const entry = tools.find(([n]) => n === name);
      assert.ok(entry);
      const [, make] = entry;
      await assert.rejects(call(make(), { ids: ['ordinary-id-1', 'ordinary-id-2', '..', 'ordinary-id-3'] }), assertInvalidParams);
      assert.strictEqual(tokenRequests, 0, 'no request was prepared, not even for the ids before the bad one');
    });
  }

  // The resource and fetchOutlookMessage have no schema to trim, and " .. " encodes to the one segment %20..%20, which is safe.
  for (const id of dots) {
    if (id !== id.trim()) continue;
    it(`the email resource refuses ${JSON.stringify(id)} and sends nothing`, async () => {
      const resource = mcp.resourceFactories.email();
      const result = await resource.handler(new URL('outlook://messages/x'), { id } as never, extraWithAuth() as never);
      assert.strictEqual(tokenRequests, 0, 'no request was prepared');
      const text = (result.contents[0] as { text: string }).text;
      assert.ok(JSON.parse(text).error, text);
    });

    it(`fetchOutlookMessage refuses ${JSON.stringify(id)} as InvalidParams and sends nothing`, async () => {
      const graph = Client.initWithMiddleware({ authProvider: auth });
      await assert.rejects(fetchOutlookMessage(graph, id), assertInvalidParams);
      assert.strictEqual(tokenRequests, 0, 'no request was prepared');
    });
  }
});
