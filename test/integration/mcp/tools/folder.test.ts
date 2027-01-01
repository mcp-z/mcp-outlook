import '../../../lib/env-loader.ts';
import { mcp } from '@mcp-z/mcp-outlook';
import { type CallToolResult, ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import { Client } from '@microsoft/microsoft-graph-client';
import assert from 'assert';
import { readFile, rm } from 'fs/promises';
import * as path from 'path';
import { fileURLToPath, pathToFileURL } from 'url';
import type { Input } from '../../../../src/mcp/tools/message-search.ts';
import { createExtra, type TypedHandler } from '../../../lib/create-extra.ts';
import createMiddlewareContext from '../../../lib/create-middleware-context.ts';
import { throwFailures } from '../../../lib/throw-failures.ts';
import waitFor from '../../../lib/wait-for.ts';

interface Found {
  folder: string;
  items: { id: string; subject: string }[];
  nextPageToken?: string;
}

const resultOf = <T>(answer: CallToolResult): T => (answer.structuredContent as { result: T }).result;

describe('folder option', () => {
  const runId = `ci-folder-${Date.now()}${Math.random().toString(36).slice(2, 8)}`;
  const store = path.resolve('.tmp', `folder-${process.pid}`);
  const parentName = `${runId} parent`;
  const childName = `${runId} child`;
  const messages: string[] = [];
  const folders: string[] = [];
  let graph: Client;
  let search: TypedHandler<Input>;
  let exportCsv: TypedHandler<Record<string, unknown>, ReturnType<typeof createExtra>>;

  before(async () => {
    const context = await createMiddlewareContext();
    graph = Client.initWithMiddleware({ authProvider: context.auth });
    search = context.middleware.withToolAuth(mcp.toolFactories.messageSearch()).handler as TypedHandler<Input>;
    exportCsv = context.middleware.withToolAuth(mcp.toolFactories.messagesExportCsv()).handler as typeof exportCsv;

    const newFolder = async (at: string, displayName: string) => {
      const { id } = await graph.api(at).post({ displayName });
      folders.push(id);
      return id as string;
    };
    const parent = await newFolder('/me/mailFolders', parentName);
    const child = await newFolder(`/me/mailFolders/${parent}/childFolders`, childName);
    const inTrash = await newFolder('/me/mailFolders/deleteditems/childFolders', `${runId} in trash`);
    const places = { inbox: 'inbox', 'inbox two': 'inbox', 'inbox three': 'inbox', drafts: 'drafts', spam: 'junkemail', trash: 'deleteditems', child, 'in trash': inTrash };
    for (const [name, folder] of Object.entries(places)) {
      const created = await graph.api(`/me/mailFolders/${folder}/messages`).post({ subject: `${runId} ${name}`, isRead: false, categories: [`ci-category ${name}`], body: { contentType: 'Text', content: name } });
      messages.push(created.id);
    }
  });

  after(async () => {
    const failures: unknown[] = [];
    const attempt = (work: Promise<unknown>) => work.catch((error) => failures.push(error));
    await attempt(rm(store, { recursive: true, force: true }));
    for (const id of messages) await attempt(graph.api(`/me/messages/${encodeURIComponent(id)}`).delete());
    // A folder goes before the folder that holds it
    for (const id of [...folders].reverse()) await attempt(graph.api(`/me/mailFolders/${encodeURIComponent(id)}`).delete());
    throwFailures('folder cleanup failed', failures);
  });

  const run = async (input: Partial<Input>): Promise<Found> => resultOf<Found>(await search({ pageSize: 50, fields: 'id,subject', shape: 'objects', contentType: 'text', excludeThreadHistory: false, ...input } as Input, createExtra()));
  const names = (found: Found) =>
    found.items
      .filter((item) => item.subject.startsWith(runId))
      .map((item) => item.subject.slice(runId.length + 1))
      .sort();

  const INBOX = ['inbox', 'inbox three', 'inbox two'];

  it('reads only the inbox when folder is not set', async () => {
    const found = await run({});
    assert.strictEqual(found.folder, 'inbox');
    assert.deepStrictEqual(names(found), INBOX);
  });

  for (const folder of ['drafts', 'spam', 'trash']) {
    it(`reads ${folder}`, async () => {
      const found = await run({ folder });
      assert.strictEqual(found.folder, folder);
      assert.deepStrictEqual(names(found), [folder]);
    });
  }

  it('reads the whole mailbox except spam, trash and the folders inside them with all', async () => {
    assert.deepStrictEqual(names(await run({ folder: 'all' })), ['child', 'drafts', ...INBOX]);
  });

  it('reads a folder inside another by name, in any letter case, and names it in the result', async () => {
    const found = await run({ folder: childName.toUpperCase() });
    assert.strictEqual(found.folder, childName);
    assert.deepStrictEqual(names(found), ['child']);
  });

  it('refuses a folder that does not exist and lists the folders', async () => {
    await assert.rejects(run({ folder: `${parentName} missing` }), (error: unknown) => {
      assert.ok(error instanceof ProtocolError);
      assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
      assert.match(error.message, /Folder not found/);
      assert.ok(error.message.includes(childName));
      return true;
    });
  });

  it('pages within the folder, and refuses the token in another folder', async () => {
    const first = await run({ pageSize: 1 });
    assert.ok(first.nextPageToken);
    const second = await run({ pageSize: 1, pageToken: first.nextPageToken });
    assert.notStrictEqual(second.items[0]?.id, first.items[0]?.id);
    await assert.rejects(run({ folder: 'drafts', pageSize: 1, pageToken: first.nextPageToken }), /Invalid pageToken; pass the same folder/);
  });

  it('applies read state together with a text search', async () => {
    const found = await waitFor('the inbox messages in the search index', async () => {
      const result = await run({ query: { subject: runId, isRead: false } });
      return names(result).length === INBOX.length ? result : undefined;
    });
    assert.deepStrictEqual(names(found), INBOX);
    assert.deepStrictEqual(names(await run({ query: { subject: runId, isRead: true } })), []);
  });

  it('exports only the inbox when folder is not set', async () => {
    const extra = createExtra({ resourceStoreUri: pathToFileURL(store).href, transport: { type: 'stdio' } });
    const result = resultOf<{ folder: string; uri: string }>(await exportCsv({ maxItems: 50, filename: 'folder.csv', contentType: 'text', excludeThreadHistory: false }, extra));
    assert.strictEqual(result.folder, 'inbox');
    const csv = await readFile(fileURLToPath(result.uri), 'utf8');
    assert.ok(csv.includes(`${runId} inbox two`));
    assert.ok(!csv.includes(`${runId} drafts`));
    assert.ok(csv.includes('"ci-category inbox two"'), 'the labels column holds the categories');
  });
});
