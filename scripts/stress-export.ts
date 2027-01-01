#!/usr/bin/env node

/**
 * Outlook export stress test, against the real test account. Run it by hand when the export or paging changes:
 *
 *   npm run test:stress
 *
 * Runs many exports of the newest messages at once, until Microsoft Graph throttles requests to the mailbox,
 * and checks every file against Graph's own list of messages. It creates no mail, and removes the files it exported.
 * Do not run it while CI or another test run uses the same account.
 */

import '../test/lib/env-loader.ts';
import { type EnrichedExtra, LoopbackOAuthProvider } from '@mcp-z/oauth-microsoft';
import type { CallToolResult } from '@mcp-z/server';
import { Client } from '@microsoft/microsoft-graph-client';
import assert from 'assert';
import { parse } from 'csv-parse/sync';
import { mkdir, readFile, rm } from 'fs/promises';
import * as path from 'path';
import { fileURLToPath, pathToFileURL } from 'url';
import { MS_SCOPE } from '../src/constants.ts';
import createStore from '../src/lib/create-store.ts';
import createTool, { type Input, type Output } from '../src/mcp/tools/messages-export-csv.ts';
import type { StorageExtra } from '../src/types.ts';
import { createConfig } from '../test/lib/config.ts';

const FOLDER = 'sent';
const MESSAGES = 100;
/** Graph serves four requests at a time for one mailbox. */
const EXPORTS_AT_ONCE = 20;
const MAX_ROUNDS = 10;

async function newestIds(graph: Client): Promise<string[]> {
  const page = await graph.api('/me/mailFolders/sentitems/messages').select('id').top(MESSAGES).get();
  return (page.value as { id: string }[]).map((message) => message.id).sort();
}

/** Count the throttled answers from Graph; every request and answer passes through unchanged. */
function countThrottled(): () => number {
  let throttled = 0;
  const send = globalThis.fetch;
  globalThis.fetch = async (...args) => {
    const response = await send(...args);
    if (response.status === 429) throttled += 1;
    return response;
  };
  return () => throttled;
}

async function stressExport(): Promise<void> {
  const throttled = countThrottled();
  const logger = { debug() {}, info() {}, warn: console.warn, error: console.error };
  const config = createConfig();
  const tokenStore = await createStore<unknown>('file://.//.tokens/store.json');
  const provider = new LoopbackOAuthProvider({ service: config.name, clientId: config.clientId, clientSecret: config.clientSecret, tenantId: config.tenantId, scope: MS_SCOPE, headless: true, logger, tokenStore });
  const graph = Client.initWithMiddleware({ authProvider: provider.toAuthProvider(await provider.getUserEmail()) });
  const exportCsv = provider.authMiddleware().withToolAuth(createTool()).handler as unknown as (input: Input, extra: EnrichedExtra & StorageExtra) => Promise<CallToolResult>;

  const store = path.resolve('.tmp', `stress-export-${process.pid}`);
  await mkdir(store, { recursive: true });
  try {
    const expected = await newestIds(graph);
    assert.strictEqual(expected.length, MESSAGES, `the ${FOLDER} folder has too few messages`);

    const exportAndCheck = async () => {
      const extra = { logger, storageContext: { resourceStoreUri: pathToFileURL(store).href, transport: { type: 'stdio' } } } as unknown as EnrichedExtra & StorageExtra;
      const answer = await exportCsv({ folder: FOLDER, maxItems: MESSAGES, filename: 'stress.csv', contentType: 'text', excludeThreadHistory: false }, extra);
      const result = (answer.structuredContent as { result: Output }).result;
      assert.ok(result.type === 'success', `export answered ${result.type}`);

      const rows = parse(await readFile(fileURLToPath(result.uri), 'utf8'), { columns: true }) as { id: string }[];
      assert.deepStrictEqual(rows.map((row) => row.id).sort(), expected, 'the file must hold every message exactly once');
      assert.strictEqual(result.rowCount, expected.length);
    };

    for (let round = 1; round <= MAX_ROUNDS && throttled() === 0; round += 1) {
      const started = Date.now();
      const results = await Promise.allSettled(Array.from({ length: EXPORTS_AT_ONCE }, exportAndCheck));
      const failures = results.flatMap((result) => (result.status === 'rejected' ? [result.reason] : []));
      console.log(`Round ${round}: ${results.length - failures.length} of ${results.length} exports complete with ${MESSAGES} messages each, ${throttled()} requests throttled, ${Math.round((Date.now() - started) / 1000)} s`);
      if (failures.length > 0) throw failures[0];
    }
    assert.ok(throttled() > 0, `Graph never throttled a request in ${MAX_ROUNDS} rounds, so nothing was proven`);
    console.log('Passed: Graph throttled requests, and no message was lost');
  } finally {
    await rm(store, { recursive: true, force: true });
  }
}

stressExport().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
