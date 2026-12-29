import type { Client } from '@microsoft/microsoft-graph-client';
import { toGraphFilter } from '../../src/email/querying/query-builder.ts';
import type { OutlookQuery } from '../../src/schemas/outlook-query-schema.ts';
import waitFor from './wait-for.ts';

// Type for error objects that may have status/code properties
type ErrorWithStatus = {
  status?: number;
  statusCode?: number;
  code?: number | string;
};

// Type for message objects returned by Graph API
type GraphMessage = {
  id?: string;
  [key: string]: unknown;
};

interface WaitForSearchOptions {
  expectedId?: string; // Wait for specific message ID in results
  select?: string; // Fields to select (default: 'id,subject')
}

/**
 * Wait for Microsoft Graph message search results using the same query compilation (OutlookQuery → toGraphFilter) as the message-search tool.
 * With `expectedId`, waits until that message is among the results. A 404 or 5xx means "not yet"; any other error fails at once.
 */
export default function waitForSearch(client: Client, query: OutlookQuery, opts?: WaitForSearchOptions): Promise<unknown[]> {
  const select = opts?.select ?? 'id,subject';
  const { search, filter } = toGraphFilter(query) || {};
  return waitFor(`search results for ${JSON.stringify(query)}${opts?.expectedId ? ` including ${opts.expectedId}` : ''}`, async () => {
    try {
      let request = client.api('/me/messages').select(select).top(50);
      if (search) request = request.search(search);
      if (filter) request = request.filter(filter);
      const response = await request.get();
      const messages: GraphMessage[] = response?.value || [];
      if (opts?.expectedId ? !messages.some((m) => m.id === opts.expectedId) : messages.length === 0) return undefined;
      return messages;
    } catch (error) {
      const statusRaw = error && typeof error === 'object' ? (error as ErrorWithStatus).status || (error as ErrorWithStatus).statusCode || (error as ErrorWithStatus).code : undefined;
      const status = typeof statusRaw === 'number' ? statusRaw : undefined;
      if (status !== 404 && !(status !== undefined && status >= 500 && status < 600)) throw error;
      return undefined;
    }
  });
}
