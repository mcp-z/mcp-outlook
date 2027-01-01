/** Outlook message CSV export tool - streams results to file without loading all data into context */

import { EmailContentTypeSchema, ExcludeThreadHistorySchema, extractCurrentMessageFromHtml, extractCurrentMessageFromHtmlToText } from '@mcp-z/email';
import type { EnrichedExtra } from '@mcp-z/oauth-microsoft';
import { schemas } from '@mcp-z/oauth-microsoft';

const { AuthRequiredBranchSchema } = schemas;

import { type CallToolResult, getFileUri, ProtocolError, ProtocolErrorCode, reserveFile, type ToolModule } from '@mcp-z/server';
import { Client } from '@microsoft/microsoft-graph-client';
import type * as MicrosoftGraph from '@microsoft/microsoft-graph-types';
import { stringify } from 'csv-stringify/sync';
import { type FileHandle, open, unlink } from 'fs/promises';
import { z } from 'zod';
import { executeQuery as executeOutlookQuery } from '../../email/querying/execute-query.ts';
import { DEFAULT_FOLDER, FolderSchema, ResultFolderSchema, resolveFolder } from '../../email/querying/mail-folder.ts';
import { cutToMaxItems } from '../../email/querying/paging-decisions.ts';
import { InvalidQueryError, OutlookQueryParameterSchema, parseOutlookQueryParameter } from '../../schemas/outlook-query-schema.ts';
import type { StorageExtra } from '../../types.ts';

const DEFAULT_PAGE_SIZE = 50;
const DEFAULT_MAX_ITEMS = 10000;
const MAX_EXPORT_ITEMS = 50000;

const ExportResultSchema = z.object({
  folder: ResultFolderSchema,
  uri: z.string().describe('File URI (file:// or http://)'),
  filename: z.string().describe('Stored filename'),
  rowCount: z.number().describe('Number of messages exported'),
  truncated: z.boolean().describe('Whether export was truncated at maxItems'),
});

const inputSchema = z.object({
  folder: FolderSchema,
  query: OutlookQueryParameterSchema.optional().describe('Structured query object or JSON string for filtering messages. Use query-syntax prompt for reference and kqlQuery for KQL syntax.'),
  maxItems: z.number().int().positive().max(MAX_EXPORT_ITEMS).default(DEFAULT_MAX_ITEMS).describe(`Maximum messages to export (default: ${DEFAULT_MAX_ITEMS}, max: ${MAX_EXPORT_ITEMS})`),
  filename: z.string().trim().min(1).default('outlook-messages.csv').describe('Output filename (default: outlook-messages.csv)'),
  contentType: EmailContentTypeSchema,
  excludeThreadHistory: ExcludeThreadHistorySchema,
});

// Success branch schema
const successBranchSchema = ExportResultSchema.extend({
  type: z.literal('success'),
});

// Output schema with auth_required support
const outputSchema = z.discriminatedUnion('type', [successBranchSchema, AuthRequiredBranchSchema]);

const config = {
  description: 'Export Outlook messages to CSV with streaming pagination. Exports the inbox, which is what a request to download email means, unless the user names another folder. Returns file URI. Use query-syntax prompt for query reference.',
  inputSchema: inputSchema,
  outputSchema: z.object({
    result: outputSchema,
  }),
} as const;

export type Input = z.infer<typeof inputSchema>;
export type Output = z.infer<typeof outputSchema>;

/**
 * Handler for outlook-messages-export-csv tool
 *
 * CRITICAL: Streaming implementation per user requirements
 * - Generate UUID upfront
 * - Write CSV header immediately
 * - Append rows as batches arrive
 * - Delete partial file on error
 * - The Graph client waits when Microsoft asks for it; any other error fails the whole export
 */
async function handler({ folder = DEFAULT_FOLDER, query, maxItems, filename, contentType, excludeThreadHistory }: Input, extra: EnrichedExtra & StorageExtra): Promise<CallToolResult> {
  const logger = extra.logger;
  const { storageContext } = extra;
  const { transport, resourceStoreUri, baseUrl } = storageContext;

  // Reserve file location for streaming write (creates directory, generates ID, formats filename)
  const reservation = await reserveFile(filename, {
    resourceStoreUri,
  });
  const { storedName, fullPath } = reservation;

  logger.info('outlook.messages.export-csv starting streaming export', { path: fullPath, maxItems });

  let handle: FileHandle | undefined;

  try {
    const parsedQuery = parseOutlookQueryParameter(query);

    logger.info('outlook.messages.export-csv called', {
      folder,
      query: parsedQuery,
      maxItems,
      filename,
      accountId: extra.authContext.accountId,
    });

    const graph = Client.initWithMiddleware({ authProvider: extra.authContext.auth });

    // Create CSV headers (all email fields)
    const csvHeaders = ['id', 'threadId', 'from', 'to', 'cc', 'bcc', 'subject', 'date', 'snippet', 'body', 'provider', 'labels'];

    // Open the file and write headers immediately. Every write is awaited, so a failure rejects here instead of becoming an unhandled event.
    handle = await open(fullPath, 'w');
    const headerLine = stringify([csvHeaders], { header: false, quoted: true, quote: '"', escape: '"' });
    await handle.appendFile(headerLine, 'utf-8');

    const mailFolder = await resolveFolder(graph, folder);

    // Internal pagination loop - append to CSV with each batch
    // If any error occurs, fail the whole operation and clean up
    let totalRows = 0;
    let nextPageToken: string | undefined;
    let truncated = false;
    const started = Date.now();

    while (totalRows < maxItems) {
      const remainingItems = maxItems - totalRows;
      const pageSize = Math.min(remainingItems, DEFAULT_PAGE_SIZE);

      const exec: {
        items: Array<{
          id: string;
          threadId?: string;
          from: string;
          to: string;
          cc: string;
          bcc: string;
          subject: string;
          date: string;
          snippet: string;
          body: string;
          provider: string;
          labels: string;
        }>;
        metadata?: { nextPageToken?: string };
      } = await executeOutlookQuery(
        graph,
        parsedQuery,
        {
          logger,
          folder: mailFolder,
          pageSize,
          ...(nextPageToken !== undefined && { pageToken: nextPageToken }),
          includeBody: true, // Always include body for CSV export
          limit: pageSize,
        },
        (m: unknown) => {
          const message = m as MicrosoftGraph.Message;
          const to = Array.isArray(message?.toRecipients)
            ? message.toRecipients
                .map((r: MicrosoftGraph.Recipient) => r?.emailAddress?.address ?? (r as { address?: string })?.address)
                .filter(Boolean)
                .join(', ')
            : '';
          const cc = Array.isArray(message?.ccRecipients)
            ? message.ccRecipients
                .map((r: MicrosoftGraph.Recipient) => r?.emailAddress?.address ?? (r as { address?: string })?.address)
                .filter(Boolean)
                .join(', ')
            : '';
          const bcc = Array.isArray(message?.bccRecipients)
            ? message.bccRecipients
                .map((r: MicrosoftGraph.Recipient) => r?.emailAddress?.address ?? (r as { address?: string })?.address)
                .filter(Boolean)
                .join(', ')
            : '';
          const fromAddr = message?.from?.emailAddress?.address ?? (message?.from as { address?: string })?.address ?? '';
          const categories = Array.isArray(message?.categories) ? message.categories.join(';') : '';

          // Process body based on contentType and excludeThreadHistory options
          let body = message?.body?.content ?? '';
          const isHtml = message?.body?.contentType?.toLowerCase() === 'html';

          if (isHtml && excludeThreadHistory) {
            body = extractCurrentMessageFromHtml(body);
          }

          if (isHtml && contentType === 'text') {
            body = excludeThreadHistory ? extractCurrentMessageFromHtmlToText(body) : extractCurrentMessageFromHtmlToText(message?.body?.content ?? '');
          }

          return {
            id: String(message?.id ?? ''),
            threadId: message?.conversationId ? String(message.conversationId) : '',
            from: fromAddr,
            to,
            cc,
            bcc,
            subject: message?.subject ?? '',
            date: message?.receivedDateTime ?? '',
            snippet: message?.bodyPreview ?? '',
            body,
            provider: 'outlook' as const,
            labels: categories,
          };
        }
      );

      // The next-page link fixes $top at the first page's size, so a batch can hold more than is still wanted
      const cut = cutToMaxItems(exec.items, totalRows, maxItems, Boolean(exec.metadata?.nextPageToken));
      truncated = cut.truncated;

      const csvRows = cut.rows.map((item) => {
        return [item.id, item.threadId, item.from, item.to, item.cc, item.bcc, item.subject, item.date, item.snippet, item.body, item.provider, item.labels];
      });

      // Append rows to CSV file immediately
      if (csvRows.length > 0) {
        const rowsContent = stringify(csvRows, { header: false, quoted: true, quote: '"', escape: '"' });
        await handle.appendFile(rowsContent, 'utf-8');
      }

      totalRows += cut.rows.length;
      nextPageToken = exec.metadata?.nextPageToken;

      logger.info('outlook.messages.export-csv batch written', {
        batchSize: cut.rows.length,
        totalRows,
        hasMore: Boolean(nextPageToken),
      });

      // A page can be empty while more pages follow, so only a missing token ends the export
      if (!nextPageToken) {
        break;
      }
    }

    // A close failure is an export failure: the file may be incomplete.
    const written = handle;
    handle = undefined;
    await written.close();

    const durationMs = Date.now() - started;

    logger.info('outlook.messages.export-csv completed', {
      rowCount: totalRows,
      truncated,
      durationMs,
      filename: storedName,
    });

    // Generate URI based on transport type (stdio: file://, HTTP: http://)
    const uri = getFileUri(storedName, transport, {
      resourceStoreUri,
      ...(baseUrl && { baseUrl }),
      endpoint: '/files',
    });

    const result: Output = {
      type: 'success' as const,
      folder: mailFolder.name,
      uri,
      filename: storedName,
      rowCount: totalRows,
      truncated,
    };

    return {
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify(result),
        },
      ],
      structuredContent: { result },
    };
  } catch (error) {
    // CRITICAL: close the file, then clean up the partial CSV file on error
    try {
      await handle?.close();
    } catch (_closeError) {
      logger.debug('Could not close CSV file after error', { path: fullPath });
    }
    try {
      await unlink(fullPath);
      logger.debug('Cleaned up partial CSV file after error', { path: fullPath });
    } catch (_cleanupError) {
      logger.debug('Could not clean up CSV file (may not exist)', { path: fullPath });
    }

    if (error instanceof ProtocolError) throw error;
    if (error instanceof InvalidQueryError) throw new ProtocolError(ProtocolErrorCode.InvalidParams, error.message);

    const message = error instanceof Error ? error.message : String(error);
    logger.error('outlook.messages.export-csv error', { error: message });

    // A file system or path-validation error names the store path in its message and stack; over HTTP the caller gets the error code only.
    const code = (error as { code?: unknown } | null)?.code;
    if (transport.type === 'http' && typeof code === 'string' && /^E[A-Z0-9_]+$/.test(code)) {
      throw new ProtocolError(ProtocolErrorCode.InternalError, `Error exporting messages to CSV: ${code}`);
    }

    throw new ProtocolError(ProtocolErrorCode.InternalError, `Error exporting messages to CSV: ${message}`, {
      stack: error instanceof Error ? error.stack : undefined,
    });
  }
}

export default function createTool() {
  return {
    name: 'messages-export-csv',
    config,
    handler,
  } satisfies ToolModule;
}
