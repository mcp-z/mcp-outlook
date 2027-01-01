import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import type { Client } from '@microsoft/microsoft-graph-client';
import { z } from 'zod';
import { idSegment } from '../../lib/id-segment.ts';
import { checkNextLink } from './next-link.ts';

export const DEFAULT_FOLDER = 'inbox';

export const FolderSchema = z
  .string()
  .trim()
  .min(1)
  .default(DEFAULT_FOLDER)
  .describe(
    'Folder to read messages from. Default: inbox. Leave it unset for a general request such as "download my email" or "all my messages": people mean their inbox. Set it only when the user names another place: sent, drafts, spam, trash, or the name of an Outlook folder. Use all (the whole mailbox except spam and trash) only when the user asks for archived mail or for mail outside the inbox. A whole mailbox can take a long time. The query filters within this folder. With a pageToken, pass the same folder again.'
  );

export const ResultFolderSchema = z.string().describe('Folder the messages were read from');

export interface MailFolder {
  name: string;
  /** Message collection of the folder, after the Graph version; absent for the whole mailbox. */
  path?: string;
  /** Folder ids whose messages are left out of the whole mailbox. */
  leaveOut?: ReadonlySet<string>;
}

interface GraphFolder {
  id: string;
  displayName?: string | null;
  childFolderCount?: number | null;
}

const FOLDERS_PATH = '/me/mailFolders';
const KNOWN_FOLDERS = new Map([
  ['inbox', 'inbox'],
  ['sent', 'sentitems'],
  ['drafts', 'drafts'],
  ['spam', 'junkemail'],
  ['trash', 'deleteditems'],
]);

/** Every folder in a folder collection, with the folders inside them. */
async function listFolders(graph: Client, collection: string): Promise<GraphFolder[]> {
  let page = await graph.api(collection).select('id,displayName,childFolderCount').top(100).get();
  const folders: GraphFolder[] = [...(page.value ?? [])];
  while (page['@odata.nextLink']) {
    page = await graph.api(checkNextLink(page['@odata.nextLink'], collection)).get();
    folders.push(...(page.value ?? []));
  }
  const inside: GraphFolder[] = [];
  for (const folder of folders) {
    if (folder.childFolderCount) inside.push(...(await listFolders(graph, `${FOLDERS_PATH}/${idSegment(folder.id)}/childFolders`)));
  }
  return [...folders, ...inside];
}

async function spamAndTrashIds(graph: Client): Promise<Set<string>> {
  const ids = new Set<string>();
  for (const known of ['junkemail', 'deleteditems']) {
    const folder = (await graph.api(`${FOLDERS_PATH}/${known}`).select('id').get()) as GraphFolder;
    ids.add(folder.id);
    for (const child of await listFolders(graph, `${FOLDERS_PATH}/${known}/childFolders`)) ids.add(child.id);
  }
  return ids;
}

/** Find the folder a tool call names. An unknown name is an error, never an empty result. */
export async function resolveFolder(graph: Client, ref: string): Promise<MailFolder> {
  const wanted = ref.trim();
  const key = wanted.toLowerCase();
  if (key === 'all') return { name: key, leaveOut: await spamAndTrashIds(graph) };
  const known = KNOWN_FOLDERS.get(key);
  if (known) return { name: key, path: `${FOLDERS_PATH}/${known}/messages` };

  const folders = await listFolders(graph, FOLDERS_PATH);
  const matches = folders.filter((f) => f.id === wanted || f.displayName?.toLowerCase() === key);
  const [match] = matches;
  if (!match) {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Folder not found: "${wanted}". Use inbox, sent, drafts, spam, trash, all, or one of these folders: ${folders.map((f) => f.displayName).join(', ')}`);
  }
  if (matches.length > 1) {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, `${matches.length} folders are named "${wanted}". Use the id of one of them: ${matches.map((f) => f.id).join(', ')}`);
  }
  return { name: match.displayName ?? wanted, path: `${FOLDERS_PATH}/${idSegment(match.id)}/messages` };
}
