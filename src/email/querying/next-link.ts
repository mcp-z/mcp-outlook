import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';

const GRAPH_HOST = 'graph.microsoft.com';
const GRAPH_VERSION_PATH = '/v1.0';
const MESSAGES_PATH = `${GRAPH_VERSION_PATH}/me/messages`;

function refuse(reason: string): never {
  throw new ProtocolError(ProtocolErrorCode.InternalError, `Microsoft Graph returned a next-page link that cannot be followed (${reason}); results would be incomplete`);
}

// Graph may percent-encode an id differently from the request, and writes a folder as mailFolders('id'), so path segments are compared decoded and split.
const segments = (pathname: string) =>
  JSON.stringify(
    pathname
      .split('/')
      .map(decodeURIComponent)
      .flatMap((segment) => {
        const folder = /^mailFolders\('(.+)'\)$/.exec(segment);
        return folder ? ['mailFolders', folder[1]] : [segment];
      })
  );

/**
 * Check an `@odata.nextLink` and return its path and query after the version (`/me/messages?...`),
 * as the URL parser writes them. Microsoft says to follow the whole link and not to rebuild it, so nothing is decoded or reordered.
 * `path` is the collection the link must page, after the version; without it, the message list.
 */
export function checkNextLink(link: string, path?: string): string {
  let url: URL;
  try {
    url = new URL(link);
  } catch {
    return refuse('not a URL');
  }
  if (url.protocol !== 'https:') return refuse(`scheme ${url.protocol.slice(0, -1)}`);
  if (url.host !== GRAPH_HOST) return refuse(`host ${url.host}`);
  const expected = path === undefined ? url.pathname === MESSAGES_PATH : segments(url.pathname) === segments(`${GRAPH_VERSION_PATH}${path}`);
  if (!expected) return refuse(`path ${url.pathname}`);
  return url.pathname.slice(GRAPH_VERSION_PATH.length) + url.search;
}
