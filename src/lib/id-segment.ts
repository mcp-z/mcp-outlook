import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';

/**
 * The id as one path segment of a Graph request. encodeURIComponent leaves "." and ".." unchanged and the
 * request URL then drops a segment (".." turns /me/messages/.. into /me/), so those two ids are refused,
 * and so is an id it cannot encode (an unpaired surrogate).
 */
export function idSegment(id: string): string {
  if (id === '.' || id === '..') throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Invalid id "${id}"`);
  try {
    return encodeURIComponent(id);
  } catch {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Invalid id');
  }
}
