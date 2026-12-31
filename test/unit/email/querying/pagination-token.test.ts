import '../../../lib/env-loader.ts';
import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import assert from 'assert';
import { checkNextLink } from '../../../../src/email/querying/next-link.ts';
import { decodeNextPageToken, encodeNextPageToken } from '../../../../src/email/querying/pagination-token.ts';

// A v2 token as the previous version issued it: base64url of {"v":2,"skipToken":"abc","offset":0,"mode":"search"}, written as a literal.
const V2_TOKEN = 'v2:eyJ2IjoyLCJza2lwVG9rZW4iOiJhYmMiLCJvZmZzZXQiOjAsIm1vZGUiOiJzZWFyY2gifQ';
const EARLIER_VERSION = /issued by an earlier mcp-outlook version and cannot be used; repeat the search without pageToken/;

describe('pagination-token', () => {
  it('round-trips link, offset, and mode', () => {
    const link = '/me/messages?$select=id&$top=3&$skip=3';
    const token = encodeNextPageToken({ link, offset: 5, mode: 'search' });
    assert.ok(token.startsWith('v3:'), 'should use v3 prefix');
    const decoded = decodeNextPageToken(token);
    assert.strictEqual(decoded.link, link);
    assert.strictEqual(decoded.offset, 5);
    assert.strictEqual(decoded.mode, 'search');
  });

  it('omits the link for the first page', () => {
    const token = encodeNextPageToken({ offset: 0 });
    assert.ok(token.startsWith('v3:'), 'should use v3 prefix');
    const decoded = decodeNextPageToken(token);
    assert.strictEqual(decoded.link, undefined);
    assert.strictEqual(decoded.offset, 0);
  });

  it('decodes no token as the first page', () => {
    const decoded = decodeNextPageToken(undefined);
    assert.strictEqual(decoded.link, undefined);
    assert.strictEqual(decoded.offset, 0);
  });

  it('refuses a raw string token as issued by an earlier version', () => {
    assert.throws(
      () => decodeNextPageToken('not-a-token'),
      (error: unknown) => {
        assert.ok(error instanceof ProtocolError);
        assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
        assert.match(error.message, EARLIER_VERSION);
        return true;
      }
    );
  });

  it('refuses a v2 token as issued by an earlier version', () => {
    assert.throws(
      () => decodeNextPageToken(V2_TOKEN),
      (error: unknown) => {
        assert.ok(error instanceof ProtocolError);
        assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
        assert.match(error.message, EARLIER_VERSION);
        return true;
      }
    );
  });

  it('preserves mode when provided', () => {
    const token = encodeNextPageToken({ link: '/me/messages?$skip=10', offset: 10, mode: 'search' });
    const decoded = decodeNextPageToken(token);
    assert.strictEqual(decoded.mode, 'search');
  });

  it('throws InvalidParams for a v3 token with bad encoding', () => {
    assert.throws(() => decodeNextPageToken('v3:!!!'), /Invalid pageToken/);
  });

  it('throws InvalidParams for a v3 token with the wrong version', () => {
    const payload = Buffer.from(JSON.stringify({ v: 1, link: '/me/messages?$skip=3', offset: 0 })).toString('base64url');
    assert.throws(() => decodeNextPageToken(`v3:${payload}`), /Invalid pageToken/);
  });

  // Links as this server issues them: the path and query checkNextLink returns for a Graph next-page link.
  const SELECT = '$select=id,conversationId,receivedDateTime,subject,bodyPreview,from,toRecipients,ccRecipients,bccRecipients';
  const issued: Array<[string, string, string | undefined]> = [
    ['a plain list', `/me/messages?${SELECT}&$top=3&$skip=3`, undefined],
    ['a search', `/me/messages?$search=%22subject%3Atest%22&${SELECT}&$top=3&$skiptoken=A1b2C3`, 'search'],
    ['a filter', `/me/messages?$filter=isRead%20eq%20false&${SELECT}&$top=3&$skiptoken=A1b2C3`, 'filter'],
  ];
  for (const [label, link, mode] of issued) {
    it(`accepts the link this server issued for ${label}`, () => {
      const decoded = decodeNextPageToken(encodeNextPageToken({ link, offset: 2, ...(mode && { mode }) }));
      assert.strictEqual(decoded.link, link);
      assert.strictEqual(decoded.offset, 2);
    });
  }

  const forged = [
    'https://evil.example/v1.0/me/messages?$skip=3',
    'https://graph.microsoft.com/v1.0/me/messages?$skip=3',
    'http://127.0.0.1:1/me/messages',
    '//evil.example/me/messages',
    'me/messages?$skip=3',
    '/me/drafts?$top=3',
    '/users',
    '/me/messages/../../users',
    '/me/messages/%2e%2e/%2e%2e/users',
    '/me/messages\\..\\users',
    '/me/messages/m1/attachments?$skip=3',
    '/beta/me/messages',
  ];
  for (const link of forged) {
    it(`refuses a token whose link is ${JSON.stringify(link)} as InvalidParams`, () => {
      assert.throws(
        () => decodeNextPageToken(encodeNextPageToken({ link, offset: 0 })),
        (error: unknown) => {
          assert.ok(error instanceof ProtocolError);
          assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
          assert.strictEqual(error.message, 'Invalid pageToken');
          return true;
        }
      );
    });
  }

  // checkNextLink accepts these (it normalizes them), so only the comparison with what was handed in refuses them.
  const notInNormalForm = [
    ['a fragment', '/me/messages?x=a#b'],
    ['a raw space', '/me/messages?x=a b'],
    ['a non-ASCII letter', '/me/messages?u=\u00fc'],
    ['a raw tab', '/me/messages?x=a\tb'],
  ];
  for (const [label, link] of notInNormalForm) {
    it(`refuses a link with ${label} though checkNextLink accepts it`, () => {
      assert.doesNotThrow(() => checkNextLink(`https://graph.microsoft.com/v1.0${link}`));
      assert.throws(
        () => decodeNextPageToken(encodeNextPageToken({ link, offset: 0 })),
        (error: unknown) => {
          assert.ok(error instanceof ProtocolError);
          assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
          assert.strictEqual(error.message, 'Invalid pageToken');
          return true;
        }
      );
    });
  }
});
