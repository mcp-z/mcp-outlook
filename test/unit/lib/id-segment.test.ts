import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import assert from 'assert';
import { idSegment } from '../../../src/lib/id-segment.ts';

describe('idSegment', () => {
  it('gives the same segment as encodeURIComponent for ordinary ids', () => {
    for (const id of ['AAMkAGI2=', 'AAMk+AGI2', 'AAMk/AGI2', 'AAMk-AGI_2', 'a b', '...', '%2e%2e', '../..', '.hidden', 'a.b']) {
      assert.strictEqual(idSegment(id), encodeURIComponent(id));
    }
  });

  it('keeps / + and = inside one segment', () => {
    assert.strictEqual(idSegment('a/b+c='), 'a%2Fb%2Bc%3D');
  });

  for (const id of ['.', '..']) {
    it(`refuses ${JSON.stringify(id)} as InvalidParams`, () => {
      assert.throws(
        () => idSegment(id),
        (error: unknown) => {
          assert.ok(error instanceof ProtocolError);
          assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
          return true;
        }
      );
    });
  }

  for (const id of ['\ud800', 'a\udc00b', '\ud800x']) {
    it(`refuses the unpaired surrogate ${JSON.stringify(id)} as InvalidParams "Invalid id"`, () => {
      assert.throws(
        () => idSegment(id),
        (error: unknown) => {
          assert.ok(error instanceof ProtocolError);
          assert.strictEqual(error.code, ProtocolErrorCode.InvalidParams);
          assert.strictEqual(error.message, 'Invalid id');
          return true;
        }
      );
    });
  }

  it('keeps a valid surrogate pair', () => {
    assert.strictEqual(idSegment('\ud83d\ude00'), '%F0%9F%98%80');
  });
});
