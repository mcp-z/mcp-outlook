import '../../../lib/env-loader.ts';
import assert from 'assert';
import { listAttachments, toAttachmentInfos } from '../../../../src/mcp/tools/message-get.ts';

describe('message-get toAttachmentInfos', () => {
  it('maps Graph name/contentType to filename/mimeType and keeps size', () => {
    assert.deepStrictEqual(toAttachmentInfos([{ id: 'a1', name: 'report.pdf', contentType: 'application/pdf', size: 1234 }]), [{ id: 'a1', filename: 'report.pdf', mimeType: 'application/pdf', size: 1234 }]);
  });

  it('includes inline attachments', () => {
    const out = toAttachmentInfos([{ id: 'a2', name: 'logo.png', contentType: 'image/png', size: 10, isInline: true }]);
    assert.strictEqual(out.length, 1);
    assert.strictEqual(out[0].mimeType, 'image/png');
  });

  it('defaults mimeType, omits missing size and skips entries without an id', () => {
    assert.deepStrictEqual(toAttachmentInfos([{ id: 'a3', name: 'x' }, { name: 'no-id' }]), [{ id: 'a3', filename: 'x', mimeType: 'application/octet-stream' }]);
  });

  it('is empty for no attachments', () => {
    assert.deepStrictEqual(toAttachmentInfos(undefined), []);
  });
});

describe('message-get listAttachments', () => {
  it('lists an inline attachment even when the message reports hasAttachments false', async () => {
    const paths: string[] = [];
    const graph = {
      api: (path: string) => {
        paths.push(path);
        return { select: () => ({ get: async () => ({ value: [{ id: 'i1', name: 'logo.png', contentType: 'image/png', size: 10, isInline: true }] }) }), get: async () => ({}) };
      },
    };
    const out = await listAttachments(graph, 'm1');
    assert.deepStrictEqual(paths, ['/me/messages/m1/attachments']);
    assert.deepStrictEqual(out, [{ id: 'i1', filename: 'logo.png', mimeType: 'image/png', size: 10 }]);
  });
});
