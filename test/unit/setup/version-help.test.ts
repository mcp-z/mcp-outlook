import assert from 'assert';
import { handleVersionHelp } from '../../../src/setup/version-help.ts';

describe('setup/version-help', () => {
  it('help names the private configuration file location', () => {
    const { handled, output } = handleVersionHelp(['--help']);
    assert.strictEqual(handled, true);
    assert.ok(output?.includes('~/.config/mcp-z/mcp-outlook/.env'));
  });

  it('help names authorization-server mode and no DCR setting', () => {
    const { output } = handleVersionHelp(['--help']);
    assert.ok(output?.includes('authorization-server'));
    assert.ok(!/dcr/i.test(output ?? ''), output);
  });

  it('help names both cases of the resource store default', () => {
    const { output } = handleVersionHelp(['--help']);
    assert.ok(output?.includes('.mcp-z/mcp-outlook/files beside the nearest .mcp.json, else ~/.mcp-z/mcp-outlook/files'));
    assert.ok(!output?.includes('(default: file://~/.mcp-z/mcp-outlook/files)'));
  });

  it('help says a non-loopback address needs --auth=authorization-server, for all four settings', () => {
    const output = handleVersionHelp(['--help']).output ?? '';
    for (const setting of ['--redirect-uri=<uri>', '--base-url=<url>', 'REDIRECT_URI ', 'BASE_URL ']) {
      const line = output.split('\n').find((l) => l.trim().startsWith(setting));
      assert.ok(line, `${setting} is listed`);
      assert.ok(line.includes('--auth=authorization-server'), line);
    }
  });
});
