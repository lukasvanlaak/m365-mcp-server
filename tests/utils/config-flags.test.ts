import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

// Each test re-imports config.ts fresh so the module-level env parse runs
// against the env vars set in the test (tests/setup.ts provides the base env).
async function loadConfig() {
  vi.resetModules();
  return import('../../src/utils/config.js');
}

describe('write-tool config flags', () => {
  const savedEnv: Record<string, string | undefined> = {};

  beforeEach(() => {
    savedEnv['ENABLE_WRITE_TOOLS'] = process.env['ENABLE_WRITE_TOOLS'];
    savedEnv['ENABLE_PERMANENT_DELETE'] = process.env['ENABLE_PERMANENT_DELETE'];
    delete process.env['ENABLE_WRITE_TOOLS'];
    delete process.env['ENABLE_PERMANENT_DELETE'];
  });

  afterEach(() => {
    for (const key of ['ENABLE_WRITE_TOOLS', 'ENABLE_PERMANENT_DELETE']) {
      if (savedEnv[key] === undefined) {
        delete process.env[key];
      } else {
        process.env[key] = savedEnv[key];
      }
    }
  });

  it('defaults both flags to false', async () => {
    const { config } = await loadConfig();

    expect(config.enableWriteTools).toBe(false);
    expect(config.enablePermanentDelete).toBe(false);
  });

  it.each([['true'], ['1']])('parses ENABLE_WRITE_TOOLS=%s as true', async (value) => {
    process.env['ENABLE_WRITE_TOOLS'] = value;

    const { config } = await loadConfig();

    expect(config.enableWriteTools).toBe(true);
  });

  it('treats other values as false', async () => {
    process.env['ENABLE_WRITE_TOOLS'] = 'yes';

    const { config } = await loadConfig();

    expect(config.enableWriteTools).toBe(false);
  });

  it('rejects ENABLE_PERMANENT_DELETE without ENABLE_WRITE_TOOLS at boot', async () => {
    process.env['ENABLE_PERMANENT_DELETE'] = 'true';

    await expect(loadConfig()).rejects.toThrow(/ENABLE_PERMANENT_DELETE requires ENABLE_WRITE_TOOLS/);
  });

  it('accepts both flags together', async () => {
    process.env['ENABLE_WRITE_TOOLS'] = 'true';
    process.env['ENABLE_PERMANENT_DELETE'] = 'true';

    const { config } = await loadConfig();

    expect(config.enablePermanentDelete).toBe(true);
  });

  it('GRAPH_SCOPES includes write scopes only when the flag is on', async () => {
    const readOnly = await loadConfig();
    expect(readOnly.GRAPH_SCOPES).not.toContain('https://graph.microsoft.com/Files.ReadWrite.All');

    process.env['ENABLE_WRITE_TOOLS'] = 'true';
    const writeEnabled = await loadConfig();
    expect(writeEnabled.GRAPH_SCOPES).toContain('https://graph.microsoft.com/Files.ReadWrite.All');
    expect(writeEnabled.GRAPH_SCOPES).toContain('https://graph.microsoft.com/Sites.ReadWrite.All');
  });
});
