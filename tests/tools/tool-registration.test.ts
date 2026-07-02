import { describe, it, expect, vi } from 'vitest';
import {
  allToolDefinitions,
  getEnabledToolDefinitions,
  ToolExecutor,
} from '../../src/tools/index.js';
import type { GraphClient } from '../../src/graph/client.js';

const OFF = { enableWriteTools: false, enablePermanentDelete: false };
const WRITE_ONLY = { enableWriteTools: true, enablePermanentDelete: false };
const FULL = { enableWriteTools: true, enablePermanentDelete: true };

const READ_TOOL_COUNT = 19; // 4 mail + 6 sharepoint + 6 onedrive + 3 calendar
const WRITE_TOOL_COUNT = 14; // 7 od_* + 7 sp_*
const PERMANENT_TOOL_NAMES = ['od_delete_item_permanent', 'sp_delete_item_permanent'];

describe('getEnabledToolDefinitions', () => {
  it('returns only read tools when write tools are disabled (default)', () => {
    const tools = getEnabledToolDefinitions(OFF);

    expect(tools).toHaveLength(READ_TOOL_COUNT);
    expect(tools.some((t) => t.name.includes('upload') || t.name.includes('delete'))).toBe(false);
  });

  it('adds write tools except permanent-delete variants with only ENABLE_WRITE_TOOLS', () => {
    const tools = getEnabledToolDefinitions(WRITE_ONLY);
    const names = tools.map((t) => t.name);

    expect(tools).toHaveLength(READ_TOOL_COUNT + WRITE_TOOL_COUNT - PERMANENT_TOOL_NAMES.length);
    expect(names).toContain('od_upload_file');
    expect(names).toContain('sp_delete_item');
    for (const permanent of PERMANENT_TOOL_NAMES) {
      expect(names).not.toContain(permanent);
    }
  });

  it('adds permanent-delete tools only when both flags are on', () => {
    const tools = getEnabledToolDefinitions(FULL);
    const names = tools.map((t) => t.name);

    expect(tools).toHaveLength(READ_TOOL_COUNT + WRITE_TOOL_COUNT);
    for (const permanent of PERMANENT_TOOL_NAMES) {
      expect(names).toContain(permanent);
    }
  });

  it('strips server-side gating metadata from the MCP-facing definitions', () => {
    for (const tool of getEnabledToolDefinitions(FULL)) {
      expect(tool).not.toHaveProperty('requiresWrite');
      expect(tool).not.toHaveProperty('requiresPermanentDelete');
    }
  });

  it('keeps MCP annotations (e.g. destructiveHint) in the output', () => {
    const deleteTool = getEnabledToolDefinitions(FULL).find((t) => t.name === 'od_delete_item');
    expect(deleteTool?.annotations).toMatchObject({ destructiveHint: true });
  });

  it('every write tool in allToolDefinitions carries requiresWrite metadata', () => {
    const writeNames = allToolDefinitions.filter((t) => t.requiresWrite).map((t) => t.name);
    expect(writeNames).toHaveLength(WRITE_TOOL_COUNT);
    for (const name of PERMANENT_TOOL_NAMES) {
      const def = allToolDefinitions.find((t) => t.name === name);
      expect(def?.requiresPermanentDelete).toBe(true);
    }
  });
});

describe('ToolExecutor gating', () => {
  function makeExecutor(flags: { enableWriteTools: boolean; enablePermanentDelete: boolean }) {
    const mockGraphClient = {
      getMyDrive: vi.fn().mockResolvedValue({ id: 'drive-1' }),
      deleteDriveItem: vi.fn().mockResolvedValue(undefined),
      permanentDeleteDriveItem: vi.fn().mockResolvedValue(undefined),
    } as unknown as GraphClient;
    return { executor: new ToolExecutor(mockGraphClient, undefined, flags), mockGraphClient };
  }

  it('rejects write tools with a clear message when the flag is off', async () => {
    const { executor, mockGraphClient } = makeExecutor(OFF);

    await expect(executor.execute('od_delete_item', { item_id: 'x1' })).rejects.toThrow(
      /disabled on this server.*ENABLE_WRITE_TOOLS=true/
    );
    expect(mockGraphClient.deleteDriveItem).not.toHaveBeenCalled();
  });

  it('names both flags for permanent-delete tools', async () => {
    const { executor } = makeExecutor(WRITE_ONLY);

    await expect(executor.execute('od_delete_item_permanent', { item_id: 'x1' })).rejects.toThrow(
      /ENABLE_WRITE_TOOLS=true and ENABLE_PERMANENT_DELETE=true/
    );
  });

  it('still reports unknown tools as unknown (not disabled)', async () => {
    const { executor } = makeExecutor(OFF);

    await expect(executor.execute('does_not_exist', {})).rejects.toThrow(/Unknown tool/);
  });

  it('dispatches write tools when enabled', async () => {
    const { executor, mockGraphClient } = makeExecutor(FULL);

    const result = (await executor.execute('od_delete_item', { item_id: 'item-1' })) as Record<string, unknown>;

    expect(mockGraphClient.deleteDriveItem).toHaveBeenCalledWith('drive-1', 'item-1');
    expect(result['deleted']).toBe(true);
  });
});
