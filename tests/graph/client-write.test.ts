import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

vi.mock('../../src/utils/config.js', () => ({
  config: { graphApiTimeoutMs: 30000 },
}));
vi.mock('../../src/utils/logger.js', () => ({
  logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn(), debug: vi.fn() },
}));

import { GraphClient } from '../../src/graph/client.js';

interface CapturedCall {
  path: string;
  method?: string;
  body?: unknown;
  query?: Record<string, unknown>;
}

type Handlers = {
  get?: (path: string) => unknown;
  post?: (path: string, body: unknown) => unknown;
  patch?: (path: string, body: unknown) => unknown;
  put?: (path: string, body: unknown) => unknown;
};

// Records every request (path, verb, body, query) and returns canned responses,
// so executeWithRetry completes. Extends the read-side capturingClient pattern
// with write verbs.
function capturingClient(calls: CapturedCall[], handlers: Handlers = {}) {
  return {
    api: (path: string) => {
      const call: CapturedCall = { path };
      calls.push(call);
      const chain: Record<string, unknown> = new Proxy(
        {},
        {
          get(_t, prop) {
            if (typeof prop === 'symbol' || prop === 'then') return undefined;
            if (prop === 'get') {
              return async () => {
                call.method = 'GET';
                return handlers.get ? handlers.get(path) : { value: [] };
              };
            }
            if (prop === 'post') {
              return async (body: unknown) => {
                call.method = 'POST';
                call.body = body;
                return handlers.post ? handlers.post(path, body) : {};
              };
            }
            if (prop === 'patch') {
              return async (body: unknown) => {
                call.method = 'PATCH';
                call.body = body;
                return handlers.patch ? handlers.patch(path, body) : {};
              };
            }
            if (prop === 'put') {
              return async (body: unknown) => {
                call.method = 'PUT';
                call.body = body;
                return handlers.put ? handlers.put(path, body) : {};
              };
            }
            if (prop === 'delete') {
              return async () => {
                call.method = 'DELETE';
                return undefined; // Graph SDK yields undefined on 204
              };
            }
            if (prop === 'query') {
              return (q: Record<string, unknown>) => {
                call.query = q;
                return chain;
              };
            }
            return () => chain;
          },
        }
      ) as Record<string, unknown>;
      return chain;
    },
  };
}

function makeClient(calls: CapturedCall[], handlers: Handlers = {}): GraphClient {
  const gc = new GraphClient({ accessToken: 'tok' } as never);
  (gc as unknown as { client: unknown }).client = capturingClient(calls, handlers);
  return gc;
}

const dirtyDriveId = 'drive/+1';
const dirtyItemId = 'item/+2=';

describe('GraphClient drive write operations', () => {
  let calls: CapturedCall[];

  beforeEach(() => {
    calls = [];
  });

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  // ===== createFolder =====

  it('creates a folder under root with conflictBehavior in the body', async () => {
    const gc = makeClient(calls, { post: () => ({ id: 'new-folder', name: 'Reports' }) });

    const item = await gc.createFolder({ driveId: dirtyDriveId, name: 'Reports' });

    expect(calls[0]?.path).toBe(`/drives/${encodeURIComponent(dirtyDriveId)}/root/children`);
    expect(calls[0]?.method).toBe('POST');
    expect(calls[0]?.body).toEqual({
      name: 'Reports',
      folder: {},
      '@microsoft.graph.conflictBehavior': 'rename',
    });
    expect(item.id).toBe('new-folder');
  });

  it('creates a folder under an encoded parent item id', async () => {
    const gc = makeClient(calls, { post: () => ({ id: 'x' }) });

    await gc.createFolder({
      driveId: 'd1',
      name: 'Sub',
      parentItemId: dirtyItemId,
      conflictBehavior: 'fail',
    });

    expect(calls[0]?.path).toBe(`/drives/d1/items/${encodeURIComponent(dirtyItemId)}/children`);
    expect(calls[0]?.path).not.toContain(dirtyItemId);
    expect((calls[0]?.body as Record<string, unknown>)['@microsoft.graph.conflictBehavior']).toBe('fail');
  });

  // ===== rename / move =====

  it('renames via PATCH with only the name in the body', async () => {
    const gc = makeClient(calls, { patch: () => ({ id: 'i1', name: 'new.txt' }) });

    await gc.renameDriveItem('d1', dirtyItemId, 'new.txt');

    expect(calls[0]?.path).toBe(`/drives/d1/items/${encodeURIComponent(dirtyItemId)}`);
    expect(calls[0]?.method).toBe('PATCH');
    expect(calls[0]?.body).toEqual({ name: 'new.txt' });
  });

  it('moves via PATCH with parentReference.id (and optional name)', async () => {
    const gc = makeClient(calls, { patch: () => ({ id: 'i1' }) });

    await gc.moveDriveItem({
      driveId: 'd1',
      itemId: 'i1',
      targetParentId: 'folder-9',
      newName: 'renamed.txt',
    });

    expect(calls[0]?.method).toBe('PATCH');
    expect(calls[0]?.body).toEqual({
      parentReference: { id: 'folder-9' },
      name: 'renamed.txt',
    });
  });

  it('move without newName omits the name field', async () => {
    const gc = makeClient(calls, { patch: () => ({ id: 'i1' }) });

    await gc.moveDriveItem({ driveId: 'd1', itemId: 'i1', targetParentId: 'folder-9' });

    expect(calls[0]?.body).toEqual({ parentReference: { id: 'folder-9' } });
  });

  // ===== delete =====

  it('soft delete issues DELETE and resolves on a 204 (undefined body)', async () => {
    const gc = makeClient(calls);

    await expect(gc.deleteDriveItem('d1', dirtyItemId)).resolves.toBeUndefined();

    expect(calls[0]?.path).toBe(`/drives/d1/items/${encodeURIComponent(dirtyItemId)}`);
    expect(calls[0]?.method).toBe('DELETE');
  });

  it('permanent delete POSTs to /permanentDelete', async () => {
    const gc = makeClient(calls, { post: () => undefined });

    await expect(gc.permanentDeleteDriveItem('d1', 'i1')).resolves.toBeUndefined();

    expect(calls[0]?.path).toBe('/drives/d1/items/i1/permanentDelete');
    expect(calls[0]?.method).toBe('POST');
  });

  // ===== upload (simple) =====

  it('uploads small content via a single PUT to the path-based content endpoint', async () => {
    const gc = makeClient(calls, { put: () => ({ id: 'up-1', name: 'notes.txt' }) });
    const content = Buffer.from('hello');

    const item = await gc.uploadFile({
      driveId: 'd1',
      fileName: 'nötes & co.txt',
      content,
    });

    expect(calls[0]?.path).toBe(`/drives/d1/root:/${encodeURIComponent('nötes & co.txt')}:/content`);
    expect(calls[0]?.method).toBe('PUT');
    expect(calls[0]?.body).toBe(content);
    expect(calls[0]?.query).toEqual({ '@microsoft.graph.conflictBehavior': 'rename' });
    expect(item.id).toBe('up-1');
  });

  it('uploads into a parent folder with replace behavior', async () => {
    const gc = makeClient(calls, { put: () => ({ id: 'up-2' }) });

    await gc.uploadFile({
      driveId: 'd1',
      fileName: 'a.txt',
      content: Buffer.from('x'),
      parentItemId: 'folder-1',
      conflictBehavior: 'replace',
    });

    expect(calls[0]?.path).toBe('/drives/d1/items/folder-1:/a.txt:/content');
    expect(calls[0]?.query).toEqual({ '@microsoft.graph.conflictBehavior': 'replace' });
  });

  // ===== upload (session) =====

  it('uploads >4MB content through an upload session with correct Content-Range chunks and no Authorization header', async () => {
    const uploadUrl = 'https://up.example.com/session-1';
    const gc = makeClient(calls, { post: () => ({ uploadUrl }) });

    const total = 6 * 1024 * 1024; // 6 MiB -> 2 chunks at 5 MiB chunk size
    const content = Buffer.alloc(total, 1);

    const fetchCalls: Array<{ url: string; init: RequestInit }> = [];
    const mockFetch = vi
      .fn()
      .mockImplementationOnce(async (url: string, init: RequestInit) => {
        fetchCalls.push({ url, init });
        return { ok: true, status: 202, json: async () => ({}) };
      })
      .mockImplementationOnce(async (url: string, init: RequestInit) => {
        fetchCalls.push({ url, init });
        return { ok: true, status: 201, json: async () => ({ id: 'big-1', name: 'big.bin' }) };
      });
    vi.stubGlobal('fetch', mockFetch);

    const item = await gc.uploadFile({ driveId: 'd1', fileName: 'big.bin', content });

    // Session creation goes through the SDK
    expect(calls[0]?.path).toBe('/drives/d1/root:/big.bin:/createUploadSession');
    expect(calls[0]?.method).toBe('POST');

    // Chunks go through plain fetch against the pre-authenticated URL
    expect(mockFetch).toHaveBeenCalledTimes(2);
    const chunkSize = 16 * 327_680; // 5 MiB, multiple of 320 KiB
    expect(fetchCalls[0]?.url).toBe(uploadUrl);
    const headers0 = fetchCalls[0]?.init.headers as Record<string, string>;
    expect(headers0['Content-Range']).toBe(`bytes 0-${chunkSize - 1}/${total}`);
    expect(headers0['Content-Length']).toBe(String(chunkSize));
    expect(headers0['Authorization']).toBeUndefined();

    const headers1 = fetchCalls[1]?.init.headers as Record<string, string>;
    expect(headers1['Content-Range']).toBe(`bytes ${chunkSize}-${total - 1}/${total}`);
    expect(headers1['Content-Length']).toBe(String(total - chunkSize));

    expect(item.id).toBe('big-1');
  });

  it('fails the upload when Graph returns no session URL', async () => {
    const gc = makeClient(calls, { post: () => ({}) });
    const content = Buffer.alloc(5 * 1024 * 1024, 1);

    await expect(gc.uploadFile({ driveId: 'd1', fileName: 'big.bin', content })).rejects.toThrow(
      /upload session URL/
    );
  });

  // ===== copy =====

  function rawResponse(monitorUrl: string | null) {
    return {
      headers: { get: (name: string) => (name === 'location' ? monitorUrl : null) },
    };
  }

  it('copy POSTs and polls the monitor URL until completed, then fetches the item', async () => {
    const monitorUrl = 'https://monitor.example.com/op-1';
    const gc = makeClient(calls, {
      post: () => rawResponse(monitorUrl),
      get: (path) =>
        path.includes('new-item-1') ? { id: 'new-item-1', name: 'copy.txt' } : { value: [] },
    });

    const mockFetch = vi
      .fn()
      .mockImplementationOnce(async () => ({
        status: 200,
        headers: { get: () => null },
        json: async () => ({ status: 'inProgress' }),
      }))
      .mockImplementationOnce(async () => ({
        status: 200,
        headers: { get: () => null },
        json: async () => ({ status: 'completed', resourceId: 'new-item-1' }),
      }));
    vi.stubGlobal('fetch', mockFetch);

    const result = await gc.copyDriveItem({
      driveId: 'd1',
      itemId: 'i1',
      targetParentId: 'folder-2',
      pollIntervalMs: 0,
    });

    expect(calls[0]?.path).toBe('/drives/d1/items/i1/copy');
    expect(calls[0]?.body).toEqual({ parentReference: { driveId: 'd1', id: 'folder-2' } });
    // Monitor polled without Authorization (plain fetch, manual redirects)
    expect(mockFetch).toHaveBeenCalledWith(monitorUrl, { redirect: 'manual' });

    expect(result.status).toBe('completed');
    if (result.status === 'completed') {
      expect(result.item.id).toBe('new-item-1');
    }
  });

  it('copy returns inProgress with the monitor URL when the poll budget is exhausted', async () => {
    const monitorUrl = 'https://monitor.example.com/op-2';
    const gc = makeClient(calls, { post: () => rawResponse(monitorUrl) });

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue({
        status: 200,
        headers: { get: () => null },
        json: async () => ({ status: 'inProgress' }),
      })
    );

    const result = await gc.copyDriveItem({
      driveId: 'd1',
      itemId: 'i1',
      pollIntervalMs: 0,
      maxPolls: 2,
    });

    expect(result).toEqual({ status: 'inProgress', monitorUrl });
  });

  it('copy throws when the monitor reports failure', async () => {
    const gc = makeClient(calls, { post: () => rawResponse('https://monitor.example.com/op-3') });

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue({
        status: 200,
        headers: { get: () => null },
        json: async () => ({ status: 'failed', error: { message: 'quota exceeded' } }),
      })
    );

    await expect(
      gc.copyDriveItem({ driveId: 'd1', itemId: 'i1', pollIntervalMs: 0 })
    ).rejects.toThrow(/quota exceeded/);
  });

  it('copy resolves the target drive root when only target_drive_id is given', async () => {
    const gc = makeClient(calls, {
      post: () => rawResponse('https://monitor.example.com/op-4'),
      get: () => ({ id: 'root-of-d2' }),
    });

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue({
        status: 200,
        headers: { get: () => null },
        json: async () => ({ status: 'inProgress' }),
      })
    );

    await gc.copyDriveItem({
      driveId: 'd1',
      itemId: 'i1',
      targetDriveId: 'd2',
      pollIntervalMs: 0,
      maxPolls: 1,
    });

    // First call resolves the root of the target drive, then the copy is posted
    expect(calls[0]?.path).toBe('/drives/d2/root');
    expect(calls[1]?.path).toBe('/drives/d1/items/i1/copy');
    expect(calls[1]?.body).toEqual({ parentReference: { driveId: 'd2', id: 'root-of-d2' } });
  });

  it('copy follows the monitor redirect to extract the created item id', async () => {
    const gc = makeClient(calls, {
      post: () => rawResponse('https://monitor.example.com/op-5'),
      get: (path) =>
        path.includes('redirected-item') ? { id: 'redirected-item' } : { value: [] },
    });

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue({
        status: 303,
        headers: {
          get: (name: string) =>
            name === 'location' ? 'https://graph.microsoft.com/v1.0/drives/d1/items/redirected-item' : null,
        },
      })
    );

    const result = await gc.copyDriveItem({ driveId: 'd1', itemId: 'i1', pollIntervalMs: 0 });

    expect(result.status).toBe('completed');
    if (result.status === 'completed') {
      expect(result.item.id).toBe('redirected-item');
    }
  });
});
