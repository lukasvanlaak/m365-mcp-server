import { describe, it, expect, vi, beforeEach } from 'vitest';

vi.mock('../../src/utils/audit.js', () => ({
  audit: vi.fn(),
}));

import {
  OneDriveTools,
  uploadFileInputSchema,
  createFolderInputSchema,
  renameItemInputSchema,
  moveItemInputSchema,
  copyItemInputSchema,
  deleteItemInputSchema,
  decodeUploadContent,
} from '../../src/tools/onedrive.js';
import { audit } from '../../src/utils/audit.js';
import type { GraphClient, GraphDriveItem } from '../../src/graph/client.js';

describe('OneDrive Write Tools', () => {
  let mockGraphClient: GraphClient;
  let odTools: OneDriveTools;

  const createdItem: GraphDriveItem = {
    id: 'new-item-1',
    name: 'report.txt',
    webUrl: 'https://contoso-my.sharepoint.com/personal/user/Documents/report.txt',
    size: 11,
    createdDateTime: '2026-07-01T08:00:00Z',
    lastModifiedDateTime: '2026-07-01T08:00:00Z',
    file: { mimeType: 'text/plain' },
  };

  beforeEach(() => {
    vi.mocked(audit).mockClear();

    mockGraphClient = {
      getMyDrive: vi.fn().mockResolvedValue({ id: 'b!drive-personal-123', name: 'OneDrive' }),
      uploadFile: vi.fn().mockResolvedValue(createdItem),
      createFolder: vi.fn().mockResolvedValue({ ...createdItem, name: 'Reports', file: undefined, folder: { childCount: 0 } }),
      renameDriveItem: vi.fn().mockResolvedValue({ ...createdItem, name: 'renamed.txt' }),
      moveDriveItem: vi.fn().mockResolvedValue(createdItem),
      copyDriveItem: vi.fn().mockResolvedValue({ status: 'completed', item: createdItem }),
      deleteDriveItem: vi.fn().mockResolvedValue(undefined),
      permanentDeleteDriveItem: vi.fn().mockResolvedValue(undefined),
    } as unknown as GraphClient;

    odTools = new OneDriveTools(mockGraphClient, { userId: 'user-1', userEmail: 'user@contoso.com' });
  });

  // ===== decodeUploadContent =====

  describe('decodeUploadContent', () => {
    it('decodes text as UTF-8', () => {
      expect(decodeUploadContent('hällo', 'text').toString('utf8')).toBe('hällo');
    });

    it('decodes valid base64', () => {
      const b64 = Buffer.from('binary!').toString('base64');
      expect(decodeUploadContent(b64, 'base64').toString('utf8')).toBe('binary!');
    });

    it('rejects invalid base64', () => {
      expect(() => decodeUploadContent('not base64!!', 'base64')).toThrow(/not valid base64/);
    });
  });

  // ===== uploadFile =====

  describe('uploadFile', () => {
    it('uploads text content to the personal drive', async () => {
      const result = (await odTools.uploadFile({
        file_name: 'report.txt',
        content: 'hello world',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.uploadFile).toHaveBeenCalledWith({
        driveId: 'b!drive-personal-123',
        fileName: 'report.txt',
        content: Buffer.from('hello world', 'utf8'),
        parentItemId: undefined,
        conflictBehavior: 'rename',
      });
      expect(result['uploaded']).toBe(true);
      expect(result['id']).toBe('new-item-1');
    });

    it('emits a file.created audit event with user identity', async () => {
      await odTools.uploadFile({ file_name: 'report.txt', content: 'x' } as never);

      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({
          event: 'file.created',
          userId: 'user-1',
          driveId: 'b!drive-personal-123',
          itemId: 'new-item-1',
        }),
        expect.any(String)
      );
    });

    it('notes the auto-rename when Graph returns a different name', async () => {
      vi.mocked(mockGraphClient.uploadFile).mockResolvedValue({ ...createdItem, name: 'report 1.txt' });

      const result = (await odTools.uploadFile({
        file_name: 'report.txt',
        content: 'x',
      } as never)) as Record<string, unknown>;

      expect(result['_note']).toMatch(/auto-renamed/);
    });

    it('rejects file names with path separators', () => {
      expect(() => uploadFileInputSchema.parse({ file_name: '../evil.txt', content: 'x' })).toThrow();
      expect(() => uploadFileInputSchema.parse({ file_name: 'a/b.txt', content: 'x' })).toThrow();
    });

    it('rejects file names ending with a period or whitespace', () => {
      expect(() => uploadFileInputSchema.parse({ file_name: 'file.', content: 'x' })).toThrow();
      expect(() => uploadFileInputSchema.parse({ file_name: ' file.txt', content: 'x' })).toThrow();
    });

    it('rejects invalid base64 content before any Graph call', async () => {
      await expect(
        odTools.uploadFile({
          file_name: 'a.bin',
          content: '!!! not base64 !!!',
          content_encoding: 'base64',
        } as never)
      ).rejects.toThrow(/not valid base64/);
      expect(mockGraphClient.uploadFile).not.toHaveBeenCalled();
    });
  });

  // ===== createFolder =====

  describe('createFolder', () => {
    it('creates a folder and emits file.folder_created', async () => {
      const result = (await odTools.createFolder({ name: 'Reports' } as never)) as Record<string, unknown>;

      expect(mockGraphClient.createFolder).toHaveBeenCalledWith({
        driveId: 'b!drive-personal-123',
        name: 'Reports',
        parentItemId: undefined,
        conflictBehavior: 'rename',
      });
      expect(result['created']).toBe(true);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.folder_created' }),
        expect.any(String)
      );
    });

    it('rejects folder names with illegal characters', () => {
      expect(() => createFolderInputSchema.parse({ name: 'a:b' })).toThrow();
      expect(() => createFolderInputSchema.parse({ name: 'a|b' })).toThrow();
    });
  });

  // ===== renameItem =====

  describe('renameItem', () => {
    it('renames an item', async () => {
      const result = (await odTools.renameItem({
        item_id: 'od-item-1',
        new_name: 'renamed.txt',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.renameDriveItem).toHaveBeenCalledWith(
        'b!drive-personal-123',
        'od-item-1',
        'renamed.txt'
      );
      expect(result['renamed']).toBe(true);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.renamed' }),
        expect.any(String)
      );
    });

    it('requires both item_id and new_name', () => {
      expect(() => renameItemInputSchema.parse({ item_id: 'x' })).toThrow();
      expect(() => renameItemInputSchema.parse({ new_name: 'y.txt' })).toThrow();
    });
  });

  // ===== moveItem =====

  describe('moveItem', () => {
    it('moves an item to the target folder', async () => {
      const result = (await odTools.moveItem({
        item_id: 'od-item-1',
        target_folder_id: 'folder-9',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.moveDriveItem).toHaveBeenCalledWith({
        driveId: 'b!drive-personal-123',
        itemId: 'od-item-1',
        targetParentId: 'folder-9',
        newName: undefined,
      });
      expect(result['moved']).toBe(true);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.moved', targetId: 'folder-9' }),
        expect.any(String)
      );
    });

    it('requires target_folder_id', () => {
      expect(() => moveItemInputSchema.parse({ item_id: 'x' })).toThrow();
    });
  });

  // ===== copyItem =====

  describe('copyItem', () => {
    it('returns the completed copy', async () => {
      const result = (await odTools.copyItem({
        item_id: 'od-item-1',
        target_folder_id: 'folder-9',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.copyDriveItem).toHaveBeenCalledWith({
        driveId: 'b!drive-personal-123',
        itemId: 'od-item-1',
        targetParentId: 'folder-9',
        newName: undefined,
      });
      expect(result['copy_status']).toBe('completed');
      expect(result['id']).toBe('new-item-1');
    });

    it('surfaces an in-progress copy with guidance', async () => {
      vi.mocked(mockGraphClient.copyDriveItem).mockResolvedValue({
        status: 'inProgress',
        monitorUrl: 'https://monitor.example.com/op',
      });

      const result = (await odTools.copyItem({ item_id: 'od-item-1' } as never)) as Record<string, unknown>;

      expect(result['copy_status']).toBe('inProgress');
      expect(result['_note']).toMatch(/od_list_files/);
    });

    it('allows omitting target_folder_id (same-folder copy)', () => {
      expect(() => copyItemInputSchema.parse({ item_id: 'x', new_name: 'copy.txt' })).not.toThrow();
    });
  });

  // ===== deleteItem =====

  describe('deleteItem', () => {
    it('soft-deletes and mentions the recycle bin', async () => {
      const result = (await odTools.deleteItem({ item_id: 'od-item-1' } as never)) as Record<string, unknown>;

      expect(mockGraphClient.deleteDriveItem).toHaveBeenCalledWith('b!drive-personal-123', 'od-item-1');
      expect(result['deleted']).toBe(true);
      expect(result['_note']).toMatch(/recycle bin/i);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.deleted' }),
        expect.any(String)
      );
    });

    it('enriches 404s with a remediation hint', async () => {
      const notFound = new Error('not found') as Error & { statusCode: number };
      notFound.statusCode = 404;
      vi.mocked(mockGraphClient.deleteDriveItem).mockRejectedValue(notFound);

      await expect(odTools.deleteItem({ item_id: 'stale-id' } as never)).rejects.toThrow(/od_list_files/);
    });

    it('validates the item id format', () => {
      expect(() => deleteItemInputSchema.parse({ item_id: 'has spaces' })).toThrow();
    });
  });

  // ===== deleteItemPermanent =====

  describe('deleteItemPermanent', () => {
    it('permanently deletes with a distinct audit event and warning note', async () => {
      const result = (await odTools.deleteItemPermanent({ item_id: 'od-item-1' } as never)) as Record<string, unknown>;

      expect(mockGraphClient.permanentDeleteDriveItem).toHaveBeenCalledWith(
        'b!drive-personal-123',
        'od-item-1'
      );
      expect(result['permanent']).toBe(true);
      expect(result['_note']).toMatch(/CANNOT be restored/);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.permanently_deleted' }),
        expect.any(String)
      );
    });
  });
});
