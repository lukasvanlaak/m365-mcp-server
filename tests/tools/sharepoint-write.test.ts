import { describe, it, expect, vi, beforeEach } from 'vitest';

vi.mock('../../src/utils/audit.js', () => ({
  audit: vi.fn(),
}));

import {
  SharePointTools,
  spUploadFileInputSchema,
  spCreateFolderInputSchema,
  spRenameItemInputSchema,
  spMoveItemInputSchema,
  spCopyItemInputSchema,
  spDeleteItemInputSchema,
} from '../../src/tools/sharepoint.js';
import { audit } from '../../src/utils/audit.js';
import type { GraphClient, GraphDriveItem } from '../../src/graph/client.js';

describe('SharePoint Write Tools', () => {
  let mockGraphClient: GraphClient;
  let spTools: SharePointTools;

  const createdItem: GraphDriveItem = {
    id: 'sp-new-1',
    name: 'minutes.docx',
    webUrl: 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/minutes.docx',
    size: 2048,
    createdDateTime: '2026-07-01T08:00:00Z',
    lastModifiedDateTime: '2026-07-01T08:00:00Z',
    file: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  };

  beforeEach(() => {
    vi.mocked(audit).mockClear();

    mockGraphClient = {
      uploadFile: vi.fn().mockResolvedValue(createdItem),
      createFolder: vi.fn().mockResolvedValue({ ...createdItem, name: 'Archive', file: undefined, folder: { childCount: 0 } }),
      renameDriveItem: vi.fn().mockResolvedValue({ ...createdItem, name: 'renamed.docx' }),
      moveDriveItem: vi.fn().mockResolvedValue(createdItem),
      copyDriveItem: vi.fn().mockResolvedValue({ status: 'completed', item: createdItem }),
      deleteDriveItem: vi.fn().mockResolvedValue(undefined),
      permanentDeleteDriveItem: vi.fn().mockResolvedValue(undefined),
    } as unknown as GraphClient;

    spTools = new SharePointTools(mockGraphClient, { userId: 'user-1', userEmail: 'user@contoso.com' });
  });

  describe('uploadFile', () => {
    it('uploads to the given drive with explicit drive_id', async () => {
      const result = (await spTools.uploadFile({
        drive_id: 'b!lib-1',
        file_name: 'minutes.docx',
        content: 'notes',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.uploadFile).toHaveBeenCalledWith({
        driveId: 'b!lib-1',
        fileName: 'minutes.docx',
        content: Buffer.from('notes', 'utf8'),
        parentItemId: undefined,
        conflictBehavior: 'rename',
      });
      expect(result['uploaded']).toBe(true);
      expect(result['drive_id']).toBe('b!lib-1');
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.created', driveId: 'b!lib-1', userId: 'user-1' }),
        expect.any(String)
      );
    });

    it('requires drive_id', () => {
      expect(() => spUploadFileInputSchema.parse({ file_name: 'a.txt', content: 'x' })).toThrow();
    });

    it('rejects illegal file names', () => {
      expect(() =>
        spUploadFileInputSchema.parse({ drive_id: 'd1', file_name: 'a<b>.txt', content: 'x' })
      ).toThrow();
    });
  });

  describe('createFolder', () => {
    it('creates a folder in the drive root', async () => {
      const result = (await spTools.createFolder({
        drive_id: 'b!lib-1',
        name: 'Archive',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.createFolder).toHaveBeenCalledWith({
        driveId: 'b!lib-1',
        name: 'Archive',
        parentItemId: undefined,
        conflictBehavior: 'rename',
      });
      expect(result['created']).toBe(true);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.folder_created' }),
        expect.any(String)
      );
    });

    it('requires drive_id and name', () => {
      expect(() => spCreateFolderInputSchema.parse({ drive_id: 'd1' })).toThrow();
      expect(() => spCreateFolderInputSchema.parse({ name: 'X' })).toThrow();
    });
  });

  describe('renameItem', () => {
    it('renames an item in the given drive', async () => {
      const result = (await spTools.renameItem({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
        new_name: 'renamed.docx',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.renameDriveItem).toHaveBeenCalledWith('b!lib-1', 'item-1', 'renamed.docx');
      expect(result['renamed']).toBe(true);
    });
  });

  describe('moveItem', () => {
    it('moves within the same drive', async () => {
      await spTools.moveItem({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
        target_folder_id: 'folder-2',
      } as never);

      expect(mockGraphClient.moveDriveItem).toHaveBeenCalledWith({
        driveId: 'b!lib-1',
        itemId: 'item-1',
        targetParentId: 'folder-2',
        newName: undefined,
      });
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.moved' }),
        expect.any(String)
      );
    });

    it('requires all three ids', () => {
      expect(() => spMoveItemInputSchema.parse({ drive_id: 'd', item_id: 'i' })).toThrow();
    });
  });

  describe('copyItem', () => {
    it('supports cross-drive copies via target_drive_id', async () => {
      await spTools.copyItem({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
        target_drive_id: 'b!lib-2',
        target_folder_id: 'folder-9',
      } as never);

      expect(mockGraphClient.copyDriveItem).toHaveBeenCalledWith({
        driveId: 'b!lib-1',
        itemId: 'item-1',
        targetDriveId: 'b!lib-2',
        targetParentId: 'folder-9',
        newName: undefined,
      });
    });

    it('surfaces an in-progress copy with sp_list_children guidance', async () => {
      vi.mocked(mockGraphClient.copyDriveItem).mockResolvedValue({
        status: 'inProgress',
        monitorUrl: 'https://monitor.example.com/op',
      });

      const result = (await spTools.copyItem({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
      } as never)) as Record<string, unknown>;

      expect(result['copy_status']).toBe('inProgress');
      expect(result['_note']).toMatch(/sp_list_children/);
    });

    it('allows same-folder copies (no targets)', () => {
      expect(() =>
        spCopyItemInputSchema.parse({ drive_id: 'd1', item_id: 'i1', new_name: 'copy.docx' })
      ).not.toThrow();
    });
  });

  describe('deleteItem', () => {
    it('soft-deletes with recycle-bin note and audit event', async () => {
      const result = (await spTools.deleteItem({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.deleteDriveItem).toHaveBeenCalledWith('b!lib-1', 'item-1');
      expect(result['deleted']).toBe(true);
      expect(result['_note']).toMatch(/recycle bin/i);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.deleted' }),
        expect.any(String)
      );
    });

    it('enriches 404s with drive+item remediation', async () => {
      const notFound = new Error('not found') as Error & { code: string };
      notFound.code = 'itemNotFound';
      vi.mocked(mockGraphClient.deleteDriveItem).mockRejectedValue(notFound);

      await expect(
        spTools.deleteItem({ drive_id: 'b!lib-1', item_id: 'stale' } as never)
      ).rejects.toThrow(/sp_list_children/);
    });

    it('validates ids', () => {
      expect(() => spDeleteItemInputSchema.parse({ drive_id: 'd1' })).toThrow();
      expect(() => spRenameItemInputSchema.parse({ drive_id: 'd1', item_id: 'i1' })).toThrow();
    });
  });

  describe('deleteItemPermanent', () => {
    it('permanently deletes with the dedicated audit event', async () => {
      const result = (await spTools.deleteItemPermanent({
        drive_id: 'b!lib-1',
        item_id: 'item-1',
      } as never)) as Record<string, unknown>;

      expect(mockGraphClient.permanentDeleteDriveItem).toHaveBeenCalledWith('b!lib-1', 'item-1');
      expect(result['permanent']).toBe(true);
      expect(audit).toHaveBeenCalledWith(
        expect.objectContaining({ event: 'file.permanently_deleted' }),
        expect.any(String)
      );
    });
  });
});
