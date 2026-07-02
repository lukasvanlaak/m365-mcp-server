import { z } from 'zod';
import { GraphClient, type GraphDrive, type GraphDriveItem } from '../graph/client.js';
import { logger } from '../utils/logger.js';
import { graphIdPattern, graphIdSchema, itemNameSchema } from '../utils/graph-id.js';
import { formatFileSize, fetchAndParseContent } from '../utils/content-fetcher.js';
import { audit } from '../utils/audit.js';
import type { UserContext } from './mail.js';

// Maximum file size for content retrieval (20MB)
const MAX_FILE_SIZE = 20 * 1024 * 1024;

// Maximum decoded upload size. Graph's simple-PUT limit is 4MB; larger content
// goes through an upload session automatically. This cap bounds memory use.
const MAX_UPLOAD_SIZE = 15 * 1024 * 1024;

const base64Pattern = /^[A-Za-z0-9+/=\r\n]+$/;

const conflictBehaviorSchema = z
  .enum(['rename', 'replace', 'fail'])
  .optional()
  .default('rename')
  .describe(
    "What to do when an item with the same name exists: 'rename' (default, auto-renames), 'replace' (overwrite), 'fail' (error)"
  );

const uploadContentSchema = z
  .string()
  .min(1)
  .max(20_000_000)
  .describe('The file content, either plain text or base64-encoded binary (set content_encoding)');

/**
 * Map Graph 404s to an error with a remediation hint pointing at the listing tools.
 * Returns the error to throw so call sites keep an explicit `throw` (control-flow
 * analysis under noImplicitReturns).
 */
function enrichNotFoundError(err: unknown, itemId: string): Error {
  const code = (err as { code?: string }).code;
  const statusCode = (err as { statusCode?: number }).statusCode;
  if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
    const hint = `Item not found: '${itemId}' in your OneDrive. The item_id may be stale. Remediation: call od_list_files or od_search to get fresh item IDs, then retry.`;
    const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
    enrichedError.code = code ?? 'itemNotFound';
    enrichedError.statusCode = statusCode ?? 404;
    return enrichedError;
  }
  return err instanceof Error ? err : new Error(String(err));
}

export function decodeUploadContent(content: string, encoding: 'text' | 'base64'): Buffer {
  if (encoding === 'base64') {
    if (!base64Pattern.test(content)) {
      throw new Error('content is not valid base64 (set content_encoding="text" for plain text)');
    }
    const buffer = Buffer.from(content, 'base64');
    if (buffer.length === 0) {
      throw new Error('base64 content decoded to zero bytes');
    }
    return buffer;
  }
  return Buffer.from(content, 'utf8');
}

// Input schemas
export const myDriveInputSchema = z.object({});

export const listFilesInputSchema = z.object({
  item_id: z
    .string()
    .regex(graphIdPattern, 'Invalid item ID format')
    .optional()
    .describe('Folder ID to list contents of. Omit to list root folder.'),
  top: z
    .number()
    .int()
    .min(1)
    .max(200)
    .optional()
    .default(50)
    .describe('Maximum number of items to return (1-200)'),
});

export const getFileInputSchema = z.object({
  item_id: graphIdSchema.describe('The ID of the file to retrieve from your OneDrive'),
});

export const searchInputSchema = z.object({
  query: z
    .string()
    .min(1)
    .max(512)
    .describe('Search query for files in your personal OneDrive'),
  top: z
    .number()
    .int()
    .min(1)
    .max(50)
    .optional()
    .default(25)
    .describe('Maximum number of results (1-50)'),
});

export const recentInputSchema = z.object({
  top: z
    .number()
    .int()
    .min(1)
    .max(50)
    .optional()
    .default(25)
    .describe('Maximum number of recent items (1-50)'),
});

export const sharedWithMeInputSchema = z.object({
  top: z
    .number()
    .int()
    .min(1)
    .max(50)
    .optional()
    .default(25)
    .describe('Maximum number of shared items (1-50)'),
});

// Write-tool input schemas
export const uploadFileInputSchema = z.object({
  file_name: itemNameSchema.describe('Name for the new file, including extension'),
  content: uploadContentSchema,
  content_encoding: z
    .enum(['text', 'base64'])
    .optional()
    .default('text')
    .describe("'text' (default) for plain text, 'base64' for binary content"),
  parent_id: z
    .string()
    .regex(graphIdPattern, 'Invalid folder ID format')
    .optional()
    .describe('Target folder ID from od_list_files. Omit to upload to the root folder.'),
  conflict_behavior: conflictBehaviorSchema,
});

export const createFolderInputSchema = z.object({
  name: itemNameSchema.describe('Name for the new folder'),
  parent_id: z
    .string()
    .regex(graphIdPattern, 'Invalid folder ID format')
    .optional()
    .describe('Parent folder ID from od_list_files. Omit to create in the root folder.'),
  conflict_behavior: conflictBehaviorSchema,
});

export const renameItemInputSchema = z.object({
  item_id: graphIdSchema.describe('The ID of the file or folder to rename'),
  new_name: itemNameSchema.describe('The new name, including extension for files'),
});

export const moveItemInputSchema = z.object({
  item_id: graphIdSchema.describe('The ID of the file or folder to move'),
  target_folder_id: graphIdSchema.describe('The ID of the destination folder (same drive)'),
  new_name: itemNameSchema.optional().describe('Optionally rename the item while moving'),
});

export const copyItemInputSchema = z.object({
  item_id: graphIdSchema.describe('The ID of the file or folder to copy'),
  target_folder_id: graphIdSchema
    .optional()
    .describe('Destination folder ID. Omit to copy into the same folder (then set new_name).'),
  new_name: itemNameSchema.optional().describe('Name for the copy'),
});

export const deleteItemInputSchema = z.object({
  item_id: graphIdSchema.describe('The ID of the file or folder to delete'),
});

export type MyDriveInput = z.infer<typeof myDriveInputSchema>;
export type ListFilesInput = z.infer<typeof listFilesInputSchema>;
export type OdGetFileInput = z.infer<typeof getFileInputSchema>;
export type SearchInput = z.infer<typeof searchInputSchema>;
export type RecentInput = z.infer<typeof recentInputSchema>;
export type SharedWithMeInput = z.infer<typeof sharedWithMeInputSchema>;
export type OdUploadFileInput = z.infer<typeof uploadFileInputSchema>;
export type OdCreateFolderInput = z.infer<typeof createFolderInputSchema>;
export type OdRenameItemInput = z.infer<typeof renameItemInputSchema>;
export type OdMoveItemInput = z.infer<typeof moveItemInputSchema>;
export type OdCopyItemInput = z.infer<typeof copyItemInputSchema>;
export type OdDeleteItemInput = z.infer<typeof deleteItemInputSchema>;

// Output formatters
function formatDriveInfo(drive: GraphDrive): Record<string, unknown> {
  const formatted: Record<string, unknown> = {
    id: drive.id,
    name: drive.name,
    type: drive.driveType,
    webUrl: drive.webUrl,
    owner: drive.owner?.user?.displayName,
  };

  if (drive.quota) {
    formatted['quota'] = {
      total: drive.quota.total !== null && drive.quota.total !== undefined ? formatFileSize(drive.quota.total) : undefined,
      used: drive.quota.used !== null && drive.quota.used !== undefined ? formatFileSize(drive.quota.used) : undefined,
      remaining: drive.quota.remaining !== null && drive.quota.remaining !== undefined ? formatFileSize(drive.quota.remaining) : undefined,
      state: drive.quota.state,
    };
  }

  return formatted;
}

function formatDriveItem(item: GraphDriveItem): Record<string, unknown> {
  const formatted: Record<string, unknown> = {
    id: item.id,
    name: item.name,
    webUrl: item.webUrl,
    lastModified: item.lastModifiedDateTime,
    created: item.createdDateTime,
  };

  if (item.file) {
    formatted['type'] = 'file';
    formatted['mimeType'] = item.file.mimeType;
    formatted['size'] = item.size;
  } else if (item.folder) {
    formatted['type'] = 'folder';
    formatted['childCount'] = item.folder.childCount;
  }

  if (item.parentReference?.path) {
    formatted['path'] = item.parentReference.path;
  }

  return formatted;
}

// Tool implementations
export class OneDriveTools {
  private graphClient: GraphClient;
  private userContext?: UserContext;
  private cachedDriveId: string | null = null;

  constructor(graphClient: GraphClient, userContext?: UserContext) {
    this.graphClient = graphClient;
    this.userContext = userContext;
  }

  private async getDriveId(): Promise<string> {
    if (!this.cachedDriveId) {
      const drive = await this.graphClient.getMyDrive();
      this.cachedDriveId = drive.id;
    }
    return this.cachedDriveId;
  }

  private auditFile(
    event:
      | 'file.created'
      | 'file.folder_created'
      | 'file.renamed'
      | 'file.moved'
      | 'file.copied'
      | 'file.deleted'
      | 'file.permanently_deleted',
    context: { driveId: string; itemId?: string; fileName?: string; targetId?: string },
    message: string
  ): void {
    audit(
      {
        event,
        userId: this.userContext?.userId,
        userEmail: this.userContext?.userEmail,
        ...context,
      },
      message
    );
  }

  async myDrive(): Promise<object> {
    logger.debug('Getting personal OneDrive info');

    const drive = await this.graphClient.getMyDrive();
    this.cachedDriveId = drive.id;

    return {
      ...formatDriveInfo(drive),
      _note:
        'This drive_id can also be used with sp_list_children and sp_get_file for advanced operations.',
    };
  }

  async listFiles(input: ListFilesInput): Promise<object> {
    const validated = listFilesInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, itemId: validated.item_id, top: validated.top }, 'Listing OneDrive files');

    try {
      const items = await this.graphClient.listDriveItems({
        driveId,
        itemId: validated.item_id,
        top: validated.top,
      });

      return {
        items: items.map(formatDriveItem),
        count: items.length,
        item_id: validated.item_id ?? 'root',
      };
    } catch (err) {
      const code = (err as { code?: string }).code;
      const statusCode = (err as { statusCode?: number }).statusCode;

      if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
        const target = validated.item_id
          ? `folder '${validated.item_id}'`
          : 'root folder';
        const hint = `Item not found: ${target} in your OneDrive. The item_id may be stale. Remediation: call od_list_files without item_id to browse from the root.`;

        const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
        enrichedError.code = code ?? 'itemNotFound';
        enrichedError.statusCode = statusCode ?? 404;
        throw enrichedError;
      }
      throw err;
    }
  }

  async getFile(input: OdGetFileInput): Promise<object> {
    const validated = getFileInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, itemId: validated.item_id }, 'Getting OneDrive file');

    let item;
    try {
      item = await this.graphClient.getDriveItem(driveId, validated.item_id);
    } catch (err) {
      const code = (err as { code?: string }).code;
      const statusCode = (err as { statusCode?: number }).statusCode;
      if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
        const hint = `File not found: item '${validated.item_id}' in your OneDrive. The ID may be stale. Remediation: call od_list_files to get fresh item IDs, then retry od_get_file.`;
        const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
        enrichedError.code = code ?? 'itemNotFound';
        enrichedError.statusCode = statusCode ?? 404;
        throw enrichedError;
      }
      throw err;
    }

    if (!item.file) {
      throw new Error(
        'The specified item is a folder, not a file. Use od_list_files with this item_id to browse its contents.'
      );
    }

    const result: Record<string, unknown> = formatDriveItem(item);

    const fileSize = item.size ?? 0;
    if (fileSize > MAX_FILE_SIZE) {
      result['content'] = null;
      result['contentError'] = `File too large (${formatFileSize(fileSize)}). Maximum size: ${formatFileSize(MAX_FILE_SIZE)}`;
      return result;
    }

    await fetchAndParseContent(
      this.graphClient,
      driveId,
      validated.item_id,
      item.name ?? 'unknown',
      MAX_FILE_SIZE,
      result
    );

    return result;
  }

  async search(input: SearchInput): Promise<object> {
    const validated = searchInputSchema.parse(input);

    logger.debug({ query: validated.query, top: validated.top }, 'Searching OneDrive');

    const items = await this.graphClient.searchMyDrive(validated.query, validated.top);

    return {
      results: items.map((item, index) => {
        const formatted = formatDriveItem(item);
        formatted['#'] = index + 1;
        if (item.id && !item.folder) {
          formatted['action'] = `To read this file: od_get_file(item_id="${item.id}")`;
        }
        return formatted;
      }),
      count: items.length,
      query: validated.query,
    };
  }

  async recent(input: RecentInput): Promise<object> {
    const validated = recentInputSchema.parse(input);

    logger.debug({ top: validated.top }, 'Getting recent OneDrive files');

    const items = await this.graphClient.getMyDriveRecent(validated.top);

    return {
      items: items.map(formatDriveItem),
      count: items.length,
    };
  }

  async sharedWithMe(input: SharedWithMeInput): Promise<object> {
    const validated = sharedWithMeInputSchema.parse(input);

    logger.debug({ top: validated.top }, 'Getting files shared with me');

    const items = await this.graphClient.getMyDriveSharedWithMe(validated.top);

    return {
      items: items.map(formatDriveItem),
      count: items.length,
      _note:
        'Shared items may reside on other drives. Use sp_get_file with drive_id from parentReference if you need to read a shared file from another drive.',
    };
  }

  // === Write operations (registered only when ENABLE_WRITE_TOOLS=true) ===

  async uploadFile(input: OdUploadFileInput): Promise<object> {
    const validated = uploadFileInputSchema.parse(input);
    const driveId = await this.getDriveId();

    const buffer = decodeUploadContent(validated.content, validated.content_encoding);
    if (buffer.length > MAX_UPLOAD_SIZE) {
      throw new Error(
        `Upload too large (${formatFileSize(buffer.length)}). Maximum: ${formatFileSize(MAX_UPLOAD_SIZE)}.`
      );
    }

    logger.debug(
      { driveId, fileName: validated.file_name, size: buffer.length },
      'Uploading file to OneDrive'
    );

    try {
      const item = await this.graphClient.uploadFile({
        driveId,
        fileName: validated.file_name,
        content: buffer,
        parentItemId: validated.parent_id,
        conflictBehavior: validated.conflict_behavior,
      });

      this.auditFile(
        'file.created',
        { driveId, itemId: item.id, fileName: item.name ?? validated.file_name },
        `File uploaded to OneDrive (${buffer.length} bytes)`
      );

      return {
        ...formatDriveItem(item),
        uploaded: true,
        _note:
          item.name !== validated.file_name
            ? `The file was auto-renamed to '${item.name}' because an item with the requested name already existed.`
            : undefined,
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.parent_id ?? 'root');
    }
  }

  async createFolder(input: OdCreateFolderInput): Promise<object> {
    const validated = createFolderInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, name: validated.name }, 'Creating OneDrive folder');

    try {
      const item = await this.graphClient.createFolder({
        driveId,
        name: validated.name,
        parentItemId: validated.parent_id,
        conflictBehavior: validated.conflict_behavior,
      });

      this.auditFile(
        'file.folder_created',
        { driveId, itemId: item.id, fileName: item.name ?? validated.name },
        'Folder created in OneDrive'
      );

      return { ...formatDriveItem(item), created: true };
    } catch (err) {
      throw enrichNotFoundError(err, validated.parent_id ?? 'root');
    }
  }

  async renameItem(input: OdRenameItemInput): Promise<object> {
    const validated = renameItemInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, itemId: validated.item_id }, 'Renaming OneDrive item');

    try {
      const item = await this.graphClient.renameDriveItem(
        driveId,
        validated.item_id,
        validated.new_name
      );

      this.auditFile(
        'file.renamed',
        { driveId, itemId: validated.item_id, fileName: item.name ?? validated.new_name },
        'Item renamed in OneDrive'
      );

      return { ...formatDriveItem(item), renamed: true };
    } catch (err) {
      throw enrichNotFoundError(err, validated.item_id);
    }
  }

  async moveItem(input: OdMoveItemInput): Promise<object> {
    const validated = moveItemInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug(
      { driveId, itemId: validated.item_id, targetFolderId: validated.target_folder_id },
      'Moving OneDrive item'
    );

    try {
      const item = await this.graphClient.moveDriveItem({
        driveId,
        itemId: validated.item_id,
        targetParentId: validated.target_folder_id,
        newName: validated.new_name,
      });

      this.auditFile(
        'file.moved',
        {
          driveId,
          itemId: validated.item_id,
          targetId: validated.target_folder_id,
          fileName: item.name,
        },
        'Item moved within OneDrive'
      );

      return { ...formatDriveItem(item), moved: true };
    } catch (err) {
      throw enrichNotFoundError(err, validated.item_id);
    }
  }

  async copyItem(input: OdCopyItemInput): Promise<object> {
    const validated = copyItemInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug(
      { driveId, itemId: validated.item_id, targetFolderId: validated.target_folder_id },
      'Copying OneDrive item'
    );

    try {
      const result = await this.graphClient.copyDriveItem({
        driveId,
        itemId: validated.item_id,
        targetParentId: validated.target_folder_id,
        newName: validated.new_name,
      });

      this.auditFile(
        'file.copied',
        { driveId, itemId: validated.item_id, targetId: validated.target_folder_id },
        'Item copied in OneDrive'
      );

      if (result.status === 'inProgress') {
        return {
          copy_status: 'inProgress',
          _note:
            'The copy continues server-side. Call od_list_files on the target folder in a few seconds to see the new item.',
        };
      }

      return { ...formatDriveItem(result.item), copy_status: 'completed' };
    } catch (err) {
      throw enrichNotFoundError(err, validated.item_id);
    }
  }

  async deleteItem(input: OdDeleteItemInput): Promise<object> {
    const validated = deleteItemInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, itemId: validated.item_id }, 'Deleting OneDrive item');

    try {
      await this.graphClient.deleteDriveItem(driveId, validated.item_id);

      this.auditFile(
        'file.deleted',
        { driveId, itemId: validated.item_id },
        'Item soft-deleted in OneDrive (recycle bin)'
      );

      return {
        deleted: true,
        item_id: validated.item_id,
        _note: 'Item moved to the OneDrive recycle bin; it can be restored from the OneDrive web UI.',
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.item_id);
    }
  }

  async deleteItemPermanent(input: OdDeleteItemInput): Promise<object> {
    const validated = deleteItemInputSchema.parse(input);
    const driveId = await this.getDriveId();

    logger.debug({ driveId, itemId: validated.item_id }, 'Permanently deleting OneDrive item');

    try {
      await this.graphClient.permanentDeleteDriveItem(driveId, validated.item_id);

      this.auditFile(
        'file.permanently_deleted',
        { driveId, itemId: validated.item_id },
        'Item PERMANENTLY deleted from OneDrive'
      );

      return {
        deleted: true,
        permanent: true,
        item_id: validated.item_id,
        _note: 'Item permanently deleted. It CANNOT be restored.',
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.item_id);
    }
  }
}

// Tool definitions for MCP registration
export const oneDriveToolDefinitions = [
  {
    name: 'od_my_drive',
    description:
      'Get your personal OneDrive info including drive ID and storage quota. ' +
      'Use this first to see available space or to get the drive_id for cross-referencing with sp_* tools.',
    inputSchema: {
      type: 'object' as const,
      properties: {},
    },
  },
  {
    name: 'od_list_files',
    description:
      'List files and folders in your personal OneDrive. Omit item_id for root folder, or provide a folder ID to browse subfolders. ' +
      'For SharePoint document libraries, use sp_list_children instead.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: {
          type: 'string',
          description: 'Folder ID to list contents of. Omit to list root folder.',
        },
        top: {
          type: 'number',
          description: 'Maximum number of items to return (1-200). Default: 50',
          minimum: 1,
          maximum: 200,
        },
      },
    },
  },
  {
    name: 'od_get_file',
    description:
      'Get a file from your personal OneDrive by item_id. PDF, Word (.docx), Excel (.xlsx), PowerPoint (.pptx) are auto-parsed to readable text. Max 20MB. ' +
      'The item_id MUST come from a recent od_list_files, od_search, or od_recent response.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: {
          type: 'string',
          description: 'The EXACT file ID from a recent od_list_files, od_search, or od_recent response.',
        },
      },
      required: ['item_id'],
    },
  },
  {
    name: 'od_search',
    description:
      'Search for files in your personal OneDrive ONLY. For searching across SharePoint sites and all drives, use sp_search instead. ' +
      'Returns file metadata and IDs. Use od_get_file to read file content.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        query: {
          type: 'string',
          description: 'Search query for files in your personal OneDrive.',
        },
        top: {
          type: 'number',
          description: 'Maximum number of results (1-50). Default: 25',
          minimum: 1,
          maximum: 50,
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'od_recent',
    description:
      'List recently accessed files in your personal OneDrive. Useful for finding files you worked on recently.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        top: {
          type: 'number',
          description: 'Maximum number of recent items (1-50). Default: 25',
          minimum: 1,
          maximum: 50,
        },
      },
    },
  },
  {
    name: 'od_shared_with_me',
    description:
      'List files that others have shared with you via OneDrive. ' +
      'Note: shared items may reside on other users\' drives.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        top: {
          type: 'number',
          description: 'Maximum number of shared items (1-50). Default: 25',
          minimum: 1,
          maximum: 50,
        },
      },
    },
  },
  {
    name: 'od_upload_file',
    description:
      'Upload (create) a file in your personal OneDrive. Provide plain text content, or base64 for binary files (set content_encoding="base64"). ' +
      'By default a name conflict auto-renames the new file (conflict_behavior="rename"); "replace" OVERWRITES the existing file.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        file_name: {
          type: 'string',
          description: 'Name for the new file, including extension (no / \\ : * ? " < > | characters).',
        },
        content: {
          type: 'string',
          description: 'The file content: plain text, or base64 when content_encoding="base64".',
        },
        content_encoding: {
          type: 'string',
          enum: ['text', 'base64'],
          description: '"text" (default) or "base64" for binary content.',
        },
        parent_id: {
          type: 'string',
          description: 'Target folder ID from od_list_files. Omit to upload to the root folder.',
        },
        conflict_behavior: {
          type: 'string',
          enum: ['rename', 'replace', 'fail'],
          description: 'On name conflict: "rename" (default), "replace" (overwrite!), or "fail".',
        },
      },
      required: ['file_name', 'content'],
    },
  },
  {
    name: 'od_create_folder',
    description:
      'Create a folder in your personal OneDrive. Omit parent_id to create it in the root folder.',
    requiresWrite: true,
    inputSchema: {
      type: 'object' as const,
      properties: {
        name: { type: 'string', description: 'Name for the new folder.' },
        parent_id: {
          type: 'string',
          description: 'Parent folder ID from od_list_files. Omit for the root folder.',
        },
        conflict_behavior: {
          type: 'string',
          enum: ['rename', 'replace', 'fail'],
          description: 'On name conflict: "rename" (default), "replace", or "fail".',
        },
      },
      required: ['name'],
    },
  },
  {
    name: 'od_rename_item',
    description:
      'Rename a file or folder in your personal OneDrive. The item_id MUST come from a recent od_list_files or od_search response.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: {
          type: 'string',
          description: 'The EXACT item ID from a recent od_list_files or od_search response.',
        },
        new_name: { type: 'string', description: 'The new name, including extension for files.' },
      },
      required: ['item_id', 'new_name'],
    },
  },
  {
    name: 'od_move_item',
    description:
      'Move a file or folder to another folder within your personal OneDrive (same drive only â€” to move to a SharePoint drive, copy with sp_* tools and delete). ' +
      'Both IDs MUST come from recent od_list_files responses.',
    requiresWrite: true,
    annotations: { destructiveHint: true, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: { type: 'string', description: 'The ID of the file or folder to move.' },
        target_folder_id: { type: 'string', description: 'The ID of the destination folder.' },
        new_name: { type: 'string', description: 'Optionally rename the item while moving.' },
      },
      required: ['item_id', 'target_folder_id'],
    },
  },
  {
    name: 'od_copy_item',
    description:
      'Copy a file or folder in your personal OneDrive. Omit target_folder_id to copy into the same folder (then provide new_name). ' +
      'Copies run server-side and may complete asynchronously â€” if copy_status is "inProgress", list the target folder a few seconds later.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: { type: 'string', description: 'The ID of the file or folder to copy.' },
        target_folder_id: {
          type: 'string',
          description: 'Destination folder ID. Omit to copy into the same folder.',
        },
        new_name: { type: 'string', description: 'Name for the copy.' },
      },
      required: ['item_id'],
    },
  },
  {
    name: 'od_delete_item',
    description:
      'Delete a file or folder from your personal OneDrive. The item moves to the recycle bin and can be restored by the user (soft delete). ' +
      'Only call this when the user explicitly asked to delete this item.',
    requiresWrite: true,
    annotations: { destructiveHint: true, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: {
          type: 'string',
          description: 'The EXACT item ID from a recent od_list_files or od_search response.',
        },
      },
      required: ['item_id'],
    },
  },
  {
    name: 'od_delete_item_permanent',
    description:
      'PERMANENTLY delete a file or folder from your personal OneDrive, bypassing the recycle bin. THIS CANNOT BE UNDONE. ' +
      'Only call this when the user explicitly asked for permanent deletion of this specific item.',
    requiresWrite: true,
    requiresPermanentDelete: true,
    annotations: { destructiveHint: true, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        item_id: {
          type: 'string',
          description: 'The EXACT item ID from a recent od_list_files or od_search response.',
        },
      },
      required: ['item_id'],
    },
  },
];
