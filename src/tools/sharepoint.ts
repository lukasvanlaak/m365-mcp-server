import { z } from 'zod';
import {
  GraphClient,
  type GraphSite,
  type GraphDrive,
  type GraphDriveItem,
  type SearchHit,
} from '../graph/client.js';
import { logger } from '../utils/logger.js';
import { graphIdPattern, graphIdSchema, itemNameSchema } from '../utils/graph-id.js';
import { formatFileSize, fetchAndParseContent } from '../utils/content-fetcher.js';
import { audit } from '../utils/audit.js';
import { decodeUploadContent } from './onedrive.js';
import type { UserContext } from './mail.js';

// Input schemas for SharePoint/Files tools
export const listSitesInputSchema = z.object({
  query: z
    .string()
    .max(256)
    .optional()
    .describe('Search query to filter sites by name'),
});

export const listDrivesInputSchema = z.object({
  site_id: z
    .string()
    .regex(graphIdPattern, 'Invalid site ID format')
    .describe(
      "Site ID to list drives from. MUST be the exact 'id' from sp_list_sites. Always call sp_list_sites first."
    ),
});

export const searchFilesInputSchema = z.object({
  query: z
    .string()
    .min(1)
    .max(512)
    .describe(
      'Search query (supports KQL). Examples: "Ersthelfer Berlin", "filename:budget.xlsx", "filetype:pdf quarterly report"'
    ),
  site_name: z
    .string()
    .max(256)
    .optional()
    .describe(
      'Optional: SharePoint site name to scope the search. Example: "IZ - Newsletter". When provided, only files from this site are returned.'
    ),
  sort: z
    .enum(['relevance', 'lastModified'])
    .optional()
    .describe('Sort order: "relevance" (default) or "lastModified" (newest first)'),
  size: z
    .number()
    .int()
    .min(1)
    .max(25)
    .optional()
    .describe('Number of results to return (default: 10, max: 25)'),
});

export const searchAndReadInputSchema = z.object({
  query: z
    .string()
    .min(1)
    .max(512)
    .describe(
      'Search query to find the file. KQL supported. Examples: "Ersthelfer Berlin", "filename:budget.xlsx"'
    ),
  site_name: z
    .string()
    .max(256)
    .optional()
    .describe('Optional: SharePoint site name to scope the search.'),
  result_index: z
    .number()
    .int()
    .min(0)
    .max(24)
    .optional()
    .describe(
      'Which search result to read (0-based). Default: 0 (top result). Use this if a previous sp_search showed multiple matches and you want a specific one.'
    ),
});

export const listChildrenInputSchema = z.object({
  drive_id: graphIdSchema
    .describe('The ID of the drive to list items from'),
  item_id: z
    .string()
    .regex(graphIdPattern, 'Invalid item ID format')
    .optional()
    .describe(
      'The ID of the folder to list children from. If not provided, lists root folder contents.'
    ),
});

export const getFileInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive containing the file'),
  item_id: graphIdSchema.describe('The ID of the file to retrieve'),
});

// Write-tool input schemas
const conflictBehaviorSchema = z
  .enum(['rename', 'replace', 'fail'])
  .optional()
  .default('rename')
  .describe(
    "What to do when an item with the same name exists: 'rename' (default, auto-renames), 'replace' (overwrite), 'fail' (error)"
  );

export const spUploadFileInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive (document library) to upload into'),
  file_name: itemNameSchema.describe('Name for the new file, including extension'),
  content: z
    .string()
    .min(1)
    .max(20_000_000)
    .describe('The file content, either plain text or base64-encoded binary (set content_encoding)'),
  content_encoding: z
    .enum(['text', 'base64'])
    .optional()
    .default('text')
    .describe("'text' (default) for plain text, 'base64' for binary content"),
  parent_id: z
    .string()
    .regex(graphIdPattern, 'Invalid folder ID format')
    .optional()
    .describe('Target folder ID from sp_list_children. Omit to upload to the drive root.'),
  conflict_behavior: conflictBehaviorSchema,
});

export const spCreateFolderInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive to create the folder in'),
  name: itemNameSchema.describe('Name for the new folder'),
  parent_id: z
    .string()
    .regex(graphIdPattern, 'Invalid folder ID format')
    .optional()
    .describe('Parent folder ID from sp_list_children. Omit to create in the drive root.'),
  conflict_behavior: conflictBehaviorSchema,
});

export const spRenameItemInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive containing the item'),
  item_id: graphIdSchema.describe('The ID of the file or folder to rename'),
  new_name: itemNameSchema.describe('The new name, including extension for files'),
});

export const spMoveItemInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive containing the item'),
  item_id: graphIdSchema.describe('The ID of the file or folder to move'),
  target_folder_id: graphIdSchema.describe('The ID of the destination folder (same drive)'),
  new_name: itemNameSchema.optional().describe('Optionally rename the item while moving'),
});

export const spCopyItemInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive containing the item'),
  item_id: graphIdSchema.describe('The ID of the file or folder to copy'),
  target_drive_id: graphIdSchema
    .optional()
    .describe('Destination drive ID for cross-drive copies. Omit to copy within the same drive.'),
  target_folder_id: graphIdSchema
    .optional()
    .describe('Destination folder ID. Omit to copy into the same folder (then set new_name).'),
  new_name: itemNameSchema.optional().describe('Name for the copy'),
});

export const spDeleteItemInputSchema = z.object({
  drive_id: graphIdSchema.describe('The ID of the drive containing the item'),
  item_id: graphIdSchema.describe('The ID of the file or folder to delete'),
});

export type ListSitesInput = z.infer<typeof listSitesInputSchema>;
export type ListDrivesInput = z.infer<typeof listDrivesInputSchema>;
export type ListChildrenInput = z.infer<typeof listChildrenInputSchema>;
export type GetFileInput = z.infer<typeof getFileInputSchema>;
export type SearchFilesInput = z.infer<typeof searchFilesInputSchema>;
export type SearchAndReadInput = z.infer<typeof searchAndReadInputSchema>;
export type SpUploadFileInput = z.infer<typeof spUploadFileInputSchema>;
export type SpCreateFolderInput = z.infer<typeof spCreateFolderInputSchema>;
export type SpRenameItemInput = z.infer<typeof spRenameItemInputSchema>;
export type SpMoveItemInput = z.infer<typeof spMoveItemInputSchema>;
export type SpCopyItemInput = z.infer<typeof spCopyItemInputSchema>;
export type SpDeleteItemInput = z.infer<typeof spDeleteItemInputSchema>;

// Maximum file size for content retrieval (20MB)
const MAX_FILE_SIZE = 20 * 1024 * 1024;

// Maximum decoded upload size (bounds memory use; >4MB uses an upload session)
const MAX_UPLOAD_SIZE = 15 * 1024 * 1024;

/**
 * Map Graph 404s to an error with a remediation hint. Returns the error so call
 * sites keep an explicit `throw` (control-flow analysis under noImplicitReturns).
 */
function enrichNotFoundError(err: unknown, driveId: string, itemId: string): Error {
  const code = (err as { code?: string }).code;
  const statusCode = (err as { statusCode?: number }).statusCode;
  if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
    const hint = `Item not found: '${itemId}' in drive '${driveId}'. The IDs may be stale. Remediation: call sp_list_drives for a fresh drive_id, then sp_list_children for fresh item IDs, and retry.`;
    const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
    enrichedError.code = code ?? 'itemNotFound';
    enrichedError.statusCode = statusCode ?? 404;
    return enrichedError;
  }
  return err instanceof Error ? err : new Error(String(err));
}


// Output formatters
function formatSite(site: GraphSite): object {
  return {
    id: site.id,
    name: site.name ?? site.displayName,
    webUrl: site.webUrl,
    description: site.description,
  };
}

function formatDrive(drive: GraphDrive): object {
  return {
    id: drive.id,
    name: drive.name,
    type: drive.driveType,
    webUrl: drive.webUrl,
    owner: drive.owner?.user?.displayName,
  };
}

function formatDriveItem(item: GraphDriveItem): object {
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

  return formatted;
}


// Tool implementations
export class SharePointTools {
  constructor(
    private graphClient: GraphClient,
    private userContext?: UserContext
  ) {}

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

  /**
   * List accessible SharePoint sites
   */
  async listSites(input: ListSitesInput): Promise<object> {
    const validated = listSitesInputSchema.parse(input);

    logger.debug({ query: validated.query }, 'Listing sites');

    const sites = await this.graphClient.listSites({
      search: validated.query,
    });

    return {
      sites: sites.map(formatSite),
      count: sites.length,
    };
  }

  /**
   * List drives (document libraries) for a SharePoint site
   */
  async listDrives(input: ListDrivesInput): Promise<object> {
    const validated = listDrivesInputSchema.parse(input);

    logger.debug({ siteId: validated.site_id }, 'Listing drives');

    const drives = await this.graphClient.listSiteDrives(validated.site_id);

    return {
      drives: drives.map(formatDrive),
      count: drives.length,
      site_id: validated.site_id,
      _note: 'Use the drive id values from this response with sp_list_children to browse files, or use sp_get_file to read a file.',
    };
  }

  /**
   * Build a KQL query with optional site scoping.
   * Returns the final query string and the resolved site URL (if any).
   */
  private async buildScopedQuery(
    query: string,
    siteName?: string
  ): Promise<{ kqlQuery: string; resolvedSite?: string; siteError?: string }> {
    if (!siteName) {
      return { kqlQuery: query };
    }

    const siteUrl = await this.graphClient.resolveSiteWebUrl(siteName);
    if (siteUrl) {
      return {
        kqlQuery: `${query} path:"${siteUrl}"`,
        resolvedSite: siteUrl,
      };
    }

    return {
      kqlQuery: query,
      siteError: `Site "${siteName}" was not found. Search will run across all sites. Use sp_list_sites to see available sites.`,
    };
  }

  /**
   * Search for files across all SharePoint sites and OneDrive
   */
  async searchFiles(input: SearchFilesInput): Promise<object> {
    const validated = searchFilesInputSchema.parse(input);
    const size = validated.size ?? 10;

    logger.debug({ query: validated.query, siteName: validated.site_name, size }, 'Searching files');

    const { kqlQuery, resolvedSite, siteError } = await this.buildScopedQuery(
      validated.query,
      validated.site_name
    );

    const result = await this.graphClient.searchDriveItems({
      query: kqlQuery,
      size,
      sortBy: validated.sort ?? 'relevance',
    });

    const items = result.hits.map((hit: SearchHit, index: number) => {
      const resource = hit.resource;
      const driveId = resource.parentReference?.driveId;
      const itemId = resource.id;

      const formatted: Record<string, unknown> = {
        '#': index + 1,
        name: resource.name,
        webUrl: resource.webUrl,
        lastModified: resource.lastModifiedDateTime,
        size: resource.size,
      };

      if (resource.folder) {
        formatted['type'] = 'folder';
      } else {
        formatted['type'] = 'file';
        if (resource.file?.mimeType) {
          formatted['mimeType'] = resource.file.mimeType;
        }
      }

      // Include search snippet if available
      if (hit.summary) {
        formatted['summary'] = hit.summary.replace(/<\/?c0>/g, '').replace(/<ddd\/>/g, '…');
      }

      // Location context from parentReference
      if (resource.parentReference?.path) {
        formatted['location'] = resource.parentReference.path;
      }

      // Include IDs for sp_get_file
      if (driveId) {
        formatted['drive_id'] = driveId;
      }
      formatted['item_id'] = itemId;

      // Anti-hallucination: embed the exact call the LLM should make
      if (driveId && itemId && !resource.folder) {
        formatted['action'] = `To read this file: sp_get_file(drive_id="${driveId}", item_id="${itemId}")`;
      }

      return formatted;
    });

    return {
      results: items,
      total: result.total,
      moreResultsAvailable: result.moreResultsAvailable,
      ...(resolvedSite ? { site_filter: resolvedSite } : {}),
      ...(siteError ? { site_warning: siteError } : {}),
      _note:
        'IMPORTANT: To read a file, use the EXACT drive_id and item_id from a result above. Do NOT use IDs from earlier messages. Alternatively, use sp_search_read to search and read in one step.',
    };
  }

  /**
   * Search for a file and immediately return its content.
   * Combines search + file retrieval in one step to prevent ID mismatches.
   */
  async searchAndRead(input: SearchAndReadInput): Promise<object> {
    const validated = searchAndReadInputSchema.parse(input);
    const resultIndex = validated.result_index ?? 0;

    logger.debug(
      { query: validated.query, siteName: validated.site_name, resultIndex },
      'Search and read file'
    );

    // Step 1: Build scoped query
    const { kqlQuery, resolvedSite } = await this.buildScopedQuery(
      validated.query,
      validated.site_name
    );

    // Step 2: Search
    const searchResult = await this.graphClient.searchDriveItems({
      query: kqlQuery,
      size: Math.max(resultIndex + 1, 5),
      sortBy: 'relevance',
    });

    if (searchResult.hits.length === 0) {
      return {
        found: false,
        query: validated.query,
        ...(resolvedSite ? { site_filter: resolvedSite } : {}),
        _note: 'No files matched. Try broader search terms or check site_name spelling. Use sp_list_sites to see available sites.',
      };
    }

    if (resultIndex >= searchResult.hits.length) {
      return {
        found: false,
        query: validated.query,
        availableResults: searchResult.hits.length,
        _note: `result_index ${resultIndex} is out of range. Only ${searchResult.hits.length} result(s) found. Use a lower index or try sp_search first to see all results.`,
      };
    }

    // Step 3: Get the target hit (safe: bounds checked above)
    const hit = searchResult.hits[resultIndex]!;
    const resource = hit.resource;
    const driveId = resource.parentReference?.driveId;
    const itemId = resource.id;

    const result: Record<string, unknown> = {
      found: true,
      name: resource.name,
      webUrl: resource.webUrl,
      lastModified: resource.lastModifiedDateTime,
      size: resource.size,
      mimeType: resource.file?.mimeType,
      searchRank: resultIndex + 1,
      totalResults: searchResult.total,
    };

    if (hit.summary) {
      result['summary'] = hit.summary.replace(/<\/?c0>/g, '').replace(/<ddd\/>/g, '…');
    }

    if (resource.parentReference?.path) {
      result['location'] = resource.parentReference.path;
    }

    // Step 4: Fetch content using IDs directly from search hit (no hallucination possible)
    if (!driveId || !itemId) {
      result['content'] = null;
      result['contentError'] = 'Search result missing drive or item ID — cannot retrieve content.';
      return result;
    }

    if (resource.folder) {
      result['content'] = null;
      result['contentError'] = 'Search result is a folder, not a file.';
      return result;
    }

    const fileSize = resource.size ?? 0;
    if (fileSize > MAX_FILE_SIZE) {
      result['content'] = null;
      result['contentError'] = `File too large (${formatFileSize(fileSize)}). Maximum: ${formatFileSize(MAX_FILE_SIZE)}.`;
      return result;
    }

    await fetchAndParseContent(this.graphClient, driveId, itemId, resource.name ?? 'unknown', MAX_FILE_SIZE, result);

    return result;
  }

  /**
   * List children items in a drive folder
   */
  async listChildren(input: ListChildrenInput): Promise<object> {
    const validated = listChildrenInputSchema.parse(input);

    logger.debug(
      { driveId: validated.drive_id, itemId: validated.item_id },
      'Listing drive items'
    );

    try {
      const items = await this.graphClient.listDriveItems({
        driveId: validated.drive_id,
        itemId: validated.item_id,
      });

      return {
        items: items.map(formatDriveItem),
        count: items.length,
        drive_id: validated.drive_id,
        item_id: validated.item_id ?? 'root',
      };
    } catch (err) {
      const code = (err as { code?: string }).code;
      const statusCode = (err as { statusCode?: number }).statusCode;

      if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
        const target = validated.item_id
          ? `item '${validated.item_id}' in drive '${validated.drive_id}'`
          : `root of drive '${validated.drive_id}'`;
        const hint = `Item not found: ${target}. The drive_id or item_id may be stale or from a previous session. Remediation: call sp_list_drives to get a fresh drive_id, then call sp_list_children with the new drive_id.`;

        const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
        enrichedError.code = code ?? 'itemNotFound';
        enrichedError.statusCode = statusCode ?? 404;
        throw enrichedError;
      }
      throw err;
    }
  }

  /**
   * Get file metadata and optionally content
   */
  async getFile(input: GetFileInput): Promise<object> {
    const validated = getFileInputSchema.parse(input);

    logger.debug(
      { driveId: validated.drive_id, itemId: validated.item_id },
      'Getting file'
    );

    // Get file metadata first
    let item;
    try {
      item = await this.graphClient.getDriveItem(
        validated.drive_id,
        validated.item_id
      );
    } catch (err) {
      const code = (err as { code?: string }).code;
      const statusCode = (err as { statusCode?: number }).statusCode;
      if (code === 'itemNotFound' || (statusCode === 404 && !code)) {
        const hint = `File not found: item '${validated.item_id}' in drive '${validated.drive_id}'. The IDs may be stale. Remediation: call sp_list_children with the drive_id to get fresh item IDs, then retry sp_get_file.`;
        const enrichedError = new Error(hint) as Error & { code?: string; statusCode?: number };
        enrichedError.code = code ?? 'itemNotFound';
        enrichedError.statusCode = statusCode ?? 404;
        throw enrichedError;
      }
      throw err;
    }

    if (!item.file) {
      throw new Error('The specified item is not a file');
    }

    const result: Record<string, unknown> = formatDriveItem(item) as Record<string, unknown>;

    // Check if file is small enough to fetch content
    const fileSize = item.size ?? 0;
    if (fileSize > MAX_FILE_SIZE) {
      result['content'] = null;
      result['contentError'] = `File too large (${formatFileSize(fileSize)}). Maximum size: ${formatFileSize(MAX_FILE_SIZE)}`;
      return result;
    }

    await fetchAndParseContent(
      this.graphClient,
      validated.drive_id,
      validated.item_id,
      item.name ?? 'unknown',
      MAX_FILE_SIZE,
      result
    );

    return result;
  }

  // === Write operations (registered only when ENABLE_WRITE_TOOLS=true) ===

  async uploadFile(input: SpUploadFileInput): Promise<object> {
    const validated = spUploadFileInputSchema.parse(input);

    const buffer = decodeUploadContent(validated.content, validated.content_encoding);
    if (buffer.length > MAX_UPLOAD_SIZE) {
      throw new Error(
        `Upload too large (${formatFileSize(buffer.length)}). Maximum: ${formatFileSize(MAX_UPLOAD_SIZE)}.`
      );
    }

    logger.debug(
      { driveId: validated.drive_id, fileName: validated.file_name, size: buffer.length },
      'Uploading file to SharePoint drive'
    );

    try {
      const item = await this.graphClient.uploadFile({
        driveId: validated.drive_id,
        fileName: validated.file_name,
        content: buffer,
        parentItemId: validated.parent_id,
        conflictBehavior: validated.conflict_behavior,
      });

      this.auditFile(
        'file.created',
        {
          driveId: validated.drive_id,
          itemId: item.id,
          fileName: item.name ?? validated.file_name,
        },
        `File uploaded to SharePoint drive (${buffer.length} bytes)`
      );

      return {
        ...(formatDriveItem(item) as Record<string, unknown>),
        uploaded: true,
        drive_id: validated.drive_id,
        _note:
          item.name !== validated.file_name
            ? `The file was auto-renamed to '${item.name}' because an item with the requested name already existed.`
            : undefined,
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.parent_id ?? 'root');
    }
  }

  async createFolder(input: SpCreateFolderInput): Promise<object> {
    const validated = spCreateFolderInputSchema.parse(input);

    logger.debug({ driveId: validated.drive_id, name: validated.name }, 'Creating SharePoint folder');

    try {
      const item = await this.graphClient.createFolder({
        driveId: validated.drive_id,
        name: validated.name,
        parentItemId: validated.parent_id,
        conflictBehavior: validated.conflict_behavior,
      });

      this.auditFile(
        'file.folder_created',
        { driveId: validated.drive_id, itemId: item.id, fileName: item.name ?? validated.name },
        'Folder created in SharePoint drive'
      );

      return {
        ...(formatDriveItem(item) as Record<string, unknown>),
        created: true,
        drive_id: validated.drive_id,
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.parent_id ?? 'root');
    }
  }

  async renameItem(input: SpRenameItemInput): Promise<object> {
    const validated = spRenameItemInputSchema.parse(input);

    logger.debug({ driveId: validated.drive_id, itemId: validated.item_id }, 'Renaming SharePoint item');

    try {
      const item = await this.graphClient.renameDriveItem(
        validated.drive_id,
        validated.item_id,
        validated.new_name
      );

      this.auditFile(
        'file.renamed',
        {
          driveId: validated.drive_id,
          itemId: validated.item_id,
          fileName: item.name ?? validated.new_name,
        },
        'Item renamed in SharePoint drive'
      );

      return {
        ...(formatDriveItem(item) as Record<string, unknown>),
        renamed: true,
        drive_id: validated.drive_id,
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.item_id);
    }
  }

  async moveItem(input: SpMoveItemInput): Promise<object> {
    const validated = spMoveItemInputSchema.parse(input);

    logger.debug(
      {
        driveId: validated.drive_id,
        itemId: validated.item_id,
        targetFolderId: validated.target_folder_id,
      },
      'Moving SharePoint item'
    );

    try {
      const item = await this.graphClient.moveDriveItem({
        driveId: validated.drive_id,
        itemId: validated.item_id,
        targetParentId: validated.target_folder_id,
        newName: validated.new_name,
      });

      this.auditFile(
        'file.moved',
        {
          driveId: validated.drive_id,
          itemId: validated.item_id,
          targetId: validated.target_folder_id,
          fileName: item.name,
        },
        'Item moved within SharePoint drive'
      );

      return {
        ...(formatDriveItem(item) as Record<string, unknown>),
        moved: true,
        drive_id: validated.drive_id,
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.item_id);
    }
  }

  async copyItem(input: SpCopyItemInput): Promise<object> {
    const validated = spCopyItemInputSchema.parse(input);

    logger.debug(
      {
        driveId: validated.drive_id,
        itemId: validated.item_id,
        targetDriveId: validated.target_drive_id,
        targetFolderId: validated.target_folder_id,
      },
      'Copying SharePoint item'
    );

    try {
      const result = await this.graphClient.copyDriveItem({
        driveId: validated.drive_id,
        itemId: validated.item_id,
        targetDriveId: validated.target_drive_id,
        targetParentId: validated.target_folder_id,
        newName: validated.new_name,
      });

      this.auditFile(
        'file.copied',
        {
          driveId: validated.drive_id,
          itemId: validated.item_id,
          targetId: validated.target_folder_id ?? validated.target_drive_id,
        },
        'Item copied in SharePoint drive'
      );

      if (result.status === 'inProgress') {
        return {
          copy_status: 'inProgress',
          _note:
            'The copy continues server-side. Call sp_list_children on the target folder in a few seconds to see the new item.',
        };
      }

      return {
        ...(formatDriveItem(result.item) as Record<string, unknown>),
        copy_status: 'completed',
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.item_id);
    }
  }

  async deleteItem(input: SpDeleteItemInput): Promise<object> {
    const validated = spDeleteItemInputSchema.parse(input);

    logger.debug({ driveId: validated.drive_id, itemId: validated.item_id }, 'Deleting SharePoint item');

    try {
      await this.graphClient.deleteDriveItem(validated.drive_id, validated.item_id);

      this.auditFile(
        'file.deleted',
        { driveId: validated.drive_id, itemId: validated.item_id },
        'Item soft-deleted in SharePoint drive (recycle bin)'
      );

      return {
        deleted: true,
        drive_id: validated.drive_id,
        item_id: validated.item_id,
        _note: 'Item moved to the site recycle bin; it can be restored from the SharePoint web UI.',
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.item_id);
    }
  }

  async deleteItemPermanent(input: SpDeleteItemInput): Promise<object> {
    const validated = spDeleteItemInputSchema.parse(input);

    logger.debug(
      { driveId: validated.drive_id, itemId: validated.item_id },
      'Permanently deleting SharePoint item'
    );

    try {
      await this.graphClient.permanentDeleteDriveItem(validated.drive_id, validated.item_id);

      this.auditFile(
        'file.permanently_deleted',
        { driveId: validated.drive_id, itemId: validated.item_id },
        'Item PERMANENTLY deleted from SharePoint drive'
      );

      return {
        deleted: true,
        permanent: true,
        drive_id: validated.drive_id,
        item_id: validated.item_id,
        _note: 'Item permanently deleted. It CANNOT be restored.',
      };
    } catch (err) {
      throw enrichNotFoundError(err, validated.drive_id, validated.item_id);
    }
  }
}

// Tool definitions for MCP registration
export const sharePointToolDefinitions = [
  {
    name: 'sp_search_read',
    description:
      'Search for a file and immediately return its content in one step. This is the EASIEST and MOST RELIABLE way to find and read a document. ' +
      'Combines search + file retrieval, so there are no ID mismatches. ' +
      'Use this FIRST when the user asks "What does document X say?" or "Show me the content of Y" or any question that requires reading file content. ' +
      'PDF, Word, Excel, PowerPoint are auto-parsed to text. Max 20MB. ' +
      'Examples: query="Ersthelfer Berlin", query="budget report" site_name="Finance Team".',
    inputSchema: {
      type: 'object' as const,
      properties: {
        query: {
          type: 'string',
          description: 'Search query to find the file. KQL supported: "Ersthelfer Berlin", "filename:budget.xlsx".',
        },
        site_name: {
          type: 'string',
          description: 'Optional: restrict search to this SharePoint site. Example: "IZ - Newsletter".',
        },
        result_index: {
          type: 'number',
          description: 'Which search result to read (0 = top result, default). Use if previous sp_search showed multiple matches.',
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'sp_search',
    description:
      'Search for files across ALL SharePoint sites and OneDrive. Returns file metadata and IDs, but NOT file content. ' +
      'If you need file CONTENT, prefer sp_search_read instead. ' +
      'Use this when the user wants to BROWSE or LIST files without reading them. ' +
      'Supports KQL syntax and optional site_name scoping. ' +
      'Examples: "Ersthelfer Berlin", "filename:budget.xlsx", "filetype:pdf quarterly".',
    inputSchema: {
      type: 'object' as const,
      properties: {
        query: {
          type: 'string',
          description: 'Search query. Supports KQL: "Ersthelfer Berlin", "filename:report.docx", "filetype:pdf budget".',
        },
        site_name: {
          type: 'string',
          description: 'Optional: restrict search to this SharePoint site. Example: "IZ - Newsletter".',
        },
        sort: {
          type: 'string',
          enum: ['relevance', 'lastModified'],
          description: 'Sort order: "relevance" (default) or "lastModified" (newest first).',
        },
        size: {
          type: 'number',
          description: 'Number of results (default: 10, max: 25)',
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'sp_list_sites',
    description:
      'List SharePoint sites accessible to the user. Returns site IDs needed for sp_list_drives. Use this when the user wants to browse a specific site, NOT when searching for document content (use sp_search_read instead).',
    inputSchema: {
      type: 'object' as const,
      properties: {
        query: {
          type: 'string',
          description: 'Search query to filter sites by name',
        },
      },
    },
  },
  {
    name: 'sp_list_drives',
    description:
      "List document libraries (drives) for a specific SharePoint site. REQUIRES site_id from sp_list_sites. Use this to browse a site's document libraries before listing files with sp_list_children.",
    inputSchema: {
      type: 'object' as const,
      properties: {
        site_id: {
          type: 'string',
          description:
            "REQUIRED. The exact site ID from sp_list_sites (format: 'hostname,guid1,guid2'). Do not guess this value.",
        },
      },
      required: ['site_id'],
    },
  },
  {
    name: 'sp_list_children',
    description:
      'List files and folders in a drive. Use for browsing folder contents. Provide item_id for a subfolder, or omit for root. drive_id MUST come from sp_list_drives or sp_search.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: {
          type: 'string',
          description: 'The exact drive ID from sp_list_drives or sp_search. Do not guess.',
        },
        item_id: {
          type: 'string',
          description:
            'Folder ID from sp_list_children. Omit to list root folder.',
        },
      },
      required: ['drive_id'],
    },
  },
  {
    name: 'sp_get_file',
    description:
      'Get file content by drive_id + item_id. PDF, Word (.docx), Excel (.xlsx), PowerPoint (.pptx) are auto-parsed to readable text. Max 20MB. ' +
      'IMPORTANT: Use the EXACT drive_id and item_id from the MOST RECENT sp_search or sp_list_children response. Do NOT use IDs from earlier messages.',
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: {
          type: 'string',
          description: 'The EXACT drive ID from the most recent sp_search or sp_list_children response.',
        },
        item_id: {
          type: 'string',
          description: 'The EXACT file ID from the most recent sp_search or sp_list_children response.',
        },
      },
      required: ['drive_id', 'item_id'],
    },
  },
  {
    name: 'sp_upload_file',
    description:
      'Upload (create) a file in a SharePoint document library or any drive by drive_id. Provide plain text content, or base64 for binary files (set content_encoding="base64"). ' +
      'By default a name conflict auto-renames the new file (conflict_behavior="rename"); "replace" OVERWRITES the existing file.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: {
          type: 'string',
          description: 'The EXACT drive ID from sp_list_drives or sp_search. Do not guess.',
        },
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
          description: 'Target folder ID from sp_list_children. Omit to upload to the drive root.',
        },
        conflict_behavior: {
          type: 'string',
          enum: ['rename', 'replace', 'fail'],
          description: 'On name conflict: "rename" (default), "replace" (overwrite!), or "fail".',
        },
      },
      required: ['drive_id', 'file_name', 'content'],
    },
  },
  {
    name: 'sp_create_folder',
    description:
      'Create a folder in a SharePoint document library or any drive by drive_id. Omit parent_id to create it in the drive root.',
    requiresWrite: true,
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The EXACT drive ID from sp_list_drives.' },
        name: { type: 'string', description: 'Name for the new folder.' },
        parent_id: {
          type: 'string',
          description: 'Parent folder ID from sp_list_children. Omit for the drive root.',
        },
        conflict_behavior: {
          type: 'string',
          enum: ['rename', 'replace', 'fail'],
          description: 'On name conflict: "rename" (default), "replace", or "fail".',
        },
      },
      required: ['drive_id', 'name'],
    },
  },
  {
    name: 'sp_rename_item',
    description:
      'Rename a file or folder in a SharePoint drive. IDs MUST come from recent sp_list_children or sp_search responses.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The drive ID containing the item.' },
        item_id: { type: 'string', description: 'The ID of the file or folder to rename.' },
        new_name: { type: 'string', description: 'The new name, including extension for files.' },
      },
      required: ['drive_id', 'item_id', 'new_name'],
    },
  },
  {
    name: 'sp_move_item',
    description:
      'Move a file or folder to another folder within the SAME drive. Cross-drive moves are not supported by Microsoft Graph — use sp_copy_item to the target drive, then sp_delete_item. ' +
      'IDs MUST come from recent sp_list_children responses.',
    requiresWrite: true,
    annotations: { destructiveHint: true, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The drive ID containing the item.' },
        item_id: { type: 'string', description: 'The ID of the file or folder to move.' },
        target_folder_id: {
          type: 'string',
          description: 'The ID of the destination folder in the SAME drive.',
        },
        new_name: { type: 'string', description: 'Optionally rename the item while moving.' },
      },
      required: ['drive_id', 'item_id', 'target_folder_id'],
    },
  },
  {
    name: 'sp_copy_item',
    description:
      'Copy a file or folder within a drive or to another drive (set target_drive_id). Omit targets to copy into the same folder (then provide new_name). ' +
      'Copies run server-side and may complete asynchronously — if copy_status is "inProgress", list the target folder a few seconds later.',
    requiresWrite: true,
    annotations: { destructiveHint: false, idempotentHint: false },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The drive ID containing the source item.' },
        item_id: { type: 'string', description: 'The ID of the file or folder to copy.' },
        target_drive_id: {
          type: 'string',
          description: 'Destination drive ID for cross-drive copies. Omit for the same drive.',
        },
        target_folder_id: {
          type: 'string',
          description: 'Destination folder ID. Omit to copy into the same folder.',
        },
        new_name: { type: 'string', description: 'Name for the copy.' },
      },
      required: ['drive_id', 'item_id'],
    },
  },
  {
    name: 'sp_delete_item',
    description:
      'Delete a file or folder from a SharePoint drive. The item moves to the site recycle bin and can be restored by the user (soft delete). ' +
      'Only call this when the user explicitly asked to delete this item.',
    requiresWrite: true,
    annotations: { destructiveHint: true, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The drive ID containing the item.' },
        item_id: {
          type: 'string',
          description: 'The EXACT item ID from a recent sp_list_children or sp_search response.',
        },
      },
      required: ['drive_id', 'item_id'],
    },
  },
  {
    name: 'sp_delete_item_permanent',
    description:
      'PERMANENTLY delete a file or folder from a SharePoint drive, bypassing the recycle bin. THIS CANNOT BE UNDONE. ' +
      'Only call this when the user explicitly asked for permanent deletion of this specific item.',
    requiresWrite: true,
    requiresPermanentDelete: true,
    annotations: { destructiveHint: true, idempotentHint: true },
    inputSchema: {
      type: 'object' as const,
      properties: {
        drive_id: { type: 'string', description: 'The drive ID containing the item.' },
        item_id: {
          type: 'string',
          description: 'The EXACT item ID from a recent sp_list_children or sp_search response.',
        },
      },
      required: ['drive_id', 'item_id'],
    },
  },
];
