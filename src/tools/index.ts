import { GraphClient } from '../graph/client.js';
import { config } from '../utils/config.js';
import { MailTools, mailToolDefinitions, type ListMessagesInput, type GetMessageInput, type ListFoldersInput, type GetAttachmentInput, type UserContext } from './mail.js';
import { SharePointTools, sharePointToolDefinitions, type ListSitesInput, type ListDrivesInput, type ListChildrenInput, type GetFileInput, type SearchFilesInput, type SearchAndReadInput, type SpUploadFileInput, type SpCreateFolderInput, type SpRenameItemInput, type SpMoveItemInput, type SpCopyItemInput, type SpDeleteItemInput } from './sharepoint.js';
import { CalendarTools, calendarToolDefinitions, type ListEventsInput, type GetEventInput } from './calendar.js';
import { OneDriveTools, oneDriveToolDefinitions, type ListFilesInput, type OdGetFileInput, type SearchInput, type RecentInput, type SharedWithMeInput, type OdUploadFileInput, type OdCreateFolderInput, type OdRenameItemInput, type OdMoveItemInput, type OdCopyItemInput, type OdDeleteItemInput } from './onedrive.js';

// Re-export tool definitions and types
export { mailToolDefinitions } from './mail.js';
export { sharePointToolDefinitions } from './sharepoint.js';
export { calendarToolDefinitions } from './calendar.js';
export { oneDriveToolDefinitions } from './onedrive.js';
export type { UserContext } from './mail.js';

/**
 * MCP tool definition plus server-side gating metadata.
 * requiresWrite / requiresPermanentDelete are stripped before definitions are
 * sent to MCP clients (see getEnabledToolDefinitions).
 */
export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema: {
    type: 'object';
    properties: Record<string, unknown>;
    required?: string[];
  };
  annotations?: Record<string, unknown>;
  requiresWrite?: boolean;
  requiresPermanentDelete?: boolean;
}

export interface ToolFlags {
  enableWriteTools: boolean;
  enablePermanentDelete: boolean;
}

// Combined tool definitions (unfiltered — includes gating metadata)
export const allToolDefinitions: ToolDefinition[] = [
  ...mailToolDefinitions,
  ...sharePointToolDefinitions,
  ...oneDriveToolDefinitions,
  ...calendarToolDefinitions,
];

function isToolEnabled(def: ToolDefinition, flags: ToolFlags): boolean {
  if (def.requiresPermanentDelete) {
    return flags.enableWriteTools && flags.enablePermanentDelete;
  }
  if (def.requiresWrite) {
    return flags.enableWriteTools;
  }
  return true;
}

/**
 * Tool definitions enabled for the given flags, with gating metadata stripped
 * so the MCP tools/list output stays clean.
 */
export function getEnabledToolDefinitions(flags: ToolFlags = config): ToolDefinition[] {
  return allToolDefinitions
    .filter((def) => isToolEnabled(def, flags))
    .map((def) => {
      const clean: ToolDefinition = {
        name: def.name,
        description: def.description,
        inputSchema: def.inputSchema,
      };
      if (def.annotations) {
        clean.annotations = def.annotations;
      }
      return clean;
    });
}

// Tool executor class that wraps all tools
export class ToolExecutor {
  private mailTools: MailTools;
  private sharePointTools: SharePointTools;
  private calendarTools: CalendarTools;
  private oneDriveTools: OneDriveTools;
  private enabledTools: Set<string>;
  private flags: ToolFlags;

  constructor(graphClient: GraphClient, userContext?: UserContext, flags: ToolFlags = config) {
    this.mailTools = new MailTools(graphClient, userContext);
    this.sharePointTools = new SharePointTools(graphClient, userContext);
    this.calendarTools = new CalendarTools(graphClient);
    this.oneDriveTools = new OneDriveTools(graphClient, userContext);
    this.flags = flags;
    this.enabledTools = new Set(
      allToolDefinitions.filter((def) => isToolEnabled(def, flags)).map((def) => def.name)
    );
  }

  async execute(toolName: string, args: Record<string, unknown>): Promise<object> {
    // Execution-time gate (defense in depth beyond tools/list filtering)
    if (!this.enabledTools.has(toolName)) {
      const definition = allToolDefinitions.find((d) => d.name === toolName);
      if (definition) {
        const flagHint = definition.requiresPermanentDelete
          ? 'ENABLE_WRITE_TOOLS=true and ENABLE_PERMANENT_DELETE=true'
          : 'ENABLE_WRITE_TOOLS=true';
        throw new Error(
          `Tool '${toolName}' is disabled on this server. Write operations require ${flagHint}.`
        );
      }
      throw new Error(`Unknown tool: ${toolName}`);
    }

    switch (toolName) {
      // Mail tools
      case 'mail_list_messages':
        return this.mailTools.listMessages(args as ListMessagesInput);
      case 'mail_get_message':
        return this.mailTools.getMessage(args as GetMessageInput);
      case 'mail_list_folders':
        return this.mailTools.listFolders(args as ListFoldersInput);
      case 'mail_get_attachment':
        return this.mailTools.getAttachment(args as GetAttachmentInput);

      // SharePoint/Files tools
      case 'sp_search_read':
        return this.sharePointTools.searchAndRead(args as SearchAndReadInput);
      case 'sp_search':
        return this.sharePointTools.searchFiles(args as SearchFilesInput);
      case 'sp_list_sites':
        return this.sharePointTools.listSites(args as ListSitesInput);
      case 'sp_list_drives':
        return this.sharePointTools.listDrives(args as ListDrivesInput);
      case 'sp_list_children':
        return this.sharePointTools.listChildren(args as ListChildrenInput);
      case 'sp_get_file':
        return this.sharePointTools.getFile(args as GetFileInput);

      // SharePoint write tools
      case 'sp_upload_file':
        return this.sharePointTools.uploadFile(args as SpUploadFileInput);
      case 'sp_create_folder':
        return this.sharePointTools.createFolder(args as SpCreateFolderInput);
      case 'sp_rename_item':
        return this.sharePointTools.renameItem(args as SpRenameItemInput);
      case 'sp_move_item':
        return this.sharePointTools.moveItem(args as SpMoveItemInput);
      case 'sp_copy_item':
        return this.sharePointTools.copyItem(args as SpCopyItemInput);
      case 'sp_delete_item':
        return this.sharePointTools.deleteItem(args as SpDeleteItemInput);
      case 'sp_delete_item_permanent':
        return this.sharePointTools.deleteItemPermanent(args as SpDeleteItemInput);

      // OneDrive tools
      case 'od_my_drive':
        return this.oneDriveTools.myDrive();
      case 'od_list_files':
        return this.oneDriveTools.listFiles(args as ListFilesInput);
      case 'od_get_file':
        return this.oneDriveTools.getFile(args as OdGetFileInput);
      case 'od_search':
        return this.oneDriveTools.search(args as SearchInput);
      case 'od_recent':
        return this.oneDriveTools.recent(args as RecentInput);
      case 'od_shared_with_me':
        return this.oneDriveTools.sharedWithMe(args as SharedWithMeInput);

      // OneDrive write tools
      case 'od_upload_file':
        return this.oneDriveTools.uploadFile(args as OdUploadFileInput);
      case 'od_create_folder':
        return this.oneDriveTools.createFolder(args as OdCreateFolderInput);
      case 'od_rename_item':
        return this.oneDriveTools.renameItem(args as OdRenameItemInput);
      case 'od_move_item':
        return this.oneDriveTools.moveItem(args as OdMoveItemInput);
      case 'od_copy_item':
        return this.oneDriveTools.copyItem(args as OdCopyItemInput);
      case 'od_delete_item':
        return this.oneDriveTools.deleteItem(args as OdDeleteItemInput);
      case 'od_delete_item_permanent':
        return this.oneDriveTools.deleteItemPermanent(args as OdDeleteItemInput);

      // Calendar tools
      case 'cal_list_calendars':
        return this.calendarTools.listCalendars();
      case 'cal_list_events':
        return this.calendarTools.listEvents(args as ListEventsInput);
      case 'cal_get_event':
        return this.calendarTools.getEvent(args as GetEventInput);

      default:
        throw new Error(`Unknown tool: ${toolName}`);
    }
  }
}
