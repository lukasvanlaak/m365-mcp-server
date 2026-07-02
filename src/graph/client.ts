import { Client, ResponseType } from '@microsoft/microsoft-graph-client';
import { config } from '../utils/config.js';
import { logger } from '../utils/logger.js';
import type { TokenSet } from '../auth/session.js';

// Graph API types (simplified)
export interface GraphUser {
  id: string;
  displayName?: string;
  mail?: string;
  userPrincipalName?: string;
}

export interface GraphMessage {
  id: string;
  subject?: string;
  bodyPreview?: string;
  body?: {
    contentType: string;
    content: string;
  };
  from?: {
    emailAddress?: {
      name?: string;
      address?: string;
    };
  };
  toRecipients?: Array<{
    emailAddress?: {
      name?: string;
      address?: string;
    };
  }>;
  ccRecipients?: Array<{
    emailAddress?: {
      name?: string;
      address?: string;
    };
  }>;
  bccRecipients?: Array<{
    emailAddress?: {
      name?: string;
      address?: string;
    };
  }>;
  receivedDateTime?: string;
  sentDateTime?: string;
  hasAttachments?: boolean;
  isRead?: boolean;
  importance?: string;
  webLink?: string;
  attachments?: GraphAttachment[];
}

export interface GraphAttachment {
  id: string;
  '@odata.type'?: string;
  name?: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
  contentBytes?: string;
  sourceUrl?: string;
  item?: {
    subject?: string;
    '@odata.type'?: string;
  };
}

export interface GraphMailFolder {
  id: string;
  displayName?: string;
  parentFolderId?: string;
  childFolderCount?: number;
  unreadItemCount?: number;
  totalItemCount?: number;
}

export interface GraphCalendar {
  id: string;
  name?: string;
  color?: string;
  isDefaultCalendar?: boolean;
  canEdit?: boolean;
  owner?: {
    name?: string;
    address?: string;
  };
}

export interface GraphCalendarEvent {
  id: string;
  subject?: string;
  bodyPreview?: string;
  body?: {
    contentType: string;
    content: string;
  };
  start?: {
    dateTime: string;
    timeZone: string;
  };
  end?: {
    dateTime: string;
    timeZone: string;
  };
  location?: {
    displayName?: string;
    address?: {
      street?: string;
      city?: string;
      state?: string;
      countryOrRegion?: string;
      postalCode?: string;
    };
    coordinates?: {
      latitude?: number;
      longitude?: number;
    };
  };
  organizer?: {
    emailAddress?: {
      name?: string;
      address?: string;
    };
  };
  attendees?: Array<{
    emailAddress?: {
      name?: string;
      address?: string;
    };
    status?: {
      response?: string;
      time?: string;
    };
    type?: string;
  }>;
  isAllDay?: boolean;
  showAs?: string;
  importance?: string;
  webLink?: string;
  onlineMeeting?: {
    joinUrl?: string;
  };
  recurrence?: unknown;
}

export interface GraphSite {
  id: string;
  name?: string;
  displayName?: string;
  webUrl?: string;
  description?: string;
}

export interface GraphDrive {
  id: string;
  name?: string;
  driveType?: string;
  webUrl?: string;
  owner?: {
    user?: {
      displayName?: string;
    };
  };
  quota?: {
    total?: number;
    used?: number;
    remaining?: number;
    state?: string;
  };
}

export interface GraphDriveItem {
  id: string;
  name?: string;
  webUrl?: string;
  size?: number;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  file?: {
    mimeType?: string;
  };
  folder?: {
    childCount?: number;
  };
  parentReference?: {
    driveId?: string;
    id?: string;
    path?: string;
  };
}

// Search API types
export interface SearchHit {
  hitId: string;
  rank: number;
  summary?: string;
  resource: GraphDriveItem & {
    '@odata.type'?: string;
    parentReference?: GraphDriveItem['parentReference'] & {
      siteId?: string;
    };
  };
}

export interface SearchHitsContainer {
  total: number;
  moreResultsAvailable: boolean;
  hits: SearchHit[];
}

// Write-operation types
export type ConflictBehavior = 'rename' | 'replace' | 'fail';

export type CopyResult =
  | { status: 'completed'; item: GraphDriveItem }
  | { status: 'inProgress'; monitorUrl: string };

// Rate limiting / retry configuration
const MAX_RETRIES = 3;
const RETRY_DELAY_MS = 1000;

// Upload configuration. Graph requires an upload session for files > 4 MB and
// chunk sizes that are multiples of 320 KiB; 16 * 320 KiB = 5 MiB per chunk.
const SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024;
const UPLOAD_CHUNK_SIZE = 16 * 327_680;

// Async-copy monitor polling defaults (injectable per call for tests)
const COPY_POLL_INTERVAL_MS = 1000;
const COPY_MAX_POLLS = 5;

function isGraphError(err: unknown): err is { statusCode: number; code?: string; message?: string } {
  return (
    typeof err === 'object' &&
    err !== null &&
    'statusCode' in err &&
    typeof (err as Record<string, unknown>)['statusCode'] === 'number'
  );
}

async function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export class GraphClient {
  private client: Client;
  private accessToken: string;

  constructor(tokens: TokenSet) {
    this.accessToken = tokens.accessToken;

    this.client = Client.init({
      authProvider: (done) => {
        done(null, this.accessToken);
      },
      defaultVersion: 'v1.0',
    });
  }

  /**
   * Resolve the mailbox path segment for a Graph request.
   * Personal-mailbox sentinels ("me", "mine", "personal", or empty/whitespace) map to
   * "/me"; a real address or user id maps to "/users/{id}". The id is percent-encoded:
   * Graph user ids/UPNs are safe but a model may pass arbitrary text, and encoding both
   * avoids `TargetIdShouldNotBeMeOrWhitespace`/malformed paths and prevents path injection
   * via a crafted mailbox value (e.g. containing "/" or "..").
   */
  private mailboxBase(userId?: string): string {
    const u = userId?.trim();
    if (!u) return '/me';
    const lower = u.toLowerCase();
    if (lower === 'me' || lower === 'mine' || lower === 'personal') return '/me';
    return `/users/${encodeURIComponent(u)}`;
  }

  /**
   * Execute a Graph API request with retry logic for rate limiting
   */
  private async executeWithRetry<T>(
    operation: () => Promise<T>,
    operationName: string
  ): Promise<T> {
    let lastError: unknown;

    for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
      try {
        const controller = new AbortController();
        const timeoutId = setTimeout(
          () => controller.abort(),
          config.graphApiTimeoutMs
        );

        try {
          const result = await operation();
          clearTimeout(timeoutId);
          return result;
        } catch (err) {
          clearTimeout(timeoutId);
          throw err;
        }
      } catch (err) {
        lastError = err;

        if (isGraphError(err)) {
          // Handle rate limiting (429)
          if (err.statusCode === 429) {
            const retryAfterHeader = 'retry-after';
            const retryAfter = (err as Record<string, unknown>)[retryAfterHeader];
            const delayMs =
              typeof retryAfter === 'string'
                ? parseInt(retryAfter, 10) * 1000
                : RETRY_DELAY_MS * Math.pow(2, attempt - 1);

            logger.warn(
              { operationName, attempt, delayMs },
              'Rate limited, retrying...'
            );

            await sleep(delayMs);
            continue;
          }

          // Don't retry client errors (4xx except 429)
          if (err.statusCode >= 400 && err.statusCode < 500) {
            throw err;
          }

          // Retry server errors (5xx)
          if (err.statusCode >= 500) {
            const delayMs = RETRY_DELAY_MS * Math.pow(2, attempt - 1);
            logger.warn(
              { operationName, attempt, statusCode: err.statusCode, delayMs },
              'Server error, retrying...'
            );
            await sleep(delayMs);
            continue;
          }
        }

        throw err;
      }
    }

    throw lastError;
  }

  // === Pagination Helper ===

  /**
   * Fetch all pages of a paginated Graph API response.
   * Follows @odata.nextLink until all results are collected.
   */
  private async fetchAllPages<T>(
    initialRequest: () => Promise<Record<string, unknown>>,
    operationName: string
  ): Promise<T[]> {
    const firstPage = await this.executeWithRetry(initialRequest, operationName);
    const items: T[] = (firstPage.value as T[] | undefined) ?? [];
    let nextLink = firstPage['@odata.nextLink'] as string | undefined;

    while (nextLink) {
      const url = nextLink;
      const page = await this.executeWithRetry(
        () => this.client.api(url).get(),
        operationName
      );
      items.push(...((page.value as T[] | undefined) ?? []));
      nextLink = page['@odata.nextLink'] as string | undefined;
    }

    return items;
  }

  // === User Operations ===

  async getMe(): Promise<GraphUser> {
    return this.executeWithRetry(
      () => this.client.api('/me').get(),
      'getMe'
    );
  }

  // === Mail Operations ===

  async listMailFolders(userId?: string): Promise<GraphMailFolder[]> {
    const base = this.mailboxBase(userId);
    return this.fetchAllPages<GraphMailFolder>(
      () =>
        this.client
          .api(`${base}/mailFolders`)
          .top(50)
          .select('id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount')
          .get(),
      'listMailFolders'
    );
  }

  async listChildFolders(parentFolderId: string, userId?: string): Promise<GraphMailFolder[]> {
    const base = this.mailboxBase(userId);
    return this.fetchAllPages<GraphMailFolder>(
      () =>
        this.client
          .api(`${base}/mailFolders/${encodeURIComponent(parentFolderId)}/childFolders`)
          .top(50)
          .select('id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount')
          .get(),
      'listChildFolders'
    );
  }

  async listMessages(options: {
    folderId?: string;
    top?: number;
    skip?: number;
    filter?: string;
    search?: string;
    select?: string[];
    orderBy?: string;
    userId?: string;
  }): Promise<{ messages: GraphMessage[]; nextLink?: string }> {
    const { folderId, top = 25, skip, filter, search, select, orderBy, userId } = options;

    const base = this.mailboxBase(userId);
    const endpoint = folderId
      ? `${base}/mailFolders/${encodeURIComponent(folderId)}/messages`
      : `${base}/messages`;

    let request = this.client.api(endpoint);

    if (top) request = request.top(top);
    if (skip) request = request.skip(skip);

    // $search and $filter/$orderby are mutually exclusive in Graph API
    if (search) {
      request = request.search(`"${search.replace(/"/g, '\\"')}"`);
      // Graph API requires ConsistencyLevel header for $search
      request = request.header('ConsistencyLevel', 'eventual');
    } else {
      if (filter) request = request.filter(filter);
      if (orderBy) request = request.orderby(orderBy);
    }

    const selectFields = select ?? [
      'id',
      'subject',
      'bodyPreview',
      'from',
      'toRecipients',
      'receivedDateTime',
      'sentDateTime',
      'hasAttachments',
      'isRead',
      'importance',
      'webLink',
    ];
    request = request.select(selectFields.join(','));

    const result = await this.executeWithRetry(() => request.get(), 'listMessages');

    return {
      messages: result.value ?? [],
      nextLink: result['@odata.nextLink'],
    };
  }

  async getMessage(
    messageId: string,
    includeBody: boolean = false,
    userId?: string
  ): Promise<GraphMessage> {
    const selectFields = [
      'id',
      'subject',
      'bodyPreview',
      'from',
      'toRecipients',
      'ccRecipients',
      'bccRecipients',
      'receivedDateTime',
      'sentDateTime',
      'hasAttachments',
      'isRead',
      'importance',
      'webLink',
    ];

    if (includeBody) {
      selectFields.push('body');
    }

    const base = this.mailboxBase(userId);
    return this.executeWithRetry(
      () =>
        this.client
          .api(`${base}/messages/${encodeURIComponent(messageId)}`)
          .select(selectFields.join(','))
          .expand('attachments($select=id,name,contentType,size,isInline)')
          .get(),
      'getMessage'
    );
  }

  async getAttachment(messageId: string, attachmentId: string, userId?: string): Promise<GraphAttachment> {
    const base = this.mailboxBase(userId);
    return this.executeWithRetry(
      () =>
        this.client
          .api(`${base}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`)
          .get(),
      'getAttachment'
    );
  }

  async listAttachments(messageId: string, userId?: string): Promise<GraphAttachment[]> {
    const base = this.mailboxBase(userId);
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api(`${base}/messages/${encodeURIComponent(messageId)}/attachments`)
          .select('id,name,contentType,size,isInline')
          .get(),
      'listAttachments'
    );
    return (result as { value?: GraphAttachment[] }).value ?? [];
  }

  // === SharePoint/OneDrive Operations ===

  async listSites(options: {
    search?: string;
    top?: number;
  }): Promise<GraphSite[]> {
    const { search, top = 25 } = options;

    // Microsoft Graph requires a search parameter to list sites
    // Use '*' as wildcard to get all accessible sites when no search is provided
    const searchQuery = search || '*';

    const request = this.client
      .api('/sites')
      .query({ search: searchQuery })
      .top(top)
      .select('id,name,displayName,webUrl,description');

    const result = await this.executeWithRetry(() => request.get(), 'listSites');

    return result.value ?? [];
  }

  async listSiteDrives(siteId: string): Promise<GraphDrive[]> {
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api(`/sites/${encodeURIComponent(siteId)}/drives`)
          .select('id,name,driveType,webUrl,owner')
          .get(),
      'listSiteDrives'
    );

    return result.value ?? [];
  }

  async getMyDrive(): Promise<GraphDrive> {
    return this.executeWithRetry(
      () =>
        this.client
          .api('/me/drive')
          .select('id,name,driveType,webUrl,owner,quota')
          .get(),
      'getMyDrive'
    );
  }

  async getMyDriveRecent(top: number = 25): Promise<GraphDriveItem[]> {
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api('/me/drive/recent')
          .top(top)
          .get(),
      'getMyDriveRecent'
    );

    return result.value ?? [];
  }

  async getMyDriveSharedWithMe(top: number = 25): Promise<GraphDriveItem[]> {
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api('/me/drive/sharedWithMe')
          .top(top)
          .get(),
      'getMyDriveSharedWithMe'
    );

    return result.value ?? [];
  }

  async searchMyDrive(query: string, top: number = 25): Promise<GraphDriveItem[]> {
    const escaped = query.replace(/'/g, "''");
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api(`/me/drive/search(q='${escaped}')`)
          .top(top)
          .select(
            'id,name,webUrl,size,createdDateTime,lastModifiedDateTime,file,folder,parentReference'
          )
          .get(),
      'searchMyDrive'
    );

    return result.value ?? [];
  }

  async searchDriveItems(options: {
    query: string;
    size?: number;
    from?: number;
    sortBy?: 'lastModified' | 'relevance';
  }): Promise<{ hits: SearchHit[]; total: number; moreResultsAvailable: boolean }> {
    const { query, size = 25, from = 0, sortBy } = options;

    const requestBody: Record<string, unknown> = {
      entityTypes: ['driveItem'],
      query: { queryString: query },
      from,
      size,
    };

    if (sortBy === 'lastModified') {
      requestBody['sortProperties'] = [
        { name: 'lastModifiedDateTime', isDescending: true },
      ];
    }

    const result = await this.executeWithRetry(
      () =>
        this.client
          .api('/search/query')
          .post({ requests: [requestBody] }),
      'searchDriveItems'
    );

    const hitsContainer: SearchHitsContainer | undefined = result?.value?.[0]?.hitsContainers?.[0];

    if (!hitsContainer) {
      return { hits: [], total: 0, moreResultsAvailable: false };
    }

    return {
      hits: hitsContainer.hits ?? [],
      total: hitsContainer.total ?? 0,
      moreResultsAvailable: hitsContainer.moreResultsAvailable ?? false,
    };
  }

  /**
   * Resolve a site name to its webUrl by searching sites.
   * Returns the best matching site URL or null if not found.
   */
  async resolveSiteWebUrl(siteName: string): Promise<string | null> {
    const sites = await this.listSites({ search: siteName, top: 5 });
    if (sites.length === 0) return null;

    // Prefer exact name/displayName match (case-insensitive), then first result
    const lower = siteName.toLowerCase();
    const exactMatch = sites.find(
      (s) =>
        s.name?.toLowerCase() === lower ||
        s.displayName?.toLowerCase() === lower
    );
    return (exactMatch ?? sites[0])?.webUrl ?? null;
  }

  async listDriveItems(options: {
    driveId: string;
    itemId?: string;
    top?: number;
  }): Promise<GraphDriveItem[]> {
    const { driveId, itemId, top = 50 } = options;

    // If itemId is provided, list children of that item
    // Otherwise, list root items
    const endpoint = itemId
      ? `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/children`
      : `/drives/${encodeURIComponent(driveId)}/root/children`;

    const result = await this.executeWithRetry(
      () =>
        this.client
          .api(endpoint)
          .top(top)
          .select(
            'id,name,webUrl,size,createdDateTime,lastModifiedDateTime,file,folder,parentReference'
          )
          .get(),
      'listDriveItems'
    );

    return result.value ?? [];
  }

  async getDriveItem(driveId: string, itemId: string): Promise<GraphDriveItem> {
    return this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`)
          .select(
            'id,name,webUrl,size,createdDateTime,lastModifiedDateTime,file,folder,parentReference'
          )
          .get(),
      'getDriveItem'
    );
  }

  // === Calendar Operations ===

  async listCalendars(): Promise<GraphCalendar[]> {
    const result = await this.executeWithRetry(
      () =>
        this.client
          .api('/me/calendars')
          .select('id,name,color,isDefaultCalendar,canEdit,owner')
          .header('Prefer', 'outlook.timezone="UTC"')
          .get(),
      'listCalendars'
    );

    return result.value ?? [];
  }

  async listEvents(options: {
    calendarId?: string;
    top?: number;
    filter?: string;
    orderBy?: string;
  }): Promise<GraphCalendarEvent[]> {
    const { calendarId, top = 25, filter, orderBy } = options;

    const endpoint = calendarId
      ? `/me/calendars/${encodeURIComponent(calendarId)}/events`
      : '/me/events';

    let request = this.client
      .api(endpoint)
      .top(top)
      .select(
        'id,subject,bodyPreview,start,end,location,organizer,attendees,isAllDay,showAs,importance,webLink,onlineMeeting,recurrence'
      )
      .header('Prefer', 'outlook.timezone="UTC"');

    if (filter) request = request.filter(filter);
    if (orderBy) request = request.orderby(orderBy);

    const result = await this.executeWithRetry(() => request.get(), 'listEvents');

    return result.value ?? [];
  }

  async listCalendarView(options: {
    startDateTime: string;
    endDateTime: string;
    calendarId?: string;
    top?: number;
    orderBy?: string;
  }): Promise<GraphCalendarEvent[]> {
    const { startDateTime, endDateTime, calendarId, top = 25, orderBy } = options;

    const endpoint = calendarId
      ? `/me/calendars/${encodeURIComponent(calendarId)}/calendarView`
      : '/me/calendarView';

    let request = this.client
      .api(endpoint)
      .query({ startDateTime, endDateTime })
      .top(top)
      .select(
        'id,subject,bodyPreview,start,end,location,organizer,attendees,isAllDay,showAs,importance,webLink,onlineMeeting,recurrence'
      )
      .header('Prefer', 'outlook.timezone="UTC"');

    if (orderBy) request = request.orderby(orderBy);

    const result = await this.executeWithRetry(() => request.get(), 'listCalendarView');

    return result.value ?? [];
  }

  async getEvent(eventId: string): Promise<GraphCalendarEvent> {
    return this.executeWithRetry(
      () =>
        this.client
          .api(`/me/events/${encodeURIComponent(eventId)}`)
          .select(
            'id,subject,bodyPreview,body,start,end,location,organizer,attendees,isAllDay,showAs,importance,webLink,onlineMeeting,recurrence'
          )
          .header('Prefer', 'outlook.timezone="UTC"')
          .get(),
      'getEvent'
    );
  }

  // === SharePoint/OneDrive Operations (continued) ===

  async getFileContent(
    driveId: string,
    itemId: string,
    maxSize: number = 20 * 1024 * 1024 // 20MB default
  ): Promise<{ content: Buffer; mimeType: string; size: number } | null> {
    // First, get the item metadata to check size
    const item = await this.getDriveItem(driveId, itemId);

    if (!item.file) {
      throw new Error('Item is not a file');
    }

    const size = item.size ?? 0;
    if (size > maxSize) {
      throw new Error(
        `File size (${size} bytes) exceeds maximum allowed (${maxSize} bytes)`
      );
    }

    const response = await this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/content`)
          .responseType('arraybuffer' as unknown as import('@microsoft/microsoft-graph-client').ResponseType)
          .get(),
      'getFileContent'
    );

    return {
      content: Buffer.from(response as ArrayBuffer),
      mimeType: item.file.mimeType ?? 'application/octet-stream',
      size,
    };
  }

  // === Drive Write Operations ===

  /**
   * Path prefix for path-based addressing under a parent item.
   * Root: /drives/{d}/root, folder: /drives/{d}/items/{id}.
   */
  private driveParentBase(driveId: string, parentItemId?: string): string {
    const drive = `/drives/${encodeURIComponent(driveId)}`;
    return parentItemId ? `${drive}/items/${encodeURIComponent(parentItemId)}` : `${drive}/root`;
  }

  /**
   * Upload a file. Dispatches to a simple PUT for content <= 4 MB and to a
   * resumable upload session for larger content.
   */
  async uploadFile(options: {
    driveId: string;
    fileName: string;
    content: Buffer;
    parentItemId?: string;
    conflictBehavior?: ConflictBehavior;
  }): Promise<GraphDriveItem> {
    const { driveId, fileName, content, parentItemId, conflictBehavior = 'rename' } = options;

    if (content.length <= SIMPLE_UPLOAD_LIMIT) {
      return this.uploadSmallFile(driveId, fileName, content, parentItemId, conflictBehavior);
    }
    return this.uploadLargeFile(driveId, fileName, content, parentItemId, conflictBehavior);
  }

  private async uploadSmallFile(
    driveId: string,
    fileName: string,
    content: Buffer,
    parentItemId: string | undefined,
    conflictBehavior: ConflictBehavior
  ): Promise<GraphDriveItem> {
    const base = this.driveParentBase(driveId, parentItemId);
    const endpoint = `${base}:/${encodeURIComponent(fileName)}:/content`;

    return this.executeWithRetry(
      () =>
        this.client
          .api(endpoint)
          .query({ '@microsoft.graph.conflictBehavior': conflictBehavior })
          .put(content),
      'uploadSmallFile'
    );
  }

  private async uploadLargeFile(
    driveId: string,
    fileName: string,
    content: Buffer,
    parentItemId: string | undefined,
    conflictBehavior: ConflictBehavior
  ): Promise<GraphDriveItem> {
    const base = this.driveParentBase(driveId, parentItemId);
    const endpoint = `${base}:/${encodeURIComponent(fileName)}:/createUploadSession`;

    const session = await this.executeWithRetry(
      () =>
        this.client.api(endpoint).post({
          item: {
            '@microsoft.graph.conflictBehavior': conflictBehavior,
            name: fileName,
          },
        }),
      'createUploadSession'
    );

    const uploadUrl = (session as { uploadUrl?: string }).uploadUrl;
    if (!uploadUrl) {
      throw new Error('Graph did not return an upload session URL');
    }

    const total = content.length;
    for (let start = 0; start < total; start += UPLOAD_CHUNK_SIZE) {
      const end = Math.min(start + UPLOAD_CHUNK_SIZE, total) - 1;
      const chunk = content.subarray(start, end + 1);

      // The uploadUrl is pre-authenticated; Graph requires the Authorization
      // header to be OMITTED, so chunks go through plain fetch, not the SDK.
      const item = await this.executeWithRetry(async () => {
        const res = await fetch(uploadUrl, {
          method: 'PUT',
          headers: {
            'Content-Length': String(chunk.length),
            'Content-Range': `bytes ${start}-${end}/${total}`,
          },
          body: chunk,
        });
        if (!res.ok) {
          const err = new Error(`Upload chunk failed with status ${res.status}`) as Error & {
            statusCode: number;
          };
          err.statusCode = res.status;
          throw err;
        }
        // 200/201 with the driveItem on the final chunk; 202 while in progress
        if (res.status === 200 || res.status === 201) {
          return (await res.json()) as GraphDriveItem;
        }
        return null;
      }, 'uploadLargeFile.chunk');

      if (item) return item;
    }

    throw new Error('Upload session finished without returning the created item');
  }

  async createFolder(options: {
    driveId: string;
    name: string;
    parentItemId?: string;
    conflictBehavior?: ConflictBehavior;
  }): Promise<GraphDriveItem> {
    const { driveId, name, parentItemId, conflictBehavior = 'rename' } = options;
    const base = this.driveParentBase(driveId, parentItemId);

    return this.executeWithRetry(
      () =>
        this.client.api(`${base}/children`).post({
          name,
          folder: {},
          '@microsoft.graph.conflictBehavior': conflictBehavior,
        }),
      'createFolder'
    );
  }

  async renameDriveItem(driveId: string, itemId: string, newName: string): Promise<GraphDriveItem> {
    return this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`)
          .patch({ name: newName }),
      'renameDriveItem'
    );
  }

  /**
   * Move an item to another folder within the SAME drive (Graph PATCH limitation).
   * Cross-drive moves must be done as copy + delete.
   */
  async moveDriveItem(options: {
    driveId: string;
    itemId: string;
    targetParentId: string;
    newName?: string;
  }): Promise<GraphDriveItem> {
    const { driveId, itemId, targetParentId, newName } = options;

    return this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`)
          .patch({
            parentReference: { id: targetParentId },
            ...(newName ? { name: newName } : {}),
          }),
      'moveDriveItem'
    );
  }

  /**
   * Copy an item. Graph performs copies asynchronously (202 + monitor URL);
   * this polls the monitor briefly and returns either the completed item or
   * the monitor URL when the copy is still running server-side.
   * Omitting target ids copies into the item's current folder (a newName is
   * then usually required to avoid a name conflict).
   */
  async copyDriveItem(options: {
    driveId: string;
    itemId: string;
    targetDriveId?: string;
    targetParentId?: string;
    newName?: string;
    pollIntervalMs?: number;
    maxPolls?: number;
  }): Promise<CopyResult> {
    const {
      driveId,
      itemId,
      targetDriveId,
      targetParentId,
      newName,
      pollIntervalMs = COPY_POLL_INTERVAL_MS,
      maxPolls = COPY_MAX_POLLS,
    } = options;

    const body: Record<string, unknown> = {};
    if (targetDriveId || targetParentId) {
      // parentReference needs an item id; resolve the target drive's root when
      // only a drive was given.
      let parentId = targetParentId;
      if (!parentId) {
        const root = await this.executeWithRetry(
          () => this.client.api(`/drives/${encodeURIComponent(targetDriveId!)}/root`).select('id').get(),
          'copyDriveItem.resolveRoot'
        );
        parentId = (root as { id?: string }).id;
      }
      body['parentReference'] = {
        driveId: targetDriveId ?? driveId,
        id: parentId,
      };
    }
    if (newName) {
      body['name'] = newName;
    }

    const response = await this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/copy`)
          .responseType(ResponseType.RAW)
          .post(body),
      'copyDriveItem'
    );

    const monitorUrl = (response as Response).headers?.get?.('location');
    if (!monitorUrl) {
      throw new Error('Graph did not return a copy monitor URL');
    }

    const resolveDriveId = targetDriveId ?? driveId;

    for (let poll = 0; poll < maxPolls; poll++) {
      if (pollIntervalMs > 0) {
        await sleep(pollIntervalMs);
      }

      // The monitor URL is pre-authenticated (no Authorization header) and may
      // redirect to the created item when done — handle redirects manually.
      const res = await fetch(monitorUrl, { redirect: 'manual' });

      if (res.status >= 300 && res.status < 400) {
        const itemUrl = res.headers.get('location') ?? '';
        const resourceId = itemUrl.split('/').pop();
        if (resourceId) {
          const item = await this.getDriveItem(resolveDriveId, resourceId);
          return { status: 'completed', item };
        }
        return { status: 'inProgress', monitorUrl };
      }

      const status = (await res.json()) as {
        status?: string;
        resourceId?: string;
        error?: { message?: string };
      };

      if (status.status === 'completed' && status.resourceId) {
        const item = await this.getDriveItem(resolveDriveId, status.resourceId);
        return { status: 'completed', item };
      }
      if (status.status === 'failed') {
        throw new Error(`Copy failed: ${status.error?.message ?? 'unknown error'}`);
      }
    }

    return { status: 'inProgress', monitorUrl };
  }

  /**
   * Delete an item (soft delete — the item moves to the drive's recycle bin).
   */
  async deleteDriveItem(driveId: string, itemId: string): Promise<void> {
    await this.executeWithRetry(
      () =>
        this.client
          .api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`)
          .delete(),
      'deleteDriveItem'
    );
  }

  /**
   * Permanently delete an item, bypassing the recycle bin.
   * Supported on OneDrive for Business / SharePoint drives only.
   */
  async permanentDeleteDriveItem(driveId: string, itemId: string): Promise<void> {
    await this.executeWithRetry(
      () =>
        this.client
          .api(
            `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/permanentDelete`
          )
          .post({}),
      'permanentDeleteDriveItem'
    );
  }
}

/**
 * Create a Graph client with the given tokens
 */
export function createGraphClient(tokens: TokenSet): GraphClient {
  return new GraphClient(tokens);
}
