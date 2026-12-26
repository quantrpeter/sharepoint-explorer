import { AuthService, isSharePointScopeError } from '../auth/AuthService';
import {
  DriveItemInfo,
  FilePreview,
  FileVersion,
  ListInfo,
  ListItemInfo,
  ListItemPage,
  ListSettings,
  SiteInfo
} from '../types';
import {
  contentTypeFor,
  guessMime,
  isImageExtension,
  isOfficeExtension,
  isPdfExtension,
  isTextExtension,
  usableName
} from '../util';
import { SharePointClient } from './SharePointClient';

interface GraphSite {
  id: string;
  name?: string;
  displayName?: string;
  webUrl: string;
  description?: string;
}

interface GraphList {
  id: string;
  name?: string;
  displayName?: string;
  description?: string;
  webUrl: string;
  lastModifiedDateTime?: string;
  list?: { template?: string; hidden?: boolean };
  drive?: { id: string };
}

interface GraphListDetails {
  name?: string;
  displayName?: string;
  description?: string;
  webUrl?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  list?: { template?: string; hidden?: boolean; contentTypesEnabled?: boolean };
}

interface GraphListCount {
  '@odata.count'?: number;
}

interface GraphPermission {
  roles?: string[];
  grantedTo?: { user?: { displayName?: string } };
  grantedToV2?: {
    user?: { displayName?: string };
    group?: { displayName?: string };
    siteGroup?: { displayName?: string };
  };
}

interface GraphDriveItem {
  id: string;
  name: string;
  size?: number;
  webUrl?: string;
  lastModifiedDateTime?: string;
  createdDateTime?: string;
  folder?: { childCount?: number };
  file?: { mimeType?: string };
  parentReference?: { id?: string; driveId?: string };
  lastModifiedBy?: { user?: { displayName?: string } };
  createdBy?: { user?: { displayName?: string } };
  '@microsoft.graph.downloadUrl'?: string;
}

interface GraphColumn {
  name?: string;
  hidden?: boolean;
  readOnly?: boolean;
  text?: Record<string, unknown>;
}

interface GraphListItem {
  id: string;
  webUrl?: string;
  lastModifiedDateTime?: string;
  createdDateTime?: string;
  lastModifiedBy?: { user?: { displayName?: string } };
  createdBy?: { user?: { displayName?: string } };
  contentType?: { name?: string };
  fields?: Record<string, unknown>;
}

export class GraphSharePointClient implements SharePointClient {
  constructor(
    private readonly auth: AuthService,
    private readonly hostname: string,
    private readonly sitePath: string
  ) {}

  async getRootSite(): Promise<SiteInfo> {
    const path = this.sitePath
      ? `/sites/${this.hostname}:${this.sitePath}`
      : `/sites/${this.hostname}`;
    const site = await this.graph<GraphSite>(path);
    return this.mapSite(site, !this.sitePath);
  }

  async getSite(siteId: string): Promise<SiteInfo> {
    const site = await this.graph<GraphSite>(`/sites/${siteId}`);
    return this.mapSite(site);
  }

  async getSubsites(siteId: string): Promise<SiteInfo[]> {
    const sites = await this.graphAll<GraphSite>(`/sites/${siteId}/sites`);
    return sites.map((site) => this.mapSite(site));
  }

  async getLists(siteId: string): Promise<ListInfo[]> {
    const lists = await this.graphAll<GraphList>(`/sites/${siteId}/lists?$expand=drive($select=id)`);
    return lists.filter((list) => !list.list?.hidden).map((list) => this.mapList(list));
  }

  async getDriveItems(siteId: string, listId: string, folderId?: string): Promise<DriveItemInfo[]> {
    const base = `/sites/${siteId}/lists/${listId}/drive`;
    const path = folderId ? `${base}/items/${folderId}/children` : `${base}/root/children`;
    const items = await this.graphAll<GraphDriveItem>(path);
    return items.map((item) => this.mapDriveItem(item));
  }

  async getDriveItem(siteId: string, listId: string, itemId: string): Promise<DriveItemInfo> {
    const item = await this.graph<GraphDriveItem>(`/sites/${siteId}/lists/${listId}/drive/items/${itemId}`);
    return this.mapDriveItem(item);
  }

  async getListItems(siteId: string, listId: string, query?: string, nextLink?: string): Promise<ListItemPage> {
    const search = query?.trim();
    const filter = !nextLink && search ? await this.listSearchFilter(siteId, listId, search) : '';
    const path = nextLink
      ? nextLink
      : filter
        ? `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=100&$filter=${encodeURIComponent(filter)}`
        : `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=100`;
    const page = await this.graphPage<GraphListItem>(
      path,
      filter ? { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } : undefined
    );
    return {
      items: page.items.map((item) => this.mapListItem(item)),
      nextLink: page.nextLink
    };
  }

  async getListItem(siteId: string, listId: string, itemId: string): Promise<ListItemInfo> {
    const item = await this.graph<GraphListItem>(
      `/sites/${siteId}/lists/${listId}/items/${itemId}?$expand=fields`
    );
    const fields = stringifyFields(item.fields || {});
    return {
      id: item.id,
      title: fields.Title || fields.LinkTitle || fields.FileLeafRef || `Item ${item.id}`,
      webUrl: item.webUrl,
      modified: item.lastModifiedDateTime,
      modifiedBy: item.lastModifiedBy?.user?.displayName,
      created: item.createdDateTime,
      createdBy: item.createdBy?.user?.displayName,
      contentType: item.contentType?.name,
      fields
    };
  }

  async getListSettings(siteId: string, listId: string): Promise<ListSettings> {
    const list = await this.graph<GraphListDetails>(
      `/sites/${siteId}/lists/${listId}?$select=displayName,name,description,webUrl,createdDateTime,lastModifiedDateTime,list`
    );
    const info = list.list || {};
    const settings: Record<string, string> = {
      'Display name': list.displayName || '',
      Name: list.name || '',
      Description: list.description || '',
      Template: info.template || '',
      'Content types enabled': yesNo(info.contentTypesEnabled),
      Hidden: yesNo(info.hidden),
      URL: list.webUrl || ''
    };
    if (list.createdDateTime) {
      settings.Created = list.createdDateTime;
    }
    if (list.lastModifiedDateTime) {
      settings.Modified = list.lastModifiedDateTime;
    }
    try {
      settings.Items = String(await this.getListItemCount(siteId, listId));
    } catch {
      // Item count is optional if the list does not return @odata.count.
    }

    let permissions: ListSettings['permissions'] = [];
    let permissionError: string | undefined;
    try {
      const response = await this.graph<{ value?: GraphPermission[] }>(`/sites/${siteId}/lists/${listId}/permissions`);
      permissions = (response.value || []).map((permission) => ({
        principal: permission.grantedToV2?.user?.displayName
          || permission.grantedToV2?.group?.displayName
          || permission.grantedToV2?.siteGroup?.displayName
          || permission.grantedTo?.user?.displayName
          || 'Unknown',
        type: permission.grantedToV2?.group
          ? 'Group'
          : permission.grantedToV2?.siteGroup
            ? 'SharePoint group'
            : 'User',
        roles: permission.roles || []
      }));
    } catch (error) {
      permissionError = error instanceof Error ? error.message : String(error);
    }

    return { settings, permissions, permissionError };
  }

  async getListItemCount(siteId: string, listId: string): Promise<number> {
    try {
      const counted = await this.graph<GraphListCount>(
        `/sites/${siteId}/lists/${listId}/items?$count=true&$top=1&$select=id`,
        undefined,
        { ConsistencyLevel: 'eventual' }
      );
      if (typeof counted['@odata.count'] === 'number') {
        return counted['@odata.count'];
      }
    } catch {
      // Fall back to paging the item ids.
    }

    const items = await this.graphAll<{ id: string }>(`/sites/${siteId}/lists/${listId}/items?$select=id&$top=999`);
    return items.length;
  }

  async getFilePreview(siteId: string, listId: string, itemId: string): Promise<FilePreview> {
    const item = await this.getDriveItem(siteId, listId, itemId);
    const mimeType = item.mimeType || guessMime(item.name);

    if (isImageExtension(item.name) || mimeType.startsWith('image/')) {
      const file = await this.downloadFile(siteId, listId, itemId);
      return {
        kind: 'image',
        mimeType: file.mimeType,
        dataUrl: `data:${file.mimeType};base64,${Buffer.from(file.bytes).toString('base64')}`
      };
    }

    if (isTextExtension(item.name) || mimeType.startsWith('text/')) {
      const file = await this.downloadFile(siteId, listId, itemId);
      return {
        kind: 'text',
        mimeType: file.mimeType,
        text: Buffer.from(file.bytes).toString('utf8')
      };
    }

    if (isPdfExtension(item.name) || mimeType === 'application/pdf') {
      const previewUrl = await this.tryPreviewUrl(siteId, listId, itemId);
      return { kind: 'pdf', mimeType: 'application/pdf', previewUrl };
    }

    try {
      const previewUrl = await this.tryPreviewUrl(siteId, listId, itemId);
      if (previewUrl) {
        return { kind: isOfficeExtension(item.name) ? 'office' : 'html', previewUrl, mimeType };
      }
    } catch {
      // Fall through to unsupported preview.
    }

    return { kind: 'unsupported', mimeType };
  }

  async getFileVersions(siteId: string, listId: string, itemId: string): Promise<FileVersion[]> {
    try {
      const versions = await this.graphAll<{
        id: string;
        lastModifiedDateTime?: string;
        size?: number;
        lastModifiedBy?: { user?: { displayName?: string } };
      }>(`/sites/${siteId}/lists/${listId}/drive/items/${itemId}/versions`);
      return versions.map((version) => ({
        id: version.id,
        modified: version.lastModifiedDateTime,
        modifiedBy: version.lastModifiedBy?.user?.displayName,
        size: version.size
      }));
    } catch {
      return [];
    }
  }

  async downloadFile(
    siteId: string,
    listId: string,
    itemId: string
  ): Promise<{ name: string; bytes: Uint8Array; mimeType: string }> {
    const item = await this.getDriveItem(siteId, listId, itemId);
    return this.withTokenRetry(async (token) => {
      const response = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/drive/items/${itemId}/content`,
        { headers: { Authorization: `Bearer ${token}` } }
      );
      if (!response.ok) {
        throw new Error(`Download failed (${response.status})`);
      }
      const bytes = new Uint8Array(await response.arrayBuffer());
      return { name: item.name, bytes, mimeType: item.mimeType || guessMime(item.name) };
    });
  }

  async uploadFile(
    siteId: string,
    listId: string,
    folderId: string | undefined,
    name: string,
    bytes: Uint8Array
  ): Promise<DriveItemInfo> {
    await this.auth.ensureWriteAccess();
    if (bytes.byteLength > 4 * 1024 * 1024) {
      return this.uploadLargeFile(siteId, listId, folderId, name, bytes);
    }

    return this.withTokenRetry(async (token) => {
      const response = await fetch(`https://graph.microsoft.com/v1.0${this.contentPath(siteId, listId, folderId, name)}`, {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/octet-stream'
        },
        body: Buffer.from(bytes)
      });
      if (!response.ok) {
        throw new Error(parseGraphError(await response.text(), response.status));
      }
      return this.mapDriveItem((await response.json()) as GraphDriveItem);
    });
  }

  async createFolder(
    siteId: string,
    listId: string,
    folderId: string | undefined,
    name: string
  ): Promise<DriveItemInfo> {
    await this.auth.ensureWriteAccess();
    const parent = folderId
      ? `/sites/${siteId}/lists/${listId}/drive/items/${folderId}/children`
      : `/sites/${siteId}/lists/${listId}/drive/root/children`;
    const item = await this.graph<GraphDriveItem>(parent, {
      method: 'POST',
      body: JSON.stringify({
        name,
        folder: {},
        '@microsoft.graph.conflictBehavior': 'rename'
      })
    });
    return this.mapDriveItem(item);
  }

  async createList(siteId: string, name: string, template: 'genericList' | 'documentLibrary'): Promise<ListInfo> {
    await this.auth.ensureWriteAccess();
    const displayName = name.trim();
    if (!displayName) {
      throw new Error('Enter a name.');
    }

    try {
      const created = await this.graph<GraphList>(`/sites/${siteId}/lists`, {
        method: 'POST',
        body: JSON.stringify({
          displayName,
          list: { template }
        })
      });
      return this.mapList(created);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (!/accessDenied|403|Sites\.Manage|permission/i.test(message)) {
        // Fall through to SharePoint REST, which can create lists with a site token.
      }
    }

    try {
      await this.auth.ensureAdminGraphAccess();
      const created = await this.graph<GraphList>(`/sites/${siteId}/lists`, {
        method: 'POST',
        body: JSON.stringify({
          displayName,
          list: { template }
        })
      });
      return this.mapList(created);
    } catch {
      return this.createListWithRest(siteId, displayName, template);
    }
  }

  async createListItem(siteId: string, listId: string, title: string): Promise<ListItemInfo> {
    await this.auth.ensureWriteAccess();
    const item = await this.graph<GraphListItem>(`/sites/${siteId}/lists/${listId}/items`, {
      method: 'POST',
      body: JSON.stringify({ fields: { Title: title } })
    });
    const fields = stringifyFields(item.fields || { Title: title });
    return {
      id: item.id,
      title: fields.Title || title,
      webUrl: item.webUrl,
      modified: item.lastModifiedDateTime,
      modifiedBy: item.lastModifiedBy?.user?.displayName,
      created: item.createdDateTime,
      createdBy: item.createdBy?.user?.displayName,
      contentType: item.contentType?.name,
      fields
    };
  }

  private async uploadLargeFile(
    siteId: string,
    listId: string,
    folderId: string | undefined,
    name: string,
    bytes: Uint8Array
  ): Promise<DriveItemInfo> {
    const session = await this.graph<{ uploadUrl: string }>(
      `${this.contentPath(siteId, listId, folderId, name).replace(/:\/content$/, ':/createUploadSession')}`,
      {
        method: 'POST',
        body: JSON.stringify({
          item: { '@microsoft.graph.conflictBehavior': 'replace' }
        })
      }
    );

    const chunkSize = 320 * 1024 * 10;
    let start = 0;
    let lastItem: GraphDriveItem | undefined;

    while (start < bytes.byteLength) {
      const end = Math.min(start + chunkSize, bytes.byteLength) - 1;
      const chunk = bytes.slice(start, end + 1);
      const response = await fetch(session.uploadUrl, {
        method: 'PUT',
        headers: {
          'Content-Length': String(chunk.byteLength),
          'Content-Range': `bytes ${start}-${end}/${bytes.byteLength}`
        },
        body: Buffer.from(chunk)
      });
      if (!response.ok) {
        throw new Error(parseGraphError(await response.text(), response.status));
      }
      if (response.status === 200 || response.status === 201) {
        lastItem = (await response.json()) as GraphDriveItem;
      }
      start = end + 1;
    }

    if (!lastItem) {
      throw new Error(`Upload of ${name} did not complete.`);
    }
    return this.mapDriveItem(lastItem);
  }

  private async tryPreviewUrl(siteId: string, listId: string, itemId: string): Promise<string | undefined> {
    try {
      const preview = await this.graph<{ getUrl?: string }>(
        `/sites/${siteId}/lists/${listId}/drive/items/${itemId}/preview`,
        { method: 'POST', body: JSON.stringify({ chromeless: true }) }
      );
      return preview.getUrl;
    } catch {
      return undefined;
    }
  }

  private contentPath(siteId: string, listId: string, folderId: string | undefined, name: string): string {
    const encoded = encodeURIComponent(name);
    return folderId
      ? `/sites/${siteId}/lists/${listId}/drive/items/${folderId}:/${encoded}:/content`
      : `/sites/${siteId}/lists/${listId}/drive/root:/${encoded}:/content`;
  }

  private mapSite(site: GraphSite, isRoot = false): SiteInfo {
    const hostLabel = hostnameLabel(site.webUrl) || this.hostname.split('.')[0];
    const name = usableName(site.displayName, site.name, hostLabel) || 'Site';
    return {
      id: site.id,
      name,
      displayName: name,
      url: site.webUrl,
      description: site.description,
      isRoot
    };
  }

  private mapList(list: GraphList): ListInfo {
    return {
      id: list.id,
      name: list.name || list.displayName || 'List',
      displayName: list.displayName || list.name || 'List',
      description: list.description,
      webUrl: list.webUrl,
      template: list.list?.template || 'genericList',
      driveId: list.drive?.id,
      lastModified: list.lastModifiedDateTime
    };
  }

  private async createListWithRest(
    siteId: string,
    name: string,
    template: 'genericList' | 'documentLibrary'
  ): Promise<ListInfo> {
    const site = await this.getSite(siteId);
    const host = new URL(site.url).hostname;
    const token = await this.auth.getSharePointAccessToken(host, true);
    const digestResponse = await fetch(`${site.url.replace(/\/+$/, '')}/_api/contextinfo`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json;odata=nometadata'
      }
    });
    const digestJson = (await digestResponse.json()) as { FormDigestValue?: string };
    if (!digestResponse.ok || !digestJson.FormDigestValue) {
      throw new Error('Unable to get a SharePoint form digest.');
    }
    const response = await fetch(`${site.url.replace(/\/+$/, '')}/_api/web/lists`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'X-RequestDigest': digestJson.FormDigestValue
      },
      body: JSON.stringify({
        Title: name,
        BaseTemplate: template === 'documentLibrary' ? 101 : 100
      })
    });
    const text = await response.text();
    if (!response.ok) {
      throw new Error(parseGraphError(text, response.status));
    }
    const created = JSON.parse(text) as { Id?: string; Title?: string; BaseTemplate?: number };
    return {
      id: created.Id || name,
      name: created.Title || name,
      displayName: created.Title || name,
      webUrl: site.url,
      template
    };
  }

  private mapDriveItem(item: GraphDriveItem): DriveItemInfo {
    const isFolder = Boolean(item.folder);
    return {
      id: item.id,
      name: item.name,
      isFolder,
      size: isFolder ? undefined : item.size,
      modified: item.lastModifiedDateTime,
      modifiedBy: item.lastModifiedBy?.user?.displayName,
      created: item.createdDateTime,
      createdBy: item.createdBy?.user?.displayName,
      webUrl: item.webUrl,
      mimeType: item.file?.mimeType,
      contentType: contentTypeFor({ isFolder, name: item.name, mimeType: item.file?.mimeType }),
      childCount: item.folder?.childCount,
      driveId: item.parentReference?.driveId,
      parentId: item.parentReference?.id,
      downloadUrl: item['@microsoft.graph.downloadUrl']
    };
  }

  private async graph<T>(path: string, init?: RequestInit, extraHeaders?: Record<string, string>): Promise<T> {
    return this.withTokenRetry(async (token) => {
      const response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
        ...init,
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
          ...(extraHeaders || {}),
          ...(init?.headers || {})
        }
      });
      if (!response.ok) {
        const text = await response.text();
        throw new Error(parseGraphError(text, response.status));
      }
      if (response.status === 204) {
        return {} as T;
      }
      return (await response.json()) as T;
    });
  }

  private async listSearchFilter(siteId: string, listId: string, query: string): Promise<string> {
    const escaped = query.replace(/'/g, "''");
    const columns = await this.graphAll<GraphColumn>(
      `/sites/${siteId}/lists/${listId}/columns?$select=name,text,hidden,readOnly`
    );
    const names = columns
      .filter((column) => column.text && !column.hidden && column.name && !column.name.startsWith('_'))
      .map((column) => column.name as string);
    const searchable = names.length ? names.slice(0, 12) : ['Title'];
    return searchable.map((name) => `fields/${name} eq '${escaped}'`).join(' or ');
  }

  private mapListItem(item: GraphListItem): ListItemInfo {
    const fields = stringifyFields(item.fields || {});
    return {
      id: item.id,
      title: fields.Title || fields.LinkTitle || fields.FileLeafRef || `Item ${item.id}`,
      webUrl: item.webUrl,
      modified: item.lastModifiedDateTime,
      modifiedBy: item.lastModifiedBy?.user?.displayName,
      created: item.createdDateTime,
      createdBy: item.createdBy?.user?.displayName,
      contentType: item.contentType?.name,
      fields
    };
  }

  private async graphPage<T>(path: string, extraHeaders?: Record<string, string>): Promise<{ items: T[]; nextLink?: string }> {
    return this.withTokenRetry(async (token) => {
      const url = path.startsWith('http') ? path : `https://graph.microsoft.com/v1.0${path}`;
      const response = await fetch(url, {
        headers: {
          Authorization: `Bearer ${token}`,
          ...(extraHeaders || {})
        }
      });
      if (!response.ok) {
        throw new Error(parseGraphError(await response.text(), response.status));
      }
      const json = (await response.json()) as { value?: T[]; '@odata.nextLink'?: string };
      return { items: json.value || [], nextLink: json['@odata.nextLink'] };
    });
  }

  private async graphAll<T>(path: string, extraHeaders?: Record<string, string>): Promise<T[]> {
    return this.withTokenRetry(async (token) => {
      const items: T[] = [];
      let next: string | undefined = path.startsWith('http') ? path : `https://graph.microsoft.com/v1.0${path}`;

      while (next) {
        const response = await fetch(next, {
          headers: {
            Authorization: `Bearer ${token}`,
            ...(extraHeaders || {})
          }
        });
        if (!response.ok) {
          const text = await response.text();
          throw new Error(parseGraphError(text, response.status));
        }
        const json = (await response.json()) as { value?: T[]; '@odata.nextLink'?: string };
        items.push(...(json.value || []));
        next = json['@odata.nextLink'];
      }
      return items;
    });
  }

  private async withTokenRetry<T>(run: (token: string) => Promise<T>): Promise<T> {
    const token = await this.requireToken();
    try {
      return await run(token);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (!isSharePointScopeError(message)) {
        throw error;
      }
      const refreshed = await this.auth.reauthenticate();
      return run(refreshed);
    }
  }

  private async requireToken(): Promise<string> {
    const token = await this.auth.getAccessToken(true);
    if (!token) {
      throw new Error('Sign in to Microsoft 365 to browse this SharePoint tenant.');
    }
    return token;
  }
}

function stringifyFields(fields: Record<string, unknown>): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [key, value] of Object.entries(fields)) {
    if (key.startsWith('@') || key.startsWith('_') || value === undefined || value === null) {
      continue;
    }
    if (typeof value === 'object') {
      const record = value as Record<string, unknown>;
      out[key] = String(record.LookupValue || record.DisplayName || record.Email || JSON.stringify(value));
    } else {
      out[key] = String(value);
    }
  }
  return out;
}

function yesNo(value: boolean | undefined): string {
  if (value === undefined) {
    return '';
  }
  return value ? 'Yes' : 'No';
}

function hostnameLabel(url: string): string | undefined {
  try {
    return new URL(url).hostname.split('.')[0];
  } catch {
    return undefined;
  }
}

function parseGraphError(text: string, status: number): string {
  try {
    const json = JSON.parse(text) as { error?: { message?: string } };
    const message = json.error?.message || `Microsoft Graph request failed (${status})`;
    if (/required Permission scopes to access a site/i.test(message)) {
      return (
        `${message} Sign in again and approve Microsoft Graph permissions Sites.ReadWrite.All and Files.ReadWrite.All. ` +
        'If consent is blocked, a tenant admin must approve those permissions.'
      );
    }
    return message;
  } catch {
    return `Microsoft Graph request failed (${status})`;
  }
}
