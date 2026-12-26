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

export interface SharePointClient {
  getRootSite(): Promise<SiteInfo>;
  getSite(siteId: string): Promise<SiteInfo>;
  getSubsites(siteId: string): Promise<SiteInfo[]>;
  getLists(siteId: string): Promise<ListInfo[]>;
  getDriveItems(siteId: string, listId: string, folderId?: string): Promise<DriveItemInfo[]>;
  getDriveItem(siteId: string, listId: string, itemId: string): Promise<DriveItemInfo>;
  getListItems(siteId: string, listId: string, query?: string, nextLink?: string): Promise<ListItemPage>;
  getListItem(siteId: string, listId: string, itemId: string): Promise<ListItemInfo>;
  getListSettings(siteId: string, listId: string): Promise<ListSettings>;
  getListItemCount(siteId: string, listId: string): Promise<number>;
  getFilePreview(siteId: string, listId: string, itemId: string): Promise<FilePreview>;
  getFileVersions(siteId: string, listId: string, itemId: string): Promise<FileVersion[]>;
  downloadFile(siteId: string, listId: string, itemId: string): Promise<{ name: string; bytes: Uint8Array; mimeType: string }>;
  uploadFile(siteId: string, listId: string, folderId: string | undefined, name: string, bytes: Uint8Array): Promise<DriveItemInfo>;
  createFolder(siteId: string, listId: string, folderId: string | undefined, name: string): Promise<DriveItemInfo>;
  createListItem(siteId: string, listId: string, title: string): Promise<ListItemInfo>;
  createList(siteId: string, name: string, template: 'genericList' | 'documentLibrary'): Promise<ListInfo>;
}
