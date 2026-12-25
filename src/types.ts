export type ConnectionKind = 'online';

export interface Connection {
  id: string;
  name: string;
  url: string;
  kind: ConnectionKind;
  hostname: string;
  sitePath: string;
}

export type AssetKind =
  | 'group'
  | 'connection'
  | 'site'
  | 'sitesFolder'
  | 'listsFolder'
  | 'librariesFolder'
  | 'pagesFolder'
  | 'list'
  | 'library'
  | 'pageLibrary'
  | 'folder'
  | 'file';

export interface SiteInfo {
  id: string;
  name: string;
  displayName: string;
  url: string;
  description?: string;
  isRoot?: boolean;
}

export interface ListInfo {
  id: string;
  name: string;
  displayName: string;
  description?: string;
  webUrl: string;
  template: string;
  itemCount?: number;
  driveId?: string;
  lastModified?: string;
}

export interface DriveItemInfo {
  id: string;
  name: string;
  isFolder: boolean;
  size?: number;
  modified?: string;
  modifiedBy?: string;
  created?: string;
  createdBy?: string;
  webUrl?: string;
  mimeType?: string;
  contentType?: string;
  childCount?: number;
  driveId?: string;
  parentId?: string;
  downloadUrl?: string;
}

export interface ListItemPage {
  items: ListItemInfo[];
  nextLink?: string;
}

export interface ListItemInfo {
  id: string;
  title: string;
  webUrl?: string;
  modified?: string;
  modifiedBy?: string;
  created?: string;
  createdBy?: string;
  contentType?: string;
  fields: Record<string, string>;
}

export interface FileVersion {
  id: string;
  modified?: string;
  modifiedBy?: string;
  size?: number;
}

export interface ListPermission {
  principal: string;
  type: string;
  roles: string[];
}

export interface ListSettings {
  settings: Record<string, string>;
  permissions: ListPermission[];
  permissionError?: string;
}

export interface FilePreview {
  kind: 'image' | 'text' | 'pdf' | 'office' | 'html' | 'unsupported';
  mimeType?: string;
  text?: string;
  dataUrl?: string;
  previewUrl?: string;
  html?: string;
}

export interface Breadcrumb {
  label: string;
  asset: AssetRef;
}

export interface AssetRef {
  connectionId: string;
  kind: AssetKind;
  siteId?: string;
  siteName?: string;
  siteUrl?: string;
  listId?: string;
  listName?: string;
  driveId?: string;
  itemId?: string;
  itemName?: string;
  webUrl?: string;
  pathLabels?: string[];
}

export interface AssetViewModel {
  asset: AssetRef;
  title: string;
  subtitle: string;
  webUrl?: string;
  itemCount?: number;
  breadcrumbs: Breadcrumb[];
  site?: SiteInfo;
  lists?: ListInfo[];
  libraries?: ListInfo[];
  pages?: ListInfo[];
  subsites?: SiteInfo[];
  items?: DriveItemInfo[];
  listItems?: ListItemInfo[];
  listNextLink?: string;
  listColumns?: string[];
  file?: DriveItemInfo;
  preview?: FilePreview;
  versions?: FileVersion[];
  properties?: Record<string, string>;
  listSettings?: ListSettings;
}
