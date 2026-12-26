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
  siteAdmin?: SiteAdminState;
}

export interface SiteAdminPerson {
  id?: string;
  loginName: string;
  name: string;
  email?: string;
}

export interface SiteAdminDeletedSite {
  url: string;
  title: string;
  deleted?: string;
}

export interface SiteAdminHub {
  id: string;
  url: string;
  title: string;
}

export interface SiteAdminApp {
  id: string;
  title: string;
}

export interface SiteAdminState {
  siteUrl: string;
  siteId?: string;
  title: string;
  isRoot: boolean;
  isSubsite: boolean;
  siteCollectionUrl?: string;
  hasAppCatalog?: boolean;
  isHubSite: boolean;
  hubSiteId?: string;
  groupId?: string;
  lockState: string;
  sharingCapability: string;
  sharingDomainRestrictionMode: string;
  sharingAllowedDomainList: string;
  sharingBlockedDomainList: string;
  defaultSharingLinkType: string;
  defaultLinkPermission: string;
  sharingLinkExpirationDays?: number;
  shareByEmailEnabled?: boolean;
  disableSharingForNonOwners?: boolean;
  sensitivityLabel?: string;
  restrictedAccessControl?: boolean;
  conditionalAccessPolicy?: string;
  storageUsageMb?: number;
  storageQuotaMb?: number;
  storageWarningMb?: number;
  customScriptsEnabled?: boolean;
  admins: SiteAdminPerson[];
  groupOwners: SiteAdminPerson[];
  groupMembers: SiteAdminPerson[];
  deletedSites: SiteAdminDeletedSite[];
  hubSites: SiteAdminHub[];
  apps: SiteAdminApp[];
  warnings: string[];
}
