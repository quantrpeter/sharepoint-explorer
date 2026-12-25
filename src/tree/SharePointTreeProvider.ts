import * as vscode from 'vscode';
import { ConnectionManager } from '../sharepoint/ConnectionManager';
import { AssetKind, AssetRef, Connection, ListInfo, SiteInfo } from '../types';
import { usableName } from '../util';

export class SharePointTreeItem extends vscode.TreeItem {
  constructor(
    public readonly asset: AssetRef,
    label: string,
    collapsibleState: vscode.TreeItemCollapsibleState,
    options?: {
      description?: string;
      tooltip?: string;
      icon?: vscode.ThemeIcon;
      contextValue?: string;
      command?: vscode.Command;
    }
  ) {
    super(label, collapsibleState);
    this.description = options?.description;
    this.tooltip = options?.tooltip || label;
    this.iconPath = options?.icon;
    this.contextValue = options?.contextValue || asset.kind;
    this.command = options?.command;
    this.id = treeId(asset);
  }
}

const EXPANSION_KEY = 'sharepointExplorer.expandedNodes';

export class SharePointTreeProvider implements vscode.TreeDataProvider<SharePointTreeItem> {
  private readonly emitter = new vscode.EventEmitter<SharePointTreeItem | undefined | void>();
  readonly onDidChangeTreeData = this.emitter.event;
  private readonly expanded: Set<string>;

  constructor(
    private readonly connections: ConnectionManager,
    private readonly context: vscode.ExtensionContext
  ) {
    this.expanded = new Set(this.context.globalState.get<string[]>(EXPANSION_KEY, ['group:connections', 'group:sites']));
  }

  async setExpanded(id: string | undefined, expanded: boolean): Promise<void> {
    if (!id) {
      return;
    }
    if (expanded) {
      this.expanded.add(id);
    } else {
      this.expanded.delete(id);
    }
    await this.context.globalState.update(EXPANSION_KEY, [...this.expanded]);
  }

  private collapsible(id: string, canExpand: boolean): vscode.TreeItemCollapsibleState {
    if (!canExpand) {
      return vscode.TreeItemCollapsibleState.None;
    }
    return this.expanded.has(id) ? vscode.TreeItemCollapsibleState.Expanded : vscode.TreeItemCollapsibleState.Collapsed;
  }

  refresh(): void {
    this.connections.refresh();
    this.emitter.fire();
  }

  getTreeItem(element: SharePointTreeItem): vscode.TreeItem {
    return element;
  }

  async getChildren(element?: SharePointTreeItem): Promise<SharePointTreeItem[]> {
    try {
      if (!element) {
        return this.rootItems();
      }
      return await this.childItems(element.asset);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      vscode.window.showErrorMessage(`SharePoint Explorer: ${message}`);
      return [];
    }
  }

  private async rootItems(): Promise<SharePointTreeItem[]> {
    const connections = this.connections.getConnections();
    if (!connections.length) {
      return [];
    }

    const items: SharePointTreeItem[] = [
      groupItem('connections', 'Connections', this.collapsible('group:connections', true))
    ];

    for (const connection of connections) {
      items.push(connectionItem(connection, this.collapsible(connectionTreeId(connection), true)));
    }
    return items;
  }

  private async childItems(asset: AssetRef): Promise<SharePointTreeItem[]> {
    if (asset.kind === 'group') {
      return [];
    }

    const connection = this.connections.getConnection(asset.connectionId);
    if (!connection) {
      return [];
    }

    if (asset.kind === 'connection') {
      const client = this.connections.getClient(connection.id);
      const site = await client.getRootSite();
      return this.siteChildren(connection, {
        connectionId: connection.id,
        kind: 'site',
        siteId: site.id,
        siteName: site.displayName,
        siteUrl: site.url,
        webUrl: site.url,
        pathLabels: [connection.name, site.displayName]
      });
    }

    if (asset.kind === 'site' && asset.siteId) {
      return this.siteChildren(connection, asset);
    }

    if (asset.kind === 'sitesFolder' && asset.siteId) {
      const client = this.connections.getClient(connection.id);
      const subsites = await client.getSubsites(asset.siteId);
      return subsites.map((site) => siteItem(connection, site, false, this.collapsible(siteTreeId(connection, site), true)));
    }

    if ((asset.kind === 'listsFolder' || asset.kind === 'librariesFolder') && asset.siteId) {
      const client = this.connections.getClient(connection.id);
      const lists = await client.getLists(asset.siteId);
      const filtered =
        asset.kind === 'listsFolder'
          ? lists.filter((list) => !isLibrary(list))
          : lists.filter((list) => isLibrary(list));
      return filtered.map((list) =>
        listItem(connection, asset, list, this.collapsible(listTreeId(connection, asset, list), isLibrary(list)))
      );
    }

    if ((asset.kind === 'library' || asset.kind === 'folder') && asset.siteId && asset.listId) {
      const client = this.connections.getClient(connection.id);
      const items = await client.getDriveItems(asset.siteId, asset.listId, asset.kind === 'folder' ? asset.itemId : undefined);
      return items
        .filter((item) => item.isFolder)
        .map((item) => driveItem(connection, asset, item, this.collapsible(folderTreeId(connection, asset, item), true)));
    }

    return [];
  }

  private async siteChildren(connection: Connection, asset: AssetRef): Promise<SharePointTreeItem[]> {
    const client = this.connections.getClient(connection.id);
    const [subsites, lists] = await Promise.all([
      client.getSubsites(asset.siteId!),
      client.getLists(asset.siteId!)
    ]);

    const children: SharePointTreeItem[] = [];
    if (subsites.length) {
      children.push(
        folderGroup(
          connection,
          asset,
          'sitesFolder',
          'Sites',
          'folder',
          subsites.length,
          this.collapsible(groupFolderTreeId(connection, asset, 'sitesFolder', 'Sites'), true)
        )
      );
    }
    const genericLists = lists.filter((list) => !isLibrary(list));
    const libraries = lists.filter((list) => isLibrary(list));
    if (genericLists.length) {
      children.push(
        folderGroup(
          connection,
          asset,
          'listsFolder',
          'Lists',
          'list-unordered',
          genericLists.length,
          this.collapsible(groupFolderTreeId(connection, asset, 'listsFolder', 'Lists'), true)
        )
      );
    }
    if (libraries.length) {
      children.push(
        folderGroup(
          connection,
          asset,
          'librariesFolder',
          'Document Libraries',
          'library',
          libraries.length,
          this.collapsible(groupFolderTreeId(connection, asset, 'librariesFolder', 'Document Libraries'), true)
        )
      );
    }
    return children;
  }
}

function isLibrary(list: ListInfo): boolean {
  return list.template === 'documentLibrary' || list.template === 'webPageLibrary' || Boolean(list.driveId);
}

function groupItem(id: string, label: string, collapsibleState: vscode.TreeItemCollapsibleState): SharePointTreeItem {
  const item = new SharePointTreeItem(
    { connectionId: '', kind: 'group', itemId: id },
    label,
    collapsibleState,
    { contextValue: 'group', icon: new vscode.ThemeIcon(id === 'connections' ? 'plug' : 'globe') }
  );
  item.contextValue = 'group';
  return item;
}

function connectionItem(
  connection: Connection,
  collapsibleState: vscode.TreeItemCollapsibleState
): SharePointTreeItem {
  return new SharePointTreeItem(
    {
      connectionId: connection.id,
      kind: 'connection',
      webUrl: connection.url,
      pathLabels: [connectionLabel(connection)]
    },
    `${connectionLabel(connection)} (SharePoint Online)`,
    collapsibleState,
    {
      description: connection.url.replace(/^https:\/\//, ''),
      tooltip: `${connectionLabel(connection)}\n${connection.url}`,
      icon: new vscode.ThemeIcon('cloud', new vscode.ThemeColor('charts.green')),
      contextValue: 'connection',
      command: openCommand({
        connectionId: connection.id,
        kind: 'connection',
        webUrl: connection.url
      })
    }
  );
}

function siteItem(
  connection: Connection,
  site: SiteInfo,
  isRoot: boolean,
  collapsibleState: vscode.TreeItemCollapsibleState
): SharePointTreeItem {
  const label = isRoot ? `${site.displayName} (Root)` : site.displayName;
  const asset: AssetRef = {
    connectionId: connection.id,
    kind: 'site',
    siteId: site.id,
    siteName: site.displayName,
    siteUrl: site.url,
    webUrl: site.url,
    pathLabels: [connection.name, site.displayName]
  };
  return new SharePointTreeItem(asset, label, collapsibleState, {
    tooltip: `${site.displayName}\n${site.url}`,
    icon: new vscode.ThemeIcon('globe'),
    contextValue: 'site',
    command: openCommand(asset)
  });
}

function folderGroup(
  connection: Connection,
  parent: AssetRef,
  kind: AssetKind,
  label: string,
  icon: string,
  count: number,
  collapsibleState: vscode.TreeItemCollapsibleState
): SharePointTreeItem {
  return new SharePointTreeItem(
    {
      ...parent,
      kind,
      itemName: label
    },
    label,
    collapsibleState,
    {
      description: String(count),
      icon: new vscode.ThemeIcon(icon),
      contextValue: kind,
      command: openCommand({ ...parent, kind: 'site' })
    }
  );
}

function listItem(
  connection: Connection,
  parent: AssetRef,
  list: ListInfo,
  collapsibleState: vscode.TreeItemCollapsibleState
): SharePointTreeItem {
  const library = isLibrary(list);
  const asset: AssetRef = {
    connectionId: connection.id,
    kind: library ? 'library' : 'list',
    siteId: parent.siteId,
    siteName: parent.siteName,
    siteUrl: parent.siteUrl,
    listId: list.id,
    listName: list.displayName,
    driveId: list.driveId,
    webUrl: list.webUrl,
    pathLabels: [...(parent.pathLabels || []), list.displayName]
  };
  return new SharePointTreeItem(
    asset,
    list.displayName,
    collapsibleState,
    {
      tooltip: `${list.displayName}\n${list.webUrl}`,
      icon: new vscode.ThemeIcon(library ? (list.template === 'webPageLibrary' ? 'browser' : 'library') : 'list-flat'),
      contextValue: library ? 'library' : 'list',
      command: openCommand(asset)
    }
  );
}

function driveItem(
  connection: Connection,
  parent: AssetRef,
  item: { id: string; name: string; isFolder: boolean; webUrl?: string },
  collapsibleState: vscode.TreeItemCollapsibleState
): SharePointTreeItem {
  const asset: AssetRef = {
    connectionId: connection.id,
    kind: item.isFolder ? 'folder' : 'file',
    siteId: parent.siteId,
    siteName: parent.siteName,
    siteUrl: parent.siteUrl,
    listId: parent.listId,
    listName: parent.listName,
    driveId: parent.driveId,
    itemId: item.id,
    itemName: item.name,
    webUrl: item.webUrl,
    pathLabels: [...(parent.pathLabels || []), item.name]
  };
  return new SharePointTreeItem(
    asset,
    item.name,
    collapsibleState,
    {
      tooltip: item.webUrl || item.name,
      icon: new vscode.ThemeIcon(item.isFolder ? 'folder' : fileIcon(item.name)),
      contextValue: item.isFolder ? 'folder' : 'file',
      command: openCommand(asset)
    }
  );
}

function fileIcon(name: string): string {
  const ext = name.split('.').pop()?.toLowerCase();
  if (ext === 'png' || ext === 'jpg' || ext === 'jpeg' || ext === 'gif' || ext === 'svg') {
    return 'file-media';
  }
  if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
    return 'graph';
  }
  if (ext === 'zip') {
    return 'file-zip';
  }
  return 'file';
}

function openCommand(asset: AssetRef): vscode.Command {
  return {
    command: 'sharepointExplorer.openAsset',
    title: 'Open Asset',
    arguments: [asset]
  };
}

function treeId(asset: AssetRef): string {
  return [asset.connectionId, asset.kind, asset.siteId, asset.listId, asset.itemId, asset.itemName]
    .filter(Boolean)
    .join(':');
}

function connectionLabel(connection: Connection): string {
  return usableName(connection.name, connection.hostname.split('.')[0]) || connection.hostname;
}

function connectionTreeId(connection: Connection): string {
  return treeId({
    connectionId: connection.id,
    kind: 'connection',
    webUrl: connection.url
  });
}

function siteTreeId(connection: Connection, site: SiteInfo): string {
  return treeId({
    connectionId: connection.id,
    kind: 'site',
    siteId: site.id
  });
}

function listTreeId(connection: Connection, parent: AssetRef, list: ListInfo): string {
  return treeId({
    connectionId: connection.id,
    kind: isLibrary(list) ? 'library' : 'list',
    siteId: parent.siteId,
    listId: list.id
  });
}

function folderTreeId(
  connection: Connection,
  parent: AssetRef,
  item: { id: string; name: string }
): string {
  return treeId({
    connectionId: connection.id,
    kind: 'folder',
    siteId: parent.siteId,
    listId: parent.listId,
    itemId: item.id,
    itemName: item.name
  });
}

function groupFolderTreeId(connection: Connection, parent: AssetRef, kind: AssetKind, label: string): string {
  return treeId({
    ...parent,
    connectionId: connection.id,
    kind,
    itemName: label
  });
}
