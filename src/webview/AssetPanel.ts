import * as vscode from 'vscode';
import { ConnectionManager } from '../sharepoint/ConnectionManager';
import { AssetRef, AssetViewModel, Breadcrumb, DriveItemInfo, ListInfo } from '../types';
import { encodeNonce, formatBytes, formatDate } from '../util';

export class AssetPanel {
  static current: AssetPanel | undefined;
  private readonly panel: vscode.WebviewPanel;
  private asset: AssetRef;
  private selectedFileId?: string;
  private disposables: vscode.Disposable[] = [];

  static async show(
    context: vscode.ExtensionContext,
    connections: ConnectionManager,
    asset: AssetRef,
    selectedFileId?: string
  ): Promise<void> {
    if (AssetPanel.current) {
      AssetPanel.current.asset = asset;
      AssetPanel.current.selectedFileId = selectedFileId;
      AssetPanel.current.panel.reveal(vscode.ViewColumn.One);
      await AssetPanel.current.render({ listing: isListingAsset(asset) });
      return;
    }

    const panel = vscode.window.createWebviewPanel(
      'sharepointExplorer.asset',
      'SharePoint',
      vscode.ViewColumn.One,
      {
        enableScripts: true,
        retainContextWhenHidden: true,
        localResourceRoots: [
          vscode.Uri.joinPath(context.extensionUri, 'media'),
          context.globalStorageUri
        ]
      }
    );

    AssetPanel.current = new AssetPanel(panel, context, connections, asset, selectedFileId);
    await AssetPanel.current.render({ listing: isListingAsset(asset) });
  }

  private constructor(
    panel: vscode.WebviewPanel,
    private readonly context: vscode.ExtensionContext,
    private readonly connections: ConnectionManager,
    asset: AssetRef,
    selectedFileId?: string
  ) {
    this.panel = panel;
    this.asset = asset;
    this.selectedFileId = selectedFileId;

    this.panel.onDidDispose(() => this.dispose(), null, this.disposables);
    this.panel.webview.onDidReceiveMessage((message) => this.onMessage(message), null, this.disposables);
  }

  async render(options?: { listing?: boolean }): Promise<void> {
    const listing = options?.listing ?? isListingAsset(this.asset);
    if (listing) {
      this.panel.webview.html = this.loadingHtml();
    } else {
      void this.panel.webview.postMessage({ type: 'previewLoading' });
    }
    try {
      const model = await this.buildModel();
      await this.attachLocalPreview(model);
      this.panel.title = model.title;
      this.panel.iconPath = vscode.Uri.joinPath(this.context.extensionUri, 'media', 'sharepoint.svg');
      this.panel.webview.html = this.html(model);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      this.panel.webview.html = this.errorHtml(message);
    }
  }

  private async buildModel(): Promise<AssetViewModel> {
    const connection = this.connections.getConnection(this.asset.connectionId);
    if (!connection) {
      throw new Error('Connection not found.');
    }
    const client = this.connections.getClient(connection.id);

    if (this.asset.kind === 'connection' || this.asset.kind === 'site' || this.asset.kind === 'sitesFolder') {
      const site = this.asset.siteId ? await client.getSite(this.asset.siteId) : await client.getRootSite();
      const [subsites, lists] = await Promise.all([client.getSubsites(site.id), client.getLists(site.id)]);
      const libraries = lists.filter(isLibrary);
      const generic = lists.filter((list) => !isLibrary(list));
      return {
        asset: { ...this.asset, kind: 'site', siteId: site.id, siteName: site.displayName, siteUrl: site.url, webUrl: site.url },
        title: site.displayName,
        subtitle: site.isRoot ? 'Root site' : 'Site',
        webUrl: site.url,
        breadcrumbs: siteCrumbs(connection.id, connection.name, site),
        site,
        subsites,
        lists: generic,
        libraries
      };
    }

    if (this.asset.kind === 'list' && this.asset.siteId && this.asset.listId) {
      const items = await client.getListItems(this.asset.siteId, this.asset.listId);
      const columns = collectColumns(items);
      return {
        asset: this.asset,
        title: this.asset.listName || 'List',
        subtitle: 'List',
        webUrl: this.asset.webUrl,
        breadcrumbs: assetCrumbs(connection.id, connection.name, this.asset),
        listItems: items,
        listColumns: columns,
        properties: {
          Name: this.asset.listName || 'List',
          Type: 'List',
          Items: String(items.length),
          URL: this.asset.webUrl || ''
        }
      };
    }

    if ((this.asset.kind === 'library' || this.asset.kind === 'folder') && this.asset.siteId && this.asset.listId) {
      const folderId = this.asset.kind === 'folder' ? this.asset.itemId : undefined;
      const items = await client.getDriveItems(this.asset.siteId, this.asset.listId, folderId);
      const selected = this.selectedFileId
        ? items.find((item) => item.id === this.selectedFileId && !item.isFolder)
        : items.find((item) => !item.isFolder);
      let preview;
      let versions;
      let file = selected;
      if (selected) {
        preview = await client.getFilePreview(this.asset.siteId, this.asset.listId, selected.id);
        versions = await client.getFileVersions(this.asset.siteId, this.asset.listId, selected.id);
        file = await client.getDriveItem(this.asset.siteId, this.asset.listId, selected.id);
      }
      return {
        asset: this.asset,
        title: this.asset.itemName || this.asset.listName || 'Library',
        subtitle: this.asset.kind === 'folder' ? 'Folder' : 'Document Library',
        webUrl: this.asset.webUrl,
        breadcrumbs: assetCrumbs(connection.id, connection.name, this.asset),
        items,
        file,
        preview,
        versions,
        properties: file
          ? fileProperties(file)
          : {
              Name: this.asset.itemName || this.asset.listName || 'Library',
              Type: this.asset.kind === 'folder' ? 'Folder' : 'Document Library',
              Items: String(items.length),
              URL: this.asset.webUrl || ''
            }
      };
    }

    if (this.asset.kind === 'file' && this.asset.siteId && this.asset.listId && this.asset.itemId) {
      const file = await client.getDriveItem(this.asset.siteId, this.asset.listId, this.asset.itemId);
      const preview = await client.getFilePreview(this.asset.siteId, this.asset.listId, this.asset.itemId);
      const versions = await client.getFileVersions(this.asset.siteId, this.asset.listId, this.asset.itemId);
      return {
        asset: this.asset,
        title: file.name,
        subtitle: file.contentType || 'File',
        webUrl: file.webUrl,
        breadcrumbs: assetCrumbs(connection.id, connection.name, this.asset),
        file,
        preview,
        versions,
        properties: fileProperties(file)
      };
    }

    throw new Error('This SharePoint item cannot be opened.');
  }

  private async onMessage(message: { type: string; payload?: Record<string, string> }): Promise<void> {
    const payload = message.payload || {};
    try {
      switch (message.type) {
        case 'openItem':
          await this.openItem(payload.id, payload.kind, payload.name, payload.webUrl);
          break;
        case 'selectFile':
          this.selectedFileId = payload.id;
          await this.render({ listing: false });
          break;
        case 'openBreadcrumb':
          await AssetPanel.show(this.context, this.connections, JSON.parse(payload.asset) as AssetRef);
          break;
        case 'download':
          await this.download(payload.id);
          break;
        case 'openInBrowser':
          if (payload.url || this.asset.webUrl) {
            await vscode.env.openExternal(vscode.Uri.parse(payload.url || this.asset.webUrl!));
          }
          break;
        case 'copyLink':
          await vscode.env.clipboard.writeText(payload.url || this.asset.webUrl || '');
          vscode.window.setStatusBarMessage('SharePoint link copied', 2000);
          break;
        case 'refresh':
          await this.render({ listing: isListingAsset(this.asset) });
          break;
        case 'upload':
          await this.upload();
          break;
        case 'newItem':
          await this.createNew();
          break;
        default:
          break;
      }
    } catch (error) {
      const text = error instanceof Error ? error.message : String(error);
      vscode.window.showErrorMessage(`SharePoint Explorer: ${text}`);
    }
  }

  private async openItem(id: string, kind: string, name: string, webUrl?: string): Promise<void> {
    if (kind === 'folder') {
      this.selectedFileId = undefined;
      this.asset = {
        ...this.asset,
        kind: 'folder',
        itemId: id,
        itemName: name,
        webUrl,
        pathLabels: [...(this.asset.pathLabels || []), name]
      };
      await this.render({ listing: true });
      return;
    }

    if (kind === 'file') {
      this.selectedFileId = id;
      if (this.asset.kind === 'file') {
        this.asset = { ...this.asset, itemId: id, itemName: name, webUrl };
      }
      await this.render({ listing: false });
      return;
    }

    if (kind === 'site' || kind === 'list' || kind === 'library') {
      const next: AssetRef = {
        connectionId: this.asset.connectionId,
        kind: kind as AssetRef['kind'],
        siteId: kind === 'site' ? id : this.asset.siteId,
        siteName: kind === 'site' ? name : this.asset.siteName,
        listId: kind === 'site' ? undefined : id,
        listName: kind === 'site' ? undefined : name,
        webUrl,
        pathLabels: [...(this.asset.pathLabels || []), name]
      };
      await AssetPanel.show(this.context, this.connections, next);
    }
  }

  private async upload(): Promise<void> {
    if (!this.isLibraryView()) {
      vscode.window.showInformationMessage('Open a document library or folder to upload files.');
      return;
    }

    const picks = await vscode.window.showOpenDialog({
      canSelectMany: true,
      openLabel: 'Upload',
      title: 'Upload files to SharePoint'
    });
    if (!picks?.length) {
      return;
    }

    await this.ensureWritable();
    const client = this.connections.getClient(this.asset.connectionId);
    const folderId = this.currentFolderId();

    await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Notification, title: 'Uploading to SharePoint', cancellable: false },
      async (progress) => {
        for (const [index, uri] of picks.entries()) {
          const name = uri.path.split('/').pop() || `upload-${index + 1}`;
          progress.report({ message: name, increment: 100 / picks.length });
          const bytes = await vscode.workspace.fs.readFile(uri);
          await client.uploadFile(this.asset.siteId!, this.asset.listId!, folderId, name, bytes);
        }
      }
    );

    await this.afterMutation(`Uploaded ${picks.length} file${picks.length === 1 ? '' : 's'}.`);
  }

  private async createNew(): Promise<void> {
    if (this.asset.kind === 'list' && this.asset.siteId && this.asset.listId) {
      const title = await vscode.window.showInputBox({
        title: 'New list item',
        prompt: 'Title',
        ignoreFocusOut: true,
        validateInput: (value) => (value.trim() ? undefined : 'Enter a title')
      });
      if (!title) {
        return;
      }
      await this.ensureWritable();
      const client = this.connections.getClient(this.asset.connectionId);
      await client.createListItem(this.asset.siteId, this.asset.listId, title.trim());
      await this.afterMutation(`Created ${title.trim()}.`);
      return;
    }

    if (!this.isLibraryView()) {
      vscode.window.showInformationMessage('Open a list, library, or folder to create an item.');
      return;
    }

    const choice = await vscode.window.showQuickPick(
      [
        { label: 'Folder', description: 'Create a folder in this library', action: 'folder' as const },
        { label: 'File', description: 'Create an empty file', action: 'file' as const }
      ],
      { title: 'New' }
    );
    if (!choice) {
      return;
    }

    const name = await vscode.window.showInputBox({
      title: choice.action === 'folder' ? 'New folder' : 'New file',
      prompt: 'Name',
      value: choice.action === 'folder' ? 'New Folder' : 'New Document.txt',
      ignoreFocusOut: true,
      validateInput: (value) => (value.trim() ? undefined : 'Enter a name')
    });
    if (!name) {
      return;
    }

    await this.ensureWritable();
    const client = this.connections.getClient(this.asset.connectionId);
    const folderId = this.currentFolderId();
    if (choice.action === 'folder') {
      await client.createFolder(this.asset.siteId!, this.asset.listId!, folderId, name.trim());
    } else {
      await client.uploadFile(
        this.asset.siteId!,
        this.asset.listId!,
        folderId,
        name.trim(),
        new TextEncoder().encode('')
      );
    }
    await this.afterMutation(`Created ${name.trim()}.`);
  }

  private async ensureWritable(): Promise<void> {
    await this.connections.ensureWriteAccess();
  }

  private isLibraryView(): boolean {
    return Boolean(
      this.asset.siteId &&
        this.asset.listId &&
        (this.asset.kind === 'library' || this.asset.kind === 'folder')
    );
  }

  private currentFolderId(): string | undefined {
    return this.asset.kind === 'folder' ? this.asset.itemId : undefined;
  }

  private async afterMutation(message: string): Promise<void> {
    await vscode.commands.executeCommand('sharepointExplorer.refresh');
    await this.render({ listing: true });
    vscode.window.showInformationMessage(message);
  }

  private async download(itemId?: string): Promise<void> {
    const targetId = itemId || this.selectedFileId || this.asset.itemId;
    if (!this.asset.siteId || !this.asset.listId || !targetId) {
      vscode.window.showInformationMessage('Select a file to download.');
      return;
    }
    const client = this.connections.getClient(this.asset.connectionId);
    const file = await client.downloadFile(this.asset.siteId, this.asset.listId, targetId);
    const dest = await vscode.window.showSaveDialog({
      defaultUri: vscode.Uri.file(file.name),
      saveLabel: 'Download'
    });
    if (!dest) {
      return;
    }
    await vscode.workspace.fs.writeFile(dest, file.bytes);
    vscode.window.showInformationMessage(`Downloaded ${file.name}`);
  }

  private async attachLocalPreview(model: AssetViewModel): Promise<void> {
    if (model.preview?.kind !== 'pdf' || model.preview.previewUrl || !model.file || !this.asset.siteId || !this.asset.listId) {
      return;
    }

    const client = this.connections.getClient(this.asset.connectionId);
    const downloaded = await client.downloadFile(this.asset.siteId, this.asset.listId, model.file.id);
    const previewDir = vscode.Uri.joinPath(this.context.globalStorageUri, 'previews');
    await vscode.workspace.fs.createDirectory(previewDir);
    const safeName = `${model.file.id.replace(/[^a-zA-Z0-9._-]/g, '_')}.pdf`;
    const fileUri = vscode.Uri.joinPath(previewDir, safeName);
    await vscode.workspace.fs.writeFile(fileUri, downloaded.bytes);
    model.preview = {
      kind: 'pdf',
      mimeType: 'application/pdf',
      previewUrl: this.panel.webview.asWebviewUri(fileUri).toString()
    };
  }

  private html(model: AssetViewModel): string {
    const webview = this.panel.webview;
    const nonce = encodeNonce();
    const styleUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'webview.css'));
    const scriptUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'webview.js'));
    const state = JSON.stringify({
      model,
      selectedFileId: this.selectedFileId || model.file?.id
    }).replace(/</g, '\\u003c');

    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src ${webview.cspSource} https: data:; style-src ${webview.cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}'; frame-src ${webview.cspSource} https: data:; object-src ${webview.cspSource} data:; worker-src ${webview.cspSource} blob:;" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <link rel="stylesheet" href="${styleUri}" />
  <title>${escapeHtml(model.title)}</title>
</head>
<body>
  <div id="app"></div>
  <script nonce="${nonce}">window.__SPE_STATE__ = ${state};</script>
  <script nonce="${nonce}" src="${scriptUri}"></script>
</body>
</html>`;
  }

  private loadingHtml(): string {
    const webview = this.panel.webview;
    const styleUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'webview.css'));
    const label =
      this.asset.kind === 'folder' || this.asset.kind === 'library'
        ? 'Loading folder…'
        : this.asset.kind === 'file'
          ? 'Loading preview…'
          : 'Loading…';
    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src ${webview.cspSource} 'unsafe-inline';" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <link rel="stylesheet" href="${styleUri}" />
  <title>Loading</title>
</head>
<body>
  <div class="loading">
    <div class="spinner" aria-hidden="true"></div>
    <div>${escapeHtml(label)}</div>
  </div>
</body>
</html>`;
  }

  private errorHtml(message: string): string {
    return `<!DOCTYPE html>
<html lang="en">
<body style="font-family: var(--vscode-font-family); color: var(--vscode-foreground); background: var(--vscode-editor-background); padding: 24px;">
  <h2>Unable to open SharePoint item</h2>
  <p>${escapeHtml(message)}</p>
</body>
</html>`;
  }

  private dispose(): void {
    AssetPanel.current = undefined;
    this.panel.dispose();
    while (this.disposables.length) {
      this.disposables.pop()?.dispose();
    }
  }
}

function isListingAsset(asset: AssetRef): boolean {
  return asset.kind !== 'file';
}

function isLibrary(list: ListInfo): boolean {
  return list.template === 'documentLibrary' || list.template === 'webPageLibrary' || Boolean(list.driveId);
}

function siteCrumbs(
  connectionId: string,
  connectionName: string,
  site: { id: string; displayName: string; url: string }
): Breadcrumb[] {
  return [
    {
      label: connectionName,
      asset: { connectionId, kind: 'connection', webUrl: site.url }
    },
    {
      label: site.displayName,
      asset: {
        connectionId,
        kind: 'site',
        siteId: site.id,
        siteName: site.displayName,
        siteUrl: site.url,
        webUrl: site.url,
        pathLabels: [connectionName, site.displayName]
      }
    }
  ];
}

function assetCrumbs(connectionId: string, connectionName: string, asset: AssetRef): Breadcrumb[] {
  const labels = asset.pathLabels?.length
    ? asset.pathLabels
    : ([connectionName, asset.siteName, asset.listName, asset.itemName].filter(Boolean) as string[]);

  return labels.map((label, index) => {
    const last = index === labels.length - 1;
    if (last) {
      return { label, asset: { ...asset, connectionId } };
    }
    if (index === 0) {
      return { label, asset: { connectionId, kind: 'connection', webUrl: asset.siteUrl || asset.webUrl } };
    }
    if (asset.listName && label === asset.listName) {
      return {
        label,
        asset: {
          connectionId,
          kind: 'library',
          siteId: asset.siteId,
          siteName: asset.siteName,
          siteUrl: asset.siteUrl,
          listId: asset.listId,
          listName: asset.listName,
          driveId: asset.driveId,
          webUrl: asset.webUrl,
          pathLabels: labels.slice(0, index + 1)
        }
      };
    }
    return {
      label,
      asset: {
        connectionId,
        kind: 'site',
        siteId: asset.siteId,
        siteName: label,
        siteUrl: asset.siteUrl,
        webUrl: asset.siteUrl,
        pathLabels: labels.slice(0, index + 1)
      }
    };
  });
}

function collectColumns(items: { fields: Record<string, string> }[]): string[] {
  const preferred = ['Title', 'Status', 'AssignedTo', 'Priority', 'Severity', 'Owner', 'Due'];
  const keys = new Set<string>();
  for (const item of items) {
    Object.keys(item.fields).forEach((key) => keys.add(key));
  }
  const ordered = preferred.filter((key) => keys.has(key));
  for (const key of keys) {
    if (!ordered.includes(key) && ordered.length < 6) {
      ordered.push(key);
    }
  }
  return ordered.length ? ordered : ['Title'];
}

function fileProperties(file: DriveItemInfo): Record<string, string> {
  return {
    Name: file.name,
    Type: file.contentType || 'File',
    Size: formatBytes(file.size),
    Modified: formatDate(file.modified),
    'Modified By': file.modifiedBy || '—',
    Created: formatDate(file.created),
    'Created By': file.createdBy || '—',
    URL: file.webUrl || ''
  };
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
