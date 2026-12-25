import * as vscode from 'vscode';
import { AuthService } from './auth/AuthService';
import { ConnectionManager } from './sharepoint/ConnectionManager';
import { SharePointTreeItem, SharePointTreeProvider } from './tree/SharePointTreeProvider';
import { AssetRef } from './types';
import { AssetPanel } from './webview/AssetPanel';

export async function activate(context: vscode.ExtensionContext): Promise<void> {
  const auth = new AuthService(context);
  const connections = new ConnectionManager(context, auth);
  await connections.purgeUnsupportedConnections();
  const tree = new SharePointTreeProvider(connections, context);

  const view = vscode.window.createTreeView('sharepointExplorer.tree', {
    treeDataProvider: tree,
    showCollapseAll: true
  });

  context.subscriptions.push(
    view,
    view.onDidExpandElement((event) => {
      void tree.setExpanded(event.element.id, true);
    }),
    view.onDidCollapseElement((event) => {
      void tree.setExpanded(event.element.id, false);
    }),
    vscode.commands.registerCommand('sharepointExplorer.connect', async () => {
      const url = await vscode.window.showInputBox({
        title: 'Connect to SharePoint Online',
        prompt: 'Tenant or site URL',
        placeHolder: 'https://yourtenant.sharepoint.com',
        ignoreFocusOut: true,
        validateInput: (value) => (value.trim() ? undefined : 'Enter a SharePoint URL')
      });
      if (!url) {
        return;
      }
      try {
        await vscode.window.withProgress(
          { location: vscode.ProgressLocation.Notification, title: 'Connecting to SharePoint Online' },
          async () => {
            await connections.connectOnline(url);
          }
        );
        tree.refresh();
        vscode.window.showInformationMessage('Connected to SharePoint Online.');
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        vscode.window.showErrorMessage(`SharePoint Explorer: ${message}`);
      }
    }),
    vscode.commands.registerCommand('sharepointExplorer.refresh', () => tree.refresh()),
    vscode.commands.registerCommand('sharepointExplorer.moreActions', async () => {
      const choice = await vscode.window.showQuickPick(
        [
          { label: 'Connect to SharePoint Online', command: 'sharepointExplorer.connect' },
          { label: 'Sign out of Microsoft 365', command: 'signout' }
        ],
        { title: 'SharePoint Explorer' }
      );
      if (!choice) {
        return;
      }
      if (choice.command === 'signout') {
        await auth.signOut();
        vscode.window.showInformationMessage('Signed out of Microsoft 365.');
        return;
      }
      await vscode.commands.executeCommand(choice.command);
    }),
    vscode.commands.registerCommand('sharepointExplorer.disconnect', async (item?: SharePointTreeItem) => {
      const connectionId = item?.asset.connectionId;
      if (!connectionId) {
        return;
      }
      await connections.disconnect(connectionId);
      tree.refresh();
    }),
    vscode.commands.registerCommand('sharepointExplorer.openAsset', async (target?: AssetRef | SharePointTreeItem) => {
      const asset = unwrapAsset(target);
      if (!asset || asset.kind === 'group') {
        return;
      }
      if (asset.kind === 'sitesFolder' || asset.kind === 'listsFolder' || asset.kind === 'librariesFolder' || asset.kind === 'pagesFolder') {
        await AssetPanel.show(context, connections, { ...asset, kind: 'site' });
        return;
      }
      await AssetPanel.show(context, connections, asset);
    }),
    vscode.commands.registerCommand('sharepointExplorer.openInBrowser', async (item?: SharePointTreeItem) => {
      const url = item?.asset.webUrl;
      if (url) {
        await vscode.env.openExternal(vscode.Uri.parse(url));
      }
    }),
    vscode.commands.registerCommand('sharepointExplorer.copyLink', async (item?: SharePointTreeItem) => {
      const url = item?.asset.webUrl;
      if (url) {
        await vscode.env.clipboard.writeText(url);
        vscode.window.setStatusBarMessage('SharePoint link copied', 2000);
      }
    }),
    vscode.commands.registerCommand('sharepointExplorer.download', async (item?: SharePointTreeItem) => {
      const asset = item?.asset;
      if (!asset?.siteId || !asset.listId || !asset.itemId) {
        return;
      }
      const client = connections.getClient(asset.connectionId);
      const file = await client.downloadFile(asset.siteId, asset.listId, asset.itemId);
      const dest = await vscode.window.showSaveDialog({ defaultUri: vscode.Uri.file(file.name) });
      if (!dest) {
        return;
      }
      await vscode.workspace.fs.writeFile(dest, file.bytes);
      vscode.window.showInformationMessage(`Downloaded ${file.name}`);
    })
  );
}

export function deactivate(): void {}

function unwrapAsset(target?: AssetRef | SharePointTreeItem): AssetRef | undefined {
  if (!target) {
    return undefined;
  }
  if ('asset' in target && target.asset) {
    return target.asset;
  }
  return target as AssetRef;
}
