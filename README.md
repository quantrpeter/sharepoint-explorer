![](image/image1.png)

# SharePoint Explorer

Browse SharePoint Online sites, subsites, lists, document libraries, and files from Visual Studio Code.

The left sidebar is a tree of connections, sites, lists, and libraries. Selecting an item opens it in the editor: libraries and folders show a file listing with preview, lists show their items, and files show content, properties, and version history.

## Features

- Connect to a SharePoint Online tenant with Microsoft sign-in
- Walk the site collection: root site, subsites, lists, and document libraries
- Open libraries, folders, lists, and files in the editor
- Preview images, text, PDF, and Office documents
- Download files, copy links, and open items in the browser
- Upload files, create folders, and add list items
- Remember expanded tree nodes between VS Code sessions
- Administer a site from tabbed Lifecycle, Ownership, Sharing, Architecture, and Storage panels

## Run locally

```bash
npm install
npm run compile
```

Then open this folder in VS Code and press **F5** (`Run Extension`). In the Extension Development Host:

1. Click the SharePoint icon in the Activity Bar
2. Run **SharePoint Explorer: Connect to SharePoint Online**
3. Expand sites in the tree and select a library or file to open it in the editor

## Connect to SharePoint Online

1. Run **SharePoint Explorer: Connect to SharePoint Online**
2. Enter a tenant name or site URL, for example `yourtenant`, `https://yourtenant.sharepoint.com`, or `https://yourtenant.sharepoint.com/sites/Projects`
3. Complete Microsoft sign-in and approve **Sites.ReadWrite.All** and **Files.ReadWrite.All**

The extension does not reuse the VS Code Microsoft account token, because that token cannot read SharePoint sites. It requests a Graph token with SharePoint read/write scopes so browse, upload, and New all work.

Open a site and use the admin tabs for tenant and site collection administration. Those actions request SharePoint admin access and extra Graph permissions (`Sites.FullControl.All`, `Group.ReadWrite.All`, `User.Read.All`). A SharePoint Administrator or Global Administrator is required for tenant-level operations such as lock state, site creation, restore, purge, quotas, and hub registration.

Existing read-only tokens are not enough for Upload or New. Reconnect and approve the write scopes.

If your tenant shows **Approval required**, a Global Admin or Cloud Application Admin must grant consent for Microsoft Graph Command Line Tools:

`https://login.microsoftonline.com/organizations/adminconsent?client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e`

To use your own Azure AD app:

1. Register a public client application
2. Add delegated permissions: `User.Read`, `Sites.ReadWrite.All`, `Files.ReadWrite.All`, `offline_access`
3. Allow public client flows
4. Set `sharepointExplorer.clientId` and optionally `sharepointExplorer.tenantId`

## Commands

| Command | Description |
| --- | --- |
| SharePoint Explorer: Connect to SharePoint Online | Add a live tenant connection |
| SharePoint Explorer: Refresh | Reload the tree |
| SharePoint Explorer: Disconnect | Remove the selected connection |
