import { AuthService } from '../auth/AuthService';
import {
  SiteAdminApp,
  SiteAdminDeletedSite,
  SiteAdminHub,
  SiteAdminPerson,
  SiteAdminState
} from '../types';
import { sharePointAdminHostname, sleep, usableName } from '../util';

const EMPTY_GUID = '00000000-0000-0000-0000-000000000000';
const TENANT_TYPE_ID = '{268004ae-ef6b-4e9b-8425-127220d84719}';

interface DigestCache {
  value: string;
  expiresAt: number;
}

export class SharePointAdminClient {
  private readonly digests = new Map<string, DigestCache>();

  constructor(
    private readonly auth: AuthService,
    private readonly hostname: string
  ) {}

  get adminHost(): string {
    return sharePointAdminHostname(this.hostname);
  }

  get adminUrl(): string {
    return `https://${this.adminHost}`;
  }

  get tenantUrl(): string {
    return `https://${this.hostname}`;
  }

  async getState(siteUrl: string): Promise<SiteAdminState> {
    await this.auth.ensureAdminGraphAccess().catch(() => undefined);
    const warnings: string[] = [];
    const scope = await this.tryAdmin(() => this.resolveSiteScope(siteUrl), warnings, 'Site scope');
    const collectionUrl = scope?.siteCollectionUrl || siteUrl;
    const props = await this.tryAdmin(() => this.getSiteProperties(collectionUrl), warnings, 'Tenant site properties');
    const siteId = guidOf(props?.SiteId || props?.siteId);
    const groupId = guidOf(props?.GroupId);
    const hubSiteId = guidOf(props?.HubSiteId);
    const hasAppCatalog = await this.tryAdmin(() => this.hasSiteCollectionAppCatalog(collectionUrl), warnings, 'App catalog');
    const web = await this.tryAdmin(
      () => this.siteGet<{ Title?: string }>(siteUrl, '/_api/web?$select=Title'),
      warnings,
      'Site title'
    );

    const [admins, deletedSites, hubSites, apps, group] = await Promise.all([
      this.tryAdmin(() => this.listSiteAdmins(siteUrl, siteId), warnings, 'Site administrators').then((value) => value || []),
      this.tryAdmin(() => this.listDeletedSites(), warnings, 'Deleted sites').then((value) => value || []),
      this.tryAdmin(() => this.listHubSites(), warnings, 'Hub sites').then((value) => value || []),
      this.tryAdmin(() => this.listApps(siteUrl), warnings, 'Site apps').then((value) => value || []),
      groupId
        ? this.tryAdmin(() => this.getGroupMembership(groupId), warnings, 'Microsoft 365 group membership')
        : Promise.resolve(undefined)
    ]);

    const denyScripts = props?.DenyAddAndCustomizePages;
    return {
      siteUrl,
      siteId,
      title: usableName(web?.Title, String(props?.Title || '')) || '',
      isRoot: isRootSite(siteUrl, this.hostname),
      isSubsite: Boolean(scope?.isSubsite),
      siteCollectionUrl: collectionUrl,
      hasAppCatalog: Boolean(hasAppCatalog),
      isHubSite: Boolean(props?.IsHubSite) || hubSiteId === siteId,
      hubSiteId: hubSiteId && hubSiteId !== EMPTY_GUID ? hubSiteId : undefined,
      groupId,
      lockState: normalizeLockState(props?.LockState),
      sharingCapability: normalizeSharing(props?.SharingCapability),
      sharingDomainRestrictionMode: normalizeDomainMode(props?.SharingDomainRestrictionMode),
      sharingAllowedDomainList: String(props?.SharingAllowedDomainList || ''),
      sharingBlockedDomainList: String(props?.SharingBlockedDomainList || ''),
      defaultSharingLinkType: normalizeLinkType(props?.DefaultSharingLinkType ?? props?.DefaultShareLinkScope),
      defaultLinkPermission: String(props?.DefaultLinkPermission || props?.DefaultShareLinkRole || 'None'),
      sharingLinkExpirationDays: numberOf(props?.OverrideTenantAnonymousLinkExpirationPolicy ? props?.AnonymousLinkExpirationInDays : props?.SharingLinkExpirationInDays),
      shareByEmailEnabled: boolOf(props?.ShareByEmailEnabled),
      disableSharingForNonOwners: boolOf(props?.DisableSharingForNonOwners),
      sensitivityLabel: guidOf(props?.SensitivityLabel2 || props?.SensitivityLabel),
      restrictedAccessControl: boolOf(props?.RestrictedAccessControl),
      conditionalAccessPolicy: String(props?.ConditionalAccessPolicy || 'AllowFullAccess'),
      storageUsageMb: bytesToMb(props?.StorageUsageCurrent ?? props?.StorageUsage),
      storageQuotaMb: numberOf(props?.StorageMaximumLevel),
      storageWarningMb: numberOf(props?.StorageWarningLevel),
      customScriptsEnabled: denyScripts === undefined ? undefined : !isDenyScripts(denyScripts),
      admins,
      groupOwners: group?.owners || [],
      groupMembers: group?.members || [],
      deletedSites,
      hubSites,
      apps,
      warnings
    };
  }

  async apply(siteUrl: string, action: string, payload: Record<string, string>): Promise<{ message: string; reloadTree?: boolean; newUrl?: string; openUrl?: string }> {
    switch (action) {
      case 'createSite':
        return { message: await this.createSite(payload), reloadTree: true };
      case 'deleteSite':
        await this.deleteSite(payload.url || siteUrl, payload.permanent === 'true');
        return { message: `Deleted ${payload.url || siteUrl}.`, reloadTree: true };
      case 'restoreSite':
        await this.adminPost('/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/RestoreDeletedSite', {
          siteUrl: payload.url
        });
        return { message: `Restored ${payload.url}.`, reloadTree: true };
      case 'purgeSite':
        await this.adminPost('/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/RemoveDeletedSite', {
          siteUrl: payload.url
        });
        return { message: `Purged ${payload.url}.`, reloadTree: true };
      case 'setLockState':
        await this.setLockState(siteUrl, payload.lockState);
        return { message: `Lock state set to ${payload.lockState}.` };
      case 'swapRootSite':
        await this.adminPost('/_api/SiteSwapJobs?api-version=1.3', {
          SourceSiteUrl: payload.sourceUrl,
          TargetSiteUrl: this.tenantUrl,
          ArchiveSiteUrl: payload.archiveUrl,
          Option: 0
        });
        return { message: 'Site swap started. The root site will update after the job finishes.', reloadTree: true };
      case 'addAdmin':
        await this.setSiteAdmin(siteUrl, payload.login, true);
        return { message: `Added ${payload.login} as a site collection administrator.` };
      case 'removeAdmin':
        await this.setSiteAdmin(siteUrl, payload.login, false);
        return { message: `Removed ${payload.login} from site collection administrators.` };
      case 'addGroupOwner':
        await this.addGroupPerson(payload.groupId, payload.email, 'owners');
        return { message: `Added ${payload.email} as a group owner.` };
      case 'removeGroupOwner':
        await this.removeGroupPerson(payload.groupId, payload.userId, 'owners');
        return { message: 'Removed the group owner.' };
      case 'addGroupMember':
        await this.addGroupPerson(payload.groupId, payload.email, 'members');
        return { message: `Added ${payload.email} as a group member.` };
      case 'removeGroupMember':
        await this.removeGroupPerson(payload.groupId, payload.userId, 'members');
        return { message: 'Removed the group member.' };
      case 'setSharing':
        await this.mergeSiteProperties(siteUrl, {
          SharingCapability: payload.sharingCapability,
          ShareByEmailEnabled: payload.shareByEmailEnabled === 'true',
          DisableSharingForNonOwners: payload.disableSharingForNonOwners === 'true'
        });
        return { message: 'Updated external sharing.' };
      case 'setDomainRestrictions':
        await this.mergeSiteProperties(siteUrl, {
          SharingDomainRestrictionMode: payload.mode,
          SharingAllowedDomainList: payload.allowed || '',
          SharingBlockedDomainList: payload.blocked || ''
        });
        return { message: 'Updated domain restrictions.' };
      case 'setDefaultLinks':
        await this.mergeSiteProperties(siteUrl, {
          DefaultSharingLinkType: payload.linkType,
          DefaultLinkPermission: payload.permission,
          OverrideTenantAnonymousLinkExpirationPolicy: Boolean(payload.expirationDays),
          AnonymousLinkExpirationInDays: Number(payload.expirationDays || 0)
        });
        return { message: 'Updated default sharing links.' };
      case 'setSensitivityAccess':
        await this.mergeSiteProperties(siteUrl, {
          SensitivityLabel2: payload.sensitivityLabel || EMPTY_GUID,
          RestrictedAccessControl: payload.restrictedAccessControl === 'true',
          ConditionalAccessPolicy: payload.conditionalAccessPolicy
        });
        return { message: 'Updated sensitivity and access settings.' };
      case 'renameSite':
        return this.renameSite(siteUrl, payload);
      case 'setTitle':
        await this.setTitle(siteUrl, payload.title);
        return { message: 'Updated the site title.', reloadTree: true };
      case 'registerHub':
        await this.sitePost(siteUrl, '/_api/site/RegisterHubSite');
        return { message: 'Registered this site as a hub site.', reloadTree: true };
      case 'unregisterHub':
        await this.sitePost(siteUrl, '/_api/site/UnRegisterHubSite');
        return { message: 'Unregistered this hub site.', reloadTree: true };
      case 'joinHub':
        await this.sitePost(siteUrl, `/_api/site/JoinHubSite('${payload.hubSiteId}')`);
        return { message: 'Associated this site with the hub.', reloadTree: true };
      case 'leaveHub':
        await this.sitePost(siteUrl, `/_api/site/JoinHubSite('${EMPTY_GUID}')`);
        return { message: 'Removed this site from its hub.', reloadTree: true };
      case 'setStorage':
        await this.mergeSiteProperties(siteUrl, {
          StorageMaximumLevel: Number(payload.quotaMb),
          StorageWarningLevel: Number(payload.warningMb)
        });
        return { message: 'Updated storage quotas.' };
      case 'setCustomScripts':
        await this.mergeSiteProperties(siteUrl, {
          DenyAddAndCustomizePages: payload.enabled === 'true' ? 0 : 1
        });
        return { message: payload.enabled === 'true' ? 'Custom scripts are enabled.' : 'Custom scripts are disabled.' };
      case 'enableAppCatalog':
        return { message: await this.enableAppCatalog(siteUrl) };
      default:
        throw new Error(`Unknown admin action: ${action}`);
    }
  }

  private async createSite(payload: Record<string, string>): Promise<string> {
    const title = payload.title?.trim();
    const type = payload.type || 'team';
    if (!title) {
      throw new Error('Enter a site title.');
    }
    if (type === 'team') {
      const alias = (payload.alias || title).replace(/[^a-zA-Z0-9]/g, '');
      const created = await this.tenantPost<{ SiteUrl?: string; siteUrl?: string }>('/_api/GroupSiteManager/CreateGroupEx', {
        displayName: title,
        alias,
        isPublic: payload.isPublic === 'true',
        optionalParams: { Description: payload.description || '' }
      });
      return `Created team site ${created.SiteUrl || created.siteUrl || `${this.tenantUrl}/sites/${alias}`}.`;
    }

    const alias = (payload.alias || title).replace(/[^a-zA-Z0-9]/g, '');
    const url = payload.url?.trim() || `${this.tenantUrl}/sites/${alias}`;
    if (!url) {
      throw new Error('Enter the new site URL.');
    }
    if (type === 'communication') {
      await this.tenantPost('/_api/SPSiteManager/Create', {
        request: {
          Title: title,
          Url: url,
          Description: payload.description || '',
          WebTemplate: 'SITEPAGEPUBLISHING#0',
          SiteDesignId: EMPTY_GUID
        }
      });
      return `Created communication site ${url}.`;
    }

    const owner = payload.owner?.trim();
    if (!owner) {
      throw new Error('Enter an owner email for the classic site.');
    }
    await this.adminPost('/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/CreateSite', {
      siteCreationProperties: {
        Url: url,
        Title: title,
        Owner: owner,
        Template: payload.template || 'STS#0',
        StorageMaximumLevel: 1024,
        TimeZoneId: 13,
        Lcid: 1033
      }
    });
    return `Created classic site ${url}.`;
  }

  private async deleteSite(siteUrl: string, permanent: boolean): Promise<void> {
    if (isRootSite(siteUrl, this.hostname)) {
      throw new Error('The tenant root site cannot be deleted.');
    }
    const scope = await this.resolveSiteScope(siteUrl);
    if (scope.isSubsite) {
      await this.siteDelete(siteUrl, '/_api/web');
      return;
    }
    const props = await this.getSiteProperties(siteUrl).catch(() => undefined);
    const groupId = guidOf(props?.GroupId);
    try {
      if (groupId) {
        await this.adminPost(`/_api/GroupSiteManager/Delete?siteUrl='${encodeURIComponent(siteUrl)}'`);
      } else {
        await this.adminPost('/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/RemoveSite', { siteUrl });
      }
    } catch {
      const siteId = guidOf(props?.SiteId) || (await this.siteGet<{ Id?: string; value?: string }>(siteUrl, '/_api/site/id')).Id
        || (await this.siteGet<{ Id?: string; value?: string }>(siteUrl, '/_api/site/id')).value;
      if (!siteId) {
        throw new Error('Unable to resolve the site collection ID for delete.');
      }
      await this.tenantPost('/_api/SPSiteManager/delete', { siteId });
    }
    if (permanent) {
      await this.adminPost('/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/RemoveDeletedSite', { siteUrl });
    }
  }

  private async enableAppCatalog(siteUrl: string): Promise<string> {
    const scope = await this.resolveSiteScope(siteUrl);
    if (scope.isSubsite && isRootSite(scope.siteCollectionUrl, this.hostname)) {
      throw new Error(
        `${siteUrl} is a subsite of the tenant root site. SharePoint app catalogs can be limited to a site collection, not to a single subsite of the root site.`
      );
    }
    const catalogUrl = scope.siteCollectionUrl;
    if (await this.hasSiteCollectionAppCatalog(catalogUrl)) {
      return `An app catalog is already enabled for ${catalogUrl}. Apps deployed there stay in that site collection.`;
    }
    await this.csom(
      `<Request AddExpandoFieldTypeSuffix="true" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ApplicationName="SharePoint Explorer" xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009"><Actions><ObjectPath Id="38" ObjectPathId="37" /><ObjectPath Id="40" ObjectPathId="39" /><ObjectPath Id="42" ObjectPathId="41" /><ObjectPath Id="44" ObjectPathId="43" /><ObjectPath Id="46" ObjectPathId="45" /><ObjectPath Id="48" ObjectPathId="47" /></Actions><ObjectPaths><Constructor Id="37" TypeId="${TENANT_TYPE_ID}" /><Method Id="39" ParentId="37" Name="GetSiteByUrl"><Parameters><Parameter Type="String">${escapeXml(catalogUrl)}</Parameter></Parameters></Method><Property Id="41" ParentId="39" Name="RootWeb" /><Property Id="43" ParentId="41" Name="TenantAppCatalog" /><Property Id="45" ParentId="43" Name="SiteCollectionAppCatalogsSites" /><Method Id="47" ParentId="45" Name="Add"><Parameters><Parameter Type="String">${escapeXml(catalogUrl)}</Parameter></Parameters></Method></ObjectPaths></Request>`
    );
    return scope.isSubsite
      ? `Enabled an app catalog for site collection ${catalogUrl}. Apps deployed there are available to this subsite and the other sites in that collection.`
      : `Enabled an app catalog for ${catalogUrl}. Apps deployed there stay in this site collection only.`;
  }

  private async resolveSiteScope(siteUrl: string): Promise<{ isSubsite: boolean; siteCollectionUrl: string; webUrl: string }> {
    const [site, web] = await Promise.all([
      this.siteGet<{ Url?: string }>(siteUrl, '/_api/site?$select=Url'),
      this.siteGet<{ Url?: string }>(siteUrl, '/_api/web?$select=Url')
    ]);
    const siteCollectionUrl = trimSlash(site.Url || siteUrl);
    const webUrl = trimSlash(web.Url || siteUrl);
    return {
      isSubsite: siteCollectionUrl.toLowerCase() !== webUrl.toLowerCase(),
      siteCollectionUrl,
      webUrl
    };
  }

  private async hasSiteCollectionAppCatalog(siteUrl: string): Promise<boolean> {
    try {
      await this.siteGet(siteUrl, '/_api/web/sitecollectionappcatalog/AvailableApps?$top=1');
      return true;
    } catch {
      return false;
    }
  }

  private async setLockState(siteUrl: string, lockState: string): Promise<void> {
    try {
      await this.mergeSiteProperties(siteUrl, { LockState: lockState === 'Unlock' ? 'Unlock' : lockState });
    } catch {
      await this.csom(
        `<Request AddExpandoFieldTypeSuffix="true" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ApplicationName="SharePoint Explorer" xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009"><Actions><ObjectPath Id="2" ObjectPathId="1" /><Method Name="SetSiteLockState" Id="3" ObjectPathId="1"><Parameters><Parameter Type="String">${escapeXml(siteUrl)}</Parameter><Parameter Type="String">${escapeXml(lockState)}</Parameter><Parameter Type="Boolean">false</Parameter><Parameter Type="Boolean">false</Parameter></Parameters></Method></Actions><ObjectPaths><Constructor Id="1" TypeId="${TENANT_TYPE_ID}" /></ObjectPaths></Request>`
      );
    }
  }

  private async renameSite(
    siteUrl: string,
    payload: Record<string, string>
  ): Promise<{ message: string; reloadTree?: boolean; newUrl?: string; openUrl?: string }> {
    const requested = payload.newUrl?.trim();
    const newTitle = payload.newTitle?.trim();
    if (!requested && !newTitle) {
      throw new Error('Enter a new title or URL.');
    }
    const targetUrl = requested ? resolveTargetUrl(siteUrl, requested) : siteUrl;
    if (targetUrl.toLowerCase() === trimSlash(siteUrl).toLowerCase()) {
      await this.setTitle(siteUrl, newTitle || '');
      return { message: 'Updated the site title.', reloadTree: true };
    }

    const scope = await this.resolveSiteScope(siteUrl);
    if (scope.isSubsite) {
      if (newTitle) {
        await this.setTitle(siteUrl, newTitle);
      }
      try {
        await this.renameSubsite(siteUrl, targetUrl, scope.siteCollectionUrl);
        return {
          message: `Changed the site URL to ${targetUrl}.`,
          reloadTree: true,
          newUrl: targetUrl
        };
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        if (!/access denied/i.test(message)) {
          throw error;
        }
        return {
          message: 'SharePoint blocked the API URL change. The site Title, description, and URL page was opened so you can set the new address there.',
          openUrl: `${trimSlash(siteUrl)}/_layouts/15/prjsetng.aspx`
        };
      }
    }

    await this.adminPost('/_api/SiteRenameJobs?api-version=1.4.7', {
      SourceSiteUrl: siteUrl,
      TargetSiteUrl: targetUrl,
      TargetSiteTitle: newTitle || null,
      Option: 0,
      Reserve: null,
      SkipGestures: null,
      OperationId: EMPTY_GUID
    });
    return {
      message: `Site rename to ${targetUrl} started. SharePoint redirects the old address after the job finishes.`,
      reloadTree: true,
      newUrl: targetUrl
    };
  }

  private async renameSubsite(siteUrl: string, targetUrl: string, siteCollectionUrl: string): Promise<void> {
    const serverRelativeUrl = new URL(targetUrl).pathname.replace(/\/+$/, '') || '/';
    const leaf = serverRelativeUrl.split('/').filter(Boolean).pop() || serverRelativeUrl;
    const errors: string[] = [];

    await this.ensureCustomScripts(siteCollectionUrl);

    const currentPath = new URL(siteUrl).pathname.replace(/\/+$/, '') || '/';
    const attempts: Array<() => Promise<void>> = [
      () => this.mergeWebUrl(siteUrl, serverRelativeUrl),
      () => this.mergeWebUrl(siteUrl, leaf),
      () => this.mergeWebUrlCsom(siteUrl, serverRelativeUrl),
      () => this.mergeWebUrlFromParent(siteCollectionUrl, currentPath, serverRelativeUrl)
    ];

    for (const attempt of attempts) {
      try {
        await attempt();
        return;
      } catch (error) {
        errors.push(error instanceof Error ? error.message : String(error));
      }
    }

    const useful = errors.filter((message) => message && !/does not exist/i.test(message));
    const detail = useful[0] || errors.filter(Boolean)[0] || 'Unable to change the subsite URL.';
    if (/access denied/i.test(detail)) {
      throw new Error(
        `${detail} SharePoint blocked the subsite URL change. The signed-in account needs Full Control on the parent site collection, and custom scripts must be allowed there.`
      );
    }
    throw new Error(detail);
  }

  private async mergeWebUrl(siteUrl: string, serverRelativeUrl: string): Promise<void> {
    await this.spo(siteUrl, '/_api/web', {
      method: 'POST',
      body: JSON.stringify({
        __metadata: { type: 'SP.Web' },
        ServerRelativeUrl: serverRelativeUrl
      }),
      extraHeaders: {
        Accept: 'application/json;odata=verbose',
        'Content-Type': 'application/json;odata=verbose',
        'X-HTTP-Method': 'MERGE',
        'IF-MATCH': '*'
      }
    });
  }

  private async mergeWebUrlCsom(siteUrl: string, serverRelativeUrl: string): Promise<void> {
    await this.csom(
      `<Request AddExpandoFieldTypeSuffix="true" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ApplicationName="SharePoint Explorer" xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009"><Actions><SetProperty Id="3" ObjectPathId="2" Name="ServerRelativeUrl"><Parameter Type="String">${escapeXml(serverRelativeUrl)}</Parameter></SetProperty><Method Name="Update" Id="4" ObjectPathId="2" /></Actions><ObjectPaths><StaticProperty Id="1" TypeId="{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}" Name="Current" /><Property Id="2" ParentId="1" Name="Web" /></ObjectPaths></Request>`,
      siteUrl
    );
  }

  private async mergeWebUrlFromParent(siteCollectionUrl: string, currentPath: string, serverRelativeUrl: string): Promise<void> {
    await this.csom(
      `<Request AddExpandoFieldTypeSuffix="true" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ApplicationName="SharePoint Explorer" xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009"><Actions><ObjectPath Id="2" ObjectPathId="1" /><ObjectPath Id="4" ObjectPathId="3" /><ObjectPath Id="6" ObjectPathId="5" /><SetProperty Id="7" ObjectPathId="5" Name="ServerRelativeUrl"><Parameter Type="String">${escapeXml(serverRelativeUrl)}</Parameter></SetProperty><Method Name="Update" Id="8" ObjectPathId="5" /></Actions><ObjectPaths><StaticProperty Id="1" TypeId="{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}" Name="Current" /><Property Id="3" ParentId="1" Name="Site" /><Method Id="5" ParentId="3" Name="OpenWeb"><Parameters><Parameter Type="String">${escapeXml(currentPath)}</Parameter></Parameters></Method></ObjectPaths></Request>`,
      siteCollectionUrl
    );
  }

  private async ensureCustomScripts(siteCollectionUrl: string): Promise<void> {
    try {
      await this.mergeSiteProperties(siteCollectionUrl, { DenyAddAndCustomizePages: 0 });
      await sleep(3000);
    } catch {
      // Rename can still succeed if custom scripts are already allowed.
    }
  }

  private async setTitle(siteUrl: string, title: string): Promise<void> {
    if (!title.trim()) {
      throw new Error('Enter a site title.');
    }
    try {
      await this.mergeSiteProperties(siteUrl, { Title: title.trim() });
    } catch {
      await this.siteMerge(siteUrl, '/_api/web', { Title: title.trim() });
    }
  }

  private async setSiteAdmin(siteUrl: string, login: string, isAdmin: boolean): Promise<void> {
    const logonName = login.includes('|') ? login : `i:0#.f|membership|${login.trim()}`;
    const user = await this.sitePost<{ Id: number }>(siteUrl, '/_api/web/ensureuser', { logonName });
    await this.siteMerge(siteUrl, `/_api/web/getuserbyid(${user.Id})`, { IsSiteAdmin: isAdmin });
  }

  private async mergeSiteProperties(siteUrl: string, properties: Record<string, unknown>): Promise<void> {
    const props = await this.getSiteProperties(siteUrl);
    const siteId = guidOf(props.SiteId || props.siteId);
    if (!siteId) {
      throw new Error('Unable to resolve the site collection ID.');
    }
    await this.adminMerge(`/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/Sites('${siteId}')`, properties);
  }

  private async getSiteProperties(siteUrl: string): Promise<Record<string, unknown>> {
    return this.adminPost<Record<string, unknown>>('/_api/SPO.Tenant/GetSitePropertiesByUrl', {
      url: siteUrl,
      includeDetail: true
    });
  }

  private async listSiteAdmins(siteUrl: string, siteId?: string): Promise<SiteAdminPerson[]> {
    try {
      const users = await this.siteGet<{ value?: Array<Record<string, unknown>> }>(
        siteUrl,
        '/_api/web/siteusers?$filter=IsSiteAdmin eq true'
      );
      return (users.value || []).map(mapPerson);
    } catch {
      if (!siteId) {
        throw new Error('Unable to list site administrators.');
      }
      const admins = await this.adminGet<{ value?: Array<Record<string, unknown>> }>(
        `/_api/SPO.Tenant/GetSiteAdministrators?siteId='${siteId}'`
      );
      return (admins.value || []).map(mapPerson);
    }
  }

  private async listDeletedSites(): Promise<SiteAdminDeletedSite[]> {
    const result = await this.adminGet<{ value?: Array<Record<string, unknown>> }>(
      '/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/GetDeletedSitePropertiesFromSharePoint'
    ).catch(() =>
      this.adminPost<{ value?: Array<Record<string, unknown>> }>(
        '/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/GetDeletedSiteProperties',
        { startIndex: 0, includeOnlyPersonalSite: false }
      )
    );
    return (result.value || []).map((site) => ({
      url: String(site.Url || site.url || ''),
      title: String(site.Title || site.url || 'Deleted site'),
      deleted: site.DeletionTime ? String(site.DeletionTime) : undefined
    }));
  }

  private async listHubSites(): Promise<SiteAdminHub[]> {
    const result = await this.adminGet<{ value?: Array<Record<string, unknown>> }>(
      '/_api/Microsoft.Online.SharePoint.TenantAdministration.Tenant/GetHubSitesProperties'
    ).catch(() => this.adminGet<{ value?: Array<Record<string, unknown>> }>('/_api/hubsites'));
    return (result.value || []).map((hub) => ({
      id: guidOf(hub.ID || hub.SiteId || hub.Id) || '',
      url: String(hub.SiteUrl || hub.Url || ''),
      title: String(hub.Title || hub.SiteUrl || 'Hub site')
    }));
  }

  private async listApps(siteUrl: string): Promise<SiteAdminApp[]> {
    const result = await this.siteGet<{ value?: Array<Record<string, unknown>> }>(siteUrl, '/_api/web/GetAppInstances');
    return (result.value || []).map((app) => ({
      id: String(app.Id || app.id || ''),
      title: String(app.Title || app.title || 'App')
    }));
  }

  private async getGroupMembership(groupId: string): Promise<{ owners: SiteAdminPerson[]; members: SiteAdminPerson[] }> {
    const token = await this.auth.ensureAdminGraphAccess();
    const [owners, members] = await Promise.all([
      graphGet<{ value?: Array<Record<string, unknown>> }>(token, `/groups/${groupId}/owners?$select=id,displayName,mail,userPrincipalName`),
      graphGet<{ value?: Array<Record<string, unknown>> }>(token, `/groups/${groupId}/members?$select=id,displayName,mail,userPrincipalName`)
    ]);
    return {
      owners: (owners.value || []).map(mapGraphPerson),
      members: (members.value || []).map(mapGraphPerson)
    };
  }

  private async addGroupPerson(groupId: string, email: string, role: 'owners' | 'members'): Promise<void> {
    const token = await this.auth.ensureAdminGraphAccess();
    const user = await graphGet<{ id: string }>(token, `/users/${encodeURIComponent(email)}`);
    await graphSend(token, `/groups/${groupId}/${role}/$ref`, {
      method: 'POST',
      body: JSON.stringify({ '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${user.id}` })
    });
  }

  private async removeGroupPerson(groupId: string, userId: string, role: 'owners' | 'members'): Promise<void> {
    const token = await this.auth.ensureAdminGraphAccess();
    await graphSend(token, `/groups/${groupId}/${role}/${userId}/$ref`, { method: 'DELETE' });
  }

  private async tryAdmin<T>(run: () => Promise<T>, warnings: string[], label: string): Promise<T | undefined> {
    try {
      return await run();
    } catch (error) {
      warnings.push(`${label}: ${error instanceof Error ? error.message : String(error)}`);
      return undefined;
    }
  }

  private async adminGet<T>(path: string): Promise<T> {
    return this.spo<T>(this.adminUrl, path, { method: 'GET' });
  }

  private async adminPost<T>(path: string, body?: unknown): Promise<T> {
    return this.spo<T>(this.adminUrl, path, { method: 'POST', body: body === undefined ? undefined : JSON.stringify(body) });
  }

  private async adminMerge(path: string, body: unknown): Promise<void> {
    await this.spo(this.adminUrl, path, {
      method: 'POST',
      body: JSON.stringify(body),
      extraHeaders: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }
    });
  }

  private async tenantPost<T>(path: string, body?: unknown): Promise<T> {
    return this.spo<T>(this.tenantUrl, path, { method: 'POST', body: body === undefined ? undefined : JSON.stringify(body) });
  }

  private async siteGet<T>(siteUrl: string, path: string): Promise<T> {
    return this.spo<T>(siteUrl, path, { method: 'GET' });
  }

  private async sitePost<T>(siteUrl: string, path: string, body?: unknown): Promise<T> {
    return this.spo<T>(siteUrl, path, { method: 'POST', body: body === undefined ? undefined : JSON.stringify(body) });
  }

  private async siteMerge(siteUrl: string, path: string, body: unknown): Promise<void> {
    await this.spo(siteUrl, path, {
      method: 'POST',
      body: JSON.stringify(body),
      extraHeaders: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }
    });
  }

  private async siteDelete(siteUrl: string, path: string): Promise<void> {
    await this.spo(siteUrl, path, {
      method: 'POST',
      body: '',
      extraHeaders: { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
    });
  }

  private async csom(xml: string, baseUrl = this.adminUrl): Promise<void> {
    const digest = await this.digest(baseUrl);
    const token = await this.auth.getSharePointAccessToken(new URL(baseUrl).hostname, true);
    const response = await fetch(`${trimSlash(baseUrl)}/_vti_bin/client.svc/ProcessQuery`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'X-RequestDigest': digest,
        'Content-Type': 'text/xml'
      },
      body: xml
    });
    const text = await response.text();
    if (!response.ok) {
      throw new Error(parseSpoError(text, response.status));
    }
    const json = JSON.parse(text) as Array<{ ErrorInfo?: { ErrorMessage?: string } }>;
    const failed = Array.isArray(json) ? json.find((item) => item?.ErrorInfo?.ErrorMessage) : undefined;
    if (failed?.ErrorInfo?.ErrorMessage) {
      throw new Error(failed.ErrorInfo.ErrorMessage);
    }
  }

  private async spo<T>(
    baseUrl: string,
    path: string,
    init: { method: string; body?: string; extraHeaders?: Record<string, string> }
  ): Promise<T> {
    const host = new URL(baseUrl).hostname;
    const token = await this.auth.getSharePointAccessToken(host, true);
    const headers: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json;odata=nometadata'
    };
    if (init.method !== 'GET') {
      headers['Content-Type'] = 'application/json;odata=nometadata';
      headers['X-RequestDigest'] = await this.digest(baseUrl);
    }
    Object.assign(headers, init.extraHeaders || {});
    const response = await fetch(`${trimSlash(baseUrl)}${path}`, {
      method: init.method,
      headers,
      body: init.body
    });
    if (response.status === 204) {
      return {} as T;
    }
    const text = await response.text();
    if (!response.ok) {
      throw new Error(parseSpoError(text, response.status));
    }
    return (text ? JSON.parse(text) : {}) as T;
  }

  private async digest(baseUrl: string): Promise<string> {
    const key = trimSlash(baseUrl).toLowerCase();
    const cached = this.digests.get(key);
    if (cached && cached.expiresAt > Date.now()) {
      return cached.value;
    }
    const host = new URL(baseUrl).hostname;
    const token = await this.auth.getSharePointAccessToken(host, true);
    const response = await fetch(`${trimSlash(baseUrl)}/_api/contextinfo`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json;odata=nometadata'
      }
    });
    const json = (await response.json()) as { FormDigestValue?: string; FormDigestTimeoutSeconds?: number };
    if (!response.ok || !json.FormDigestValue) {
      throw new Error('Unable to get a SharePoint form digest.');
    }
    this.digests.set(key, {
      value: json.FormDigestValue,
      expiresAt: Date.now() + Math.max((json.FormDigestTimeoutSeconds || 1800) - 60, 60) * 1000
    });
    return json.FormDigestValue;
  }
}

async function graphGet<T>(token: string, path: string): Promise<T> {
  return graphSend<T>(token, path, { method: 'GET' });
}

async function graphSend<T>(token: string, path: string, init: RequestInit): Promise<T> {
  const response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
    ...init,
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      ...(init.headers || {})
    }
  });
  if (response.status === 204) {
    return {} as T;
  }
  const text = await response.text();
  if (!response.ok) {
    throw new Error(parseSpoError(text, response.status));
  }
  return (text ? JSON.parse(text) : {}) as T;
}

function mapPerson(user: Record<string, unknown>): SiteAdminPerson {
  return {
    id: user.Id !== undefined ? String(user.Id) : undefined,
    loginName: String(user.LoginName || user.loginName || ''),
    name: String(user.Title || user.Name || user.name || user.LoginName || 'User'),
    email: user.Email || user.UserPrincipalName ? String(user.Email || user.UserPrincipalName) : undefined
  };
}

function mapGraphPerson(user: Record<string, unknown>): SiteAdminPerson {
  return {
    id: user.id ? String(user.id) : undefined,
    loginName: String(user.userPrincipalName || user.mail || ''),
    name: String(user.displayName || user.userPrincipalName || 'User'),
    email: user.mail || user.userPrincipalName ? String(user.mail || user.userPrincipalName) : undefined
  };
}

function guidOf(value: unknown): string | undefined {
  if (!value) {
    return undefined;
  }
  const match = String(value).match(/[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}/);
  const guid = match?.[0]?.toLowerCase();
  return guid && guid !== EMPTY_GUID ? guid : undefined;
}

function numberOf(value: unknown): number | undefined {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function boolOf(value: unknown): boolean | undefined {
  if (typeof value === 'boolean') {
    return value;
  }
  if (value === 'true' || value === 'True') {
    return true;
  }
  if (value === 'false' || value === 'False') {
    return false;
  }
  return undefined;
}

function bytesToMb(value: unknown): number | undefined {
  const parsed = Number(value);
  if (!Number.isFinite(parsed)) {
    return undefined;
  }
  return parsed > 10_000_000 ? Math.round(parsed / (1024 * 1024)) : parsed;
}

function isDenyScripts(value: unknown): boolean {
  return value === true || value === 1 || value === '1' || value === 'Enabled' || value === 'True';
}

function normalizeLockState(value: unknown): string {
  const raw = String(value || 'Unlock');
  if (/noaccess/i.test(raw)) return 'NoAccess';
  if (/readonly/i.test(raw)) return 'ReadOnly';
  if (/noadditions/i.test(raw)) return 'NoAdditions';
  return 'Unlock';
}

function normalizeSharing(value: unknown): string {
  const map: Record<string, string> = {
    '0': 'Disabled',
    '1': 'ExistingExternalUserSharingOnly',
    '2': 'ExternalUserSharingOnly',
    '3': 'ExternalUserAndGuestSharing',
    Disabled: 'Disabled',
    ExistingExternalUserSharingOnly: 'ExistingExternalUserSharingOnly',
    ExternalUserSharingOnly: 'ExternalUserSharingOnly',
    ExternalUserAndGuestSharing: 'ExternalUserAndGuestSharing'
  };
  return map[String(value)] || String(value || 'Disabled');
}

function normalizeDomainMode(value: unknown): string {
  const map: Record<string, string> = {
    '0': 'None',
    '1': 'AllowList',
    '2': 'BlockList',
    None: 'None',
    AllowList: 'AllowList',
    BlockList: 'BlockList'
  };
  return map[String(value)] || 'None';
}

function normalizeLinkType(value: unknown): string {
  const map: Record<string, string> = {
    '0': 'None',
    '1': 'AnonymousAccess',
    '2': 'Internal',
    '3': 'Direct',
    None: 'None',
    AnonymousAccess: 'AnonymousAccess',
    Internal: 'Internal',
    Direct: 'Direct',
    Anyone: 'AnonymousAccess',
    Organization: 'Internal',
    SpecificPeople: 'Direct'
  };
  return map[String(value)] || 'None';
}

function resolveTargetUrl(currentUrl: string, input: string): string {
  const value = input.trim();
  if (/^https?:\/\//i.test(value)) {
    return trimSlash(value);
  }
  const current = new URL(currentUrl);
  if (value.startsWith('/')) {
    return trimSlash(`${current.origin}${value}`);
  }
  const parts = current.pathname.replace(/\/+$/, '').split('/');
  parts[parts.length - 1] = value.replace(/^\/+|\/+$/g, '');
  return trimSlash(`${current.origin}${parts.join('/')}`);
}

function isRootSite(siteUrl: string, hostname: string): boolean {
  try {
    const parsed = new URL(siteUrl);
    return parsed.hostname.toLowerCase() === hostname.toLowerCase() && (parsed.pathname === '/' || parsed.pathname === '');
  } catch {
    return false;
  }
}

function trimSlash(value: string): string {
  return value.replace(/\/+$/, '');
}

function escapeXml(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function parseSpoError(text: string, status: number): string {
  try {
    const json = JSON.parse(text) as {
      error?: { message?: string | { value?: string } };
      'odata.error'?: { message?: { value?: string } };
      error_description?: string;
    };
    const message = json.error?.message;
    if (typeof message === 'string') {
      return message;
    }
    return message?.value || json['odata.error']?.message?.value || json.error_description || `SharePoint request failed (${status})`;
  } catch {
    return text || `SharePoint request failed (${status})`;
  }
}
