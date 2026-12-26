(function () {
  const vscode = acquireVsCodeApi();
  const state = window.__SPE_STATE__ || {};
  const model = state.model;
  const icons = state.icons || {};
  const persisted = vscode.getState() || {};
  let query = state.query || '';
  let showSettings = Boolean(state.showSettings);
  let hasMore = Boolean(state.hasMore);
  let loadingMore = false;
  let searchTimer;
  let tab = 'preview';
  let siteTab = state.siteTab || persisted.siteTab || 'contents';
  let selectedId = state.selectedFileId || (model.file && model.file.id);
  let splitRatio = typeof persisted.splitRatio === 'number' ? persisted.splitRatio : 0.34;

  const app = document.getElementById('app');
  window.addEventListener('message', (event) => {
    if (event.data && event.data.type === 'previewLoading') {
      showPreviewLoading();
    }
    if (event.data && event.data.type === 'tabLoading') {
      showTabLoading(event.data.label);
    }
    if (event.data && event.data.type === 'listPage') {
      model.listItems = event.data.items || [];
      hasMore = Boolean(event.data.nextLink);
      loadingMore = false;
      const wrap = app.querySelector('.table-wrap');
      const scrollTop = wrap ? wrap.scrollTop : 0;
      render();
      const nextWrap = app.querySelector('.table-wrap');
      if (nextWrap) {
        nextWrap.scrollTop = scrollTop;
      }
    }
  });
  render();

  function render() {
    app.innerHTML = '';
    app.appendChild(renderCrumbs());
    app.appendChild(renderHeader());
    if (model.site) {
      app.appendChild(renderSiteTabs());
    } else {
      app.appendChild(renderToolbar());
    }
    app.appendChild(renderMain());
    applySplit();
  }

  function renderCrumbs() {
    const nav = el('div', 'crumbs');
    (model.breadcrumbs || []).forEach((crumb, index) => {
      if (index) {
        nav.appendChild(document.createTextNode('›'));
      }
      const button = document.createElement('button');
      button.textContent = crumb.label;
      button.addEventListener('click', () => {
        vscode.postMessage({ type: 'openBreadcrumb', payload: { asset: JSON.stringify(crumb.asset) } });
      });
      nav.appendChild(button);
    });
    return nav;
  }

  function renderHeader() {
    const header = el('div', model.site ? 'header no-toolbar' : 'header');
    const icon = el('div', 'header-icon');
    const iconSrc = iconForKind(model.asset.kind, model.file && model.file.name);
    if (iconSrc) {
      const image = document.createElement('img');
      image.src = iconSrc;
      image.alt = '';
      icon.appendChild(image);
    }
    const text = document.createElement('div');
    const title = document.createElement('h1');
    title.textContent = model.title;
    const meta = el('div', 'meta');
    meta.appendChild(span(model.subtitle));
    if (model.listItems) {
      const count = typeof model.itemCount === 'number' ? model.itemCount : model.listItems.length;
      meta.appendChild(span('|'));
      meta.appendChild(span(count + (count === 1 ? ' item' : ' items')));
    }
    if (model.asset.pathLabels && model.asset.pathLabels.length) {
      meta.appendChild(span('|'));
      meta.appendChild(span(model.asset.pathLabels.slice(1).join('/') || model.asset.pathLabels.join('/')));
    }
    if (model.webUrl) {
      meta.appendChild(span('|'));
      const link = document.createElement('a');
      link.href = '#';
      link.textContent = model.webUrl;
      link.style.color = 'var(--spe-link)';
      link.addEventListener('click', (event) => {
        event.preventDefault();
        vscode.postMessage({ type: 'openInBrowser', payload: { url: model.webUrl } });
      });
      meta.appendChild(link);
      const copy = el('button', 'copy');
      copy.textContent = 'Copy';
      copy.addEventListener('click', () => vscode.postMessage({ type: 'copyLink', payload: { url: model.webUrl } }));
      meta.appendChild(copy);
    }
    text.appendChild(title);
    text.appendChild(meta);
    header.appendChild(icon);
    header.appendChild(text);
    return header;
  }

  function renderToolbar() {
    const bar = el('div', 'toolbar');
    if (model.items) {
      bar.appendChild(button('Upload', 'primary', () => vscode.postMessage({ type: 'upload' })));
      bar.appendChild(button('New', '', () => vscode.postMessage({ type: 'newItem' })));
    } else if (model.listItems) {
      bar.appendChild(button('New', 'primary', () => vscode.postMessage({ type: 'newItem' })));
    }
    if (model.asset.listId && (model.asset.kind === 'list' || model.asset.kind === 'library' || model.asset.kind === 'pageLibrary')) {
      bar.appendChild(button(showSettings ? 'Items' : 'Settings', '', () => {
        vscode.postMessage({ type: showSettings ? 'hideSettings' : 'showSettings' });
      }));
    }
    if (!model.listItems) {
      bar.appendChild(button('Download', '', () => vscode.postMessage({ type: 'download', payload: { id: selectedId || '' } })));
    }
    bar.appendChild(button('Sync', '', () => vscode.postMessage({ type: 'refresh' })));
    if (!model.listItems) {
      bar.appendChild(button('Open in Browser', '', () => vscode.postMessage({ type: 'openInBrowser', payload: { url: model.webUrl || '' } })));
    }
    bar.appendChild(button('Copy Link', '', () => vscode.postMessage({ type: 'copyLink', payload: { url: model.webUrl || '' } })));
    bar.appendChild(el('div', 'spacer'));
    if (model.items || model.listItems) {
      const search = document.createElement('input');
      search.className = 'search';
      search.placeholder = 'Search in ' + model.title;
      search.value = query;
      search.addEventListener('input', () => {
        query = search.value;
        if (model.listItems) {
          clearTimeout(searchTimer);
          searchTimer = setTimeout(() => {
            vscode.postMessage({ type: 'search', payload: { query: query } });
          }, 350);
          return;
        }
        render();
        const next = app.querySelector('.search');
        if (next) {
          next.focus();
          next.setSelectionRange(query.length, query.length);
        }
      });
      bar.appendChild(search);
    }
    return bar;
  }

  function renderMain() {
    const main = el('div', 'main');
    if (model.site) {
      main.appendChild(renderSite());
      return main;
    }
    if (showSettings && model.listSettings) {
      main.appendChild(renderListSettings(model.listSettings));
      return main;
    }
    if (model.listItems) {
      main.appendChild(renderSplit(renderList(), renderItemDetails()));
      return main;
    }
    if (model.items) {
      main.appendChild(renderSplit(renderLibrary(), renderPreviewShell(true)));
      return main;
    }
    if (model.file) {
      const preview = renderPreviewShell(true);
      preview.style.flex = '1';
      main.appendChild(preview);
      return main;
    }
    const empty = el('div', 'empty');
    empty.textContent = 'Nothing to display.';
    main.appendChild(empty);
    return main;
  }

  function renderSiteTabs() {
    const bar = el('div', 'site-tabs');
    [
      ['contents', 'Contents'],
      ['lifecycle', 'Lifecycle'],
      ['ownership', 'Ownership'],
      ['sharing', 'Sharing'],
      ['architecture', 'Architecture'],
      ['storage', 'Storage']
    ].forEach(([id, label]) => {
      const buttonEl = el('button', 'tab' + (siteTab === id ? ' active' : ''));
      buttonEl.textContent = label;
      buttonEl.addEventListener('click', () => {
        siteTab = id;
        bar.querySelectorAll('.tab').forEach((tabButton) => tabButton.classList.remove('active'));
        buttonEl.classList.add('active');
        vscode.setState(Object.assign({}, vscode.getState() || {}, { siteTab: siteTab }));
        showTabLoading(id === 'contents' ? 'Loading site…' : 'Loading site administration…');
        vscode.postMessage({ type: 'siteTab', payload: { tab: id } });
      });
      bar.appendChild(buttonEl);
    });
    return bar;
  }

  function renderSite() {
    const wrap = document.createElement('div');
    wrap.style.overflow = 'auto';
    wrap.style.flex = '1';
    if (siteTab !== 'contents') {
      wrap.appendChild(renderSiteAdmin());
      return wrap;
    }
    if (model.site.description) {
      const intro = el('div', 'empty');
      intro.textContent = model.site.description;
      wrap.appendChild(intro);
    }
    const actions = el('div', 'site-create');
    actions.appendChild(button('New list', 'primary', () => vscode.postMessage({ type: 'createList', payload: { template: 'genericList' } })));
    actions.appendChild(button('New document library', '', () => vscode.postMessage({ type: 'createList', payload: { template: 'documentLibrary' } })));
    wrap.appendChild(actions);
    addCards(wrap, 'Subsites', model.subsites || [], 'site');
    addCards(wrap, 'Lists', model.lists || [], 'list', true);
    addCards(wrap, 'Document Libraries', model.libraries || [], 'library', true);
    addCards(wrap, 'Pages', model.pages || [], 'pageLibrary');
    return wrap;
  }

  function renderSiteAdmin() {
    const wrap = el('div', 'admin');
    const admin = model.siteAdmin;
    if (!admin) {
      const loading = el('div', 'empty');
      loading.textContent = 'Loading site administration…';
      wrap.appendChild(loading);
      return wrap;
    }
    if (admin.warnings && admin.warnings.length) {
      const note = el('div', 'admin-warning');
      note.textContent = admin.warnings.join(' ');
      wrap.appendChild(note);
    }
    if (siteTab === 'lifecycle') {
      wrap.appendChild(adminSection('Create & Delete', renderCreateDelete(admin)));
      wrap.appendChild(adminSection('Restore & Purge', renderRestorePurge(admin)));
      wrap.appendChild(adminSection('Lock State', renderLockState(admin)));
      wrap.appendChild(adminSection('Site Swap', renderSiteSwap(admin)));
    } else if (siteTab === 'ownership') {
      wrap.appendChild(adminSection('Manage Site Admins', renderSiteAdmins(admin)));
      wrap.appendChild(adminSection('Microsoft 365 Group Sync', renderGroupSync(admin)));
    } else if (siteTab === 'sharing') {
      wrap.appendChild(adminSection('External Sharing', renderExternalSharing(admin)));
      wrap.appendChild(adminSection('Domain Restrictions', renderDomainRestrictions(admin)));
      wrap.appendChild(adminSection('Default Links', renderDefaultLinks(admin)));
      wrap.appendChild(adminSection('Sensitivity & Access', renderSensitivity(admin)));
    } else if (siteTab === 'architecture') {
      wrap.appendChild(adminSection('URL & Title', renderUrlTitle(admin)));
      wrap.appendChild(adminSection('Hub Sites', renderHubSites(admin)));
    } else if (siteTab === 'storage') {
      wrap.appendChild(adminSection('Storage Quotas', renderStorage(admin)));
      wrap.appendChild(adminSection('Custom Scripts', renderCustomScripts(admin)));
      wrap.appendChild(adminSection('App & API Management', renderApps(admin)));
    }
    return wrap;
  }

  function adminSection(title, body) {
    const section = el('div', 'admin-section');
    const heading = document.createElement('h2');
    heading.textContent = title;
    section.appendChild(heading);
    section.appendChild(body);
    return section;
  }

  function renderCreateDelete(admin) {
    const body = document.createElement('div');
    body.appendChild(help(admin.isSubsite
      ? 'Delete this subsite, or provision a new Team, Communication, or Classic site.'
      : 'Provision a Team site, Communication site, or Classic site, or delete this site collection.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Title', input('create-title', 'New site title')));
    form.appendChild(field('Type', select('create-type', [
      ['team', 'Team site'],
      ['communication', 'Communication site'],
      ['classic', 'Classic site']
    ], 'team')));
    form.appendChild(field('Alias or URL', input('create-url', 'alias or https://tenant.sharepoint.com/sites/name')));
    form.appendChild(field('Owner email', input('create-owner', 'Required for classic sites')));
    form.appendChild(button('Create site', 'primary', () => {
      const type = valueOf('create-type');
      const aliasOrUrl = valueOf('create-url');
      adminAction('createSite', {
        title: valueOf('create-title'),
        type: type,
        alias: aliasOrUrl,
        url: aliasOrUrl.indexOf('http') === 0 ? aliasOrUrl : '',
        owner: valueOf('create-owner'),
        isPublic: 'false'
      });
    }));
    body.appendChild(form);
    if (!admin.isRoot) {
      const danger = el('div', 'admin-form');
      danger.appendChild(button(admin.isSubsite ? 'Delete this subsite' : 'Delete this site', '', () => adminAction('deleteSite', {
        url: admin.siteUrl,
        permanent: 'false',
        subsite: admin.isSubsite ? 'true' : 'false'
      })));
      if (!admin.isSubsite) {
        danger.appendChild(button('Delete and purge', '', () => adminAction('deleteSite', { url: admin.siteUrl, permanent: 'true', subsite: 'false' })));
      }
      body.appendChild(danger);
    }
    return body;
  }

  function renderRestorePurge(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Restore deleted sites from the Admin Center recycle bin within 93 days, or permanently purge them.'));
    if (!admin.deletedSites.length) {
      body.appendChild(help('No deleted sites were returned.'));
      return body;
    }
    admin.deletedSites.forEach((site) => {
      const row = el('div', 'admin-row');
      const text = document.createElement('div');
      text.innerHTML = '<strong>' + escapeHtml(site.title) + '</strong><div class="muted">' + escapeHtml(site.url) + '</div>';
      row.appendChild(text);
      row.appendChild(button('Restore', '', () => adminAction('restoreSite', { url: site.url })));
      row.appendChild(button('Purge', '', () => adminAction('purgeSite', { url: site.url })));
      body.appendChild(row);
    });
    return body;
  }

  function renderLockState(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Change the site lock state for maintenance, archiving, or compliance.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Lock state', select('lock-state', [
      ['Unlock', 'Unlocked'],
      ['ReadOnly', 'Read-only'],
      ['NoAccess', 'No access'],
      ['NoAdditions', 'No additions']
    ], admin.lockState || 'Unlock')));
    form.appendChild(button('Apply lock state', 'primary', () => adminAction('setLockState', { lockState: valueOf('lock-state') })));
    body.appendChild(form);
    return body;
  }

  function renderSiteSwap(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Replace the tenant root site with another modern site. The current root site is archived at the URL you provide.'));
    if (!admin.isRoot) {
      body.appendChild(help('Open the tenant root site to run a site swap.'));
      return body;
    }
    const form = el('div', 'admin-form');
    form.appendChild(field('Source site URL', input('swap-source', 'https://tenant.sharepoint.com/sites/newroot')));
    form.appendChild(field('Archive URL', input('swap-archive', 'https://tenant.sharepoint.com/sites/archive-root')));
    form.appendChild(button('Swap root site', 'primary', () => adminAction('swapRootSite', {
      sourceUrl: valueOf('swap-source'),
      archiveUrl: valueOf('swap-archive')
    })));
    body.appendChild(form);
    return body;
  }

  function renderSiteAdmins(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Assign, change, or remove site collection administrators.'));
    admin.admins.forEach((person) => {
      const row = el('div', 'admin-row');
      row.appendChild(span(person.name + (person.email ? ' · ' + person.email : '')));
      row.appendChild(button('Remove', '', () => adminAction('removeAdmin', { login: person.loginName || person.email || '' })));
      body.appendChild(row);
    });
    const form = el('div', 'admin-form');
    form.appendChild(field('User email', input('admin-email', 'user@contoso.com')));
    form.appendChild(button('Add administrator', 'primary', () => adminAction('addAdmin', { login: valueOf('admin-email') })));
    body.appendChild(form);
    return body;
  }

  function renderGroupSync(admin) {
    const body = document.createElement('div');
    if (!admin.groupId) {
      body.appendChild(help('This site is not connected to a Microsoft 365 group.'));
      return body;
    }
    body.appendChild(help('Add or remove owners and members for this Microsoft 365 group-connected site.'));
    body.appendChild(personList('Owners', admin.groupOwners, 'removeGroupOwner', admin.groupId));
    body.appendChild(personList('Members', admin.groupMembers, 'removeGroupMember', admin.groupId));
    const form = el('div', 'admin-form');
    form.appendChild(field('User email', input('group-email', 'user@contoso.com')));
    form.appendChild(button('Add owner', '', () => adminAction('addGroupOwner', { groupId: admin.groupId, email: valueOf('group-email') })));
    form.appendChild(button('Add member', 'primary', () => adminAction('addGroupMember', { groupId: admin.groupId, email: valueOf('group-email') })));
    body.appendChild(form);
    return body;
  }

  function personList(title, people, action, groupId) {
    const wrap = document.createElement('div');
    const heading = el('div', 'section-title');
    heading.textContent = title;
    wrap.appendChild(heading);
    (people || []).forEach((person) => {
      const row = el('div', 'admin-row');
      row.appendChild(span(person.name + (person.email ? ' · ' + person.email : '')));
      row.appendChild(button('Remove', '', () => adminAction(action, { groupId: groupId, userId: person.id || '' })));
      wrap.appendChild(row);
    });
    return wrap;
  }

  function renderExternalSharing(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Override tenant defaults with a site-specific sharing level.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('External sharing', select('share-capability', [
      ['ExternalUserAndGuestSharing', 'Anyone'],
      ['ExternalUserSharingOnly', 'New and existing guests'],
      ['ExistingExternalUserSharingOnly', 'Existing guests'],
      ['Disabled', 'Only people in your organization']
    ], admin.sharingCapability)));
    form.appendChild(checkbox('share-email', 'Allow sharing by email', admin.shareByEmailEnabled));
    form.appendChild(checkbox('share-owners', 'Only owners can share', admin.disableSharingForNonOwners));
    form.appendChild(button('Save sharing', 'primary', () => adminAction('setSharing', {
      sharingCapability: valueOf('share-capability'),
      shareByEmailEnabled: checkedOf('share-email') ? 'true' : 'false',
      disableSharingForNonOwners: checkedOf('share-owners') ? 'true' : 'false'
    })));
    body.appendChild(form);
    return body;
  }

  function renderDomainRestrictions(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Allow or block external sharing with specific email domains for this site.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Restriction mode', select('domain-mode', [
      ['None', 'No domain restrictions'],
      ['AllowList', 'Allow only these domains'],
      ['BlockList', 'Block these domains']
    ], admin.sharingDomainRestrictionMode || 'None')));
    form.appendChild(field('Allowed domains', input('domain-allowed', 'contoso.com fabrikam.com', admin.sharingAllowedDomainList)));
    form.appendChild(field('Blocked domains', input('domain-blocked', 'example.com', admin.sharingBlockedDomainList)));
    form.appendChild(button('Save domain restrictions', 'primary', () => adminAction('setDomainRestrictions', {
      mode: valueOf('domain-mode'),
      allowed: valueOf('domain-allowed'),
      blocked: valueOf('domain-blocked')
    })));
    body.appendChild(form);
    return body;
  }

  function renderDefaultLinks(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Configure the default sharing link type, permission, and expiration.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Default link type', select('link-type', [
      ['None', 'Tenant default'],
      ['Direct', 'Specific people'],
      ['Internal', 'People in your organization'],
      ['AnonymousAccess', 'Anyone']
    ], admin.defaultSharingLinkType || 'None')));
    form.appendChild(field('Default permission', select('link-permission', [
      ['None', 'Tenant default'],
      ['View', 'View'],
      ['Edit', 'Edit']
    ], admin.defaultLinkPermission || 'None')));
    form.appendChild(field('Expiration days', input('link-expire', '0 for tenant default', admin.sharingLinkExpirationDays || '')));
    form.appendChild(button('Save default links', 'primary', () => adminAction('setDefaultLinks', {
      linkType: valueOf('link-type'),
      permission: valueOf('link-permission'),
      expirationDays: valueOf('link-expire')
    })));
    body.appendChild(form);
    return body;
  }

  function renderSensitivity(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Apply a sensitivity label, set a conditional access policy, and restrict site access to security groups.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Sensitivity label ID', input('label-id', 'GUID of the Microsoft Purview label', admin.sensitivityLabel || '')));
    form.appendChild(field('Conditional access', select('ca-policy', [
      ['AllowFullAccess', 'Allow full access'],
      ['AllowLimitedAccess', 'Allow limited, web-only access'],
      ['BlockAccess', 'Block access'],
      ['AuthenticationContext', 'Use authentication context']
    ], admin.conditionalAccessPolicy || 'AllowFullAccess')));
    form.appendChild(checkbox('restricted-access', 'Restrict access to selected security groups', admin.restrictedAccessControl));
    form.appendChild(button('Save access settings', 'primary', () => adminAction('setSensitivityAccess', {
      sensitivityLabel: valueOf('label-id'),
      conditionalAccessPolicy: valueOf('ca-policy'),
      restrictedAccessControl: checkedOf('restricted-access') ? 'true' : 'false'
    })));
    body.appendChild(form);
    return body;
  }

  function renderUrlTitle(admin) {
    const body = document.createElement('div');
    body.appendChild(help(admin.isSubsite
      ? 'Change this subsite URL or title. Enter a full URL or just the last path segment, for example blue2.'
      : 'Change this site URL or title. SharePoint redirects the old address after a site collection rename.'));
    const form = el('div', 'admin-form');
    form.appendChild(field('Title', input('site-title', 'Site title', usableTitle(admin.title, model.title))));
    const currentUrl = input('site-current-url', admin.siteUrl, admin.siteUrl);
    currentUrl.readOnly = true;
    currentUrl.setAttribute('aria-readonly', 'true');
    form.appendChild(field('Current URL', currentUrl));
    form.appendChild(field('New URL', input('site-url', 'https://tenant.sharepoint.com/blue2 or blue2', '')));
    form.appendChild(button('Change site URL', 'primary', () => {
      const newUrl = valueOf('site-url').trim();
      const newTitle = valueOf('site-title').trim();
      if (!newUrl && !newTitle) {
        return;
      }
      adminAction('renameSite', {
        newTitle: newTitle,
        newUrl: newUrl,
        currentUrl: admin.siteUrl
      });
    }));
    body.appendChild(form);
    return body;
  }

  function renderHubSites(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Register or unregister this site as a hub, or associate it with an existing hub.'));
    body.appendChild(help(admin.isHubSite ? 'This site is a hub site.' : (admin.hubSiteId ? 'This site is associated with a hub.' : 'This site is not a hub and is not associated with a hub.')));
    const actions = el('div', 'admin-form');
    if (admin.isHubSite) {
      actions.appendChild(button('Unregister hub site', '', () => adminAction('unregisterHub', {})));
    } else {
      actions.appendChild(button('Register as hub site', 'primary', () => adminAction('registerHub', {})));
    }
    if (admin.hubSiteId && !admin.isHubSite) {
      actions.appendChild(button('Leave hub', '', () => adminAction('leaveHub', {})));
    }
    body.appendChild(actions);
    if (!admin.isHubSite && admin.hubSites.length) {
      const form = el('div', 'admin-form');
      form.appendChild(field('Hub site', select('hub-id', admin.hubSites.map((hub) => [hub.id, hub.title + ' · ' + hub.url]), admin.hubSiteId || admin.hubSites[0].id)));
      form.appendChild(button('Associate with hub', 'primary', () => adminAction('joinHub', { hubSiteId: valueOf('hub-id') })));
      body.appendChild(form);
    }
    return body;
  }

  function renderStorage(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Monitor storage consumption and set custom storage limits when tenant storage management is Manual.'));
    body.appendChild(help('Used: ' + (admin.storageUsageMb != null ? admin.storageUsageMb + ' MB' : 'unknown')));
    const form = el('div', 'admin-form');
    form.appendChild(field('Quota MB', input('quota-mb', '1024', admin.storageQuotaMb || '')));
    form.appendChild(field('Warning MB', input('warning-mb', '900', admin.storageWarningMb || '')));
    form.appendChild(button('Save storage quotas', 'primary', () => adminAction('setStorage', {
      quotaMb: valueOf('quota-mb'),
      warningMb: valueOf('warning-mb')
    })));
    body.appendChild(form);
    return body;
  }

  function renderCustomScripts(admin) {
    const body = document.createElement('div');
    body.appendChild(help('Enable or disable custom scripts (DenyAddAndCustomizePages) on this site.'));
    const form = el('div', 'admin-form');
    form.appendChild(checkbox('custom-scripts', 'Allow custom scripts', admin.customScriptsEnabled));
    form.appendChild(button('Save custom script setting', 'primary', () => adminAction('setCustomScripts', {
      enabled: checkedOf('custom-scripts') ? 'true' : 'false'
    })));
    body.appendChild(form);
    return body;
  }

  function renderApps(admin) {
    const body = document.createElement('div');
    body.appendChild(help(admin.hasAppCatalog
      ? 'This site collection already has an app catalog. Apps deployed there stay in this site collection only.'
      : 'Set up an app catalog for this site collection only. Apps deployed there are not published tenant-wide.'));
    if (admin.isSubsite) {
      body.appendChild(help('SharePoint app catalogs are enabled on the parent site collection' + (admin.siteCollectionUrl ? ' (' + admin.siteCollectionUrl + ')' : '') + ', not on a single subsite.'));
    }
    if (!admin.apps.length) {
      body.appendChild(help('No site apps were returned.'));
    }
    admin.apps.forEach((appInfo) => {
      const row = el('div', 'admin-row');
      row.appendChild(span(appInfo.title));
      body.appendChild(row);
    });
    const form = el('div', 'admin-form');
    form.appendChild(button(admin.hasAppCatalog ? 'App catalog is enabled' : 'Set up app catalog for this site', 'primary', () => adminAction('enableAppCatalog', {})));
    form.appendChild(button('Open API access page', '', () => vscode.postMessage({
      type: 'openInBrowser',
      payload: { url: admin.siteUrl.replace(/\/$/, '') + '/_layouts/15/online/AdminHome.aspx#/webApiPermissionManagement' }
    })));
    body.appendChild(form);
    return body;
  }

  function adminAction(action, payload) {
    if (!needsAdminConfirm(action)) {
      showTabLoading('Loading site administration…');
    }
    vscode.postMessage({ type: 'siteAdminAction', payload: Object.assign({ action: action }, payload || {}) });
  }

  function needsAdminConfirm(action) {
    return ['deleteSite', 'purgeSite', 'swapRootSite', 'renameSite', 'unregisterHub', 'removeAdmin'].indexOf(action) >= 0;
  }

  function field(label, control) {
    const wrap = el('label', 'admin-field');
    const caption = document.createElement('span');
    caption.textContent = label;
    wrap.appendChild(caption);
    wrap.appendChild(control);
    return wrap;
  }

  function usableTitle() {
    for (let i = 0; i < arguments.length; i++) {
      const value = String(arguments[i] || '').trim();
      if (value && value !== '.' && value !== '/') {
        return value;
      }
    }
    return '';
  }

  function input(id, placeholder, value) {
    const node = document.createElement('input');
    node.id = id;
    node.className = 'search';
    node.placeholder = placeholder || '';
    if (value !== undefined && value !== null) {
      node.value = String(value);
    }
    return node;
  }

  function select(id, options, value) {
    const node = document.createElement('select');
    node.id = id;
    node.className = 'search';
    options.forEach((option) => {
      const item = document.createElement('option');
      item.value = option[0];
      item.textContent = option[1];
      if (String(value) === String(option[0])) {
        item.selected = true;
      }
      node.appendChild(item);
    });
    return node;
  }

  function checkbox(id, label, checked) {
    const wrap = el('label', 'admin-check');
    const node = document.createElement('input');
    node.type = 'checkbox';
    node.id = id;
    node.checked = Boolean(checked);
    wrap.appendChild(node);
    wrap.appendChild(span(label));
    return wrap;
  }

  function help(text) {
    const node = el('p', 'admin-help');
    node.textContent = text;
    return node;
  }

  function valueOf(id) {
    const node = document.getElementById(id);
    return node ? node.value : '';
  }

  function checkedOf(id) {
    const node = document.getElementById(id);
    return Boolean(node && node.checked);
  }

  function addCards(wrap, title, items, kind, showEmpty) {
    if (!items.length && !showEmpty) {
      return;
    }
    const heading = el('div', 'section-title');
    heading.textContent = title;
    wrap.appendChild(heading);
    if (!items.length) {
      const empty = el('div', 'empty');
      empty.textContent = title === 'Document Libraries' ? 'No document libraries yet.' : 'No lists yet.';
      wrap.appendChild(empty);
      return;
    }
    const cards = el('div', 'cards');
    items.forEach((item) => {
      const card = el('div', 'card');
      const iconSrc = iconForKind(kind);
      if (iconSrc) {
        const icon = el('div', 'card-icon');
        const image = document.createElement('img');
        image.src = iconSrc;
        image.alt = '';
        icon.appendChild(image);
        card.appendChild(icon);
      }
      const text = el('div', 'card-text');
      const name = document.createElement('h3');
      name.textContent = item.displayName || item.name;
      const detail = document.createElement('p');
      detail.textContent = cardDetail(item);
      text.appendChild(name);
      text.appendChild(detail);
      card.appendChild(text);
      card.addEventListener('click', () => {
        vscode.postMessage({
          type: 'openItem',
          payload: { id: item.id, kind: kind, name: item.displayName || item.name, webUrl: item.url || item.webUrl || '' }
        });
      });
      cards.appendChild(card);
    });
    wrap.appendChild(cards);
  }

  function renderLibrary() {
    const wrap = el('div', 'table-wrap');
    const items = (model.items || []).filter((item) => !query || item.name.toLowerCase().includes(query));
    if (!items.length) {
      const empty = el('div', 'empty');
      empty.textContent = query ? 'No matching files.' : 'This folder is empty.';
      wrap.appendChild(empty);
      return wrap;
    }
    const table = document.createElement('table');
    table.innerHTML = '<thead><tr><th></th><th>Name</th><th>Modified</th><th>Modified By</th><th>Size</th><th>Content Type</th></tr></thead>';
    const body = document.createElement('tbody');
    items.forEach((item) => {
      const row = document.createElement('tr');
      if (item.id === selectedId) {
        row.className = 'selected';
      }
      row.innerHTML =
        '<td><input type="checkbox" /></td>' +
        '<td class="name-cell"><span class="file-icon">' + fileGlyph(item) + '</span>' + escapeHtml(item.name) + '</td>' +
        '<td>' + escapeHtml(formatDate(item.modified)) + '</td>' +
        '<td>' + escapeHtml(item.modifiedBy || '—') + '</td>' +
        '<td>' + escapeHtml(item.isFolder ? '—' : formatBytes(item.size)) + '</td>' +
        '<td>' + escapeHtml(item.contentType || (item.isFolder ? 'Folder' : 'File')) + '</td>';
      row.addEventListener('click', (event) => {
        if (event.target && event.target.type === 'checkbox') {
          return;
        }
        if (!item.isFolder) {
          body.querySelectorAll('tr.selected').forEach((selectedRow) => selectedRow.classList.remove('selected'));
          row.classList.add('selected');
        }
        vscode.postMessage({
          type: item.isFolder ? 'openItem' : 'selectFile',
          payload: { id: item.id, kind: item.isFolder ? 'folder' : 'file', name: item.name, webUrl: item.webUrl || '' }
        });
      });
      row.addEventListener('dblclick', () => {
        vscode.postMessage({
          type: 'openItem',
          payload: { id: item.id, kind: item.isFolder ? 'folder' : 'file', name: item.name, webUrl: item.webUrl || '' }
        });
      });
      body.appendChild(row);
    });
    table.appendChild(body);
    wrap.appendChild(table);
    return wrap;
  }

  function renderList() {
    const wrap = el('div', 'table-wrap');
    const columns = model.listColumns || ['Title'];
    const items = model.listItems || [];
    if (!items.length) {
      const empty = el('div', 'empty');
      empty.textContent = query ? 'No matching items.' : 'This list is empty.';
      wrap.appendChild(empty);
      return wrap;
    }
    const table = document.createElement('table');
    const head = document.createElement('thead');
    const headRow = document.createElement('tr');
    columns.forEach((column) => {
      const th = document.createElement('th');
      th.textContent = column;
      headRow.appendChild(th);
    });
    head.appendChild(headRow);
    table.appendChild(head);
    const body = document.createElement('tbody');
    items.forEach((item) => {
      const row = document.createElement('tr');
      columns.forEach((column) => {
        const td = document.createElement('td');
        td.textContent = item.fields[column] || (column === 'Title' ? item.title : '—');
        row.appendChild(td);
      });
      if (item.id === selectedId) {
        row.className = 'selected';
      }
      row.addEventListener('click', () => {
        body.querySelectorAll('tr.selected').forEach((selectedRow) => selectedRow.classList.remove('selected'));
        row.classList.add('selected');
        vscode.postMessage({
          type: 'selectListItem',
          payload: { id: item.id, name: item.title || '', webUrl: item.webUrl || '' }
        });
      });
      body.appendChild(row);
    });
    table.appendChild(body);
    wrap.appendChild(table);
    if (hasMore) {
      const more = el('div', 'load-more');
      more.textContent = loadingMore ? 'Loading…' : 'Scroll to load more';
      wrap.appendChild(more);
    }
    wrap.addEventListener('scroll', () => {
      if (!hasMore || loadingMore) {
        return;
      }
      if (wrap.scrollTop + wrap.clientHeight >= wrap.scrollHeight - 40) {
        loadingMore = true;
        const more = wrap.querySelector('.load-more');
        if (more) {
          more.textContent = 'Loading…';
        }
        vscode.postMessage({ type: 'loadMore' });
      }
    });
    return wrap;
  }

  function renderListSettings(settings) {
    const wrap = el('div', 'settings');
    const heading = el('div', 'section-title');
    heading.textContent = 'List settings';
    wrap.appendChild(heading);
    wrap.appendChild(renderPropertyTable(settings.settings || {}));

    const permissionsHeading = el('div', 'section-title');
    permissionsHeading.textContent = 'Permissions';
    wrap.appendChild(permissionsHeading);
    if (settings.permissionError) {
      const note = el('div', 'empty');
      note.textContent = settings.permissionError;
      wrap.appendChild(note);
    } else if (!settings.permissions || !settings.permissions.length) {
      const note = el('div', 'empty');
      note.textContent = 'No unique permissions. This list inherits permissions from the site.';
      wrap.appendChild(note);
    } else {
      const table = document.createElement('table');
      table.innerHTML = '<thead><tr><th>Name</th><th>Type</th><th>Permission levels</th></tr></thead>';
      const body = document.createElement('tbody');
      settings.permissions.forEach((permission) => {
        const row = document.createElement('tr');
        row.innerHTML =
          '<td>' + escapeHtml(permission.principal) + '</td>' +
          '<td>' + escapeHtml(permission.type) + '</td>' +
          '<td>' + escapeHtml((permission.roles || []).join(', ') || '—') + '</td>';
        body.appendChild(row);
      });
      table.appendChild(body);
      wrap.appendChild(table);
    }
    return wrap;
  }

  function renderPropertyTable(properties, filter) {
    const list = document.createElement('dl');
    list.className = 'props';
    const needle = (filter || '').trim().toLowerCase();
    const entries = Object.entries(properties).filter(([key, value]) => {
      if (!needle) {
        return true;
      }
      return key.toLowerCase().includes(needle) || String(value || '').toLowerCase().includes(needle);
    });
    if (!entries.length) {
      const empty = el('div', 'empty');
      empty.textContent = 'No matching properties.';
      return empty;
    }
    entries.forEach(([key, value]) => {
      const dt = document.createElement('dt');
      dt.textContent = key;
      const dd = document.createElement('dd');
      dd.textContent = value || '—';
      list.appendChild(dt);
      list.appendChild(dd);
    });
    return list;
  }

  function renderItemDetails() {
    const preview = el('div', 'preview');
    const bar = el('div', 'preview-bar');
    const title = el('div', 'preview-title');
    title.textContent = selectedId ? 'Item properties' : 'Properties';
    bar.appendChild(title);
    if (selectedId) {
      const filter = document.createElement('input');
      filter.className = 'search property-filter';
      filter.placeholder = 'Filter properties';
      filter.addEventListener('input', () => {
        const body = preview.querySelector('.preview-body');
        if (!body) {
          return;
        }
        body.innerHTML = '';
        body.appendChild(renderPropertyTable(model.properties || {}, filter.value));
      });
      bar.appendChild(el('div', 'spacer'));
      bar.appendChild(filter);
    }
    preview.appendChild(bar);
    const body = el('div', 'preview-body');
    if (!selectedId) {
      const empty = el('div', 'empty');
      empty.textContent = 'Select an item to view its properties.';
      body.appendChild(empty);
    } else {
      body.appendChild(renderProperties());
    }
    preview.appendChild(body);
    return preview;
  }

  function renderPreviewShell(showFileActions) {
    const preview = el('div', 'preview');
    const bar = el('div', 'preview-bar');
    const tabs = el('div', 'tabs');
    ['preview', 'properties', 'versions'].forEach((name) => {
      const buttonEl = el('button', 'tab' + (tab === name ? ' active' : ''));
      buttonEl.textContent = name === 'preview' ? 'Preview' : name === 'properties' ? 'Properties' : 'Version History';
      buttonEl.addEventListener('click', () => {
        tab = name;
        render();
      });
      tabs.appendChild(buttonEl);
    });
    bar.appendChild(tabs);
    bar.appendChild(el('div', 'spacer'));
    if (showFileActions && model.file) {
      const title = el('div', 'preview-title');
      title.innerHTML = '<span class="file-icon">' + fileGlyph(model.file) + '</span>' + escapeHtml(model.file.name);
      bar.appendChild(title);
      bar.appendChild(button('Download', '', () => vscode.postMessage({ type: 'download', payload: { id: model.file.id } })));
      bar.appendChild(button('Open in Browser', '', () => vscode.postMessage({ type: 'openInBrowser', payload: { url: model.file.webUrl || model.webUrl || '' } })));
    }
    preview.appendChild(bar);
    const body = el('div', 'preview-body');
    if (tab === 'properties') {
      body.appendChild(renderProperties());
    } else if (tab === 'versions') {
      body.appendChild(renderVersions());
    } else {
      const previewNode = renderPreview();
      if (model.preview && (model.preview.kind === 'pdf' || model.preview.kind === 'office' || model.preview.previewUrl)) {
        body.classList.add('media');
      }
      body.appendChild(previewNode);
    }
    preview.appendChild(body);
    return preview;
  }

  function showTabLoading(label) {
    const main = app.querySelector('.main');
    if (!main) {
      return;
    }
    main.innerHTML = '';
    const loading = el('div', 'loading tab-loading');
    loading.innerHTML = '<div class="spinner" aria-hidden="true"></div><div>' + escapeHtml(label || 'Loading…') + '</div>';
    main.appendChild(loading);
  }

  function showPreviewLoading() {
    const body = app.querySelector('.preview-body');
    if (!body) {
      return;
    }
    body.classList.remove('media');
    body.innerHTML = '';
    const loading = el('div', 'loading preview-loading');
    loading.innerHTML = '<div class="spinner" aria-hidden="true"></div><div>Loading preview…</div>';
    body.appendChild(loading);
  }

  function renderPreview() {
    const preview = model.preview;
    if (!preview) {
      const empty = el('div', 'empty');
      empty.textContent = 'Select a file to preview it.';
      return empty;
    }
    if (preview.kind === 'image' && preview.dataUrl) {
      const img = document.createElement('img');
      img.src = preview.dataUrl;
      img.alt = model.file ? model.file.name : 'Preview';
      return img;
    }
    if (preview.kind === 'text') {
      const pre = document.createElement('pre');
      pre.textContent = preview.text || '';
      return pre;
    }
    if (preview.kind === 'html' && preview.html) {
      const holder = document.createElement('div');
      holder.innerHTML = preview.html;
      return holder;
    }
    if (preview.kind === 'pdf' && (preview.previewUrl || preview.dataUrl)) {
      const iframe = document.createElement('iframe');
      iframe.src = preview.previewUrl || preview.dataUrl;
      iframe.title = model.file ? model.file.name : 'PDF preview';
      return iframe;
    }
    if ((preview.kind === 'office' || preview.kind === 'html') && (preview.previewUrl || preview.dataUrl)) {
      const iframe = document.createElement('iframe');
      iframe.src = preview.previewUrl || preview.dataUrl;
      return iframe;
    }
    const empty = el('div', 'empty');
    empty.textContent = 'Preview is not available for this file. Download it or open it in the browser.';
    return empty;
  }

  function renderProperties() {
    return renderPropertyTable(model.properties || {});
  }

  function renderVersions() {
    const versions = model.versions || [];
    if (!versions.length) {
      const empty = el('div', 'empty');
      empty.textContent = 'No version history is available.';
      return empty;
    }
    const table = document.createElement('table');
    table.innerHTML = '<thead><tr><th>Version</th><th>Modified</th><th>Modified By</th><th>Size</th></tr></thead>';
    const body = document.createElement('tbody');
    versions.forEach((version) => {
      const row = document.createElement('tr');
      row.innerHTML =
        '<td>' + escapeHtml(version.id) + '</td>' +
        '<td>' + escapeHtml(formatDate(version.modified)) + '</td>' +
        '<td>' + escapeHtml(version.modifiedBy || '—') + '</td>' +
        '<td>' + escapeHtml(formatBytes(version.size)) + '</td>';
      body.appendChild(row);
    });
    table.appendChild(body);
    return table;
  }

  function renderSplit(topNode, bottomNode) {
    const split = el('div', 'split');
    const top = el('div', 'split-top');
    const splitter = el('div', 'splitter');
    const bottom = el('div', 'split-bottom');
    top.appendChild(topNode);
    bottom.appendChild(bottomNode);
    split.appendChild(top);
    split.appendChild(splitter);
    split.appendChild(bottom);
    splitter.addEventListener('mousedown', (event) => {
      event.preventDefault();
      splitter.classList.add('dragging');
      const onMove = (moveEvent) => {
        const rect = split.getBoundingClientRect();
        splitRatio = Math.min(0.82, Math.max(0.16, (moveEvent.clientY - rect.top) / rect.height));
        applySplit();
      };
      const onUp = () => {
        splitter.classList.remove('dragging');
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
        vscode.setState({ splitRatio: splitRatio });
      };
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    });
    return split;
  }

  function applySplit() {
    const top = app.querySelector('.split-top');
    if (top) {
      top.style.flex = '0 0 ' + Math.round(splitRatio * 1000) / 10 + '%';
    }
  }

  function button(label, extra, onClick) {
    const btn = el('button', 'btn' + (extra ? ' ' + extra : ''));
    btn.textContent = label;
    btn.addEventListener('click', onClick);
    return btn;
  }

  function el(tag, className) {
    const node = document.createElement(tag);
    if (className) {
      node.className = className;
    }
    return node;
  }

  function span(text) {
    const node = document.createElement('span');
    node.textContent = text;
    return node;
  }

  function cardDetail(item) {
    const raw = item.url || item.webUrl || '';
    if (raw) {
      return pathWithoutHost(raw);
    }
    return item.description || '';
  }

  function pathWithoutHost(url) {
    try {
      const parsed = new URL(url);
      const path = decodeURIComponent(parsed.pathname || '');
      return path && path !== '/' ? path : '';
    } catch {
      return String(url).replace(/^https?:\/\/[^/]+/i, '');
    }
  }

  function iconForKind(kind) {
    if (kind === 'list' || kind === 'listsFolder') {
      return icons.list;
    }
    if (kind === 'pageLibrary' || kind === 'pagesFolder') {
      return icons.page;
    }
    if (kind === 'folder' || kind === 'sitesFolder') {
      return icons.folder;
    }
    if (kind === 'site' || kind === 'connection') {
      return icons.site;
    }
    return icons.library;
  }

  function fileGlyph(item) {
    if (item.isFolder) {
      return '📁';
    }
    const ext = (item.name.split('.').pop() || '').toLowerCase();
    if (ext === 'docx' || ext === 'doc') return '📘';
    if (ext === 'xlsx' || ext === 'xls') return '📗';
    if (ext === 'pptx' || ext === 'ppt') return '📙';
    if (['png', 'jpg', 'jpeg', 'gif', 'svg', 'webp'].includes(ext)) return '🖼️';
    if (ext === 'pdf') return '📕';
    return '📄';
  }

  function formatBytes(size) {
    if (size === undefined || size === null) return '—';
    if (size < 1024) return size + ' B';
    if (size < 1024 * 1024) return Math.round(size / 1024) + ' KB';
    const mb = size / (1024 * 1024);
    return (mb >= 10 ? Math.round(mb) : mb.toFixed(1)) + ' MB';
  }

  function formatDate(value) {
    if (!value) return '—';
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return value;
    return date.toLocaleString(undefined, {
      month: 'short',
      day: 'numeric',
      year: 'numeric',
      hour: 'numeric',
      minute: '2-digit'
    });
  }

  function escapeHtml(value) {
    return String(value || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }
})();
