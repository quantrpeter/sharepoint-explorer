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
  let selectedId = state.selectedFileId || (model.file && model.file.id);
  let splitRatio = typeof persisted.splitRatio === 'number' ? persisted.splitRatio : 0.34;

  const app = document.getElementById('app');
  window.addEventListener('message', (event) => {
    if (event.data && event.data.type === 'previewLoading') {
      showPreviewLoading();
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
    app.appendChild(renderToolbar());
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
    const header = el('div', 'header');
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

  function renderSite() {
    const wrap = document.createElement('div');
    wrap.style.overflow = 'auto';
    wrap.style.flex = '1';
    if (model.site.description) {
      const intro = el('div', 'empty');
      intro.textContent = model.site.description;
      wrap.appendChild(intro);
    }
    addCards(wrap, 'Subsites', model.subsites || [], 'site');
    addCards(wrap, 'Lists', model.lists || [], 'list');
    addCards(wrap, 'Document Libraries', model.libraries || [], 'library');
    addCards(wrap, 'Pages', model.pages || [], 'pageLibrary');
    return wrap;
  }

  function addCards(wrap, title, items, kind) {
    if (!items.length) {
      return;
    }
    const heading = el('div', 'section-title');
    heading.textContent = title;
    wrap.appendChild(heading);
    const cards = el('div', 'cards');
    items.forEach((item) => {
      const card = el('div', 'card');
      const name = document.createElement('h3');
      name.textContent = item.displayName || item.name;
      const detail = document.createElement('p');
      detail.textContent = item.url || item.webUrl || item.description || '';
      card.appendChild(name);
      card.appendChild(detail);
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
