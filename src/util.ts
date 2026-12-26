export function usableName(...candidates: Array<string | undefined>): string | undefined {
  for (const candidate of candidates) {
    const value = candidate?.trim();
    if (value && value !== '.' && value !== '/') {
      return value;
    }
  }
  return undefined;
}

export function normalizeSharePointUrl(input: string): { url: string; hostname: string; sitePath: string } {
  let value = input.trim();
  if (!value) {
    throw new Error('Enter a SharePoint tenant name or URL.');
  }
  if (!/^https?:\/\//i.test(value)) {
    value = `https://${value}`;
  }

  const parsed = new URL(value);
  let hostname = parsed.hostname.toLowerCase();
  // Allow a tenant name such as "quantr" as shorthand for quantr.sharepoint.com.
  if (hostname && !hostname.includes('.')) {
    hostname = `${hostname}.sharepoint.com`;
  }
  let sitePath = parsed.pathname.replace(/\/+$/, '');
  if (!sitePath || sitePath === '/') {
    sitePath = '';
  }

  const url = `https://${hostname}${sitePath}`;
  return { url, hostname, sitePath };
}

export function sharePointAdminHostname(hostname: string): string {
  const parts = hostname.toLowerCase().split('.');
  if (!parts[0].endsWith('-admin')) {
    parts[0] = `${parts[0]}-admin`;
  }
  return parts.join('.');
}

export function formatBytes(size?: number): string {
  if (size === undefined || size === null || Number.isNaN(size)) {
    return '—';
  }
  if (size < 1024) {
    return `${size} B`;
  }
  if (size < 1024 * 1024) {
    return `${Math.round(size / 1024)} KB`;
  }
  const mb = size / (1024 * 1024);
  return `${mb >= 10 ? Math.round(mb) : mb.toFixed(1)} MB`;
}

export function formatDate(value?: string): string {
  if (!value) {
    return '—';
  }
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return value;
  }
  return date.toLocaleString(undefined, {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
    hour: 'numeric',
    minute: '2-digit'
  });
}

export function contentTypeFor(item: { isFolder?: boolean; name: string; mimeType?: string }): string {
  if (item.isFolder) {
    return 'Folder';
  }
  const ext = extensionOf(item.name);
  if (['png', 'jpg', 'jpeg', 'gif', 'webp', 'svg', 'bmp'].includes(ext)) {
    return 'Image';
  }
  if (['mp4', 'mov', 'webm'].includes(ext)) {
    return 'Video';
  }
  if (['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'pdf', 'txt', 'md', 'csv'].includes(ext)) {
    return 'Document';
  }
  if (item.mimeType?.startsWith('image/')) {
    return 'Image';
  }
  return 'File';
}

export function extensionOf(name: string): string {
  const idx = name.lastIndexOf('.');
  return idx >= 0 ? name.slice(idx + 1).toLowerCase() : '';
}

export function isTextExtension(name: string): boolean {
  return ['txt', 'md', 'json', 'xml', 'csv', 'html', 'htm', 'css', 'js', 'ts', 'log', 'yml', 'yaml'].includes(
    extensionOf(name)
  );
}

export function isImageExtension(name: string): boolean {
  return ['png', 'jpg', 'jpeg', 'gif', 'webp', 'svg', 'bmp'].includes(extensionOf(name));
}

export function isOfficeExtension(name: string): boolean {
  return ['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx'].includes(extensionOf(name));
}

export function isPdfExtension(name: string): boolean {
  return extensionOf(name) === 'pdf';
}

export function guessMime(name: string, fallback?: string): string {
  const ext = extensionOf(name);
  const map: Record<string, string> = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    svg: 'image/svg+xml',
    pdf: 'application/pdf',
    txt: 'text/plain',
    md: 'text/markdown',
    json: 'application/json',
    csv: 'text/csv',
    html: 'text/html',
    htm: 'text/html',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  };
  return map[ext] || fallback || 'application/octet-stream';
}

export function encodeNonce(): string {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let out = '';
  for (let i = 0; i < 32; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

export function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
