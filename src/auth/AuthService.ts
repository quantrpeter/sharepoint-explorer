import * as vscode from 'vscode';
import { sleep } from '../util';

const GRAPH_SCOPES = [
  'offline_access',
  'openid',
  'profile',
  'https://graph.microsoft.com/User.Read',
  'https://graph.microsoft.com/Sites.ReadWrite.All',
  'https://graph.microsoft.com/Files.ReadWrite.All'
];
const ADMIN_GRAPH_SCOPES = [
  ...GRAPH_SCOPES,
  'https://graph.microsoft.com/Sites.FullControl.All',
  'https://graph.microsoft.com/Group.ReadWrite.All',
  'https://graph.microsoft.com/User.Read.All'
];
const TOKEN_KEY = 'sharepointExplorer.tokens';
const SPO_TOKEN_KEY = 'sharepointExplorer.spoTokens';
const DEFAULT_CLIENT_ID = '14d82eec-204b-4c2f-b7e8-296a70dab67e';

interface StoredTokens {
  accessToken: string;
  refreshToken?: string;
  expiresAt: number;
}

interface DeviceCodeResponse {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
  message?: string;
}

interface TokenResponse {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  error?: string;
  error_description?: string;
}

interface TokenClaims {
  scp?: string;
  roles?: string[];
  aud?: string;
}

export class AuthService {
  constructor(private readonly context: vscode.ExtensionContext) {}

  async getAccessToken(interactive: boolean): Promise<string | undefined> {
    const cached = await this.readTokens();
    if (cached && cached.expiresAt > Date.now() + 60_000 && hasSharePointScopes(cached.accessToken)) {
      return cached.accessToken;
    }

    if (cached?.refreshToken) {
      try {
        const refreshed = await this.refresh(cached.refreshToken);
        if (hasSharePointScopes(refreshed.accessToken)) {
          await this.writeTokens(refreshed);
          return refreshed.accessToken;
        }
      } catch {
        // Fall through to a fresh sign-in.
      }
      await this.clear();
    } else if (cached) {
      await this.clear();
    }

    // VS Code's built-in Microsoft client cannot grant Sites.Read.All.
    // Only reuse the editor login when the user configured their own app registration.
    if (this.settings().clientId !== DEFAULT_CLIENT_ID) {
      const vscodeToken = await this.tryVsCodeMicrosoft(interactive);
      if (vscodeToken && hasSharePointScopes(vscodeToken)) {
        return vscodeToken;
      }
    }

    if (!interactive) {
      return undefined;
    }

    const tokens = await this.deviceCodeLogin();
    if (!hasSharePointScopes(tokens.accessToken)) {
      throw new Error(missingScopeMessage(tokens.accessToken));
    }
    await this.writeTokens(tokens);
    return tokens.accessToken;
  }

  async signOut(): Promise<void> {
    await this.clear();
  }

  async ensureAdminGraphAccess(): Promise<string> {
    const cached = await this.readTokens();
    if (cached && cached.expiresAt > Date.now() + 60_000 && hasAdminGraphScopes(cached.accessToken)) {
      return cached.accessToken;
    }
    if (cached?.refreshToken) {
      try {
        const refreshed = await this.refresh(cached.refreshToken, ADMIN_GRAPH_SCOPES);
        if (hasSharePointScopes(refreshed.accessToken)) {
          await this.writeTokens(refreshed);
          if (hasAdminGraphScopes(refreshed.accessToken)) {
            return refreshed.accessToken;
          }
        }
      } catch {
        // Fall through to interactive admin consent.
      }
    }
    const tokens = await this.deviceCodeLogin(
      ADMIN_GRAPH_SCOPES,
      'Approve SharePoint admin Graph permissions Sites.FullControl.All, Group.ReadWrite.All, and User.Read.All.'
    );
    await this.writeTokens(tokens);
    return tokens.accessToken;
  }

  async getSharePointAccessToken(host: string, interactive: boolean): Promise<string> {
    const key = host.toLowerCase();
    const cached = await this.readSpoTokens();
    const current = cached[key];
    if (current && current.expiresAt > Date.now() + 60_000 && hasSharePointFullControl(current.accessToken)) {
      return current.accessToken;
    }

    const graph = await this.readTokens();
    const refreshToken = current?.refreshToken || graph?.refreshToken;
    if (refreshToken) {
      for (const scopes of [
        [`https://${key}/AllSites.FullControl`, 'offline_access'],
        [`https://${key}/.default`, 'offline_access']
      ]) {
        try {
          const refreshed = await this.refresh(refreshToken, scopes);
          cached[key] = refreshed;
          await this.writeSpoTokens(cached);
          return refreshed.accessToken;
        } catch {
          // Try the next SharePoint scope set.
        }
      }
    }

    if (!interactive) {
      throw new Error(`Sign in again to manage SharePoint on ${key}.`);
    }

    let tokens: StoredTokens;
    try {
      tokens = await this.deviceCodeLogin(
        [`https://${key}/AllSites.FullControl`, 'offline_access', 'openid', 'profile'],
        `Approve SharePoint Full Control for ${key}. Tenant admin actions need a SharePoint Administrator or Global Administrator.`
      );
    } catch {
      tokens = await this.deviceCodeLogin(
        [`https://${key}/.default`, 'offline_access', 'openid', 'profile'],
        `Approve SharePoint access for ${key}. Tenant admin actions need a SharePoint Administrator or Global Administrator.`
      );
    }
    cached[key] = tokens;
    await this.writeSpoTokens(cached);
    return tokens.accessToken;
  }

  async reauthenticate(): Promise<string> {
    await this.clear();
    const token = await this.getAccessToken(true);
    if (!token) {
      throw new Error('Microsoft sign-in was cancelled.');
    }
    return token;
  }

  async ensureWriteAccess(): Promise<string> {
    const token = await this.getAccessToken(true);
    if (token && hasSharePointWriteScopes(token)) {
      return token;
    }
    const refreshed = await this.reauthenticate();
    if (!hasSharePointWriteScopes(refreshed)) {
      throw new Error(missingWriteScopeMessage(refreshed));
    }
    return refreshed;
  }

  private async tryVsCodeMicrosoft(interactive: boolean): Promise<string | undefined> {
    const { tenantId, clientId } = this.settings();
    // VS Code's built-in Microsoft client is not preauthorized for Sites.Read.All.
    // Override the client so consent can include SharePoint scopes.
    const scopes = [
      `VSCODE_CLIENT_ID:${clientId}`,
      `VSCODE_TENANT:${tenantId}`,
      ...GRAPH_SCOPES
    ];

    try {
      const session = await vscode.authentication.getSession('microsoft', scopes, {
        createIfNone: interactive,
        silent: !interactive
      });
      return session?.accessToken;
    } catch {
      return undefined;
    }
  }

  private async deviceCodeLogin(
    scopes: string[] = GRAPH_SCOPES,
    approvalHint = 'Approve Sites.ReadWrite.All and Files.ReadWrite.All.'
  ): Promise<StoredTokens> {
    const { tenantId, clientId } = this.settings();
    const body = new URLSearchParams({
      client_id: clientId,
      scope: scopes.join(' ')
    });

    const start = await fetchJson<DeviceCodeResponse>(
      `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/devicecode`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body
      }
    );

    const open = 'Open Browser';
    const copy = 'Copy Code';
    void vscode.window
      .showInformationMessage(
        `SharePoint sign-in: enter code ${start.user_code} at ${start.verification_uri}. ${approvalHint}`,
        open,
        copy
      )
      .then(async (choice) => {
        if (choice === open) {
          await vscode.env.openExternal(vscode.Uri.parse(start.verification_uri));
        } else if (choice === copy) {
          await vscode.env.clipboard.writeText(start.user_code);
        }
      });

    await vscode.env.clipboard.writeText(start.user_code);
    await vscode.env.openExternal(vscode.Uri.parse(start.verification_uri));

    const deadline = Date.now() + start.expires_in * 1000;
    let interval = Math.max(start.interval, 5) * 1000;

    while (Date.now() < deadline) {
      await sleep(interval);
      const tokenBody = new URLSearchParams({
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        client_id: clientId,
        device_code: start.device_code
      });

      const response = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: tokenBody
      });
      const json = (await response.json()) as TokenResponse;

      if (json.access_token) {
        return {
          accessToken: json.access_token,
          refreshToken: json.refresh_token,
          expiresAt: Date.now() + json.expires_in * 1000
        };
      }

      if (json.error === 'authorization_pending') {
        continue;
      }
      if (json.error === 'slow_down') {
        interval += 5000;
        continue;
      }
      throw new Error(friendlyAuthError(json.error_description || json.error || 'Microsoft sign-in failed.'));
    }

    throw new Error('Microsoft sign-in timed out. Try connecting again.');
  }

  private async refresh(refreshToken: string, scopes: string[] = GRAPH_SCOPES): Promise<StoredTokens> {
    const { tenantId, clientId } = this.settings();
    const body = new URLSearchParams({
      client_id: clientId,
      grant_type: 'refresh_token',
      refresh_token: refreshToken,
      scope: scopes.join(' ')
    });
    const json = await fetchJson<TokenResponse>(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body
    });
    if (!json.access_token) {
      throw new Error(json.error_description || 'Unable to refresh Microsoft token.');
    }
    return {
      accessToken: json.access_token,
      refreshToken: json.refresh_token || refreshToken,
      expiresAt: Date.now() + json.expires_in * 1000
    };
  }

  private settings(): { tenantId: string; clientId: string } {
    const config = vscode.workspace.getConfiguration('sharepointExplorer');
    return {
      tenantId: config.get<string>('tenantId') || 'organizations',
      clientId: config.get<string>('clientId') || DEFAULT_CLIENT_ID
    };
  }

  private async readTokens(): Promise<StoredTokens | undefined> {
    const raw = await this.context.secrets.get(TOKEN_KEY);
    if (!raw) {
      return undefined;
    }
    try {
      return JSON.parse(raw) as StoredTokens;
    } catch {
      return undefined;
    }
  }

  private async writeTokens(tokens: StoredTokens): Promise<void> {
    await this.context.secrets.store(TOKEN_KEY, JSON.stringify(tokens));
  }

  private async readSpoTokens(): Promise<Record<string, StoredTokens>> {
    const raw = await this.context.secrets.get(SPO_TOKEN_KEY);
    if (!raw) {
      return {};
    }
    try {
      return JSON.parse(raw) as Record<string, StoredTokens>;
    } catch {
      return {};
    }
  }

  private async writeSpoTokens(tokens: Record<string, StoredTokens>): Promise<void> {
    await this.context.secrets.store(SPO_TOKEN_KEY, JSON.stringify(tokens));
  }

  private async clear(): Promise<void> {
    await this.context.secrets.delete(TOKEN_KEY);
    await this.context.secrets.delete(SPO_TOKEN_KEY);
  }
}

export function hasSharePointScopes(token: string): boolean {
  const granted = grantedScopes(token);
  return (
    /\bSites\.(Read|ReadWrite|Manage|FullControl)\.All\b/.test(granted) ||
    /\bSites\.Selected\b/.test(granted)
  );
}

export function hasSharePointFullControl(token: string): boolean {
  return /\bAllSites\.FullControl\b/.test(grantedScopes(token));
}

export function hasAdminGraphScopes(token: string): boolean {
  const granted = grantedScopes(token);
  return /\bGroup\.ReadWrite\.All\b/.test(granted) && /\bSites\.(FullControl|Manage)\.All\b/.test(granted);
}

export function hasSharePointWriteScopes(token: string): boolean {
  const granted = grantedScopes(token);
  const canWriteSites = /\bSites\.(ReadWrite|Manage|FullControl)\.All\b/.test(granted);
  const canWriteFiles = /\bFiles\.ReadWrite(\.All)?\b/.test(granted);
  return canWriteSites || canWriteFiles;
}

export function isSharePointScopeError(message: string): boolean {
  return /required Permission scopes to access a site/i.test(message) || /accessDenied/i.test(message);
}

function missingScopeMessage(token: string): string {
  const claims = decodeJwt(token);
  const granted = claims?.scp || (claims?.roles || []).join(' ') || 'none';
  return (
    `Signed in, but the token is missing SharePoint permissions (granted: ${granted}). ` +
    'Reconnect and approve Sites.ReadWrite.All and Files.ReadWrite.All. ' +
    'If your tenant requires admin approval, ask an admin to consent to Microsoft Graph Command Line Tools.'
  );
}

function missingWriteScopeMessage(token: string): string {
  const granted = grantedScopes(token) || 'none';
  return (
    `Upload and New need write permissions (granted: ${granted}). ` +
    'Sign in again and approve Sites.ReadWrite.All and Files.ReadWrite.All.'
  );
}

function grantedScopes(token: string): string {
  const claims = decodeJwt(token);
  if (!claims) {
    return '';
  }
  return `${claims.scp || ''} ${(claims.roles || []).join(' ')}`;
}

function friendlyAuthError(message: string): string {
  if (/AADSTS65001|AADSTS65004|admin.*consent|Approval required/i.test(message)) {
    return (
      `${message} A tenant admin must grant consent for Sites.ReadWrite.All and Files.ReadWrite.All. ` +
      'Admin consent URL: https://login.microsoftonline.com/organizations/adminconsent?client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e'
    );
  }
  return message;
}

function decodeJwt(token: string): TokenClaims | undefined {
  const parts = token.split('.');
  if (parts.length < 2) {
    return undefined;
  }
  try {
    const normalized = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    const padded = normalized + '='.repeat((4 - (normalized.length % 4)) % 4);
    return JSON.parse(Buffer.from(padded, 'base64').toString('utf8')) as TokenClaims;
  } catch {
    return undefined;
  }
}

async function fetchJson<T>(url: string, init: RequestInit): Promise<T> {
  const response = await fetch(url, init);
  const json = (await response.json()) as T & { error_description?: string; error?: string };
  if (!response.ok) {
    throw new Error(friendlyAuthError(json.error_description || json.error || `Request failed (${response.status})`));
  }
  return json;
}
