import * as vscode from 'vscode';
import { AuthService } from '../auth/AuthService';
import { Connection } from '../types';
import { normalizeSharePointUrl, usableName } from '../util';
import { GraphSharePointClient } from './GraphSharePointClient';
import { SharePointAdminClient } from './SharePointAdminClient';
import { SharePointClient } from './SharePointClient';

const STORAGE_KEY = 'sharepointExplorer.connections';

export class ConnectionManager {
  private readonly clients = new Map<string, SharePointClient>();
  private readonly adminClients = new Map<string, SharePointAdminClient>();

  constructor(
    private readonly context: vscode.ExtensionContext,
    private readonly auth: AuthService
  ) {}

  getConnections(): Connection[] {
    return this.context.globalState
      .get<Connection[]>(STORAGE_KEY, [])
      .filter((connection) => connection.kind === 'online')
      .map((connection) => ({
        ...connection,
        name: usableName(connection.name, connection.hostname.split('.')[0]) || connection.hostname
      }));
  }

  getConnection(id: string): Connection | undefined {
    return this.getConnections().find((connection) => connection.id === id);
  }

  getClient(connectionId: string): SharePointClient {
    const existing = this.clients.get(connectionId);
    if (existing) {
      return existing;
    }
    const connection = this.getConnection(connectionId);
    if (!connection) {
      throw new Error('Connection not found.');
    }
    const client = new GraphSharePointClient(this.auth, connection.hostname, connection.sitePath);
    this.clients.set(connectionId, client);
    return client;
  }

  getAdminClient(connectionId: string): SharePointAdminClient {
    const existing = this.adminClients.get(connectionId);
    if (existing) {
      return existing;
    }
    const connection = this.getConnection(connectionId);
    if (!connection) {
      throw new Error('Connection not found.');
    }
    const client = new SharePointAdminClient(this.auth, connection.hostname);
    this.adminClients.set(connectionId, client);
    return client;
  }

  async purgeUnsupportedConnections(): Promise<void> {
    const stored = this.context.globalState.get<Array<Connection & { kind?: string }>>(STORAGE_KEY, []);
    const online = stored.filter((connection) => connection.kind === 'online' || !connection.kind);
    if (online.length !== stored.length) {
      await this.save(online.map((connection) => ({ ...connection, kind: 'online' })));
    }
  }

  async connectOnline(rawUrl: string): Promise<Connection> {
    const parsed = normalizeSharePointUrl(rawUrl);
    const token = await this.auth.reauthenticate();
    if (!token) {
      throw new Error('Microsoft sign-in was cancelled.');
    }

    const client = new GraphSharePointClient(this.auth, parsed.hostname, parsed.sitePath);
    const site = await client.getRootSite();
    const connection: Connection = {
      id: `online-${parsed.hostname}-${parsed.sitePath || 'root'}`.replace(/[^a-zA-Z0-9-]/g, '-'),
      name: usableName(site.displayName, site.name, parsed.hostname.split('.')[0]) || parsed.hostname,
      url: parsed.url,
      kind: 'online',
      hostname: parsed.hostname,
      sitePath: parsed.sitePath
    };

    const others = this.getConnections().filter((entry) => entry.id !== connection.id);
    await this.save([...others, connection]);
    this.clients.set(connection.id, client);
    return connection;
  }

  async disconnect(connectionId: string): Promise<void> {
    await this.save(this.getConnections().filter((connection) => connection.id !== connectionId));
    this.clients.delete(connectionId);
    this.adminClients.delete(connectionId);
  }

  refresh(): void {
    this.clients.clear();
    this.adminClients.clear();
  }

  async ensureWriteAccess(): Promise<void> {
    await this.auth.ensureWriteAccess();
  }

  private async save(connections: Connection[]): Promise<void> {
    await this.context.globalState.update(STORAGE_KEY, connections);
  }
}
