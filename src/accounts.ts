import type { Mode } from './capabilities.js';
import { CliError } from './errors.js';

export interface Identity { clientId: string; tenantId: string }
export interface SavedIdentity extends Identity { homeAccountId: string }
export interface Connection extends SavedIdentity {
  cacheFile: string;
  username: string;
  meId: string;
  scopes?: string[];
}
type Apps = Partial<Record<Mode, Identity>>;
export interface Account {
  address?: string; // Legacy connections only: resolve from Graph, not the MSAL username.
  apps: Apps;
  active: Mode;
  connections: Partial<Record<Mode, Connection>>;
  shared: string[];
}
export interface State {
  version: 3;
  apps: Apps; // Initial configuration before the first login.
  accounts: Account[]; // Default first. Each shared address belongs to exactly one account.
}

const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
export function parseIdentity(clientId: string, tenantId: string): Identity {
  if (!GUID.test(clientId)) throw new CliError('INVALID_INPUT', 'Invalid application (client) ID');
  if (!GUID.test(tenantId)) throw new CliError('INVALID_INPUT', 'Invalid directory (tenant) ID');
  return { clientId, tenantId };
}
export function parseMode(value: string): Mode {
  if (value !== 'read-only' && value !== 'read-write') throw new CliError('INVALID_INPUT', 'Mode must be read-only or read-write');
  return value;
}
export function addressOf(value: string): string {
  if (typeof value !== 'string' || value.length > 254 || !/^[\p{L}\p{N}._+'#-]+@[\p{L}\p{N}.-]+\.[\p{L}\p{N}-]+$/u.test(value)) {
    throw new CliError('INVALID_INPUT', 'Supply a plain mailbox address such as person@example.com');
  }
  return value.toLowerCase();
}
type UserKey = Pick<SavedIdentity, 'homeAccountId' | 'tenantId'>;
export function sameUser(a: UserKey, b: UserKey): boolean {
  return a.homeAccountId === b.homeAccountId && a.tenantId.toLowerCase() === b.tenantId.toLowerCase();
}
export function active(account: Account): Connection { return account.connections[account.active]!; }

// In v2 two modes could actually belong to different people. Never silently combine their identities.
function migrate(old: { apps: Apps; active?: Mode; connections: Account['connections'] }): State {
  if (old.active !== undefined && !old.connections[parseMode(old.active)]) throw new Error();
  const accounts: Account[] = [];
  for (const [key, c] of Object.entries(old.connections)) {
    const mode = parseMode(key);
    let account = accounts.find(a => sameUser(active(a), c));
    if (!account) {
      account = { apps: { ...old.apps }, active: mode, connections: {}, shared: [] };
      accounts.push(account);
    }
    account.connections[mode] = c;
    if (mode === old.active) {
      account.active = mode;
      accounts.unshift(...accounts.splice(accounts.indexOf(account), 1));
    }
  }
  return { version: 3, apps: accounts.length ? {} : old.apps, accounts };
}

function validateApps(apps: Apps) {
  if (!apps || typeof apps !== 'object' || Array.isArray(apps)) throw new Error();
  for (const [mode, app] of Object.entries(apps)) {
    parseMode(mode);
    parseIdentity(app.clientId, app.tenantId);
  }
}
export function parseState(data: string | undefined): State {
  if (data === undefined) return { version: 3, apps: {}, accounts: [] };
  try {
    let parsed = JSON.parse(data);
    if (parsed.version === undefined || parsed.version === 1) {
      const app = parseIdentity(parsed.clientId, parsed.tenantId);
      parsed = { version: 2, apps: { 'read-only': app }, active: 'read-only', connections: {
        'read-only': { ...app, homeAccountId: parsed.homeAccountId, cacheFile: 'cache.json', username: '', meId: '' },
      } };
    }
    validateApps(parsed.apps);
    const state: State = parsed.version === 2 ? migrate(parsed) : parsed;
    if (state.version !== 3 || !Array.isArray(state.accounts)) throw new Error();
    const addresses = new Set<string>();
    const files = new Set<string>();
    for (const a of state.accounts) {
      validateApps(a.apps);
      if (!a.connections[parseMode(a.active)] || !Array.isArray(a.shared) || (!a.address && a.shared.length)) throw new Error();
      for (const address of a.address === undefined ? [] : [a.address, ...a.shared]) {
        if (addressOf(address) !== address || addresses.has(address)) throw new Error();
        addresses.add(address);
      }
      for (const [mode, c] of Object.entries(a.connections)) {
        parseMode(mode);
        parseIdentity(c.clientId, c.tenantId);
        if (!c.homeAccountId || typeof c.homeAccountId !== 'string' || !sameUser(active(a), c)
          || typeof c.username !== 'string' || typeof c.meId !== 'string' || (a.address && !c.meId && c.cacheFile !== 'cache.json')
          || (c.scopes !== undefined && (!Array.isArray(c.scopes) || c.scopes.some(s => typeof s !== 'string')))
          || !/^(cache\.json|cache-[0-9a-f-]{36}\.json)$/.test(c.cacheFile) || files.has(c.cacheFile)) throw new Error();
        files.add(c.cacheFile);
      }
    }
    return state;
  } catch { throw new CliError('INVALID_CONFIG', 'Invalid Outlook CLI configuration; existing files were not changed'); }
}
