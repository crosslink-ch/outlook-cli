import { randomUUID } from 'node:crypto';
import { lstat, readFile } from 'node:fs/promises';
import { InteractionRequiredAuthError, PublicClientApplication, type AccountInfo, type AuthenticationResult, type DeviceCodeRequest, type SilentFlowRequest } from '@azure/msal-node';
import { active, addressOf, parseIdentity, parseMode, parseState, sameUser, type Account, type Connection, type Identity, type SavedIdentity, type State } from './accounts.js';
import { availableOperations, hasScope, permittedOperations, SHARED_OPERATIONS, SHARED_READ, type Grant, type Mode } from './capabilities.js';
import { CliError } from './errors.js';
import { GraphClient } from './graph.js';
import { configRoot, readPrivate, refreshCache, removePrivate, replaceConfig, writePrivate } from './storage.js';

export { parseIdentity, parseMode, type Identity, type SavedIdentity } from './accounts.js';
const SCOPES = ['User.Read', 'Mail.Read'];
// Optional mail-write scopes are requested on login but never required for older connections.
const REQUIRED_SCOPES: Record<Mode, string[]> = { 'read-only': SCOPES, 'read-write': [...SCOPES, 'Calendars.ReadWrite'] };
const MODE_SCOPES: Record<Mode, string[]> = { 'read-only': SCOPES, 'read-write': [...REQUIRED_SCOPES['read-write'], 'Mail.ReadWrite', 'Mail.Send'] };

type Notify = (message: string) => void;
export interface AuthApp {
  getTokenCache(): { deserialize(data: string): void; serialize(): string; getAllAccounts(): Promise<AccountInfo[]> };
  acquireTokenByDeviceCode(request: DeviceCodeRequest): Promise<AuthenticationResult | null>;
  acquireTokenSilent(request: SilentFlowRequest): Promise<AuthenticationResult | null>;
}
export interface AuthDependencies { createApp(identity: Identity): AuthApp; transport: typeof fetch }
const defaultDependencies: AuthDependencies = {
  createApp: identity => new PublicClientApplication({
    auth: { clientId: identity.clientId, authority: `https://login.microsoftonline.com/${identity.tenantId}` },
    system: { loggerOptions: { piiLoggingEnabled: false, loggerCallback: () => {} } },
  }),
  transport: (...args) => fetch(...args),
};

function mismatch(): never {
  throw new CliError('IDENTITY_MISMATCH', 'Microsoft identity does not match this account; existing credentials were not changed');
}
function notSignedIn(): never { throw new CliError('AUTH_REQUIRED', 'Not signed in; run outlook auth login'); }
function checkApp(state: State, mode: Mode, identity: Identity): void {
  parseMode(mode);
  parseIdentity(identity.clientId, identity.tenantId);
  const other = mode === 'read-only' ? 'read-write' : 'read-only';
  const apps = [state.apps[other], ...state.accounts.flatMap(a => [a.apps[other], a.connections[other]])];
  if (apps.some(app => app?.clientId.toLowerCase() === identity.clientId.toLowerCase())) {
    throw new CliError('INVALID_CONFIG', 'Read-only and read-write modes must use distinct application client IDs');
  }
}

export class AuthManager {
  private readonly snapshots = new WeakMap<State, string | undefined>();
  constructor(readonly root = configRoot(), private readonly deps: AuthDependencies = defaultDependencies) {}

  private async load(): Promise<State> {
    const data = await readPrivate('config.json', this.root);
    const state = parseState(data);
    this.snapshots.set(state, data);
    return state;
  }

  private save(state: State) {
    return replaceConfig(this.snapshots.get(state), JSON.stringify(state), this.root);
  }

  // Legacy configs have only an MSAL username (or no address at all). Never treat it as Graph proof.
  private async resolveLegacy(state: State) {
    const names = new Set<string>();
    for (const a of state.accounts) {
      if (!a.address) await this.cached(a, a.active);
      for (const name of [a.address!, ...a.shared]) {
        if (names.has(name)) throw new CliError('IDENTITY_MISMATCH', 'Multiple connections resolve to the same mailbox; cannot select an account safely');
        names.add(name);
      }
    }
  }

  private async route(state: State, mailbox?: string): Promise<{ account: Account; shared?: string }> {
    if (mailbox === undefined) return { account: state.accounts[0] ?? notSignedIn() };
    const address = addressOf(mailbox);
    await this.resolveLegacy(state);
    for (const account of state.accounts) {
      if (account.address === address) return { account };
      if (account.shared.includes(address)) return { account, shared: address };
    }
    const names = inventory(state).map(m => m.address).join(', ');
    throw new CliError('UNKNOWN_MAILBOX', `Mailbox is not connected. Connected mailboxes: ${names || '(none)'}`);
  }

  private async select(state: State, mailbox?: string) {
    const { account, shared } = await this.route(state, mailbox);
    if (shared) throw new CliError('ACCOUNT_REQUIRED', 'Select a signed-in account, not a shared mailbox');
    return account;
  }

  private validateResult(result: AuthenticationResult | null, identity: Identity, mode: Mode): asserts result is AuthenticationResult & { account: AccountInfo; expiresOn: Date } {
    if (!result?.accessToken || !result.account?.homeAccountId || !result.expiresOn || !Number.isFinite(result.expiresOn.getTime()) || result.expiresOn.getTime() <= Date.now()) {
      throw new CliError('AUTH_REQUIRED', 'Microsoft session expired or sign-in did not complete; run outlook auth login');
    }
    if (result.tenantId?.toLowerCase() !== identity.tenantId.toLowerCase() || result.account.tenantId?.toLowerCase() !== identity.tenantId.toLowerCase()) mismatch();
    if (!Array.isArray(result.scopes) || REQUIRED_SCOPES[mode].some(scope => !hasScope(result.scopes, scope))) {
      throw new CliError('INSUFFICIENT_SCOPE', 'Microsoft did not grant all required permissions for this mode');
    }
  }

  private async silent(app: AuthApp, account: AccountInfo, mode: Mode) {
    try { return await app.acquireTokenSilent({ account, scopes: MODE_SCOPES[mode] }); }
    catch (error) {
      if (mode === 'read-only') throw error;
      return app.acquireTokenSilent({ account, scopes: REQUIRED_SCOPES[mode] });
    }
  }

  private async device(app: AuthApp, scopes: string[], notify: Notify) {
    try { return await app.acquireTokenByDeviceCode({ scopes, deviceCodeCallback: response => notify(response.message) }); }
    catch { throw new CliError('AUTH_REQUIRED', 'Microsoft sign-in failed or was cancelled; existing credentials were not changed'); }
  }

  private async verify(result: AuthenticationResult | null, identity: Identity, mode: Mode) {
    this.validateResult(result, identity, mode);
    const grant: Grant = { mode, scopes: result.scopes, expiresAt: result.expiresOn.getTime() };
    const graph = new GraphClient(result.accessToken, this.deps.transport, grant);
    const me = await graph.me();
    this.validateResult(result, identity, mode); // /me may outlast a near-expiry access token.
    if (!me?.id || me.id !== (result.uniqueId || result.account.localAccountId)) mismatch();
    const address = addressOf(me.userPrincipalName || me.mail || '');
    return { graph, me, grant, address, result };
  }

  async configure(mode: Mode, identity: Identity, mailbox?: string): Promise<void> {
    const state = await this.load();
    checkApp(state, mode, identity);
    const target = mailbox === undefined ? state.accounts[0] ?? state : await this.select(state, mailbox);
    target.apps[mode] = identity;
    await this.save(state);
  }

  private async setup(mode: Mode, identity?: Identity, mailbox?: string) {
    parseMode(mode);
    const state = await this.load();
    const expected = mailbox === undefined ? undefined : await this.select(state, mailbox);
    const selected = identity ?? (expected ?? state.accounts[0] ?? state).apps[mode];
    if (!selected) throw new CliError('APP_NOT_CONFIGURED', 'Configure the application and tenant IDs for this mode first');
    checkApp(state, mode, selected);
    return { state, mode, selected, expected, app: this.deps.createApp(selected) };
  }

  async login(mode: Mode, notify: Notify, identity?: Identity, mailbox?: string) {
    const setup = await this.setup(mode, identity, mailbox);
    const result = await this.device(setup.app, MODE_SCOPES[mode], notify);
    return this.activate(setup, result, false);
  }

  async importCache(source: string, mode: Mode = 'read-only', identity?: Identity, mailbox?: string) {
    const setup = await this.setup(mode, identity, mailbox);
    const info = await lstat(source);
    if (!info.isFile() || info.uid !== process.getuid?.() || (info.mode & 0o077)) {
      throw new CliError('UNSAFE_CACHE', 'Source token cache must be an owner-only regular file');
    }
    const { app } = setup;
    let result: AuthenticationResult | null;
    try {
      app.getTokenCache().deserialize(await readFile(source, 'utf8'));
      const accounts = await app.getTokenCache().getAllAccounts();
      if (accounts.length !== 1) throw new CliError('INVALID_CACHE', 'Source cache must contain exactly one signed-in account');
      result = await this.silent(app, accounts[0]!, mode);
      if (result?.account && result.account.homeAccountId !== accounts[0]!.homeAccountId) mismatch();
    } catch (error) {
      if (error instanceof CliError) throw error;
      throw new CliError('AUTH_REQUIRED', 'Source cache cannot acquire a valid token for this application');
    }
    return this.activate(setup, result, true);
  }

  private async activate(setup: Awaited<ReturnType<AuthManager['setup']>>, token: AuthenticationResult | null, importing: boolean) {
    const { state, mode, selected, expected, app } = setup;
    const { me, address, result } = await this.verify(token, selected, mode);
    let account = state.accounts.find(a => sameUser(active(a), result.account));
    if (expected && (expected !== account || expected.address !== address)) mismatch();
    if (account) {
      if (active(account).meId && active(account).meId !== me.id) mismatch();
      if (importing && account.connections[mode]) throw new CliError('ALREADY_CONFIGURED', 'Already configured for this mode; refusing to overwrite another account');
    } else {
      const apps = state.accounts.length ? {} : state.apps;
      account = { apps, connections: {}, active: mode, shared: [] };
      state.apps = {};
      state.accounts.push(account);
    }
    if (state.accounts.some(a => a.shared.includes(address))) {
      throw new CliError('ALREADY_CONFIGURED', 'This address is connected as a shared mailbox; remove the shared entry before signing in');
    }
    account.address = address;
    await this.resolveLegacy(state);
    account.apps[mode] = selected;
    account.active = mode;
    await this.commit(state, account, mode, app, { ...selected, homeAccountId: result.account.homeAccountId, username: result.account.username, meId: me.id, scopes: result.scopes });
    return me;
  }

  private async commit(state: State, account: Account, mode: Mode, app: AuthApp, connection: Omit<Connection, 'cacheFile'>) {
    const oldFile = account.connections[mode]?.cacheFile;
    const cacheFile = `cache-${randomUUID()}.json`;
    await writePrivate(cacheFile, app.getTokenCache().serialize(), this.root);
    account.connections[mode] = { ...connection, cacheFile };
    try { await this.save(state); }
    catch (error) { await removePrivate(cacheFile, this.root); throw error; }
    if (oldFile) await removePrivate(oldFile, this.root).catch(() => {});
  }

  private async sharedToken(app: AuthApp, account: AccountInfo, mode: Mode, identity: Connection, notify?: Notify) {
    try { return await app.acquireTokenSilent({ account, scopes: [...SCOPES, SHARED_READ] }); }
    catch (error) {
      const code = (error as { errorCode?: string })?.errorCode;
      const interaction = error instanceof InteractionRequiredAuthError || ['interaction_required', 'consent_required', 'login_required'].includes(code ?? '');
      if (!notify || !interaction) throw new CliError('AUTH_REQUIRED', 'Cannot refresh shared mail access; run outlook mailbox add with the via account');
      // Request no new draft or calendar privileges, even for a pre-drafts read-write login.
      const existing = MODE_SCOPES[mode].filter(scope => hasScope(identity.scopes ?? REQUIRED_SCOPES[mode], scope));
      const consent = await this.device(app, [...existing, SHARED_READ], notify);
      this.validateResult(consent, identity, mode);
      return consent;
    }
  }

  private async cached(owner: Account, mode: Mode, shared?: string, notify?: Notify) {
    const identity = owner.connections[mode];
    if (!identity) throw new CliError('AUTH_REQUIRED', 'No authorized cached connection for this mode; run outlook auth login');
    const app = this.deps.createApp(identity);
    let result: AuthenticationResult | null;
    let data, cacheBefore;
    try {
      data = await readPrivate(identity.cacheFile, this.root);
      if (!data) throw new Error('Missing cache');
      app.getTokenCache().deserialize(data);
      cacheBefore = app.getTokenCache().serialize();
      const account = chooseAccount(await app.getTokenCache().getAllAccounts(), identity.homeAccountId);
      result = shared ? await this.sharedToken(app, account, mode, identity, notify) : await this.silent(app, account, mode);
    } catch (error) {
      if (error instanceof CliError) throw error;
      throw new CliError('AUTH_REQUIRED', 'Microsoft session expired or revoked; run outlook auth login again');
    }
    // Verify /me on a separate account-only client. Never open the shared URL guard for /me.
    const verified = await this.verify(result, identity, shared ? 'read-only' : mode);
    if (!sameUser(identity, verified.result.account) || (identity.meId && verified.me.id !== identity.meId)
      || (owner.address && owner.address !== verified.address)) mismatch();
    owner.address = verified.address;
    identity.username = verified.result.account.username;
    identity.meId = verified.me.id;
    if (shared) {
      if (!hasScope(verified.grant.scopes, SHARED_READ)) throw new CliError('INSUFFICIENT_SCOPE', 'Microsoft did not grant Mail.Read.Shared');
      verified.grant = { ...verified.grant, sharedAddress: shared };
      verified.graph = new GraphClient(verified.result.accessToken, this.deps.transport, verified.grant);
    } else identity.scopes = verified.grant.scopes;
    return { ...verified, identity, app, data, cacheBefore };
  }

  async use(mode: Mode, mailbox?: string) {
    parseMode(mode);
    const state = await this.load();
    const account = await this.select(state, mailbox);
    const session = await this.cached(account, mode);
    account.active = mode;
    await this.commit(state, account, mode, session.app, session.identity);
    return session.me;
  }

  async savedIdentity(mailbox?: string): Promise<SavedIdentity> {
    const { clientId, tenantId, homeAccountId } = active(await this.select(await this.load(), mailbox));
    return { clientId, tenantId, homeAccountId };
  }

  async connection(mailbox?: string) {
    const state = await this.load();
    const { account, shared } = await this.route(state, mailbox);
    const { graph, grant, identity, me, app, cacheBefore, data } = await this.cached(account, account.active, shared);
    const expected = this.snapshots.get(state);
    const after = app.getTokenCache().serialize();
    if (after !== cacheBefore) await refreshCache(expected, identity.cacheFile, data, after, this.root);
    else if (await readPrivate('config.json', this.root) !== expected) {
      throw new CliError('CONCURRENT_AUTH_CHANGE', 'Authentication changed during verification; retry without switching modes');
    }
    return { graph, grant, identity, me, mailbox: shared ?? account.address, mailboxes: inventory(state) };
  }

  async mailboxes(mailbox?: string) {
    const state = await this.load();
    await this.resolveLegacy(state);
    if (mailbox !== undefined) await this.route(state, mailbox);
    return inventory(state);
  }

  async addMailbox(mailbox: string, via: string | undefined, notify: Notify) {
    const address = addressOf(mailbox);
    const state = await this.load();
    const account = await this.select(state, via);
    await this.resolveLegacy(state);
    if (state.accounts.some(a => a.address === address || (a !== account && a.shared.includes(address)))) {
      throw new CliError('ALREADY_CONFIGURED', 'This address is already connected as an account or through another account');
    }
    // Stage both MSAL and config changes until the identity and the actual mailbox have been checked.
    const session = await this.cached(account, account.active, address, notify);
    const sampleCount = await session.graph.probeInbox();
    if (!account.shared.includes(address)) account.shared.push(address);
    if (session.cacheBefore !== session.app.getTokenCache().serialize()) {
      await this.commit(state, account, account.active, session.app, session.identity);
    } else await this.save(state);
    return { address, via: account.address!, sampleCount };
  }

  async setDefault(mailbox: string) {
    const state = await this.load();
    const account = await this.select(state, mailbox);
    state.accounts.unshift(...state.accounts.splice(state.accounts.indexOf(account), 1));
    await this.save(state);
    return account.address!;
  }

  async removeMailbox(mailbox: string) { await this.disconnect(addressOf(mailbox), true); }
  async logout(mailbox?: string) { await this.disconnect(mailbox, false); }

  private async disconnect(mailbox: string | undefined, sharedOnly: boolean) {
    const state = await this.load();
    let removed = state.accounts;
    if (mailbox !== undefined) {
      const { account, shared } = await this.route(state, mailbox);
      if (shared) {
        account.shared = account.shared.filter(address => address !== shared);
        return this.save(state);
      }
      if (sharedOnly) throw new CliError('ACCOUNT_REQUIRED', 'Use auth logout --mailbox to remove a signed-in account');
      removed = [account];
    }
    state.accounts = state.accounts.filter(a => !removed.includes(a));
    if (state.accounts.length) await this.save(state);
    else await replaceConfig(this.snapshots.get(state), undefined, this.root);
    for (const a of removed) for (const c of Object.values(a.connections)) await removePrivate(c.cacheFile, this.root);
    if (mailbox === undefined) await removePrivate('cache.json', this.root);
  }

  async status(mailbox?: string): Promise<AuthStatus> {
    try { return report(await this.connection(mailbox)); }
    catch (error) { return report(undefined, error instanceof CliError ? error : undefined); }
  }
}

export interface Mailbox {
  address: string;
  kind: 'account' | 'shared';
  default: boolean;
  via?: string;
  operations: string[];
}

// Inventory shows the last confirmed permissions; only a live grant authorizes an operation.
function inventory(state: State): Mailbox[] {
  const entries: Mailbox[] = [];
  for (const a of state.accounts) {
    if (!a.address) continue;
    const scopes = active(a).scopes ?? REQUIRED_SCOPES[a.active];
    entries.push({ address: a.address, kind: 'account', default: a === state.accounts[0], operations: permittedOperations({ mode: a.active, scopes }) });
    for (const address of a.shared) {
      entries.push({ address, kind: 'shared', default: false, via: a.address, operations: [...SHARED_OPERATIONS] });
    }
  }
  return entries;
}

export interface AuthStatus {
  mailbox?: string;
  mailboxes?: Mailbox[];
  signedIn: boolean;
  mode?: Mode;
  username?: string;
  clientId?: string;
  tenantId?: string;
  homeAccountId?: string;
  me?: Awaited<ReturnType<GraphClient['me']>>;
  scopes?: string[];
  expiresAt?: number;
  operations: string[];
  error?: { code: string; message: string };
}

export function report(session?: Awaited<ReturnType<AuthManager['connection']>>, error?: CliError): AuthStatus {
  if (!session) return { signedIn: false, operations: [], error: { code: error?.code ?? 'AUTH_REQUIRED', message: error?.message ?? 'Not signed in; run outlook auth login' } };
  const { grant, identity, me, mailbox, mailboxes } = session;
  return { signedIn: true, mailbox, mailboxes, mode: grant.mode, username: identity.username, clientId: identity.clientId, tenantId: identity.tenantId, homeAccountId: identity.homeAccountId, me, scopes: grant.scopes, expiresAt: grant.expiresAt, operations: availableOperations(grant) };
}

export function chooseAccount<T extends { homeAccountId: string }>(accounts: T[], homeAccountId: string): T {
  const account = accounts.find(a => a.homeAccountId === homeAccountId);
  if (!account) throw new Error('No cached account matches this login; run outlook auth login');
  return account;
}

// Compatibility exports retain the original signatures; old login/import default to read-only.
export async function savedIdentity(root = configRoot()): Promise<SavedIdentity> {
  return new AuthManager(root).savedIdentity();
}
export async function login(identity: Identity, notify: (message: string) => void, root = configRoot()) {
  return new AuthManager(root).login('read-only', notify, identity);
}
export async function graphForSavedLogin(root = configRoot(), deps?: AuthDependencies, mailbox?: string): Promise<GraphClient> {
  return (await new AuthManager(root, deps).connection(mailbox)).graph;
}
export async function status(root = configRoot(), deps?: AuthDependencies): Promise<AuthStatus> {
  return new AuthManager(root, deps).status();
}
export async function logout(root = configRoot()): Promise<void> {
  return new AuthManager(root).logout();
}
export async function importCache(source: string, identity: Identity, root = configRoot()) {
  return new AuthManager(root).importCache(source, 'read-only', identity);
}
