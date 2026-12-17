import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import type { AccountInfo, AuthenticationResult, DeviceCodeRequest, SilentFlowRequest } from '@azure/msal-node';
import { AuthManager, graphForSavedLogin, type AuthDependencies } from '../src/auth.js';
import { readPrivate, writePrivate } from '../src/storage.js';
import { run } from '../src/program.js';

const tenantId = '00000000-0000-0000-0000-000000000001';
const ro = { tenantId, clientId: '10000000-0000-0000-0000-000000000001' };
const rw = { tenantId, clientId: '20000000-0000-0000-0000-000000000001' };
const alice = 'alice@example.test';
const bob = 'bob@example.test';
const team = 'team+news@example.test';
const base = ['User.Read', 'Mail.Read'];
const noop = () => {};
function account(username: string, tenant = tenantId): AccountInfo {
  const localAccountId = username.split('@')[0]!;
  return { username, tenantId: tenant, localAccountId, homeAccountId: `${localAccountId}.${tenant}`, environment: 'login.microsoftonline.com' };
}

async function fixture() {
  const root = await mkdtemp(join(tmpdir(), 'outlook-multi-'));
  const requests: { kind: string; scopes: string[]; username: string }[] = [];
  const urls: URL[] = [];
  const control = { user: alice, refresh: false, error: '', graphUser: '', probeStatus: 200, next: '', omit: [] as string[] };
  const deps: AuthDependencies = {
    createApp(identity) {
      let data = '';
      async function acquire(request: SilentFlowRequest | DeviceCodeRequest) {
        const silent = 'account' in request;
        const user = silent ? request.account : account(control.user, identity.tenantId);
        requests.push({ kind: silent ? 'silent' : 'device', scopes: request.scopes, username: user.username });
        if (!silent) request.deviceCodeCallback?.({ message: 'Microsoft sign-in instructions' } as any);
        if (!silent || control.refresh) data = JSON.stringify({ user, generation: requests.length });
        if (silent && control.error && request.scopes.includes('Mail.Read.Shared')) {
          throw Object.assign(new Error('sensitive details'), { errorCode: control.error });
        }
        return { account: user, tenantId: user.tenantId, uniqueId: user.localAccountId, accessToken: user.username,
          scopes: request.scopes.filter(s => !control.omit.includes(s)), expiresOn: new Date(Date.now() + 3600000) } as AuthenticationResult;
      }
      return {
        getTokenCache: () => ({ deserialize: raw => { data = raw; }, serialize: () => data, getAllAccounts: async () => [JSON.parse(data).user] }),
        acquireTokenByDeviceCode: acquire, acquireTokenSilent: acquire,
      };
    },
    async transport(input, init) {
      const url = new URL(String(input));
      urls.push(url);
      assert.equal(init?.method, 'GET');
      const user = account(control.graphUser || new Headers(init?.headers).get('Authorization')!.slice(7));
      if (url.pathname === '/v1.0/me') return Response.json({ id: user.localAccountId, userPrincipalName: user.username.toUpperCase() });
      if (url.searchParams.get('$select') === 'id') return Response.json({ value: [{ id: 'private-probe-id' }] }, { status: control.probeStatus });
      if (url.pathname.includes('/messages/')) return Response.json({ id: 'a/b' });
      return Response.json({ value: [{ id: 'item' }], '@odata.nextLink': urls.at(-1)?.searchParams.has('page') ? undefined : control.next });
    },
  };
  const manager = new AuthManager(root, deps);
  const files = async () => Promise.all((await readdir(root)).sort().map(async name => [name, await readPrivate(name, root)]));
  const cli = async (...args: string[]) => {
    let out = '', err = '';
    const code = await run([...args, '--json'], { manager, io: { out: s => { out += s; }, err: s => { err += s; } } });
    return { code, err, json: JSON.parse(out) };
  };
  return { root, deps, manager, requests, urls, control, files, cli };
}

test('a second tenant adds an independent account; only a verified re-login replaces that mode of that account', async () => {
  const { root, deps, manager, control } = await fixture();
  await manager.login('read-only', noop, ro);
  const first = (await manager.connection()).identity.cacheFile;
  const original = await readPrivate(first, root);
  control.user = bob;
  const other = { ...ro, tenantId: '00000000-0000-0000-0000-000000000002' };
  await manager.login('read-only', noop, other);
  assert.equal(await readPrivate(first, root), original);
  assert.equal((await manager.connection()).me.id, 'alice');
  const second = await manager.connection(bob.toUpperCase());
  assert.equal(second.identity.tenantId, other.tenantId);
  assert.equal((await (await graphForSavedLogin(root, deps, bob)).me()).id, 'bob');
  await manager.login('read-only', noop, undefined, bob);
  assert.notEqual((await manager.connection(bob)).identity.cacheFile, second.identity.cacheFile);
  assert.equal(await readPrivate(second.identity.cacheFile, root), undefined);
  assert.equal(await readPrivate(first, root), original);
  await assert.rejects(manager.login('read-only', noop, ro, alice), { code: 'IDENTITY_MISMATCH' });
  assert.equal(await readPrivate(first, root), original);
});

for (const version of [1, 2]) test(`v${version} cache migrates on a change, not during parallel silent reads, even with refresh`, async () => {
  const { root, manager, requests, control } = await fixture();
  const user = account(alice);
  const identity = { ...ro, homeAccountId: user.homeAccountId };
  const config = JSON.stringify(version === 1 ? identity : {
    version, apps: { 'read-only': ro }, active: 'read-only', connections: {
      'read-only': { ...identity, username: alice, meId: 'alice', cacheFile: 'cache.json' },
    },
  });
  await writePrivate('config.json', config, root);
  await writePrivate('cache.json', JSON.stringify({ user }), root);
  control.refresh = true;
  const sessions = await Promise.all(Array.from({ length: 6 }, () => manager.connection()));
  assert.ok(sessions.every(s => s.me.id === 'alice'));
  assert.equal(await readPrivate('config.json', root), config);
  assert.equal(JSON.parse((await readPrivate('cache.json', root))!).user.username, alice);
  await manager.use('read-only', alice);
  assert.equal(JSON.parse((await readPrivate('config.json', root))!).version, 3);
  assert.equal((await manager.connection(alice)).me.id, 'alice');
  assert.ok(requests.every(r => r.kind === 'silent'));
});

test('CLI targets account modes, preserves raw output, switches default and logs out only the selected account', async () => {
  const { cli, manager, control, files, root } = await fixture();
  await manager.login('read-only', noop, ro);
  control.user = bob;
  assert.equal((await cli('auth', 'login')).json.id, 'bob');
  assert.equal((await cli('auth', 'configure', '--mode', 'read-write', '--client-id', rw.clientId, '--tenant-id', tenantId, '--mailbox', bob)).code, 0);
  assert.equal((await cli('--mailbox', bob, 'auth', 'login', '--mode', 'read-write')).code, 0);
  assert.equal((await cli('auth', 'status')).json.me.id, 'alice');
  assert.equal((await cli('capabilities', '--mailbox', bob)).json.data.mode, 'read-write');
  const list = await cli('mailbox', 'list');
  assert.deepEqual(list.json.data.map((m: any) => [m.address, m.kind, m.default]), [[alice, 'account', true], [bob, 'account', false]]);
  assert.deepEqual(list.json.data[0].operations, ['me', 'list', 'search', 'read']);
  assert.ok(list.json.data[1].operations.includes('draft.send'));
  assert.equal((await cli('auth', 'default', bob.toUpperCase())).code, 0);
  assert.equal((await cli('me')).json.id, 'bob');
  assert.equal((await cli('auth', '--mailbox', bob, 'use', '--mode', 'read-only')).json.data.id, 'bob');
  assert.equal((await cli('auth', 'status')).json.mode, 'read-only');
  assert.equal((await cli(`--mailbox=${alice}`, 'me')).json.id, 'alice');
  const before = await files();
  for (const args of [['list'], ['calendar', 'create'], ['auth', 'logout']]) {
    const result = await cli(...args, '--mailbox', 'unknown@example.test');
    assert.equal(result.code, 1);
    assert.equal(result.json.error.code, 'UNKNOWN_MAILBOX');
    assert.ok(result.json.error.message.includes(alice) && result.json.error.message.includes(bob));
  }
  assert.equal((await cli('auth', 'logout', '--mailbox=')).code, 1);
  assert.equal((await cli('auth', 'logout', '--mailbox', alice, '--mailbox', bob)).code, 1);
  assert.equal((await cli('auth', 'logout', '--mailbox')).code, 1);
  assert.deepEqual(await files(), before);
  assert.equal((await cli('auth', 'logout', '--mailbox', bob)).code, 0);
  assert.equal((await cli('me')).json.id, 'alice');
  assert.equal((await readdir(root)).length, 2);
  assert.deepEqual((await cli('auth', 'logout')).json, { signedIn: false });
  assert.deepEqual(await files(), []);
});

const sharedScopes = [...base, 'Mail.Read.Shared'];
const sharedPath = '/v1.0/users/team%2Bnews%40example.test';

test('mailbox add silently verifies the specified account, probes only one ID and returns no content', async () => {
  const { cli, manager, control, requests, urls } = await fixture();
  await manager.login('read-only', noop, ro);
  control.user = bob;
  await manager.login('read-write', noop, rw);
  requests.length = 0;
  urls.length = 0;
  const result = await cli('mailbox', 'add', team.toUpperCase(), '--via', bob);
  assert.equal(result.code, 0, JSON.stringify(result));
  assert.deepEqual(result.json, { ok: true, data: { address: team, via: bob, sampleCount: 1 } });
  assert.equal(result.err, '');
  assert.deepEqual(requests, [{ kind: 'silent', username: bob, scopes: sharedScopes }]);
  assert.deepEqual(urls.map(u => u.pathname), ['/v1.0/me', `${sharedPath}/mailFolders/inbox/messages`]);
  assert.deepEqual([...urls[1]!.searchParams], [['$top', '1'], ['$select', 'id']]);
  const entries = (await cli('mailbox', 'list')).json.data;
  assert.deepEqual(entries[2], { address: team, via: bob, kind: 'shared', default: false, operations: ['list', 'search', 'read'] });
  const current = (await cli('auth', 'status', '--mailbox', team)).json;
  assert.equal(current.mailbox, team);
  assert.equal(current.me.id, 'bob');
  assert.equal(current.mode, 'read-only');
  assert.deepEqual(current.operations, entries[2].operations);
  assert.deepEqual(current.mailboxes, entries);
  assert.deepEqual((await cli('--mailbox', team, 'capabilities')).json.data.operations, current.operations);
  assert.equal((await cli('me')).json.id, 'alice');
  await manager.connection(bob);
  assert.ok(!requests.at(-1)!.scopes.includes('Mail.Read.Shared'));
});

test('incremental consent runs once, via the default account, with only previously granted permissions plus shared read', async () => {
  const { cli, manager, control, requests, files } = await fixture();
  control.omit = ['Mail.ReadWrite', 'Mail.Send'];
  await manager.login('read-write', noop, rw);
  const before = await files();
  control.error = 'consent_required';
  requests.length = 0;
  const response = await cli('mailbox', 'add', team);
  assert.equal(response.code, 0, JSON.stringify(response));
  assert.equal(response.err, 'Microsoft sign-in instructions\n');
  assert.deepEqual(requests, [
    { kind: 'silent', scopes: sharedScopes, username: alice },
    { kind: 'device', scopes: [...base, 'Calendars.ReadWrite', 'Mail.Read.Shared'], username: alice },
  ]);
  assert.notDeepEqual(await files(), before);
  const after = await files();
  assert.equal((await cli('list', '--mailbox', team)).code, 1, 'shared reads never prompt');
  assert.equal(requests.filter(r => r.kind === 'device').length, 1);
  assert.deepEqual(await files(), after);
  control.error = '';
  assert.equal((await cli('list', '--mailbox', team)).code, 0);
  assert.equal((await manager.connection()).grant.mode, 'read-write');
});

for (const problem of ['wrong user', 'failed probe', 'network error', 'missing permission', 'wrong Graph identity']) {
  test(`shared registration rolls back config and cache on ${problem}`, async () => {
    const { cli, manager, control, requests, files, urls } = await fixture();
    await manager.login('read-only', noop, ro);
    const before = await files();
    urls.length = 0;
    requests.length = 0;
    control.refresh = true;
    if (problem === 'wrong user') { control.error = 'interaction_required'; control.user = bob; }
    if (problem === 'failed probe') { control.error = 'consent_required'; control.probeStatus = 403; }
    if (problem === 'network error') control.error = 'network_error';
    if (problem === 'missing permission') control.omit = ['Mail.Read.Shared'];
    if (problem === 'wrong Graph identity') control.graphUser = bob;
    const response = await cli('mailbox', 'add', team);
    assert.equal(response.code, 1);
    assert.doesNotMatch(JSON.stringify(response), /sensitive|private-probe/);
    assert.equal(requests.filter(r => r.kind === 'device').length, ['wrong user', 'failed probe'].includes(problem) ? 1 : 0);
    assert.equal(urls.filter(u => u.pathname.startsWith('/v1.0/users/')).length, problem === 'failed probe' ? 1 : 0);
    assert.deepEqual(await files(), before);
    assert.equal((await cli('list', '--mailbox', team)).json.error.code, 'UNKNOWN_MAILBOX');
  });
}

test('only allowlisted shared mail is routed; the via identity is checked on each call and cannot write or see calendars', async () => {
  const { cli, manager, control, urls, requests } = await fixture();
  await manager.login('read-write', noop, rw);
  assert.equal((await cli('mailbox', 'add', team)).code, 0);
  for (const [args, suffix] of [[['list'], 'mailFolders/inbox/messages'], [['search', 'keyword'], 'messages'], [['read', 'a/b'], 'messages/a%2Fb']] as const) {
    urls.length = 0;
    assert.equal((await cli(...args, '--mailbox', team.toUpperCase())).code, 0);
    assert.deepEqual(urls.map(u => u.pathname), ['/v1.0/me', `${sharedPath}/${suffix}`]);
    assert.deepEqual(requests.at(-1)!.scopes, sharedScopes);
  }
  for (const [group, command] of [['calendar', 'list'], ['calendar', 'create'], ['draft', 'reply'], ['draft', 'send']]) {
    urls.length = 0;
    const failure = await cli('--mailbox', team, group, command);
    assert.equal(failure.json.error.code, 'SHARED_MAILBOX_READ_ONLY');
    assert.ok(urls.every(u => u.pathname === '/v1.0/me'));
  }
  urls.length = 0;
  control.graphUser = bob;
  assert.equal((await cli('list', '--mailbox', team)).json.error.code, 'IDENTITY_MISMATCH');
  assert.deepEqual(urls.map(u => u.pathname), ['/v1.0/me']);
  urls.length = 0;
  const unknown = await cli('list', '--mailbox', bob);
  assert.equal(unknown.json.error.code, 'UNKNOWN_MAILBOX');
  assert.ok(unknown.json.error.message.includes(team));
  assert.deepEqual(urls, []);
});

test('shared removal and targeted logout cannot remove unrelated accounts or reroute another account’s entries', async () => {
  const { cli, manager, control, files } = await fixture();
  await manager.login('read-only', noop, ro);
  control.user = bob;
  await manager.login('read-only', noop, ro);
  const add = () => cli('mailbox', 'add', team, '--via', bob);
  assert.equal((await add()).code, 0);
  const before = await files();
  for (const args of [['auth', 'default', team], ['mailbox', 'remove', bob], ['mailbox', 'add', team, '--via', alice],
    ['mailbox', 'add', alice], ['mailbox', 'add', 'bad/../../path@example.test'], ['mailbox', 'add', 'other@example.test', '--via', team]]) {
    assert.equal((await cli(...args)).code, 1);
    assert.deepEqual(await files(), before);
  }
  for (const args of [['mailbox', 'remove', team], ['auth', 'logout', '--mailbox', team]]) {
    assert.equal((await cli(...args)).code, 0);
    assert.equal((await cli('list', '--mailbox', team)).json.error.code, 'UNKNOWN_MAILBOX');
    assert.equal((await cli('me', '--mailbox', bob)).json.id, 'bob');
    assert.equal((await add()).code, 0);
  }
  assert.equal((await cli('auth', 'logout', '--mailbox', bob)).code, 0);
  assert.deepEqual((await cli('mailbox', 'list')).json.data.map((m: any) => m.address), [alice]);
  assert.equal((await cli('list', '--mailbox', team)).json.error.code, 'UNKNOWN_MAILBOX');
});

test('a login cannot shadow an existing shared address, remove its via account or corrupt config', async () => {
  const { cli, manager, control, files } = await fixture();
  await manager.login('read-only', noop, ro);
  assert.equal((await cli('mailbox', 'add', bob)).code, 0);
  const before = await files();
  control.user = bob;
  await assert.rejects(manager.login('read-only', noop, ro), { code: 'ALREADY_CONFIGURED' });
  assert.deepEqual(await files(), before);
  assert.equal((await cli('list', '--mailbox', bob)).code, 0);
});

test('v2 connections with distinct people migrate separately, preserving the active identity and both caches', async () => {
  const { root, cli, requests, files } = await fixture();
  const cacheFile = 'cache-00000000-0000-0000-0000-000000000001.json';
  const connection = (app: typeof ro, username: string, file: string) => ({ ...app, homeAccountId: account(username).homeAccountId,
    cacheFile: file, username, meId: account(username).localAccountId });
  await writePrivate('cache.json', JSON.stringify({ user: account(alice) }), root);
  await writePrivate(cacheFile, JSON.stringify({ user: account(bob) }), root);
  await writePrivate('config.json', JSON.stringify({ version: 2, apps: { 'read-only': ro, 'read-write': rw }, active: 'read-write',
    connections: { 'read-only': connection(ro, alice, 'cache.json'), 'read-write': connection(rw, bob, cacheFile) } }), root);
  const before = await files();
  assert.equal((await cli('me')).json.id, 'bob');
  assert.deepEqual((await cli('mailbox', 'list')).json.data.map((m: any) => m.address), [bob, alice]);
  assert.deepEqual(await files(), before);
  assert.equal((await cli('auth', 'default', alice)).code, 0);
  assert.equal((await cli('auth', 'status')).json.mode, 'read-only');
  assert.equal((await cli('auth', 'status', '--mailbox', bob)).json.mode, 'read-write');
  assert.ok(requests.every(r => r.kind === 'silent'));
  assert.deepEqual((await files()).filter(([file]) => file !== 'config.json'), before.filter(([file]) => file !== 'config.json'));
});

test('import-cache can add another person in the same mode but never overwrite a login or cross an explicit selector', async () => {
  const { manager, cli, files } = await fixture();
  const dir = await mkdtemp(join(tmpdir(), 'outlook-import-'));
  await writePrivate('cache.json', JSON.stringify({ user: account(bob) }), dir);
  await manager.login('read-only', noop, ro);
  const before = await files();
  const args = ['auth', 'import-cache', '--from', join(dir, 'cache.json')];
  assert.equal((await cli(...args, '--mailbox', alice)).json.error.code, 'IDENTITY_MISMATCH');
  assert.deepEqual(await files(), before);
  assert.equal((await cli(...args)).json.id, 'bob');
  const after = await files();
  assert.equal((await cli(...args)).json.error.code, 'ALREADY_CONFIGURED');
  assert.deepEqual(await files(), after);
  assert.equal((await cli('me')).json.id, 'alice');
});

test('parallel account and shared reads may refresh without rewriting v3 or disabling either route', async () => {
  const { root, cli, manager, control } = await fixture();
  await manager.login('read-only', noop, ro);
  assert.equal((await cli('mailbox', 'add', team)).code, 0);
  const before = await readPrivate('config.json', root);
  control.refresh = true;
  const results = await Promise.all([team, alice, team, alice, alice, team].map(address => cli('list', '--mailbox', address)));
  for (const result of results) assert.deepEqual(result.json, [{ id: 'item' }]);
  assert.equal(await readPrivate('config.json', root), before);
  assert.equal((await manager.connection(team)).me.id, 'alice');
});

test('incremental consent must preserve the required via-mode grant and never request shared write permissions', async () => {
  const { manager, control, files, requests, cli } = await fixture();
  await manager.login('read-write', noop, rw);
  const before = await files();
  control.error = 'consent_required';
  control.omit = ['Calendars.ReadWrite'];
  const response = await cli('mailbox', 'add', team);
  assert.deepEqual(requests.at(-1)?.scopes, [...base, 'Calendars.ReadWrite', 'Mail.ReadWrite', 'Mail.Send', 'Mail.Read.Shared']);
  assert.equal(response.code, 1);
  assert.equal(response.json.error.code, 'INSUFFICIENT_SCOPE');
  assert.deepEqual(await files(), before);
});
