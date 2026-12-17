import { test } from 'node:test';
import assert from 'node:assert/strict';
import { GraphClient } from '../src/graph.js';

test('list follows Graph nextLink until the requested limit, without fetching bodies', async () => {
  const urls: URL[] = [];
  const fakeFetch: typeof fetch = async (input, init) => {
    assert.equal(init?.method, 'GET');
    const url = new URL(String(input));
    urls.push(url);
    return new Response(JSON.stringify(urls.length === 1
      ? { value: [{ id: '1' }, { id: '2' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skiptoken=next' }
      : { value: [{ id: '3' }, { id: '4' }] }), { status: 200 });
  };
  const client = new GraphClient('test-token', fakeFetch);
  const messages = await client.list('inbox', 3);
  assert.deepEqual(messages.map(m => m.id), ['1', '2', '3']);
  assert.equal(urls.length, 2);
  assert.equal(urls[0]!.searchParams.get('$top'), '3');
  assert.equal(urls[0]!.searchParams.get('$select'), 'id,subject,from,receivedDateTime,bodyPreview,isRead,hasAttachments');
});

test('search encodes the query and requests only message summaries', async () => {
  let called: URL | undefined;
  const fakeFetch: typeof fetch = async (input) => {
    called = new URL(String(input));
    return new Response(JSON.stringify({ value: [{ id: 'found' }] }), { status: 200 });
  };
  const messages = await new GraphClient('test-token', fakeFetch).search('quarterly "report"', 5);
  assert.deepEqual(messages.map(m => m.id), ['found']);
  assert.equal(called?.pathname, '/v1.0/me/messages');
  assert.equal(called?.searchParams.get('$search'), '"quarterly \\"report\\""');
  assert.equal(called?.searchParams.get('$top'), '5');
});

test('search follows nextLink to fill the requested limit', async () => {
  let calls = 0;
  const fakeFetch: typeof fetch = async () => {
    calls++;
    return new Response(JSON.stringify(calls === 1
      ? { value: [{ id: 'first' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skiptoken=next' }
      : { value: [{ id: 'second' }] }), { status: 200 });
  };
  const messages = await new GraphClient('test-token', fakeFetch).search('anything', 2);
  assert.deepEqual(messages.map(m => m.id), ['first', 'second']);
  assert.equal(calls, 2);
});

test('read requests a single encoded message ID and text body without mutation', async () => {
  let called: URL | undefined;
  const fakeFetch: typeof fetch = async (input, init) => {
    called = new URL(String(input));
    assert.equal(init?.method, 'GET');
    assert.equal(new Headers(init?.headers).get('Prefer'), 'outlook.body-content-type="text"');
    return new Response(JSON.stringify({ id: 'a/b', subject: 'Hello', body: { contentType: 'text', content: 'Test' } }), { status: 200 });
  };
  const message = await new GraphClient('test-token', fakeFetch).read('a/b');
  assert.equal(message.body?.content, 'Test');
  assert.equal(called?.pathname, '/v1.0/me/messages/a%2Fb');
});

test('me identifies the authenticated account and rejects a cross-origin page link', async () => {
  const fakeFetch: typeof fetch = async (input) => {
    const url = new URL(String(input));
    if (url.pathname === '/v1.0/me') {
      return new Response(JSON.stringify({ id: 'user-1', mail: 'person@example.com' }), { status: 200 });
    }
    return new Response(JSON.stringify({ value: [{ id: '1' }], '@odata.nextLink': 'https://evil.example/steal' }), { status: 200 });
  };
  const client = new GraphClient('test-token', fakeFetch);
  assert.equal((await client.me()).mail, 'person@example.com');
  await assert.rejects(client.list('inbox', 2), /outside the signed-in mailbox/);
});

test('shared clients pin reads and continuation links to the exact encoded mailbox and collection', async () => {
  const grant = { mode: 'read-write' as const, scopes: ['User.Read', 'Mail.Read', 'Mail.Read.Shared', 'Calendars.ReadWrite', 'Mail.ReadWrite', 'Mail.Send'],
    sharedAddress: 'team+news@example.test', expiresAt: Date.now() + 3600000 };
  const root = 'https://graph.microsoft.com/v1.0/users/team%2Bnews%40example.test';
  const calls: string[] = [];
  let next = `${root}/messages?page=2`;
  const client = new GraphClient('synthetic', async input => {
    const url = new URL(String(input));
    calls.push(url.pathname);
    return Response.json({ value: [{ id: 'a' }], '@odata.nextLink': url.searchParams.has('page') ? undefined : next });
  }, grant);
  assert.equal((await client.search('hello', 2)).length, 2);
  next = `${root}/mailFolders/inbox/messages?page=2`;
  assert.equal((await client.list('inbox', 2)).length, 2);
  await client.read('a/b');
  const base = new URL(root).pathname;
  assert.deepEqual(calls, [`${base}/messages`, `${base}/messages`, `${base}/mailFolders/inbox/messages`, `${base}/mailFolders/inbox/messages`, `${base}/messages/a%2Fb`]);
  for (const escape of ['https://graph.microsoft.com/v1.0/me/messages', `${root}.evil/messages`, `${root}/calendar`,
    `${root}/../different%40example.test/messages`, `${root.replace('graph.microsoft.com', 'other.test')}/messages`,
    `${root.replace('https://', 'https://user@')}/messages`, `${root}/messages#fragment`]) {
    next = escape;
    calls.length = 0;
    await assert.rejects(client.search('hello', 2), /outside/);
    assert.deepEqual(calls, [`${base}/messages`]);
  }
  next = 'https://graph.microsoft.com/v1.0/users/team+news@example.test/messages?page=2';
  assert.equal((await client.search('hello', 2)).length, 2, 'Graph can return a literal @ in the same mailbox segment');
  assert.equal(calls.at(-1), `${base}/messages`);
  calls.length = 0;
  await assert.rejects(client.calendars(), { code: 'SHARED_MAILBOX_READ_ONLY' });
  await assert.rejects(client.sendDraft('a'), { code: 'SHARED_MAILBOX_READ_ONLY' });
  await assert.rejects(client.me());
  assert.deepEqual(calls, []);
});
