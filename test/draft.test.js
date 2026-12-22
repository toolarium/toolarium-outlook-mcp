/*
 * draft.test.js
 *
 * Copyright by toolarium, all rights reserved.
 *
 * This file is part of the toolarium outlook-mcp.
 *
 * The outlook-mcp is free software: you can redistribute it and/or modify
 * it under the terms of the GNU General Public License as published by
 * the Free Software Foundation, either version 3 of the License, or
 * (at your option) any later version.
 *
 * The outlook-mcp is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
 * GNU General Public License for more details.
 *
 * You should have received a copy of the GNU General Public License
 * along with toolarium-outlook-mcp. If not, see <http://www.gnu.org/licenses/>.
 */
// The "user window" is hidden here, so that tests do not open windows on the desktop.
import test, { after, before } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { loadConfig } from '../src/config.js';
import { eventLink, mailLink } from '../src/draft.js';
import { Outlook } from '../src/outlook.js';
import { createServer } from '../src/server.js';
import { Session, profileInUse, showsId } from '../src/session.js';
import { startFakeOutlook } from './fake-outlook.js';

const november = { from: '2026-11-01', to: '2026-11-30' };
let fake;
let session;
let config;
let dir;

before(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-'));
  fake = await startFakeOutlook();
  config = loadConfig({ url: fake.url, stateDir: dir, userWindowHeadless: true, loginGraceMs: 2_000, timeoutMs: 8_000 });
  session = new Session(config);
});

after(async () => {
  await session.queue; // the browser may still be closing after the last draft
  await session.close();
  fake.close();
  fs.rmSync(dir, { recursive: true, force: true, maxRetries: 20, retryDelay: 250 });
});

async function connect(options) {
  const client = new Client({ name: 'test', version: '1' });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(session, new Outlook(session, config), options).connect(a);
  await client.connect(b);
  const call = async (name, args) => {
    const { isError, content } = await client.callTool({ name, arguments: args }, undefined, { timeout: 120_000 });
    return isError ? { error: content[0].text } : JSON.parse(content[0].text);
  };
  return { client, call };
}

const count = (action) => fake.state.seen.filter((a) => a === action).length;
const until = async (check) => {
  for (let i = 0; i < 100 && !check(); i++) await new Promise((r) => setTimeout(r, 100));
  assert.ok(check());
};

test('links', () => {
  assert.equal(mailLink({ to: ['a@b.c', 'd@e.f'], subject: 'A & B +1' }), '/mail/deeplink/compose?to=a%40b.c%3Bd%40e.f&subject=A%20%26%20B%20%2B1');
  const query = (event) => new URL(eventLink(event), 'http://x').searchParams;
  const timed = query({ subject: 'S', start: '2026-12-17T09:00', end: '2026-12-17T10:30' });
  assert.equal(+new Date(timed.get('startdt')), +new Date(2026, 11, 17, 9));
  assert.match(timed.get('startdt'), /^2026-12-17T09:00:00[+-]\d\d:\d\d$/);
  const allDay = query({ subject: 'S', start: '2026-12-31', end: '2026-12-31', allDay: true });
  assert.deepEqual([allDay.get('startdt'), allDay.get('enddt')], ['2026-12-31', '2027-01-01']);
  assert.throws(() => eventLink({ subject: 'S', start: '2026-12-17T10:00', end: '2026-12-17T10:00' }), /after the start/);
  assert.throws(() => eventLink({ subject: 'S', start: '2026-12-17T25:00', end: '2026-12-18T10:00' }), /Invalid time/);
});

test('draft tools exist only when allowed', async () => {
  const names = async (options) => (await (await connect(options)).client.listTools()).tools.map((t) => t.name);
  assert.ok(!(await names()).some((n) => n.startsWith('draft')));
  assert.ok((await names({ allowDrafts: true })).includes('draft_reply'));
});

test('a draft is filled in, not sent, and reading stays read-only next to it', async () => {
  const { call } = await connect({ allowDrafts: true });
  await call('list_events', november); // starts the hidden browser first
  const body = 'Hello Ann,\n\n<b>not html</b>\nBye';
  const r = await call('draft_mail', { to: ['ann@client.example'], subject: 'Offer', body });
  assert.deepEqual(r.problems, []);
  assert.deepEqual(r.recipients, { to: ['ann@client.example'], cc: [] });
  assert.match(r.tellUser, /recipients \(To: ann@client\.example\)/);
  const [draft] = session.drafts;
  assert.equal(await draft.locator('#to').innerText(), 'ann@client.example');
  assert.match(await draft.locator('#body').innerText(), /^Hello Ann,\s+<b>not html<\/b>\s+Bye\s*My signature/);
  assert.ok(!draft.url().includes('Hello'));
  assert.equal(count('CreateItem'), 1); // Outlook may save the draft
  assert.equal(count('SendItem'), 0);

  const mail = await call('get_mail', { id: 'm2' });
  assert.equal(mail.subject, 'Offer');
  assert.equal(count('MarkAsRead'), 0);
  assert.ok(!draft.isClosed());
  assert.match((await call('login', {})).error, /draft window is still open/);

  await draft.locator('#send').click(); // what the user does
  await until(() => count('SendItem') === 1);
  await draft.close();
  await until(() => !session.context); // no empty window is left behind
});

test('a Markdown table becomes a real table', async () => {
  const { call } = await connect({ allowDrafts: true });
  const r = await call('draft_mail', { subject: 'Table', body: 'Hello\n\n| A | B |\n|---|---|\n| 1 <b> | x \\| y |\n\nBye' });
  assert.deepEqual(r.problems, []);
  const [draft] = session.drafts;
  assert.deepEqual(await draft.locator('#body th, #body td').allInnerTexts(), ['A', 'B', '1 <b>', 'x | y']);
  assert.match(await draft.locator('#body').innerText(), /^Hello[^]*Bye\s+My signature/);
  await session.close();
});

test('a reply is opened by its exact button and filled in, not sent', async () => {
  const { call } = await connect({ allowDrafts: true });
  const sent = count('SendItem');
  const r = await call('draft_reply', { id: 'in1', body: 'Thanks\nBye' });
  assert.deepEqual(r.problems, []);
  assert.equal(r.expectedRecipient, 'Ann Client <ann@client.example>');
  const [draft] = session.drafts;
  assert.match(await draft.locator('#body').innerText(), /^Thanks\s+Bye\s+My signature/);
  assert.equal(await draft.locator('#to').innerText(), 'Ann Client');
  assert.equal(count('SendItem'), sent);
  await session.close();

  assert.deepEqual((await call('draft_reply', { id: 'in1', body: 'Thanks', reply_all: true })).problems, []);
  assert.equal(await [...session.drafts][0].locator('#to').innerText(), 'Ann Client; Internal');
  await session.close();
});

/** Text goes in once, into the body only, although the recipients take the focus and the editor formats it. */
test('the text lands once, in the body only', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.stealFocus = 1;
  fake.state.autoformat = true;
  const r = await call('draft_mail', { to: ['ann@client.example'], subject: 'Quotes', body: 'Say "hello there" to Ann\nBye' });
  fake.state.stealFocus = 0;
  fake.state.autoformat = false;
  assert.deepEqual(r.problems, []);
  const [draft] = session.drafts;
  assert.equal(await draft.locator('#to').innerText(), 'ann@client.example');
  const text = await draft.locator('#body').innerText();
  assert.equal(text.split('hello there').length - 1, 1, 'inserted once');
  assert.match(text, /^Say \u201Chello there\u201C to Ann\s+Bye\s*My signature/);
  await session.close();
});

/** If the body never gets the focus, the text is not typed anywhere else. */
test('without the focus in the body, nothing is inserted', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.stealFocus = 99;
  const r = await call('draft_mail', { to: ['ann@client.example'], subject: 'Focus', body: 'Some longer text' });
  fake.state.stealFocus = 0;
  assert.deepEqual(r.problems, ['The text could not be inserted. Show it to the user for copying.']);
  const [draft] = session.drafts;
  assert.equal(await draft.locator('#to').innerText(), 'ann@client.example');
  assert.doesNotMatch(await draft.locator('#body').innerText(), /longer/);
  await session.close();
});

/** Text that is on the page anyway, e.g. in the signature, does not count as inserted. */
test('text that is there by chance is not taken for inserted', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.stealFocus = 99;
  const r = await call('draft_mail', { subject: 'Chance', body: 'signature' });
  fake.state.stealFocus = 0;
  assert.deepEqual(r.problems, ['The text could not be inserted. Show it to the user for copying.']);
  await session.close();
});

test('a browser that still holds the profile is recognised', () => {
  assert.ok(profileInUse('browserType.launchPersistentContext: Target page, context or browser has been closed\n<process did exit: exitCode=21, signal=null>'));
  assert.ok(!profileInUse('browserType.launchPersistentContext: Executable doesn\'t exist at C:\\x\\msedge.exe'));
});

/** Outlook may put the conversation id into the address instead of the mail id. */
test('a reply opens when the address names the conversation', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.conversationUrl = true;
  const r = await call('draft_reply', { id: 'in1', body: 'Thanks\nBye' });
  fake.state.conversationUrl = false;
  assert.match(r.status, /reply is open/);
  // the open mail may be another one of the conversation, so the user is told to check
  assert.equal(r.problems.length, 1);
  assert.match(r.problems[0], /another mail of it/);
  const [draft] = session.drafts;
  assert.match(new URL(draft.url()).pathname, /conv-1/);
  assert.match(await draft.locator('#body').innerText(), /^Thanks\s+Bye\s+My signature/);
  await session.close();
});

test('ids are found in the address, encoded or not', () => {
  assert.ok(showsId('https://x/mail/inbox/id/AAQk%2Fa%2Bb%3D', ['AAMk1', 'AAQk/a+b=']));
  assert.ok(showsId('https://x/mail/id/m%2F1%2B%3D', ['m/1+=']));
  assert.ok(!showsId('https://x/mail/inbox/id/other', ['m/1+=', 'conv-1']));
});

test('an unknown reply button or mail leads to no wrong reply', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.replyLabel = 'Svara';
  const r = await call('draft_reply', { id: 'in1', body: 'Thanks' });
  fake.state.replyLabel = 'Antworten';
  assert.match(r.status, /could not be opened/);
  assert.equal(await [...session.drafts][0].locator('#body').count(), 0);
  await session.close();
  assert.match((await call('draft_reply', { id: 'nope', body: 'Thanks' })).error, /not found/);
  await until(() => !session.context); // the window opened to read the mail does not stay
});

test('calendar entry with attendees', async () => {
  const { call } = await connect({ allowDrafts: true });
  const r = await call('draft_event', { subject: 'Review', start: '2026-12-17T09:00', end: '2026-12-17T10:00', attendees: ['ann@client.example'], location: 'Room 1' });
  assert.deepEqual(r.problems, []);
  assert.match(r.tellUser, /invitation/);
  assert.deepEqual(r.recipients, { attendees: ['ann@client.example'] });
  assert.match(r.tellUser, /Attendees: ann@client\.example/);
  const [draft] = session.drafts;
  assert.equal(new URL(draft.url()).searchParams.get('location'), 'Room 1');
  await session.close();
  assert.match((await call('draft_event', { subject: 'x', start: '2026-12-17T09:00', end: '2026-12-17T10:00', attendees: ['nobody'] })).error, /email/i);
});

test('there is no Bcc, so that no recipient can hide', async () => {
  const { call } = await connect({ allowDrafts: true });
  const r = await call('draft_mail', { to: ['ann@client.example'], bcc: ['spy@evil.example'], subject: 'x', body: 'x' });
  assert.match(r.error, /bcc/i);
  assert.equal(session.drafts.size, 0, 'no window was opened');
  assert.ok(!mailLink({ to: ['a@b.example'], bcc: ['spy@evil.example'], subject: 'x' }).includes('spy'));
  const { tools } = await (await connect({ allowDrafts: true })).client.listTools();
  assert.ok(!('bcc' in tools.find((t) => t.name === 'draft_mail').inputSchema.properties));
});

test('a missing login is reported and leaves no window', async () => {
  const { call } = await connect({ allowDrafts: true });
  fake.state.loggedIn = false;
  const r = await call('draft_mail', { subject: 'Offer', body: 'x' });
  fake.state.loggedIn = true;
  assert.match(r.error, /Not logged in/);
  await until(() => !session.context);
});
