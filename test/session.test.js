/*
 * session.test.js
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
// Resilience of the browser session: a shared profile, a crashed page, time limits.
import test, { after, before } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { loadConfig } from '../src/config.js';
import { Outlook } from '../src/outlook.js';
import { createServer } from '../src/server.js';
import { Session } from '../src/session.js';
import { startFakeOutlook } from './fake-outlook.js';

let fake;
let dir;
const sessions = [];

before(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-'));
  fake = await startFakeOutlook();
});

after(async () => {
  for (const s of sessions) await s.close();
  fake.close();
  fs.rmSync(dir, { recursive: true, force: true, maxRetries: 20, retryDelay: 250 });
});

function session(overrides = {}) {
  const s = new Session(loadConfig({ url: fake.url, stateDir: dir, loginGraceMs: 2_000, timeoutMs: 8_000, ...overrides }));
  sessions.push(s);
  return s;
}

async function connect(s) {
  const client = new Client({ name: 'test', version: '1' });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(s, new Outlook(s, s.config)).connect(a);
  await client.connect(b);
  return async (name, args) => {
    const { isError, content } = await client.callTool({ name, arguments: args }, undefined, { timeout: 120_000 });
    return isError ? { error: content[0].text } : JSON.parse(content[0].text);
  };
}

test('a profile in use by another process is waited for, then reported', async () => {
  const first = session();
  await first.open();
  const second = session({ profileWaitMs: 3_000 });
  await assert.rejects(second.open(), /Another outlook-mcp process/);
  await first.close();
  await second.open(); // free again
  assert.ok(second.page);
  await second.close();
});

test('a crashed page is replaced by the next call', async () => {
  const s = session();
  await s.open();
  const crashed = s.page;
  await crashed.goto('chrome://crash').catch(() => {});
  for (let i = 0; i < 50 && !crashed.isClosed(); i++) await new Promise((r) => setTimeout(r, 100));
  assert.ok(crashed.isClosed(), 'the crashed page was closed');
  await s.open();
  assert.notEqual(s.page, crashed);
  assert.equal(s.page.isClosed(), false);
  await s.close();
});

test('a call returns what it has at its time limit', async () => {
  const s = session({ callTimeLimitMs: 3_000 });
  const call = await connect(s);
  const started = Date.now();
  const r = await call('list_events', { from: '2026-12-01', to: '2027-02-28' }); // needs paging over months
  assert.ok(Date.now() - started < 20_000, 'stopped early');
  const reported = r.error || r.problems.join(' ');
  assert.match(reported, /time limit/);
  clearTimeout(s.idleTimer);
  await s.close();
});

test('periods are limited, so that one call cannot take hours', async () => {
  const s = session({ callTimeLimitMs: 1 }); // the year below need not be read
  const call = await connect(s);
  const r = await call('search_mail', { folder: 'inbox', from: '2025-01-01', to: '2026-12-31' });
  assert.match(r.error, /at most 366 days/);
  const year = await call('list_events', { from: '2026-01-01', to: '2026-12-31' });
  assert.doesNotMatch(year.error || '', /at most/, 'a whole year is fine');
  clearTimeout(s.idleTimer);
  await s.close();
});

test('after login, reading uses a tab of its own, and the user can work in the login tab', async () => {
  const s = session({ userWindowHeadless: true });
  await s.startLogin();
  const login = s.loginPage;
  assert.ok(await s.waitForLogin(10_000), 'login detected');
  await s.visit('/mail/inbox', (c) => c.length > 1);
  assert.ok(s.page && s.page !== login, 'reading has a tab of its own');
  assert.equal(new URL(login.url()).pathname, '/mail/', 'reading left the login tab alone');

  const sent = () => fake.state.seen.filter((a) => a === 'SendItem').length;
  const send = (page) => page.evaluate(() => fetch('/owa/service.svc?action=SendItem', {
    method: 'POST', headers: { 'x-owa-urlpostdata': encodeURIComponent('{"Body":{}}') },
  }).then((r) => r.status));
  const before = sent();
  await send(login);
  assert.equal(sent(), before + 1, 'the user can send from the login tab');

  const [popup] = await Promise.all([s.context.waitForEvent('page'), login.evaluate(() => { window.open('/mail/'); })]);
  for (let i = 0; i < 50 && !s.userPages.has(popup); i++) await new Promise((r) => setTimeout(r, 100));
  await send(popup);
  assert.equal(sent(), before + 2, 'and from a window opened from it');

  await assert.rejects(send(s.page), 'the reading tab stays read-only');
  assert.equal(sent(), before + 2);
  await s.close();
});

/** A page that loads slower than the navigation timeout is waited for, not reported as failed. */
test('a slow page is waited for', async () => {
  const s = session({ pageResponseMs: 1_000 });
  fake.state.slowPageMs = 4_000; // longer than navigation timeout and login grace together
  try {
    const captures = await s.visit('/mail/inbox', (c) => c.length > 1);
    assert.ok(captures.length > 1, 'Outlook loaded its data');
  } finally {
    fake.state.slowPageMs = 0;
    await s.close();
  }
});

test('overlong inputs are refused', async () => {
  const s = session();
  const call = await connect(s);
  const r = await call('search_mail', { from: '2026-11-01', to: '2026-11-30', query: 'x'.repeat(201) });
  assert.match(r.error, /query/i);
  assert.match((await call('get_mail', { id: 'x'.repeat(1_001) })).error, /id/i);
  assert.equal(s.context, undefined, 'refused before the browser started');
});

test('the reading tab cannot post to unknown addresses, reads still work', async () => {
  const s = session();
  const captures = await s.visit('/mail/inbox', (c) => c.length > 1);
  assert.ok(captures.length > 1, 'Outlook loaded its data');
  const post = (path) => s.page.evaluate((p) => fetch(p, { method: 'POST' }).then((r) => r.status), path);
  await assert.rejects(post('/ows/beta/settings'));
  await assert.rejects(post('/owa/service.svc?action=GetAndMarkRead'));
  assert.equal(await post('/owa/startupdata.ashx'), 200);
  await s.close();
});
