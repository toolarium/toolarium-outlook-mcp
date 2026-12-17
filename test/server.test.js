/*
 * server.test.js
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
// Runs the real server over MCP with a real headless browser against fake-outlook.js.
import test, { after, before } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { startFakeOutlook } from './fake-outlook.js';

const entry = fileURLToPath(new URL('../src/index.js', import.meta.url));
const november = { from: '2026-11-01', to: '2026-11-30' };
let fake;
let client;
let dir;

before(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-'));
  fake = await startFakeOutlook();
  client = new Client({ name: 'test', version: '1' });
  await client.connect(new StdioClientTransport({
    command: process.execPath,
    args: [entry],
    env: { ...process.env, OUTLOOK_URL: fake.url, OUTLOOK_STATE_DIR: path.join(dir, 'state') },
  }));
});

after(async () => {
  await client?.close();
  fake?.close();
  fs.rmSync(dir, { recursive: true, force: true, maxRetries: 20, retryDelay: 250 });
});

async function call(name, args = {}) {
  const result = await client.callTool({ name, arguments: args }, undefined, { timeout: 180_000 });
  const text = result.content[0].text;
  return result.isError ? { error: text } : JSON.parse(text);
}

test('lists events of the requested range only', async () => {
  const r = await call('list_events', november);
  assert.deepEqual(r.problems, []);
  assert.deepEqual(r.events.map((e) => e.subject), ['Project "X" ü', 'Focus time', 'Holiday']);
  assert.equal(r.events[0].start, '2026-11-03 09:00');
  assert.equal(r.events[0].recurring, true);
});

test('pages forward to later months', async () => {
  const r = await call('list_events', { from: '2026-12-01', to: '2027-02-28' });
  assert.deepEqual(r.problems, []);
  assert.deepEqual(r.events.map((e) => e.subject), ['Other month', 'February']);
});

test('returns event attendees', async () => {
  const r = await call('get_event', { id: 'ev/1+a=' });
  assert.deepEqual(r.attendees, ['Test Owner <owner@example.com>', 'Bob <bob@client.example>']);
});

test('scrolls the mail list to the start date, past a pinned old mail', async () => {
  const r = await call('search_mail', { folder: 'sentitems', ...november });
  assert.deepEqual(r.problems, []);
  assert.deepEqual(r.mails.map((m) => m.id), ['m/1+=', 'm2', 'm3']);
});

test('tells the inbox from other folders', async () => {
  const r = await call('search_mail', { folder: 'inbox', ...november });
  assert.deepEqual(r.mails.map((m) => m.id), ['in1']);
});

test('reads a mail without marking it as read', async () => {
  const r = await call('get_mail', { id: 'm/1+=' });
  assert.equal(r.body, 'Hello & welcome\nLine 2');
  assert.deepEqual(r.to, ['Ann Client <ann@client.example>']);
  assert.ok(fake.state.seen.includes('GetConversationItems'));
  assert.ok(!fake.state.seen.includes('MarkAsRead'));
});

test('lists drafts by their last change and reports those without a date', async () => {
  const r = await call('search_mail', { folder: 'drafts', ...november });
  assert.deepEqual(r.mails.map((m) => [m.id, m.sent]), [['d1', '2026-11-15 10:00']]);
  assert.deepEqual(r.problems, ['1 mails without a date are not listed.']);
});

test('conversation view: opens threads and keeps only mails of the folder', async () => {
  fake.state.threads = true;
  const r = await call('search_mail', { folder: 'sentitems', ...november });
  fake.state.threads = false;
  assert.deepEqual(r.mails.map((m) => m.id), ['m/1+=', 'm2']);
});

test('reports a missing login', async () => {
  fake.state.loggedIn = false;
  const r = await call('list_events', november);
  fake.state.loggedIn = true;
  assert.match(r.error, /Not logged in/);
});
