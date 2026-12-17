/*
 * unit.test.js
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
import fs from 'node:fs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { isWriteRequest } from '../src/guard.js';
import { extract, htmlToText, person, shape } from '../src/parse.js';
import { parseRange } from '../src/dates.js';
import { addressOf, firstGap, Outlook } from '../src/outlook.js';
import { debug, setDebug, where } from '../src/log.js';
import { loadConfig } from '../src/config.js';
import { Session } from '../src/session.js';

const post = (url, body) => isWriteRequest({ url, method: 'POST', body });

test('guard blocks writes and unknown actions, allows reads', () => {
  const owa = 'https://outlook.office.com/owa/service.svc?action=';
  for (const a of ['GetItem', 'FindItem', 'FindConversation', 'GetCalendarView']) assert.equal(post(owa + a), false, a);
  for (const a of ['SendItem', 'CreateItem', 'UpdateItem', 'DeleteItem', 'MarkAsRead', 'ApplyConversationAction', 'Whatever', '']) {
    assert.equal(post(owa + a), true, a);
  }
  assert.equal(post('https://outlook.office.com/api/v2.0/me/sendmail'), true);
  assert.equal(post('https://outlook.office.com/owa/startupdata.ashx?app=Mail'), false);
  assert.equal(post('https://outlook.office.com/graphql', '{"query":"mutation M { x }"}'), true);
  assert.equal(post('https://outlook.office.com/graphql', '{"query":"query Q { x }"}'), false);
  assert.equal(isWriteRequest({ url: 'https://outlook.office.com/x', method: 'DELETE' }), true);
});

test('guard blocks what is not known to be a read', () => {
  const owa = 'https://outlook.office.com/owa/service.svc?action=';
  // read verbs with a change in the name, a lower-case name, or no name
  for (const a of ['GetAndMarkRead', 'SyncAndUpdateItems', 'getitem', 'Get', 'IssueX']) assert.equal(post(owa + a), true, a);
  // whole words only: these stay reads
  for (const a of ['GetUserSettings', 'ResolveAddress', 'SubscribeToNotification', 'GetConversationItems']) assert.equal(post(owa + a), false, a);
  // the action may come in a header
  assert.equal(isWriteRequest({ url: 'https://outlook.office.com/owa/service.svc', method: 'POST', headers: { action: 'GetItem' } }), false);
  assert.equal(isWriteRequest({ url: 'https://outlook.office.com/owa/service.svc', method: 'POST', headers: { action: 'MarkAsRead' } }), true);
  // other hosts and unknown paths
  assert.equal(post('https://substrate.office.com/ows/v1.0/MarkRead'), true);
  assert.equal(post('https://graph.microsoft.com/v1.0/me/messages/1'), true);
  assert.equal(post('https://outlook.office.com/ows/beta/settings'), true);
  assert.equal(post('https://browser.events.data.microsoft.com/OneCollector/1.0/'), true);
  assert.equal(post('https://substrate.office.com/search/api/v2/query'), false);
  // GraphQL: only queries that are written out
  assert.equal(post('https://outlook.office.com/graphql', '{"operationName":"X","extensions":{"persistedQuery":{"sha256Hash":"ab"}}}'), true);
  assert.equal(post('https://outlook.office.com/graphql', '[{"query":"query A { x }"},{"query":"mutation B { y }"}]'), true);
  assert.equal(post('https://outlook.office.com/graphql', '{"query":"# comment\\n{ x }"}'), false);
  assert.equal(post('https://outlook.office.com/graphql', 'not json'), true);
  // sign-in stays possible, also silently while reading
  assert.equal(post('https://login.microsoftonline.com/common/oauth2/v2.0/token'), false);
  assert.equal(isWriteRequest({ url: 'https://outlook.office.com/owa/', method: 'POST', navigation: true }), false);
});

test('parsing helpers', () => {
  assert.equal(person({ Mailbox: { Name: 'A', EmailAddress: 'a@b.c' } }), 'A <a@b.c>');
  assert.equal(person({ Name: 'A', EmailAddress: '/O=X/CN=a' }), 'A');
  assert.equal(htmlToText('<p>a&nbsp;&lt;b&gt;</p><script>x</script><p>&#252;</p>'), 'a <b>\nü');
  assert.deepEqual(shape({ Subject: 'secret', 'a@b.c': 1, __type: 'Message:#Exchange' }),
    { Subject: 'string', '<key>': 'number', __type: 'Message:#Exchange' });
});

test('HTML conversion takes linear time, also for crafted mails', () => {
  assert.equal(htmlToText('<P CLASS="x">a</P><BR/>b<!-- c --><Style>x</STYLE >d &AMP; &#x41;&#65;'), 'a\n\nbd & AA');
  assert.equal(htmlToText('1 < 2 and 3 > 2 <3'), '1 < 2 and 3 > 2 <3');
  assert.equal(htmlToText('a<style>unclosed'), 'aunclosed');
  assert.equal(htmlToText('&amp;lt;'), '&lt;', 'decoded once');
  for (const piece of ['<a', '<style', '<head>', '<!--', '<p ', '&#x', ' \n', '</', '<a>']) {
    const started = Date.now();
    htmlToText(piece.repeat(400_000));
    assert.ok(Date.now() - started < 2_000, `${JSON.stringify(piece)} took ${Date.now() - started} ms`);
  }
});

test('plain text bodies keep their "<", and parsing does not change cached data', () => {
  const item = (id, body) => ({ __type: 'Message:#Exchange', ItemId: { Id: id }, Subject: 's', DateTimeSent: '2026-11-01T10:00:00', ...body });
  const capture = (json) => ({ request: null, json });
  const a = capture([item('t', { Body: { BodyType: 'Text', Value: 'x <b> y' } }), item('h', { Body: { BodyType: 'HTML', Value: '<b>bold</b>' } })]);
  const b = capture([item('t', { Subject: 'changed', Preview: 'p' })]);
  const mails = extract([a]).mails;
  assert.equal(mails.get('t').body, 'x <b> y');
  assert.equal(mails.get('h').body, 'bold');
  assert.equal(extract([a, b]).mails.get('t').subject, 'changed');
  assert.equal(extract([a]).mails.get('t').subject, 's', 'merging copied the item');
  assert.equal(extract([capture([item('u', { Body: 'plain <text> without markup' })])]).mails.get('u').body, 'plain <text> without markup');
});

test('a call can be cancelled, and gets a time limit', async () => {
  const session = new Session(loadConfig({ callTimeLimitMs: 50 }));
  let ran = false;
  await assert.rejects(session.exclusive(async () => { ran = true; }, { signal: AbortSignal.abort() }), /cancelled/);
  assert.equal(ran, false);

  const controller = new AbortController();
  const cancelled = session.exclusive(async () => {
    assert.equal(session.stopping, false);
    controller.abort();
    return session.stopping;
  }, { signal: controller.signal });
  assert.equal(await cancelled, true);

  const timed = await session.exclusive(async () => {
    await new Promise((r) => setTimeout(r, 120));
    return session.stopping;
  });
  assert.equal(timed, true);
  assert.equal(session.stopping, false, 'only during a call');
  clearTimeout(session.idleTimer);
});

test('the own address must match as a whole', () => {
  assert.equal(addressOf('Ann <ANN@corp.example> '), 'ann@corp.example');
  assert.equal(addressOf('ann@corp.example'), 'ann@corp.example');
  assert.equal(addressOf('Ann'), '');
  const outlook = new Outlook(null, { ownerName: '', ownerEmail: 'ann@corp.example' });
  assert.equal(outlook.isOwn('Ann <Ann@Corp.example>'), true);
  assert.equal(outlook.isOwn('Jo <joann@corp.example>'), false);
  assert.equal(outlook.isOwn('Ann <ann@corp.example.evil>'), false);
  const mail = { from: 'Jo <joann@corp.example>', to: ['Bob <bob@x.example>'] };
  assert.equal(outlook.replyRecipient(mail), mail.from);
  assert.equal(outlook.replyRecipient({ ...mail, from: 'ann@corp.example' }), mail.to[0]);
});

test('diagnose leaves out keys that are data', () => {
  const categories = { Alpha: { Color: 1 }, Beta: { Color: 2 }, Gamma: { Color: 3 }, Delta: { Color: 4 } };
  assert.deepEqual(shape({ Categories: categories }), { Categories: { '<key>': { Color: 'number' } } });
  const start = { DateTime: 'x', TimeZone: 'y' };
  assert.deepEqual(shape({ Start: start, End: start, Subject: 's', Id: 1 }),
    { Start: { DateTime: 'string', TimeZone: 'string' }, End: { DateTime: 'string', TimeZone: 'string' }, Subject: 'string', Id: 'number' });
  assert.deepEqual(shape({ Report_20261101: 1, ['A'.repeat(41)]: 2 }), { '<key>': 'number' });
});

test('debug output goes to stderr, without queries or ids', () => {
  assert.equal(where('https://outlook.office.com/mail/id/AAMkADQ3ZmY2YTlmLWE2NzEtNDk2MS1iZjQ4LTg2OGY1ZjQ0AAA?q=secret'), 'outlook.office.com/mail/id/<id>');
  assert.equal(where('https://outlook.office.com/owa/service.svc?action=GetItem&x=1'), 'outlook.office.com/owa/service.svc?action=GetItem');
  const lines = [];
  const original = console.error;
  console.error = (...parts) => lines.push(parts.join(' '));
  try {
    debug('hidden');
    setDebug(true);
    debug('shown');
  } finally {
    setDebug(false);
    console.error = original;
  }
  assert.equal(lines.length, 1);
  assert.match(lines[0], /outlook-mcp: shown$/);
});

test('date ranges', () => {
  const november = parseRange('2026-11-01', '2026-11-30');
  const part = (from, to) => parseRange(from, to);
  assert.equal(firstGap([part('2026-11-16', '2026-12-06'), part('2026-10-26', '2026-11-15')], november), null);
  assert.equal(firstGap([part('2026-10-26', '2026-11-08'), part('2026-11-16', '2026-12-06')], november), +new Date(2026, 10, 9));
  assert.equal(firstGap([part('2026-12-01', '2026-12-31')], november), +new Date(2026, 10, 1));
  assert.throws(() => parseRange('2026-02-30', '2026-03-01'), /Invalid date/);
  assert.throws(() => parseRange('2026-03-02', '2026-03-01'), /before/);
});

test('VERSION, package.json and the changelog name the same version', () => {
  const read = (f) => fs.readFileSync(new URL(`../${f}`, import.meta.url), 'utf8');
  const v = Object.fromEntries(read('VERSION').split(/\r?\n/).filter(Boolean).map((l) => l.split('=').map((s) => s.trim())));
  const version = `${v['major.number']}.${v['minor.number']}.${v['revision.number']}${v.qualifier ? `-${v.qualifier}` : ''}`;
  assert.equal(JSON.parse(read('package.json')).version, version);
  assert.equal(read('CHANGELOG.md').match(/^## \[ *([^\] ]+) *\]/m)?.[1], `${v['major.number']}.${v['minor.number']}.${v['revision.number']}`);
});

test('npm test runs every test file', () => {
  const script = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8')).scripts.test;
  for (const file of fs.readdirSync(new URL('.', import.meta.url)).filter((f) => f.endsWith('.test.js'))) {
    assert.ok(script.includes(`test/${file}`), `${file} is missing in the "test" script of package.json`);
  }
});
