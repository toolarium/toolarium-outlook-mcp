/*
 * fake-outlook.js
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
// Minimal stand-in for Outlook on the web. It imitates the request pattern and
// JSON conventions the server relies on; it is not proof that the real site matches.
import http from 'node:http';

const SENT = 'folder-sent==';
const INBOX = 'folder-inbox==';
const DRAFTS = 'folder-drafts==';
const box = (Name, EmailAddress) => ({ Mailbox: { Name, EmailAddress } });
const me = box('Test Owner', 'owner@example.com');
const ann = box('Ann Client', 'ann@client.example');

const events = [
  { ItemId: { Id: 'ev/1+a=' }, Subject: 'Project "X" ü', Start: '2026-11-03T09:00:00', End: '2026-11-03T10:15:00', IsMeeting: true, CalendarItemType: 'Occurrence', Location: { DisplayName: 'Room 1' } },
  { ItemId: { Id: 'ev2' }, Subject: 'Focus time', Start: '2026-11-04T13:00:00', End: '2026-11-04T13:20:00', IsMeeting: false, CalendarItemType: 'Single', Sensitivity: 'Private' },
  { ItemId: { Id: 'ev3' }, Subject: 'Holiday', Start: '2026-11-05T00:00:00', End: '2026-11-06T00:00:00', IsAllDayEvent: true, IsMeeting: false },
  { ItemId: { Id: 'ev4' }, Subject: 'Other month', Start: '2026-12-01T09:00:00', End: '2026-12-01T10:00:00', IsMeeting: false },
  { ItemId: { Id: 'ev5' }, Subject: 'February', Start: '2027-02-26T09:00:00', End: '2027-02-26T10:00:00', IsMeeting: false },
].map((e) => ({ __type: 'CalendarItem:#Exchange', ParentFolderId: { Id: 'cal-main' }, Organizer: ann, ...e }));

const mail = (id, subject, sent, folder = SENT, extra = {}) => ({
  __type: 'Message:#Exchange', ItemId: { Id: id }, ParentFolderId: { Id: folder }, Subject: subject,
  DateTimeSent: sent, DateTimeReceived: sent, From: folder === SENT ? me : ann, DisplayTo: 'Ann Client',
  ConversationId: { Id: 'conv-1' }, ...extra,
});
const sentPages = [
  [mail('pinned', 'Old pinned', '2025-01-01T08:00:00'), mail('m/1+=', 'RE: Offer', '2026-11-20T15:00:00')],
  [mail('m2', 'Offer', '2026-11-20T09:30:00'), mail('m3', 'Report', '2026-11-10T11:00:00')],
  [mail('m4', 'October mail', '2026-10-30T11:00:00')],
];
const drafts = [
  mail('d1', 'Unfinished', undefined, DRAFTS, { From: me, LastModifiedTime: '2026-11-15T10:00:00' }),
  mail('d2', 'No date', undefined, DRAFTS, { From: me }),
];
const allMails = [...drafts, ...sentPages.flat(), mail('in1', 'Question', '2026-11-12T10:00:00', INBOX)];
const details = (m) => ({
  ...m,
  ToRecipients: [ann.Mailbox],
  CcRecipients: [{ Name: 'Internal', EmailAddress: '/O=EX/CN=internal' }],
  NormalizedBody: { BodyType: 'HTML', Value: '<style>p{}</style><p>Hello &amp; welcome</p><p>Line 2</p>' },
});

const page = `<!doctype html><title>fake</title><h2 id="subject"></h2><button>REPLYLABEL</button><button>Reply all</button><button>Send reply</button><div id="form"></div><div role="listbox" id="list" style="height:600px;overflow:auto">
<div role="option" style="height:80px">mail</div><div style="height:30000px"></div></div><script>
const call = (action, body) => fetch('/owa/service.svc?action=' + action, { method: 'POST',
  headers: { action, 'x-owa-urlpostdata': encodeURIComponent(JSON.stringify({ Body: body })) } }).then((r) => r.json());
const [, module, a, b] = location.pathname.split('/');
(async () => {
  await fetch('/owa/startupdata.ashx', { method: 'POST' });
  if (module === 'calendar' && a === 'view') {
    // Like the real site: an upcoming event first, the view clearly later. The date in the
    // address is ignored, the view starts in December 2026 and then shows single weeks.
    await call('GetCalendarEvent', { id: 'ev2' });
    await new Promise((r) => setTimeout(r, 2500));
    const iso = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') + 'T00:00:00.000';
    const loaded = new Set();
    const load = (from, days) => call('GetCalendarView', { RangeStart: iso(from), RangeEnd: iso(new Date(from.getFullYear(), from.getMonth(), from.getDate() + days)) });
    let week = new Date(2026, 11, 14);
    const step = (days) => {
      week = new Date(week.getFullYear(), week.getMonth(), week.getDate() + days);
      const inFirstView = week >= new Date(2026, 10, 30) && week < new Date(2027, 0, 11);
      if (!inFirstView && !loaded.has(+week)) { loaded.add(+week); load(week, 7); }
    };
    document.getElementById('form').innerHTML = '<button aria-label="Next week planning, 10:30 to 11:00">x</button><button id="p" aria-label="Go to previous week">p</button><button id="n" aria-label="Go to next week">n</button>';
    document.getElementById('p').onclick = () => step(-7);
    document.getElementById('n').onclick = () => step(7);
    await load(new Date(2026, 10, 30), 42);
  } else if (module === 'calendar') {
    await call('GetCalendarEvent', { id: decodeURIComponent(b) });
  } else if (a === 'id') {
    call('MarkAsRead', { id: decodeURIComponent(b) }).catch(() => {});
    const { Nodes: [item] } = await call('GetConversationItems', { id: decodeURIComponent(b) });
    // like the real site in conversation view: the address names the conversation, not the mail
    if (window.conversationUrl && item) history.replaceState(null, '', '/mail/inbox/id/' + encodeURIComponent(item.ConversationId.Id));
    document.getElementById('subject').textContent = item ? item.Subject : 'Another mail';
    document.querySelectorAll('button').forEach((button) => button.onclick = () => {
      document.getElementById('form').innerHTML = '<div id="to" contenteditable="true" style="width:300px;height:20px">Ann Client' + (button.textContent === 'Reply all' ? '; Internal' : '') +
        '</div><button id="send">Send</button><div id="body" contenteditable="true" style="width:800px;height:400px"><br>My signature</div>';
      document.getElementById('send').onclick = () => call('SendItem', {});
      call('CreateItem', {});
    });
  } else {
    // only ids, never names; the inbox is requested besides the opened folder
    const list = (Id, Offset) => ({ Offset, ParentFolderIds: [{ __type: 'FolderId:#Exchange', Id }], SortOrder: [{ Order: 'Descending', Path: { FieldURI: 'DateTimeReceived' } }] });
    let offset = 0, busy = false, done = false;
    const load = async () => {
      if (busy || done) return;
      busy = true;
      const r = await call(window.threads ? 'FindConversation' : 'FindItem', list('folder-' + (a === 'sentitems' ? 'sent' : a) + '==', offset++));
      done = r.IncludesLastItemInRange;
      busy = false;
    };
    await load();
    if (a !== 'inbox') await call('FindItem', list('folder-inbox==', 0));
    await call('FindFolder', { ParentFolderIds: [{ __type: 'FolderId:#Exchange', Id: 'folder-root==' }] });
    document.getElementById('list').addEventListener('scroll', load);
  }
})();
</script>`;

const form = `<!doctype html><title>draft</title><input id="subject"><div id="to" contenteditable="true" style="width:300px;height:20px"></div>
<button id="send">Send</button><div id="body" contenteditable="true" style="width:800px;height:400px"></div><script>
const post = (action) => fetch('/owa/service.svc?action=' + action, { method: 'POST', headers: { 'x-owa-urlpostdata': encodeURIComponent('{"Body":{}}') } });
const q = new URLSearchParams(location.search);
document.getElementById('subject').value = q.get('subject');
document.getElementById('to').textContent = q.get('to') || '';
setTimeout(() => { document.getElementById('body').innerHTML = '<div>My signature</div>'; }, 300);
// like the real site: the recipients take the focus back, and the editor formats what it gets
let steal = STEAL_FOCUS;
document.getElementById('body').addEventListener('focus', () => { if (steal-- > 0) document.getElementById('to').focus(); });
if (AUTOFORMAT) {
  document.getElementById('body').addEventListener('input', (event) => {
    const walker = document.createTreeWalker(event.target, NodeFilter.SHOW_TEXT);
    for (let node; (node = walker.nextNode());) if (node.data.includes('"')) node.data = node.data.replace(/"/g, '\\u201C');
  });
}
document.getElementById('send').onclick = () => post('SendItem');
post('GetItem'); post('CreateItem'); // Outlook saves drafts by itself
</script>`;

export async function startFakeOutlook() {
  const state = {
    loggedIn: true, threads: false, replyLabel: 'Antworten', seen: [],
    stealFocus: 0, autoformat: false, conversationUrl: false, slowPageMs: 0,
  };
  const server = http.createServer((req, res) => {
    const url = new URL(req.url, 'http://x');
    const json = (value) => res.setHeader('content-type', 'application/json; charset=utf-8').end(JSON.stringify(value));
    req.resume();
    if (url.pathname === '/login') return res.setHeader('content-type', 'text/html').end('<h1>Sign in</h1>');
    if (!state.loggedIn) return res.writeHead(302, { location: `http://localhost:${server.address().port}/login` }).end();
    if (url.pathname === '/owa/startupdata.ashx') {
      return json({
        owaUserConfig: { SessionSettings: { UserDisplayName: 'Test Owner', UserEmailAddress: 'owner@example.com' } },
        preloaded: allMails.at(-1), // inbox mail that must not show up among sent mails
      });
    }
    if (url.pathname === '/owa/service.svc') {
      const action = url.searchParams.get('action');
      const { Body: body } = JSON.parse(decodeURIComponent(req.headers['x-owa-urlpostdata']));
      state.seen.push(action);
      if (action === 'FindFolder') return json({ IncludesLastItemInRange: true });
      if (['GetItem', 'CreateItem', 'SendItem', 'MarkAsRead'].includes(action)) return json({});
      if (action === 'GetCalendarView') {
        return json({ Items: events.filter((e) => e.Start < body.RangeEnd && e.End > body.RangeStart) });
      }
      if (action === 'GetCalendarEvent') {
        const event = events.find((e) => e.ItemId.Id === body.id);
        return json({ Items: event ? [{ ...event, RequiredAttendees: [me], OptionalAttendees: [box('Bob', 'bob@client.example')] }] : [] });
      }
      if (action === 'GetConversationItems') {
        const found = allMails.find((m) => m.ItemId.Id === body.id);
        const items = state.threads ? allMails.filter((m) => /offer/i.test(m.Subject) || m.Subject === 'Question') : [found].filter(Boolean);
        return json({ Nodes: items.map(details) });
      }
      const folder = body.ParentFolderIds[0].Id;
      if (action === 'FindConversation') {
        return json({
          IncludesLastItemInRange: true,
          Conversations: [{ __type: 'ConversationType:#Exchange', ConversationId: { Id: 'c1' }, ItemIds: [{ Id: 'm/1+=' }, { Id: 'm2' }], ConversationTopic: 'Offer', LastDeliveryTime: '2026-11-20T15:00:00' }],
        });
      }
      const pages = { [INBOX]: [[allMails.at(-1)]], [DRAFTS]: [drafts] }[folder] || sentPages;
      return json({ Items: pages[body.Offset] || [], IncludesLastItemInRange: body.Offset >= pages.length - 1 });
    }
    if (url.pathname.includes('/deeplink/compose')) {
      return res.setHeader('content-type', 'text/html').end(form.replace('STEAL_FOCUS', state.stealFocus).replace('AUTOFORMAT', state.autoformat));
    }
    const html = page.replace('REPLYLABEL', state.replyLabel)
      .replace('<script>', `<script>window.threads=${state.threads};window.conversationUrl=${state.conversationUrl};`);
    setTimeout(() => res.setHeader('content-type', 'text/html').end(html), state.slowPageMs);
  });
  await new Promise((resolve) => server.listen(0, resolve));
  return { state, url: `http://127.0.0.1:${server.address().port}`, close: () => { server.closeAllConnections(); server.close(); } };
}
