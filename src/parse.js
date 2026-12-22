/*
 * parse.js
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
// Turns the undocumented JSON of Outlook on the web into plain events and mails.
// If Microsoft changes the format, this is the file to adapt.

const str = (v) => (typeof v === 'string' ? v : '');
const list = (v) => (Array.isArray(v) ? v : []);

export function walk(node, visit, depth = 0) {
  if (!node || typeof node !== 'object' || depth > 40) return;
  if (!Array.isArray(node)) visit(node);
  for (const child of Object.values(node)) walk(child, visit, depth + 1);
}

/** "Name <mail>", like the PowerShell exporter. Exchange-internal addresses (/O=...) are dropped. */
export function person(p) {
  const box = p?.Mailbox || p;
  if (!box || typeof box !== 'object') return '';
  const name = str(box.Name).trim();
  const raw = str(box.EmailAddress) || str(box.EmailAddress?.Address) || str(box.Address);
  const mail = raw.includes('@') ? raw.trim() : '';
  if (name && mail && name !== mail) return `${name} <${mail}>`;
  return mail || name;
}

const people = (v) => list(v).map(person).filter(Boolean);

// Mails come from anyone, so the conversion must take linear time whatever the input:
// a regular expression that searches ahead for a closing tag can be made to take minutes.
const MAX_HTML = 2_000_000;
const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };
const RAW_TEXT = { style: /<\/style\s*>/gi, script: /<\/script\s*>/gi, head: /<\/head\s*>/gi };
const LINE_END = /^(br|\/(p|div|tr|li|h[1-6]))$/;
const isLetter = (c) => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');

export function htmlToText(source) {
  const html = source.length > MAX_HTML ? source.slice(0, MAX_HTML) : source;
  const parts = [];
  const unclosed = new Set(); // raw-text elements with no closing tag further on
  let i = 0;
  while (i < html.length) {
    const lt = html.indexOf('<', i);
    if (lt < 0) {
      parts.push(html.slice(i).replace(/\s+/g, ' '));
      break;
    }
    parts.push(html.slice(i, lt).replace(/\s+/g, ' '));
    if (html.startsWith('<!--', lt)) {
      const end = html.indexOf('-->', lt + 4);
      i = end < 0 ? html.length : end + 3;
      continue;
    }
    const next = html[lt + 1];
    if (!isLetter(next) && next !== '!' && !(next === '/' && isLetter(html[lt + 2]))) {
      parts.push('<'); // text such as "a < b"
      i = lt + 1;
      continue;
    }
    const gt = html.indexOf('>', lt + 1);
    if (gt < 0) {
      parts.push(html.slice(lt).replace(/\s+/g, ' ')); // no tag can end any more
      break;
    }
    i = gt + 1;
    const name = /^\/?[a-z][a-z0-9]*/i.exec(html.slice(lt + 1, gt))?.[0].toLowerCase() || '';
    if (LINE_END.test(name)) parts.push('\n');
    const close = RAW_TEXT[name];
    if (close && !unclosed.has(name)) {
      close.lastIndex = i;
      const match = close.exec(html);
      if (match) i = match.index + match[0].length;
      else unclosed.add(name);
    }
  }
  const codePoint = (n) => (n > 0 && n <= 0x10ffff ? String.fromCodePoint(n) : '');
  return parts.join('')
    .replace(/&(#x[0-9a-f]{1,6}|#\d{1,7}|amp|lt|gt|quot|apos|nbsp);/gi, (_, e) => {
      if (e[0] !== '#') return ENTITIES[e.toLowerCase()];
      return codePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
    })
    .split('\n').map((line) => line.trim()).join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Converts only bodies that are HTML: a plain text mail may contain "<" anywhere. */
function bodyText(n) {
  for (const b of [n.NormalizedBody, n.Body, n.UniqueBody]) {
    const value = str(b) || str(b?.Value);
    if (!value) continue;
    const type = str(b?.BodyType);
    const html = type ? /html/i.test(type) : /<(html|body|div|p|br|span|table|font)\b/i.test(value);
    return html ? htmlToText(value) : value;
  }
  return '';
}

function location(n) {
  return str(n.Location) || str(n.Location?.DisplayName) || str(n.EnhancedLocation?.DisplayName)
    || list(n.Locations).map((l) => str(l?.DisplayName)).filter(Boolean).join('; ');
}

const isPrivate = (n) => n.Sensitivity === 'Private' || n.Sensitivity === 2;
const typeOf = (n) => str(n.__type).split(':')[0];

function classify(n) {
  const type = typeOf(n);
  if (n.ItemId?.Id) {
    if (/^(CalendarItem|CalendarEvent)/.test(type)) return 'event';
    if (/Message(Type)?$/.test(type)) return 'mail';
    if ((n.DateTimeReceived || n.DateTimeSent) && 'Subject' in n && !n.CalendarItemType) return 'mail';
    if (n.Start && n.End) return 'event';
  }
  if (n.ConversationId?.Id && n.LastDeliveryTime) return 'conversation';
  return null;
}

function toEvent(n) {
  const required = people(n.RequiredAttendees);
  const kind = n.CalendarItemType;
  return {
    id: n.ItemId.Id,
    calendarId: str(n.ParentFolderId?.Id),
    subject: str(n.Subject),
    start: n.Start,
    end: n.End,
    allDay: n.IsAllDayEvent === true,
    location: location(n),
    organizer: person(n.Organizer),
    requiredAttendees: required,
    attendees: [...required, ...people(n.OptionalAttendees), ...people(n.Resources)],
    isMeeting: typeof n.IsMeeting === 'boolean' ? n.IsMeeting : undefined,
    cancelled: n.IsCancelled === true,
    private: isPrivate(n),
    recurring: n.IsRecurring === true || ['Occurrence', 'Exception', 1, 2].includes(kind),
    master: kind === 'RecurringMaster' || kind === 3,
    detailed: 'RequiredAttendees' in n || 'OptionalAttendees' in n,
    body: bodyText(n),
  };
}

function toMail(n) {
  return {
    id: n.ItemId.Id,
    conversationId: str(n.ConversationId?.Id),
    folderId: str(n.ParentFolderId?.Id),
    subject: str(n.Subject),
    from: person(n.From) || person(n.Sender),
    to: people(n.ToRecipients),
    cc: people(n.CcRecipients),
    displayTo: str(n.DisplayTo),
    // drafts have not been sent, so use their last change
    sent: n.DateTimeSent || n.DateTimeReceived || n.LastModifiedTime || n.DateTimeCreated || '',
    private: isPrivate(n),
    hasAttachments: n.HasAttachments === true,
    preview: str(n.Preview),
    detailed: Array.isArray(n.ToRecipients),
    body: bodyText(n),
  };
}

function toConversation(n) {
  const ids = [...list(n.ItemIds), ...list(n.GlobalItemIds)].map((i) => i?.Id).filter(Boolean);
  return {
    id: n.ConversationId.Id,
    itemIds: [...new Set(ids)],
    subject: str(n.ConversationTopic) || str(n.Subject),
    last: n.LastDeliveryTime,
  };
}

/**
 * Keeps the fuller value when the same item shows up in a list and a detail response.
 * Items of a capture are cached, so they are copied, never changed.
 */
function merge(map, item) {
  const old = map.get(item.id);
  if (!old) {
    map.set(item.id, { ...item });
    return;
  }
  for (const [key, value] of Object.entries(item)) {
    const empty = value === '' || value === undefined || value === false
      || (Array.isArray(value) && value.length === 0);
    if (!empty) old[key] = value;
  }
}

/** The folder a list request asked for: a well-known name ("sentitems") or an id. */
function requestedFolder(request) {
  let found = '';
  walk(request, (n) => {
    if (!found && /FolderId/.test(typeOf(n)) && typeof n.Id === 'string') found = n.Id;
  });
  return found;
}

/** Lists of mails are sorted by date; folder trees and internal lists are not. */
function isMailList(request) {
  let found = false;
  walk(request, (n) => {
    if (Array.isArray(n.SortOrder) && n.SortOrder.some((s) => /Received|Renew|Delivery|Sent/i.test(str(s?.Path?.FieldURI)))) found = true;
  });
  return found;
}

function requestedRange(request) {
  let range = null;
  walk(request, (n) => {
    const start = n.RangeStart || n.StartRange;
    const end = n.RangeEnd || n.EndRange;
    if (!range && start && end) range = { start: new Date(start), end: new Date(end) };
  });
  return range;
}

// Callers look at the same captures again after every step, so each one is parsed once.
const parsed = new WeakMap();

function parseCapture(capture) {
  let result = parsed.get(capture);
  if (result) return result;
  const { request, json } = capture;
  result = { range: requestedRange(request), page: null, events: [], mails: [], conversations: [], owner: null };
  const page = { folder: requestedFolder(request), dates: [], last: false };
  walk(json, (n) => {
    if (n.IncludesLastItemInRange === true) page.last = true;
    if (!result.owner && str(n.UserEmailAddress).includes('@')) {
      result.owner = { name: str(n.UserDisplayName), email: n.UserEmailAddress };
    }
    const kind = classify(n);
    if (kind === 'event') {
      result.events.push(toEvent(n));
    } else if (kind === 'mail') {
      const mail = toMail(n);
      result.mails.push(mail);
      page.dates.push(new Date(mail.sent));
    } else if (kind === 'conversation') {
      const conversation = { ...toConversation(n), folder: page.folder };
      result.conversations.push(conversation);
      page.dates.push(new Date(conversation.last));
    }
  });
  if (isMailList(request)) result.page = page;
  parsed.set(capture, result);
  return result;
}

/** @param captures [{ request, json }] in arrival order */
export function extract(captures) {
  const out = {
    events: new Map(),
    mails: new Map(),
    conversations: new Map(),
    pages: [], // per response with a mail list: requested folder, dates in list order, end reached
    ranges: [], // date ranges the calendar asked for
    owner: { name: '', email: '' },
  };
  for (const capture of captures) {
    const p = parseCapture(capture);
    if (p.range) out.ranges.push(p.range);
    if (p.owner && !out.owner.email) out.owner = p.owner;
    for (const e of p.events) merge(out.events, e);
    for (const m of p.mails) merge(out.mails, m);
    for (const c of p.conversations) merge(out.conversations, c);
    if (p.page) out.pages.push(p.page);
  }
  return out;
}

/** Structure of a response without any of its values, safe to share when the format changes. */
export function shape(value, depth = 0) {
  if (value === null) return 'null';
  if (typeof value !== 'object') return typeof value;
  if (depth > 14) return '...';
  if (Array.isArray(value)) return value.length ? [shape(value[0], depth + 1)] : [];
  const entries = Object.entries(value);
  if (isDictionary(entries)) return { '<key>': shape(entries[0][1], depth + 1) };
  const out = {};
  for (const [key, v] of entries) {
    out[fieldName(key) ? key : '<key>'] = key === '__type' && /^[\w:#.]{1,80}$/.test(v) ? v : shape(v, depth + 1);
  }
  return out;
}

/** Field names look like "ItemId"; names, addresses, ids and dates do not, and are left out. */
const fieldName = (key) => /^[A-Za-z_][A-Za-z0-9_]{0,39}$/.test(key) && !/\d{4}/.test(key);

/**
 * An object used as a dictionary is keyed by data, such as category or folder names, which
 * may look like field names. It has several keys whose values are all objects of one structure.
 */
function isDictionary(entries) {
  if (entries.length < 4) return false;
  const structures = new Set(entries.map(([, v]) => (v && typeof v === 'object' ? JSON.stringify(shape(v, 13)) : null)));
  return structures.size === 1 && !structures.has(null);
}
