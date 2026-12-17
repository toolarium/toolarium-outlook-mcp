/*
 * outlook.js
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
import { createHash } from 'node:crypto';
import { extract } from './parse.js';
import { localStamp } from './dates.js';

export const FOLDERS = ['inbox', 'sentitems', 'drafts', 'archive', 'deleteditems'];
const MAX_SCROLLS = 200;
const MAX_CALENDAR_STEPS = 160; // weeks, about three years
const DIAGNOSE_HINT = 'Outlook may have changed; run "outlook-mcp diagnose".';
const STOPPED = 'Stopped at the time limit of the call, so the result is incomplete. Ask for a shorter period.';

/** The address of "Name <address>", or of a bare address, in lower case; '' if there is none. */
export function addressOf(person) {
  const match = /<([^<>]*)>\s*$/.exec(person || '');
  const address = (match ? match[1] : person || '').trim().toLowerCase();
  return address.includes('@') ? address : '';
}

export const calendarKey = (id) => (id ? `cal-${createHash('sha256').update(id).digest('hex').slice(0, 8)}` : 'unknown');

/**
 * Read operations on Outlook. Results carry `problems`: every known reason why
 * the data may be incomplete, so that gaps are not silent.
 */
export class Outlook {
  constructor(session, config) {
    this.session = session;
    this.owner = { name: config.ownerName, email: config.ownerEmail };
    this.folderIds = {}; // name in the address -> id
  }

  /** An error, unless the call ran out of time: then that is the reason. */
  failure(message) {
    return new Error(this.session.stopping ? 'The call was cancelled or reached its time limit.' : message);
  }

  read(captures) {
    const data = extract(captures);
    this.owner.name ||= data.owner.name;
    this.owner.email ||= data.owner.email;
    return data;
  }

  async listEvents(range, { calendar } = {}) {
    const problems = [];
    // Outlook loads single upcoming events first, so only a loaded period tells that the view is there.
    // It may ignore the date in the address and show the current week; then page to the right one.
    const { start } = range;
    let captures = await this.session.visit(
      `/calendar/view/month/${start.getFullYear()}/${start.getMonth() + 1}/1`,
      (c) => extract(c).ranges.length > 0,
    );
    let data = this.read(captures);
    if (!data.ranges.length) throw this.failure(`No calendar data recognised. ${DIAGNOSE_HINT}`);
    for (let i = 0, idle = 0; i < MAX_CALENDAR_STEPS && idle < 10; i++) {
      const gap = firstGap(data.ranges, range);
      if (!gap) break;
      if (this.session.stopping) {
        problems.push(STOPPED);
        break;
      }
      const loaded = data.ranges.length;
      const forward = gap >= Math.min(...data.ranges.map((r) => +r.start));
      if (!await this.session.stepCalendar(forward)) break;
      captures = this.session.captures;
      data = this.read(captures);
      idle = data.ranges.length > loaded ? 0 : idle + 1; // the first steps may stay within the loaded weeks
    }
    const gap = firstGap(data.ranges, range);
    if (gap) problems.push(`Could not confirm that Outlook loaded all events, at least from ${localStamp(new Date(gap))} on.`);
    if (gap && this.session.stopping) problems.push(STOPPED);

    let events = [...data.events.values()]
      .filter((e) => !e.master)
      .map((e) => ({ ...e, start: new Date(e.start), end: new Date(e.end), calendar: calendarKey(e.calendarId) }))
      .filter((e) => e.start < range.end && (e.end > range.start || e.start >= range.start))
      .sort((a, b) => a.start - b.start);
    const calendars = {};
    for (const e of events) calendars[e.calendar] = (calendars[e.calendar] || 0) + 1;
    if (calendar) events = events.filter((e) => e.calendar === calendar);
    return { events, calendars, problems: [...new Set(problems)] };
  }

  /** @param maxThreads how many conversations to open at most, in conversation view */
  async listMails(folder, range, { maxItems = Infinity, maxThreads = Infinity } = {}) {
    const problems = [];
    if (folder !== 'inbox' && !this.folderIds.inbox) await this.openFolder('inbox');
    let captures = await this.openFolder(folder);
    let data = this.read(captures);
    if (!this.folderIds[folder]) throw this.failure(`No mail list recognised for "${folder}". ${DIAGNOSE_HINT}`);

    let complete = false;
    let stalled = 0;
    for (let i = 0; i <= MAX_SCROLLS; i++) {
      // The list is newest first. Look at the last entries only: pinned mails sit on top whatever their age.
      if (this.pagesOf(data, folder).some((p) => p.last || p.dates.at(-1) < range.start)) {
        complete = true;
        break;
      }
      if (this.mailsOf(data, folder).filter((m) => inRange(m.sent, range)).length >= maxItems) break;
      if (this.session.stopping) {
        problems.push(STOPPED);
        break;
      }
      stalled = (await this.session.scrollList()) ? 0 : stalled + 1;
      if (stalled >= 2) break;
      captures = this.session.captures;
      data = this.read(captures);
    }
    if (!complete) problems.push(`The "${folder}" list was not read back to the start date.`);
    if (folder === 'inbox') problems.push('If Focused Inbox is switched on, only the visible tab is covered.');

    const all = this.mailsOf(data, folder);
    const mails = all.filter((m) => inRange(m.sent, range));
    const undated = all.filter((m) => !m.sent).length;
    if (undated) problems.push(`${undated} mails without a date are not listed.`);
    const known = new Set(mails.map((m) => m.id));

    // Conversation view lists threads only, so open each thread that may contain a match
    const threads = [...data.conversations.values()].filter((c) =>
      this.sameFolder(c.folder, folder) && new Date(c.last) >= range.start && !c.itemIds.some((id) => known.has(id)));
    let unopened = 0; // subjects stay out of problems: they are written by others
    for (const [i, thread] of threads.entries()) {
      if (mails.length >= maxItems) {
        problems.push('Stopped at the result limit.');
        break;
      }
      if (i >= maxThreads) {
        problems.push(`Opened only ${maxThreads} of ${threads.length} conversations; mails of the others are missing. Ask for a shorter period.`);
        break;
      }
      if (this.session.stopping) {
        problems.push(STOPPED);
        break;
      }
      const found = thread.itemIds.length ? await this.openMails(thread.itemIds) : [];
      if (!found.length && !this.session.stopping) unopened++;
      for (const mail of found) {
        if (known.has(mail.id) || !inRange(mail.sent, range) || !this.belongs(mail, folder, problems)) continue;
        known.add(mail.id);
        mails.push(mail);
      }
    }
    if (this.session.stopping) problems.push(STOPPED);
    if (unopened) problems.push(`Could not open ${unopened} conversation(s); their mails are missing.`);
    mails.sort((a, b) => new Date(b.sent) - new Date(a.sent));
    return { mails, problems: [...new Set(problems)] };
  }

  /**
   * Opens a folder and learns its id. Outlook never tells which id belongs to which name, but it
   * requests the opened folder and, besides that, only the inbox.
   */
  async openFolder(folder) {
    const find = (c) => extract(c).pages.find((p) => p.folder && (folder === 'inbox' || p.folder !== this.folderIds.inbox));
    const captures = await this.session.visit(`/mail/${folder}`, (c) => !!find(c));
    const page = find(captures);
    // an unknown folder leads to the inbox, whose address is just /mail/
    if (page && (folder === 'inbox' || this.session.path().startsWith(`/mail/${folder}`))) this.folderIds[folder] = page.folder;
    return captures;
  }

  sameFolder(requested, folder) {
    return !!requested && requested === this.folderIds[folder];
  }

  pagesOf(data, folder) {
    return data.pages.filter((p) => this.sameFolder(p.folder, folder));
  }

  /** Outlook preloads other folders too, so mails count only if their folder matches. */
  mailsOf(data, folder) {
    const id = this.folderIds[folder];
    return [...data.mails.values()].filter((m) => m.folderId === id);
  }

  /** A thread mixes folders; if the mail does not tell its folder, fall back to the sender. */
  belongs(mail, folder, problems) {
    const id = this.folderIds[folder];
    if (id && mail.folderId) return mail.folderId === id;
    if (folder === 'sentitems' && this.owner.email) return this.isOwn(mail.from);
    problems.push(`Could not tell which mails of a conversation belong to "${folder}".`);
    return true;
  }

  /** Opens the first mail and returns all mails Outlook loads with it, or [] if it did not show up. */
  async openMails(ids) {
    const pick = (c) => {
      const mails = [...extract(c).mails.values()].filter((m) => m.detailed);
      return mails.some((m) => ids.includes(m.id)) ? mails : [];
    };
    const captures = await this.session.visit(`/mail/id/${encodeURIComponent(ids[0])}`, (c) => pick(c).length > 0);
    this.read(captures);
    return pick(captures);
  }

  async getMail(id) {
    const mail = (await this.openMails([id])).find((m) => m.id === id);
    if (!mail) throw this.failure('Mail not found, or Outlook did not return its content.');
    return mail;
  }

  /** Who a reply should go to: the sender, or the first recipient of one's own mail. */
  replyRecipient(mail) {
    return (this.isOwn(mail.from) && mail.to[0]) || mail.from;
  }

  /** Whether the person is the owner of the mailbox: the whole address must match. */
  isOwn(person) {
    const own = addressOf(this.owner.email);
    return !!own && addressOf(person) === own;
  }

  async getEvent(id) {
    const pick = (c) => {
      const event = extract(c).events.get(id);
      return event?.detailed ? event : null;
    };
    const event = pick(await this.session.visit(`/calendar/item/${encodeURIComponent(id)}`, (c) => !!pick(c)));
    if (!event) throw this.failure('Event not found, or Outlook did not return its details.');
    return { ...event, start: new Date(event.start), end: new Date(event.end), calendar: calendarKey(event.calendarId) };
  }
}

/** The first moment of the range that no loaded period covers, or null. */
export function firstGap(loaded, { start, end }) {
  let covered = +start;
  for (const r of [...loaded].sort((a, b) => a.start - b.start)) {
    if (r.start <= covered && r.end > covered) covered = +r.end;
  }
  return covered >= +end ? null : covered;
}

function inRange(date, { start, end }) {
  const d = new Date(date);
  return d >= start && d < end;
}
