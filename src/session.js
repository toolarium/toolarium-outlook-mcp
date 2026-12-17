/*
 * session.js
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
import path from 'node:path';
import { chromium } from 'playwright-core';
import { renderBody } from './body.js';
import { graphQLOperations, isWriteRequest } from './guard.js';
import { debug, where } from './log.js';

const OUTLOOK_HOSTS = ['outlook.office.com', 'outlook.office365.com', 'outlook.cloud.microsoft', 'outlook.live.com'];
// Chromium marks a profile in use with these files (Linux and macOS, Windows), and says so when it hands over
const LOCK_FILES = ['SingletonLock', 'lockfile'];
const PROFILE_IN_USE = /ProcessSingleton|SingletonLock|existing browser session|profile.{0,40}in use/i;
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const firstLine = (error) => error.message.split('\n')[0];

/** Rejects after `ms`; the timer does not keep the process alive. */
function withTimeout(promise, ms, error) {
  let timer;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => reject(error), ms);
    timer.unref?.();
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

export class LoginRequiredError extends Error {
  constructor() {
    super('Not logged in to Outlook. Call the "login" tool; the user then signs in by hand in the browser window that opens.');
    this.name = 'LoginRequiredError';
  }
}

class PageTimeoutError extends Error {
  constructor() {
    super('The browser page did not respond. Try again.');
    this.name = 'PageTimeoutError';
  }
}

/** Owns the browser. Never sees credentials: the user types them into the real login page. */
export class Session {
  constructor(config) {
    this.config = config;
    this.hosts = new Set([...OUTLOOK_HOSTS, new URL(config.url).hostname]);
    this.origin = new URL(config.url).origin;
    this.captures = [];
    this.pending = 0;
    this.lastActivity = 0;
    this.queue = Promise.resolve();
    this.drafts = new Set(); // pages with a draft, operated by the user
    this.userPages = new Set(); // other pages the user operates: the login tab and what it opens
    this.stopSignal = null; // set during a call: aborted when it is cancelled or out of time
  }

  /**
   * There is one browser page, so calls run one after the other. Each call gets until
   * `callTimeLimitMs`, or until `signal` aborts; then `stopping` tells it to finish.
   */
  exclusive(task, { signal } = {}) {
    const run = this.queue.then(async () => {
      clearTimeout(this.idleTimer);
      if (signal?.aborted) throw new Error('The call was cancelled.');
      const stop = new AbortController();
      const abort = () => stop.abort();
      const timer = setTimeout(abort, this.config.callTimeLimitMs);
      signal?.addEventListener('abort', abort, { once: true });
      this.stopSignal = stop.signal;
      try {
        return await task();
      } finally {
        clearTimeout(timer);
        signal?.removeEventListener('abort', abort);
        this.stopSignal = null;
      }
    }).finally(() => {
      this.idleTimer = setTimeout(() => this.closeLater(), this.config.idleCloseMs);
      this.idleTimer.unref();
    });
    this.queue = run.catch(() => {});
    return run;
  }

  /** Closes the browser after running calls, unless the user is still working on a draft. */
  closeLater() {
    this.queue = this.queue.then(() => (this.drafts.size ? undefined : this.close()));
  }

  /** True once the running call is cancelled or out of time: loops then return what they have. */
  get stopping() {
    return !!this.stopSignal?.aborted;
  }

  isOutlook(url) {
    try { return this.hosts.has(new URL(url).hostname); } catch { return false; }
  }

  /** @param forUser whether the user has to see and operate the window */
  async open({ forUser = false } = {}) {
    if (this.context) {
      if (!this.page || this.page.isClosed()) await this.newReadingPage(); // none yet, closed by the user, or crashed
      return;
    }
    const headless = forUser ? this.config.userWindowHeadless : this.config.headless;
    const profile = path.join(this.config.stateDir, 'browser-profile');
    if (!headless && process.platform === 'linux' && !process.env.DISPLAY && !process.env.WAYLAND_DISPLAY) {
      throw new Error('This needs a graphical display. Run it in a desktop session, or connect with "ssh -X".');
    }
    fs.mkdirSync(profile, { recursive: true, mode: 0o700 });
    if (process.platform !== 'win32') {
      // The profile holds the login, and Playwright's Chromium stores cookies with a fixed key there.
      // mkdirSync sets the mode of new folders only.
      for (const dir of [this.config.stateDir, profile]) {
        try { fs.chmodSync(dir, 0o700); } catch { /* not the owner */ }
      }
    }
    debug(`starting the browser, ${headless ? 'hidden' : 'visible'}`);
    const context = await this.launch(profile, headless);
    this.context = context;
    this.forUser = forUser;
    context.on('close', () => { if (this.context === context) this.forget(); });
    context.setDefaultTimeout(this.config.pageResponseMs);
    await context.route('**/*', (route) => this.guard(route)); // every host: Outlook also writes through others
    context.on('response', (response) => this.capture(response));
    context.on('page', (page) => this.adopt(page));
    this.page = this.watch(context.pages()[0] || await context.newPage());
  }

  /**
   * Reading gets a tab of its own, so that it never takes over a tab the user works in.
   * The user's tab stays in front.
   */
  async newReadingPage() {
    this.page = this.watch(await this.context.newPage());
    debug('opened a new reading tab');
    const user = [...this.userPages].find((p) => !p.isClosed());
    if (user) await user.bringToFront().catch(() => {});
  }

  /** A window that the user opens from a draft or the login tab, e.g. a popped-out draft, is the user's too. */
  async adopt(page) {
    const opener = await page.opener().catch(() => null);
    if (this.drafts.has(opener)) {
      debug('a draft window opened another window');
      this.addDraft(page);
    } else if (this.userPages.has(opener)) {
      this.userPages.add(this.watch(page));
    }
  }

  addDraft(page) {
    this.drafts.add(this.watch(page));
    page.on('dialog', () => {}); // "discard changes?" is for the user to answer
    page.on('close', () => {
      this.drafts.delete(page);
      if (!this.drafts.size && this.closeAfterDrafts) this.closeLater();
    });
    return page;
  }

  /** Starts the browser; waits a while if another process uses the profile. */
  async launch(profile, headless) {
    const { browser } = this.config;
    const deadline = Date.now() + this.config.profileWaitMs;
    for (;;) {
      try {
        return await chromium.launchPersistentContext(profile, {
          ...(/[\\/]/.test(browser) ? { executablePath: browser } : { channel: browser }),
          headless,
          viewport: headless ? { width: 1400, height: 1000 } : null,
          serviceWorkers: 'block', // otherwise requests bypass the write guard
          acceptDownloads: false,
        });
      } catch (error) {
        if (!PROFILE_IN_USE.test(error.message) && !profileLocked(profile)) {
          throw new Error(`Could not start the browser "${browser}". Check that it is installed (see OUTLOOK_BROWSER). ${firstLine(error)}`);
        }
        debug('the browser profile is in use, waiting');
        if (Date.now() >= deadline || this.stopping) {
          const minutes = Math.round(this.config.idleCloseMs / 60_000);
          throw new Error(`Another outlook-mcp process, for example in another Claude Code session, or a login window uses the login. It is released when that process ends or after ${minutes} minutes without calls. Try again later.`);
        }
        await sleep(2_000);
      }
    }
  }

  /** A crashed tab is closed, so that the next call opens a new one. */
  watch(page) {
    page.on('crash', () => {
      debug('a browser tab crashed');
      this.crashed = page;
      page.close().catch(() => {});
    });
    return page;
  }

  /**
   * Waits for a page operation that has no timeout of its own, such as `page.evaluate`:
   * a hung page would block every later call. A hung reading page is replaced next time.
   */
  async respond(page, operation) {
    try {
      return await withTimeout(operation, this.config.pageResponseMs, new PageTimeoutError());
    } catch (error) {
      if (error instanceof PageTimeoutError) {
        debug('a browser tab did not respond');
        if (page === this.page) page.close().catch(() => {});
      }
      throw error;
    }
  }

  evaluate(page, fn, arg) {
    return this.respond(page, page.evaluate(fn, arg));
  }

  /** Polls `check` until it holds, the timeout passes or the call stops. */
  async poll(check, timeoutMs) {
    const deadline = Date.now() + timeoutMs;
    do {
      if (await check()) return true;
      await sleep(200);
    } while (Date.now() < deadline && !this.stopping);
    return false;
  }

  async guard(route) {
    const request = route.request();
    let write;
    try {
      if (request.method() === 'GET') {
        write = false; // most requests: decided at once
      } else {
        // In the windows the user operates, the user saves or sends; everywhere else writes are blocked
        const page = pageOf(request);
        write = !this.drafts.has(page) && !this.userPages.has(page) && isWriteRequest({
          url: request.url(), method: request.method(), headers: request.headers(), body: request.postData(),
          navigation: request.isNavigationRequest(),
        });
      }
    } catch {
      write = true; // when in doubt, block
    }
    if (write) {
      const graphql = /graphql|\/gql/i.test(request.url()) ? ` operations=${graphQLOperations(request.postData())}` : '';
      debug('blocked', request.method(), where(request.url()) + graphql);
    }
    await (write ? route.abort('blockedbyclient') : route.continue()).catch(() => {});
  }

  async capture(response) {
    const url = response.url();
    if (!this.isOutlook(url) || !/json/i.test(response.headers()['content-type'] || '')) return;
    const page = pageOf(response.request());
    if (page && page === this.loginPage && response.status() === 200) this.loginSeen = Date.now();
    if (page !== this.page) return; // the user's windows are not a data source
    const bucket = this.captures; // a late response must not leak into the next navigation
    this.pending++;
    try {
      const text = await withTimeout(response.text(), 15_000, new Error('slow response'));
      if (!text) return;
      const request = response.request();
      const headers = request.headers();
      const u = new URL(url);
      bucket.push({
        path: u.pathname,
        action: u.searchParams.get('action') || headers.action || '',
        status: response.status(),
        request: parseRequest(headers['x-owa-urlpostdata'], request.postData()),
        json: JSON.parse(text),
      });
    } catch {
      // not JSON after all, or the page navigated away
    } finally {
      this.pending--;
      this.lastActivity = Date.now();
    }
  }

  /**
   * Opens an Outlook path and waits until `ready(captures)` holds and traffic has settled.
   * Also returns after the timeout, so callers must check what they got.
   */
  async visit(target, ready) {
    await this.open();
    this.captures = [];
    this.lastActivity = Date.now();
    const started = Date.now();
    debug('visit', where(this.origin + target));
    await this.navigate(this.origin + target);
    const captures = await this.settle(target, ready);
    debug(`visit done after ${Date.now() - started} ms, ${captures.length} responses${this.stopping ? ', stopped' : ''}`);
    return captures;
  }

  async settle(target, ready) {
    const deadline = Date.now() + this.config.timeoutMs;
    const section = target.split('/').slice(0, 2).join('/'); // "/mail" or "/calendar"
    let awaySince = 0;
    while (Date.now() < deadline && !this.stopping) {
      await sleep(200);
      if (!this.page || this.page.isClosed()) {
        throw new Error(this.crashed && this.crashed === this.page ? 'The browser page crashed. Try again.' : 'The browser window was closed.');
      }
      const url = this.page.url();
      if (!this.isOutlook(url)) {
        awaySince ||= Date.now();
        if (Date.now() - awaySince > this.config.loginGraceMs) {
          debug('login required, the page is at', where(url));
          throw new LoginRequiredError();
        }
        continue;
      }
      awaySince = 0;
      // Outlook may move to another host (e.g. outlook.cloud.microsoft) and lose the path
      const { origin, pathname } = new URL(url);
      if (origin !== this.origin) {
        this.origin = origin;
        if (!pathname.startsWith(section)) {
          this.captures = [];
          await this.navigate(origin + target);
          continue;
        }
      }
      if (this.isQuiet() && ready(this.captures)) break;
    }
    return this.captures;
  }

  async navigate(url, page = this.page) {
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: this.config.timeoutMs }).catch((error) => {
      // redirects during sign-in interrupt the navigation; the wait loop deals with that
      if (!/interrupted|ERR_ABORTED/i.test(error.message)) throw new Error(`Cannot open Outlook: ${firstLine(error)}`);
    });
  }

  /** Path of the page that is open for reading. */
  path() {
    return this.page ? new URL(this.page.url()).pathname : '';
  }

  isQuiet() {
    return this.pending === 0 && Date.now() - this.lastActivity > this.config.quietMs;
  }

  /** Scrolls the message list. Returns false when nothing new was loaded. */
  async scrollList() {
    const before = this.captures.length;
    const point = await this.evaluate(this.page, listPoint, null).catch(() => null);
    if (!point) return false;
    const input = (action) => this.respond(this.page, action);
    await input(this.page.mouse.move(point.x, point.y));
    for (let i = 0; i < 6; i++) {
      await input(this.page.mouse.wheel(0, 2_500));
      await sleep(500);
      if (this.captures.length > before || this.pending) break;
    }
    const deadline = Date.now() + 10_000;
    while (!this.isQuiet() && Date.now() < deadline && !this.stopping) await sleep(100);
    return this.captures.length > before;
  }

  /** Pages the calendar by one week or month. Returns false if there is no such button. */
  async stepCalendar(forward) {
    const direction = forward ? /next|nächst|suivant|successiv|prossim/i : /previous|vorherig|vorig|précédent|precedent/i;
    const unit = /\b(day|week|month|tag|woche|monat|jour|semaine|mois|giorno|settimana|mese)/i;
    const buttons = this.page.locator('button[aria-label]').filter({ visible: true });
    const names = await this.respond(this.page, buttons.evaluateAll((all) => all.map((e) => e.getAttribute('aria-label'))));
    // calendar entries are buttons too, but their names contain a time
    const index = names.findIndex((n) => direction.test(n) && unit.test(n) && !/\d[:.]\d\d/.test(n));
    if (index < 0) return false;
    const before = this.captures.length;
    await buttons.nth(index).click({ timeout: 5_000 }).catch(() => {});
    await this.poll(() => this.captures.length > before || this.pending, 1_000);
    await this.poll(() => !this.pending && Date.now() - this.lastActivity > 300, 10_000);
    return true;
  }

  /** Opens a visible window. Later calls keep using it, so session cookies stay valid. */
  async startLogin() {
    if (this.drafts.size) throw new Error('A draft window is still open. Ask the user to finish or close it first.');
    await this.close();
    await this.open({ forUser: true });
    this.closeAfterDrafts = false;
    // The first tab is the user's. Reading happens in a tab of its own, opened by the next call.
    this.loginPage = this.page;
    this.userPages.add(this.page);
    this.page = null;
    this.loginSeen = 0;
    await this.navigate(`${this.config.url}/mail/`, this.loginPage);
  }

  async waitForLogin(timeoutMs) {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      await sleep(500);
      const page = this.loginPage;
      if (!page || page.isClosed()) return false;
      if (this.isOutlook(page.url()) && this.loginSeen && Date.now() - this.loginSeen > this.config.quietMs) return true;
    }
    return false;
  }

  /**
   * Opens a visible window, lets `fill` prepare it and leaves it to the user.
   * The only click ever made in it is the one on "Reply"; nothing presses keys.
   */
  async userWindow(target, fill) {
    if (!this.context || !this.forUser) {
      await this.close();
      await this.open({ forUser: true });
      this.closeAfterDrafts = true;
    }
    const page = this.addDraft(await this.context.newPage());
    debug('opened a draft window', where(this.origin + target));
    try {
      await this.navigate(this.origin + target, page);
      const result = await fill(page);
      await page.bringToFront();
      return result;
    } catch (error) {
      if (page.isClosed()) throw new Error('The draft window was closed.');
      await page.close().catch(() => {});
      throw error;
    }
  }

  /** Returns which parts of the new mail or calendar entry could be confirmed on the page. */
  openDraft(target, { subject, body }) {
    return this.userWindow(target, async (page) => {
      const ready = await this.waitFor(page, target, () => this.evaluate(page, editBody, null));
      return {
        subjectFilled: ready && await this.poll(() => this.evaluate(page, hasFieldValue, subject), 5_000),
        bodyFilled: !body || (ready && await this.fillBody(page, body)),
      };
    });
  }

  /**
   * Opens a mail and its reply form. If that is not safely possible, the mail stays open
   * for the user to continue by hand.
   */
  openReply({ id, subject, recipient, replyAll, body }) {
    const target = `/mail/id/${encodeURIComponent(id)}`;
    const result = { replyOpened: false, recipientShown: false, bodyFilled: false };
    return this.userWindow(target, async (page) => {
      const button = replyButton(page, replyAll);
      // Outlook falls back to another mail if it does not find this one, so check what is open
      const ready = await this.waitFor(page, target, async () =>
        safeDecode(page.url()).includes(id) && await this.evaluate(page, showsText, subject) && await button.isVisible());
      // an open form would be an earlier draft of the user
      if (!ready || await this.evaluate(page, editBody, null)) return result;
      await button.click();
      result.replyOpened = await this.poll(() => this.evaluate(page, editBody, null), 15_000);
      if (!result.replyOpened) return result;
      result.recipientShown = await this.poll(() => this.evaluate(page, hasRecipient, recipient), 5_000);
      result.bodyFilled = await this.fillBody(page, body);
      return result;
    });
  }

  /** Waits for `check` in a user window; false after the timeout. */
  async waitFor(page, target, check) {
    const deadline = Date.now() + this.config.timeoutMs;
    let awaySince = 0;
    let retried = false;
    while (Date.now() < deadline && !this.stopping) {
      await sleep(200);
      if (page.isClosed()) return false;
      const url = page.url();
      if (!this.isOutlook(url)) {
        awaySince ||= Date.now();
        if (Date.now() - awaySince > this.config.loginGraceMs) throw new LoginRequiredError();
        continue;
      }
      awaySince = 0;
      const { origin, pathname } = new URL(url);
      if (origin !== this.origin) {
        this.origin = origin;
        if (!retried && pathname !== new URL(target, origin).pathname) {
          retried = true;
          await this.navigate(origin + target, page);
          continue;
        }
      }
      // a redirect during the check destroys the script context: just look again
      const timeout = new PageTimeoutError();
      if (await withTimeout(check(), this.config.pageResponseMs, timeout).catch(() => false)) return true;
    }
    return false;
  }

  /** Outlook may still rebuild the form while loading, so check that the text stays. */
  async fillBody(page, body) {
    const { text, html } = renderBody(body);
    const check = { check: text, table: !!html };
    for (let attempt = 0; attempt < 2; attempt++) {
      await sleep(this.config.quietMs);
      if (attempt && await this.evaluate(page, editBody, check)) return true;
      await this.evaluate(page, editBody, { insert: text, html });
      await sleep(this.config.quietMs);
      if (await this.evaluate(page, editBody, check)) return true;
    }
    return false;
  }

  forget() {
    this.context = this.page = this.loginPage = null;
    this.drafts.clear();
    this.userPages.clear();
  }

  /** A browser that does not close in time is left to the exit of the process, which ends it. */
  async close() {
    const context = this.context;
    this.forget();
    if (context) debug('closing the browser');
    if (context) await withTimeout(context.close(), 10_000, new Error('close')).catch(() => {});
  }
}

function pageOf(request) {
  try { return request.frame().page(); } catch { return null; } // e.g. requests of a worker
}

// Outlook has no stable ids for its buttons, only names in the user's language
const REPLY = ['Reply', 'Antworten', 'Répondre', 'Rispondi'];
const REPLY_ALL = ['Reply all', 'Allen antworten', 'Répondre à tous', 'Rispondi a tutti'];

function replyButton(page, replyAll) {
  // the whole name must match, so that "Send reply" or the like can never be hit
  const name = new RegExp(`^(${(replyAll ? REPLY_ALL : REPLY).join('|')})$`, 'i');
  return page.getByRole('button', { name }).filter({ visible: true }).first();
}

function profileLocked(profile) {
  return LOCK_FILES.some((name) => {
    try { return !!fs.lstatSync(path.join(profile, name)); } catch { return false; }
  });
}

// The next functions run inside the page

/**
 * A point in the middle of the visible part of the mail list, for the mouse wheel: the list is
 * the element that scrolls the mail entries, whatever the window size.
 */
function listPoint() {
  const entry = document.querySelector('[role="option"]');
  if (!entry) return null;
  let list = entry.parentElement;
  const scrolls = (e) => e.scrollHeight > e.clientHeight && /auto|scroll/.test(getComputedStyle(e).overflowY);
  while (list && list !== document.body && !scrolls(list)) list = list.parentElement;
  const r = (list && list !== document.body ? list : entry).getBoundingClientRect();
  const top = Math.max(r.top, 0);
  const bottom = Math.min(r.bottom, innerHeight);
  return bottom > top ? { x: r.left + r.width / 2, y: (top + bottom) / 2 } : null;
}

function hasFieldValue(value) {
  return [...document.querySelectorAll('input, textarea')].some((e) => e.value === value);
}

function showsText(text) {
  const squeeze = (s) => s.replace(/\s+/g, ' ').trim();
  return squeeze(document.body.innerText).includes(squeeze(text));
}

/** Looks for "Name <address>" in the recipient fields. */
function hasRecipient(recipient) {
  const [, name, address] = /^(.*?)\s*(?:<(.*)>)?$/.exec(recipient);
  const area = (e) => e.clientWidth * e.clientHeight;
  return [...document.querySelectorAll('[contenteditable="true"]')].sort((a, b) => area(b) - area(a)).slice(1)
    .some((e) => [name, address].some((part) => part && e.innerText.toLowerCase().includes(part.toLowerCase())));
}

/** Finds the text area of the form (the largest editable element), and fills or checks it. */
function editBody(task) {
  const area = (e) => e.clientWidth * e.clientHeight;
  const editor = [...document.querySelectorAll('[contenteditable="true"]')].sort((a, b) => area(b) - area(a))[0];
  if (!editor || area(editor) < 20_000) return false; // the recipient fields are editable too, but small
  const squeeze = (s) => s.replace(/\s+/g, '');
  if (task?.check) {
    return squeeze(editor.innerText).includes(squeeze(task.check)) && (!task.table || !!editor.querySelector('table'));
  }
  if (task?.insert) {
    editor.focus();
    getSelection().collapse(editor, 0); // above the signature
    if (task.html) {
      // let Outlook's editor take it over like a pasted table; a plain editor ignores the event
      const clipboardData = new DataTransfer();
      clipboardData.setData('text/html', task.html);
      clipboardData.setData('text/plain', task.insert);
      const ignored = editor.dispatchEvent(new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }));
      if (ignored) document.execCommand('insertHTML', false, task.html);
      return true;
    }
    task.insert.split(/\r?\n/).forEach((line, i) => {
      if (i) document.execCommand('insertLineBreak');
      if (line) document.execCommand('insertText', false, line);
    });
  }
  return true;
}

function parseRequest(header, body) {
  for (const candidate of [header && safeDecode(header), body]) {
    if (!candidate) continue;
    try { return JSON.parse(candidate); } catch { /* try the next one */ }
  }
  return null;
}

function safeDecode(value) {
  try { return decodeURIComponent(value); } catch { return value; }
}
