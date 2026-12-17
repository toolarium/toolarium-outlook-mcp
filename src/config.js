/*
 * config.js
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
import os from 'node:os';
import path from 'node:path';

const env = process.env;

/** A Playwright channel ("msedge", "chrome") or the path of a Chromium-based browser. */
function defaultBrowser() {
  if (process.platform === 'darwin') {
    return fs.existsSync('/Applications/Microsoft Edge.app') || !fs.existsSync('/Applications/Google Chrome.app') ? 'msedge' : 'chrome';
  }
  if (process.platform !== 'linux') return 'msedge';
  if (fs.existsSync('/opt/google/chrome/chrome')) return 'chrome';
  if (fs.existsSync('/opt/microsoft/msedge/msedge')) return 'msedge';
  if (fs.existsSync('/usr/bin/chromium')) return '/usr/bin/chromium';
  return 'chrome';
}

export function loadConfig(overrides = {}) {
  const stateDir = env.OUTLOOK_STATE_DIR
    || path.join(env.LOCALAPPDATA || path.join(os.homedir(), '.local', 'share'), 'toolarium-outlook-mcp');
  return {
    url: (env.OUTLOOK_URL || 'https://outlook.office.com').replace(/\/+$/, ''),
    browser: env.OUTLOOK_BROWSER || defaultBrowser(),
    headless: env.OUTLOOK_HEADLESS !== 'false',
    userWindowHeadless: false, // only tests hide the windows meant for the user
    stateDir, // holds the login session: keep it outside the repository
    ownerName: env.OUTLOOK_OWNER_NAME || '',
    ownerEmail: env.OUTLOOK_OWNER_EMAIL || '',
    timeoutMs: 45_000,
    loginGraceMs: 12_000, // silent single sign-on passes through the login host
    quietMs: 1_500,
    idleCloseMs: 10 * 60_000,
    callTimeLimitMs: 3 * 60_000, // a tool call then returns what it has, with a problem
    pageResponseMs: 15_000, // longest wait for a script in the page
    profileWaitMs: 30_000, // for another process to release the browser profile
    ...overrides,
  };
}
