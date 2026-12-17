/*
 * log.js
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
// Debug output on stderr, as stdout belongs to the protocol. Switched on with OUTLOOK_DEBUG=true.
// It tells what the server does, never what a mail or calendar entry contains.

let enabled = process.env.OUTLOOK_DEBUG === 'true';

export function setDebug(on) {
  enabled = !!on;
}

export function debug(...parts) {
  if (enabled) console.error(`${new Date().toISOString()} outlook-mcp:`, ...parts);
}

/** Host and path of an address, without its query, which can carry search words or ids. */
export function where(url) {
  try {
    const u = new URL(url);
    const path = u.pathname.split('/').map((s) => (s.length > 30 || /[@%]/.test(s) ? '<id>' : s)).join('/');
    const action = u.searchParams.get('action');
    return `${u.host}${path}${action ? `?action=${action}` : ''}`;
  } catch {
    return '<invalid url>';
  }
}
