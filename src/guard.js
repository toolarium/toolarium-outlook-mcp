/*
 * guard.js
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
// Decides which requests the reading page may send. Opening a mail in Outlook on the web
// normally marks it as read, so writes are stopped at network level. Whatever is not
// known to be a read is blocked, on every host: Outlook also writes through other hosts.

// Sign-in, also the silent renewal of tokens while reading
const LOGIN_HOSTS = new Set(['login.microsoftonline.com', 'login.microsoft.com', 'login.live.com', 'login.windows.net']);

// Actions of service.svc that read: a verb, then a capital, e.g. GetItem, FindConversation
const READ_ACTION = /^(Get|Find|Search|Resolve|Expand|Load|Sync|Is|Has|Subscribe|Unsubscribe|Log)[A-Z]\w*$/;
// ... and that contain no word of a change, as "GetAndMarkRead" does. Whole words, so that
// e.g. "GetUserSettings" or "ResolveAddress" stay reads.
const CHANGE = new Set(['Mark', 'Set', 'Update', 'Create', 'Delete', 'Remove', 'Send', 'Move', 'Copy', 'Apply', 'Save',
  'Add', 'Accept', 'Decline', 'Respond', 'Flag', 'Archive', 'Empty', 'Upload', 'Post', 'Change', 'Modify', 'Clear',
  'Put', 'Patch', 'Edit', 'Insert', 'Purge', 'Restore', 'Snooze', 'Pin', 'Unpin', 'Dismiss',
  'Cancel', 'Propose', 'Block', 'Unblock', 'Ignore', 'Import', 'Export', 'Share', 'Unshare', 'Enable', 'Disable']);
const words = (action) => action.match(/[A-Z][a-z]*/g) || [];

// Other requests that only read, although they are POST
const READ_PATHS = [
  /^\/owa\/([^/]+\/)?(startupdata|sessiondata|userbootsettings)\.ashx$/i,
  // the channel that tells about new mails; without it Outlook polls and never settles
  /^\/owa\/notificationchannel(\/negotiate)?$/i,
  /^\/search\/api\/v\d+\/(query|suggestions|init)$/i,
];

/** True if the request may change something, so the reading page must not send it. */
export function isWriteRequest({ url, method, headers = {}, body = '', navigation = false }) {
  const verb = method.toUpperCase();
  if (verb === 'GET' || verb === 'HEAD' || verb === 'OPTIONS') return false;
  if (verb !== 'POST') return true;

  const u = new URL(url);
  // a page that posts a form to load is a sign-in step, e.g. the answer of the login host to Outlook
  if (navigation || LOGIN_HOSTS.has(u.hostname)) return false;
  if (/\/service\.svc/i.test(u.pathname)) {
    const action = u.searchParams.get('action') || headers.action || '';
    return !READ_ACTION.test(action) || words(action).some((w) => CHANGE.has(w));
  }
  if (/graphql|\/gql/i.test(u.pathname)) return !isGraphQLRead(body);
  if (/\/\$batch$/.test(u.pathname)) return !isBatchRead(body);
  return !READ_PATHS.some((p) => p.test(u.pathname));
}

/** Only queries that state their operation in full: a persisted query sends a hash, which tells nothing. */
function isGraphQLRead(body) {
  let request;
  try { request = JSON.parse(body || ''); } catch { return false; }
  const operations = Array.isArray(request) ? request : [request];
  return operations.length > 0 && operations.every((op) =>
    typeof op?.query === 'string' && /^\s*(query\b|\{)/.test(stripComments(op.query)) && !/\bmutation\b/i.test(op.query));
}

/** A JSON batch of REST requests reads if every request in it is a GET. */
function isBatchRead(body) {
  let batch;
  try { batch = JSON.parse(body || ''); } catch { return false; }
  const requests = Array.isArray(batch?.requests) ? batch.requests : [];
  return requests.length > 0 && requests.every((r) => String(r?.method).toUpperCase() === 'GET');
}

/** Names of the GraphQL operations of a request, for debug output: names from code, not content. */
export function graphQLOperations(body) {
  try {
    const request = JSON.parse(body || '');
    return (Array.isArray(request) ? request : [request])
      .map((op) => (typeof op?.operationName === 'string' && /^\w{1,60}$/.test(op.operationName) ? op.operationName : '?')).join(',');
  } catch {
    return '?';
  }
}

const stripComments = (query) => query.replace(/#[^\n]*/g, '');
