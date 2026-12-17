/*
 * draft.js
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
// Links that open a prefilled form in Outlook on the web. The text is not part of the
// link: it could exceed the length limit and would show up in server logs.
import { parseDay } from './dates.js';

const pad = (n) => String(n).padStart(2, '0');

function link(path, values) {
  const query = Object.entries(values).filter(([, v]) => v)
    .map(([key, v]) => `${key}=${encodeURIComponent(v)}`); // URLSearchParams would turn spaces into "+"
  return `${path}?${query.join('&')}`;
}

/** There is no Bcc: a hidden recipient is what text injected by a mail would ask for. */
export function mailLink({ to = [], cc = [], subject }) {
  return link('/mail/deeplink/compose', { to: to.join(';'), cc: cc.join(';'), subject });
}

/** Local time with its offset, so that Outlook cannot take it for another time zone. */
function parseLocalTime(text) {
  const m = /^(\d{4}-\d{2}-\d{2})[T ](\d{2}):(\d{2})$/.exec(text);
  if (!m || +m[2] > 23 || +m[3] > 59) throw new Error(`Invalid time "${text}", expected YYYY-MM-DDTHH:MM.`);
  const date = parseDay(m[1]);
  date.setHours(+m[2], +m[3]);
  const offset = -date.getTimezoneOffset();
  const zone = `${offset < 0 ? '-' : '+'}${pad(Math.floor(Math.abs(offset) / 60))}:${pad(Math.abs(offset) % 60)}`;
  return { date, text: `${m[1]}T${m[2]}:${m[3]}:00${zone}` };
}

export function eventLink({ subject, start, end, allDay = false, location, attendees = [] }) {
  let from;
  let to;
  if (allDay) {
    const last = parseDay(end);
    if (last < parseDay(start)) throw new Error('The end is before the start.');
    last.setDate(last.getDate() + 1); // Outlook expects the day after the last one
    from = start;
    to = `${last.getFullYear()}-${pad(last.getMonth() + 1)}-${pad(last.getDate())}`;
  } else {
    const [a, b] = [start, end].map(parseLocalTime);
    if (b.date <= a.date) throw new Error('The end must be after the start.');
    [from, to] = [a.text, b.text];
  }
  return link('/calendar/deeplink/compose', {
    path: '/calendar/action/compose', rru: 'addevent', subject, startdt: from, enddt: to,
    allday: allDay ? 'true' : '', location, to: attendees.join(';'),
  });
}
