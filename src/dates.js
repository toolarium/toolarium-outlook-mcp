/*
 * dates.js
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
const pad = (n) => String(n).padStart(2, '0');

/** Local midnight for YYYY-MM-DD; throws on impossible dates such as 2026-02-30. */
export function parseDay(text) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
  const day = match && new Date(+match[1], +match[2] - 1, +match[3]);
  if (!day || day.getMonth() !== +match[2] - 1 || day.getDate() !== +match[3]) {
    throw new Error(`Invalid date "${text}", expected YYYY-MM-DD.`);
  }
  return day;
}

/** Both days inclusive; `end` is the following midnight. */
export function parseRange(from, to) {
  const start = parseDay(from);
  const last = parseDay(to);
  if (last < start) throw new Error('"to" is before "from".');
  return { start, end: new Date(last.getFullYear(), last.getMonth(), last.getDate() + 1) };
}

export const localStamp = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
