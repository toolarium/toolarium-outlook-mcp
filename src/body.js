/*
 * body.js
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
// Text of a draft: plain text, in which Markdown tables become real tables.

const escape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const isRow = (line) => /^\s*\|.*\|\s*$/.test(line);
const isSeparator = (line) => isRow(line) && /^[\s|:-]+$/.test(line) && line.includes('-');
const cells = (line) => line.trim().slice(1, -1).split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, '|'));

/** Returns { text, html }; html is null if there is no table. */
export function renderBody(source) {
  const lines = source.split(/\r?\n/);
  const html = [];
  const text = [];
  let hasTable = false;
  for (let i = 0; i < lines.length; i++) {
    if (!isRow(lines[i]) || !isSeparator(lines[i + 1] || '')) {
      html.push(`<div>${escape(lines[i]) || '<br>'}</div>`);
      text.push(lines[i]);
      continue;
    }
    hasTable = true;
    const rows = [cells(lines[i])];
    for (i += 2; i < lines.length && isRow(lines[i]); i++) rows.push(cells(lines[i]));
    i--;
    const style = 'border:1px solid #999;padding:4px 8px;text-align:left;vertical-align:top';
    const row = (values, tag) => `<tr>${values.map((v) => `<${tag} style="${style}">${escape(v)}</${tag}>`).join('')}</tr>`;
    html.push(`<table style="border-collapse:collapse">${rows.map((r, n) => row(r, n ? 'td' : 'th')).join('')}</table>`);
    text.push(...rows.map((r) => r.join('\t')));
  }
  return { text: text.join('\n'), html: hasTable ? `${html.join('')}<div><br></div>` : null };
}
