#!/usr/bin/env node
/*
 * index.js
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
import { parseArgs } from 'node:util';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { loadConfig } from './config.js';
import { Session } from './session.js';
import { login } from './login.js';
import { Outlook } from './outlook.js';
import { createServer } from './server.js';
import { shape } from './parse.js';

const config = loadConfig();
const session = new Session(config);
const command = process.argv[2] || 'serve';

/** Records the structure of Outlook's responses, without any content. */
async function diagnose() {
  const mask = (p) => p.split('/').map((s) => (s.includes('@') || s.length > 30 ? '<id>' : s)).join('/');
  const report = {};
  for (const target of ['/calendar/view/month', '/mail/sentitems', '/mail/drafts']) {
    console.log(`Reading ${target} ...`);
    const captures = await session.visit(target, (c) => c.length > 3);
    report[target] = captures.map((c) => ({
      path: mask(c.path), action: c.action, status: c.status, request: shape(c.request), response: shape(c.json),
    }));
  }
  const file = path.join(config.stateDir, 'diagnose.json');
  fs.writeFileSync(file, JSON.stringify(report, null, 1), { mode: 0o600 });
  console.log(`Written (field names and types only): ${file}`);
  return 0;
}

async function serve() {
  const { values } = parseArgs({ args: process.argv.slice(3), options: { 'allow-drafts': { type: 'boolean', default: false } } });
  let stopping = false;
  const stop = async () => {
    if (stopping) return;
    stopping = true;
    setTimeout(() => process.exit(0), 5_000).unref(); // a hung browser must not keep the process
    await session.close();
    process.exit(0);
  };
  process.on('SIGINT', stop);
  process.on('SIGTERM', stop);
  process.stdin.on('end', stop);
  await createServer(session, new Outlook(session, config), { allowDrafts: values['allow-drafts'] }).connect(new StdioServerTransport());
}

const commands = { login: () => login(session), diagnose };
if (command === 'serve') {
  await serve();
} else if (Object.hasOwn(commands, command)) {
  try {
    process.exitCode = await commands[command]();
  } catch (error) {
    console.error(error.name === 'LoginRequiredError'
      ? 'Not logged in to Outlook. Run "outlook-mcp login" first.'
      : error.message);
    process.exitCode = 1;
  } finally {
    await session.close();
  }
} else {
  console.error('Usage: outlook-mcp [serve [--allow-drafts]|login|diagnose]');
  process.exitCode = 2;
}
