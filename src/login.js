/*
 * login.js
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
/** Login on the command line; returns the exit code. */
export async function login(session) {
  await session.startLogin();
  console.log('Sign in to Outlook in the browser window. Choose "Yes" when asked to stay signed in.');
  const ok = await session.waitForLogin(10 * 60_000);
  console.log(ok ? 'Login stored.' : 'No login detected.');
  return ok ? 0 : 1;
}
