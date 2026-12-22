[![License](https://img.shields.io/github/license/toolarium/toolarium-outlook-mcp)](https://github.com/toolarium/toolarium-outlook-mcp/blob/master/LICENSE)


# toolarium-outlook-mcp

An MCP server that lets an AI assistant work with your Outlook mails and calendar. It uses Outlook on the
web through a browser in which you sign in by hand, including MFA. It never sees your password, and it needs neither the
Outlook application nor an app registration.

**Before using it with a work account**, check that your company allows automated access and sending
mail content to an AI model.

## Features

- Read received, sent and draft mails
- Read calendar entries with attendees
- Prepare mails and replies *(optional)*
- Prepare calendar entries with and without attendees *(optional)*

The assistant never sends anything: it fills in the form, **you check it and click Send or Save.**

## Getting Started

### Quick start

1. Install [Node.js](https://nodejs.org) 20 or newer, and Microsoft Edge or Google Chrome.
2. Open a terminal and paste the line for your system:

   Windows:

   ```
   powershell -c "irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex"
   ```

   Linux and macOS:

   ```
   curl -fsSL https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.sh | bash
   ```

3. A browser window opens. Sign in to Outlook and choose **Yes** when asked to stay signed in.
4. Restart your MCP client and check that `outlook` is connected.
5. Ask, for example: "What is on my calendar this week?"

To update, see [Update](#update).

### Requirements

| | Windows | Linux | macOS |
|---|---|---|---|
| Node.js | 20 or newer | 20 or newer | 20 or newer |
| Browser | Microsoft Edge (comes with Windows) | Chrome, Edge or Chromium (not the snap package) | Edge or Chrome |
| Also | `curl` and `tar` (come with Windows 10 and newer) | a graphical desktop for signing in | |

The install line registers the server with the `claude` command, so by default it needs that command. For another
MCP client, use `--no-register` (see [Other MCP clients](#other-mcp-clients)). If Node.js is not in the path, the
scripts take it from [toolarium common-build](https://github.com/toolarium/toolarium-common-build).

### What the install does

It downloads the project, installs its dependencies, opens the browser window for signing in, and registers the
server. Everything stays in one folder:

| | Windows | Linux and macOS |
|---|---|---|
| Folder | `%LOCALAPPDATA%\toolarium-outlook-mcp` | `~/.local/share/toolarium-outlook-mcp` |
| Program | `app` in that folder | `app` in that folder |
| Login | `browser-profile` in that folder | `browser-profile` in that folder |

`OUTLOOK_MCP_HOME` sets another program folder. In a checkout, run `bin\install.bat` or `bin/install.sh`, which
install the checkout itself.

### Options

| Option | Purpose |
|---|---|
| `--read-only` | The assistant can only read, not prepare mails or calendar entries |
| `--no-login` | Do not sign in |
| `--no-register` | Do not register the server, e.g. to use another MCP client |

On Linux and macOS, put them after the line: `... | bash -s -- --read-only`. On Windows, set the environment variable
`OUTLOOK_MCP_OPTIONS` before running the line, e.g. in cmd: `set OUTLOOK_MCP_OPTIONS=--read-only`.

### Other MCP clients

Install with `--no-register` and configure this command in the client:

| System | Command |
|---|---|
| Windows | `cmd /c %LOCALAPPDATA%\toolarium-outlook-mcp\app\bin\outlook-mcp.bat serve --allow-drafts` |
| Linux and macOS | `<home>/.local/share/toolarium-outlook-mcp/app/bin/outlook-mcp serve --allow-drafts` |

Write out `<home>`, your home folder: clients start the command without a shell, which would expand `~`. Leave out
`--allow-drafts` for read only.

### Update

An update replaces the program folder `app` only. The login is kept, so add `--no-login`. Quit your MCP client
first, and give the same options as at the install, e.g. `--read-only`: the server is registered again with them.

**To a released version** (recommended): pick the version on the
[releases page](https://github.com/toolarium/toolarium-outlook-mcp/releases) and set its `.tgz` archive before the
install line. For version `0.8.1`:

Windows (cmd):

```
set OUTLOOK_MCP_ARCHIVE_URL=https://github.com/toolarium/toolarium-outlook-mcp/releases/download/v0.8.1/toolarium-outlook-mcp-v0.8.1.tgz
set OUTLOOK_MCP_OPTIONS=--no-login
powershell -c "irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex"
```

Linux and macOS:

```
curl -fsSL https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.sh \
  | OUTLOOK_MCP_ARCHIVE_URL=https://github.com/toolarium/toolarium-outlook-mcp/releases/download/v0.8.1/toolarium-outlook-mcp-v0.8.1.tgz bash -s -- --no-login
```

For another version, replace `0.8.1` in both places of the address. An older version is installed the same way.

**To the latest development state**: run the install line without `OUTLOOK_MCP_ARCHIVE_URL`. It installs the
current `master` branch on GitHub, which may contain unreleased changes.

Windows (cmd):

```
set OUTLOOK_MCP_ARCHIVE_URL=
set OUTLOOK_MCP_OPTIONS=--no-login
powershell -c "irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex"
```

Linux and macOS:

```
curl -fsSL https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.sh | bash -s -- --no-login
```

**From a checkout** (for development): install the checkout itself once. The server then runs from the checkout, and
an update is `git pull` followed by a restart of your MCP client; if `package-lock.json` changed, run `npm ci` first.

```
bin\install.bat --no-login      (Windows)
bin/install.sh --no-login       (Linux and macOS)
```

Then restart your MCP client. The installed version is in the file `VERSION` of the program folder. What changed
from version to version is in [CHANGELOG.md](CHANGELOG.md).

The scripts in the program folder (`app\bin\install.bat`, `app/bin/install.sh`) do not update: started there, they
install that folder again, without downloading anything.

### Uninstall

1. Unregister the server: `claude mcp remove outlook --scope user`
2. Delete the folder listed above. This also deletes the login.

## Usage

Ask in your own words, for example:

- "What is on my calendar this week?"
- "Which mails did I get from Ann since Monday? Summarize them."
- "What did I write to Ann last week?"
- "Which drafts did I start this month?"
- "Draft a mail to ann@example.com that the offer follows on Friday."
- "Draft a reply to Ann's last mail and accept the date."
- "Prepare a meeting with ann@example.com tomorrow from 10 to 11."

When the login has expired, the assistant opens a browser window. Sign in there, leave the window open and tell the
assistant that you are done. It reads in a tab of its own, so you can keep working in the tab you signed in with.

## Tools

| Tool | Purpose |
|---|---|
| `login` | Opens a window for signing in again |
| `search_mail` | Mails of a folder (`inbox`, `sentitems`, `drafts`, `archive`, `deleteditems`) between two dates, optionally filtered by text |
| `get_mail` | One mail with recipients and text |
| `list_events` | Calendar entries between two dates |
| `get_event` | One calendar entry with attendees and description |

Only with `--allow-drafts`:

| Tool | Purpose |
|---|---|
| `draft_mail` | Opens a new mail with recipients (To, Cc; no Bcc), subject and text |
| `draft_reply` | Opens the reply (or reply to all) to a mail with your text |
| `draft_event` | Opens a new calendar entry, with or without attendees |

Sending a calendar entry with attendees mails them an invitation. Finish drafts before you quit your MCP client, because that
closes the window.

## Settings (environment variables)

| Variable | Default |
|---|---|
| `OUTLOOK_URL` | `https://outlook.office.com` |
| `OUTLOOK_BROWSER` | Windows: `msedge`; macOS: Edge, else Chrome; Linux: the first found of Chrome, Edge, Chromium. Accepts `msedge`, `chrome` or a path |
| `OUTLOOK_HEADLESS` | `true`; `false` shows the browser while reading |
| `OUTLOOK_STATE_DIR` | `%LOCALAPPDATA%\toolarium-outlook-mcp`, on Linux and macOS `~/.local/share/toolarium-outlook-mcp` |
| `OUTLOOK_OWNER_NAME`, `OUTLOOK_OWNER_EMAIL` | read from Outlook |
| `OUTLOOK_DEBUG` | `false`; `true` writes what the server does to stderr, e.g. blocked requests and timings, never content |

## Security

- The browser profile in `OUTLOOK_STATE_DIR` gives access to your mailbox. Do not copy or share it; delete the folder to
  remove the login. On Windows the browser encrypts the login with your Windows account. On Linux and macOS it is
  stored with a fixed key, so the folder's permissions protect it: the server keeps them at owner only (`700`).
- There are no tools for sending, changing or deleting. The server also blocks every request of the reading page, to
  any host, that is not known to be a read, so reading a mail does not mark it as read. Only the windows you work in
  are exempt, so that you can send from them: drafts, the tab you signed in with, and windows opened from those.
  Outlook's interface is undocumented: if data is missing, `OUTLOOK_DEBUG=true` shows which requests were blocked.
- Mails can contain text that tries to instruct the AI. Results are labelled as untrusted, but be careful when combining
  this server with tools that can send data elsewhere.

## Limits

- Microsoft can change Outlook on the web at any time. If data is no longer recognised, run `outlook-mcp diagnose`. It
  writes field names and types, without content, for adapting `src/parse.js`.
- Results list known gaps under `problems`.
- A call reads at most 366 days. It stops after 3 minutes, or when the client cancels it, and then returns what it has
  read so far with a note under `problems`. In conversation view, at most 100 conversations are opened per call.
- The mail list must be sorted by date, newest first. With Focused Inbox, only the visible tab is read.
- Text search covers subject, people and preview, not the full body.
- Replies need Outlook in English, German, French or Italian. In other languages the mail is opened and you click Reply
  yourself.
- Preparing a reply may mark the mail as read. In a conversation with several mails, check the recipients.

## Use in other projects

Other Node.js projects can read through the same login, as
[toolarium-outlook-exporter](https://github.com/toolarium/toolarium-outlook-exporter) does:

```js
import { loadConfig, Outlook, Session } from 'toolarium-outlook-mcp';

const config = loadConfig();
const session = new Session(config);
const outlook = new Outlook(session, config);
const range = { start: new Date(2026, 11, 1), end: new Date(2027, 0, 1) };
const { events, problems } = await outlook.listEvents(range);
await session.close();
```

Only one process at a time can use the login. Another process, such as the MCP server of a second client session,
waits up to 30 seconds for it and then reports that the login is in use. The server releases the login after 10 minutes
without calls.

## Tests

`npm test` runs the server with a headless browser against `test/fake-outlook.js`, an imitation of Outlook on the web.
GitHub Actions runs them on every push to `master` and every pull request to it, on Linux with Chrome and on Windows
with Edge.

## Versioning

We use [SemVer](http://semver.org/) for versioning. For the versions available, see the
[tags on this repository](https://github.com/toolarium/toolarium-outlook-mcp/tags).

To release a new version, e.g. `0.8.2`:

1. Start its entry on top of `CHANGELOG.md` and set the version, in the same commit, so that the tests stay green:
   `bash .github/scripts/set-version.sh 0.8.2` (sets `VERSION`, `package.json` and `package-lock.json`).
2. Push to `master`.
3. Start the GitHub Action **Outlook MCP Release** on `master` with the version, first with **Dry run**, then without.

The action checks that the tag does not exist yet and that the changelog starts with the version, runs the tests on
Linux and Windows, tags `v<version>` and publishes a GitHub release with the changelog entry and the archives
`toolarium-outlook-mcp-v<version>.tgz` and `.zip`. A version with a qualifier, e.g. `0.8.2-rc.1`, becomes a
pre-release.
How to install a released version is described in [Update](#update).
