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

Requires an MCP client, Node.js 20 or newer and Microsoft Edge, Google Chrome or
Chromium (not the snap package). The scripts find Node.js through
[toolarium common-build](https://github.com/toolarium/toolarium-common-build) if it is not in the path.

Copy and paste the line for your system.

Windows (PowerShell):

```powershell
irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex
```

Linux:

```bash
curl -fsSL https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.sh | bash
```

This downloads the project to `%LOCALAPPDATA%\toolarium-outlook-mcp\app` or `~/.local/share/toolarium-outlook-mcp/app`,
or to `OUTLOOK_MCP_HOME` if set. In a checkout, run `bin\install.bat` or `bin/install.sh` instead, which installs the
checkout itself.

It installs the dependencies, opens a browser window in which you sign in to Outlook, and registers the server with
`claude mcp add`. Choose "Yes" when asked to stay signed in, otherwise the login ends when the browser closes. Signing in
needs a graphical desktop. Run the same line again to update or to change an option. On Windows, options go
into `OUTLOOK_MCP_OPTIONS`, e.g. `$env:OUTLOOK_MCP_OPTIONS='--read-only'; irm ... | iex`; on Linux they follow the
script: `| bash -s -- --read-only`:

| Option | Purpose |
|---|---|
| `--read-only` | The assistant can only read, not prepare mails or calendar entries |
| `--no-login` | Do not sign in |
| `--no-register` | Do not register the server, e.g. to use another MCP client |

For another MCP client, configure the command `bin/outlook-mcp serve --allow-drafts`, on Windows
`cmd /c <project folder>\bin\outlook-mcp.bat serve --allow-drafts`.

To remove the server, unregister it (`claude mcp remove outlook --scope user` if the script registered it), delete
the downloaded `app` folder, and delete the
login (see [Security](#security)).

## Usage

Restart your MCP client, check that `outlook` is connected, and ask in your own words:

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
| `OUTLOOK_BROWSER` | Windows: `msedge`; Linux: the first found of Chrome, Edge, Chromium. Accepts `msedge`, `chrome` or a path |
| `OUTLOOK_HEADLESS` | `true`; `false` shows the browser while reading |
| `OUTLOOK_STATE_DIR` | `%LOCALAPPDATA%\toolarium-outlook-mcp`, on Linux `~/.local/share/toolarium-outlook-mcp` |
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

## Versioning

We use [SemVer](http://semver.org/) for versioning. For the versions available, see the
[tags on this repository](https://github.com/toolarium/toolarium-outlook-mcp/tags).
