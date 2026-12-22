# toolarium-outlook-mcp

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [ 0.8.1 ] - 2026-12-22
### Fixed
- The text of a prepared mail, reply or calendar entry could also land in the recipient field, or twice in the body.
- Prepared replies did not open the reply form when Outlook showed the mail as part of a conversation.
- Outlook sometimes did not open when its page loaded slowly or the previous browser was still shutting down.

## [ 0.8.0 ] - 2026-12-17
### Added
- MCP server that reads received, sent and draft mails and calendar entries from Outlook on the web.
- Optional tools (`--allow-drafts`) that prepare mails, replies and calendar entries with or without attendees, which the user checks and sends.
- Install scripts for Windows and Linux, which also download the project, so that one line installs it.
- Interface for other projects to read mails and calendar entries.
