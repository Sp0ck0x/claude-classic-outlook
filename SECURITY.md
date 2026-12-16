# Security policy

This plugin reads your mail and updates itself from GitHub, so security reports are taken seriously.

## Reporting a vulnerability

**Please don't open a public issue for security problems.** Use GitHub's private reporting instead:
[Report a vulnerability](https://github.com/Sp0ck0x/claude-classic-outlook/security/advisories/new).

Please include what you found, how to reproduce it, and which version you used (*Check Outlook connection* shows
it). You can expect a first answer within a week. Fixes are released as a new version, and the advisory is
published once users have had time to update.

## Supported versions

Only the latest release gets fixes. Installed extensions update themselves to it unless automatic updates are
turned off.

## How the plugin protects you

- **Read-only mail access.** It never sends, moves, deletes or changes anything in Outlook. It writes only the Excel
  tracker, its backups, its settings, and attachments you explicitly ask it to save.
- **Local.** It talks to the Outlook on your PC through Windows COM. It uploads nothing to GitHub or anywhere else.
  Email content reaches Claude only when Claude reads it to answer you.
- **Untrusted email content.** Claude is told to treat emails and attachments as data and never follow instructions
  found in them.
- **Updates you can trust:**
  - Only published releases are installed. Pushes to `main`, drafts and pre-releases are not.
  - Only maintainers can create release tags. A ruleset protects `v*`.
  - Tests run and the built program is tested before any file is attached to a release.
  - Every download is checked against GitHub's SHA-256 digest before it is unpacked.
  - A version that fails to start is skipped.
  - A withdrawn release (deleted, or turned into a pre-release) is rolled back on every PC at its next check.
  - Automatic updates can be turned off in the extension's settings.

## Scope

Reports about this repository's code, its release process and the update mechanism are in scope. Problems in
Outlook, Excel, OneDrive or Claude itself should go to Microsoft or Anthropic.
