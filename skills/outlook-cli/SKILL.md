---
name: outlook-cli
description: "Use the local outlook-cli for Outlook mail, drafts, attachments, Microsoft 365 group inboxes and monitoring, calendar, contacts, tasks, Teams, OneDrive, SharePoint, mailbox settings, signatures, and authentication."
---

# Outlook CLI

Use `outlook-cli` for Microsoft 365 work. It is installed globally and authenticated for the local user.

Default output is human tables. Prefer `--json` for agent reads when a command supports it. `--table` is useful when answering a human directly.

Interactive commands may show Rich spinners on stderr while waiting on Microsoft APIs. Use global `--no-spinner` or `OUTLOOK_CLI_NO_SPINNER=1` when quiet stderr matters.

## Operating Rules

- Start read-only. Mutating commands require explicit user intent.
- In Pi codemode, prefer the `mcp__outlook` tools (`outlook` server, `outlook-cli mcp`) for reading mail, calendar, contacts, tasks, Teams and files, and for creating drafts. They return structured JSON with full IDs. MCP send tools `mail_send`, `draft_send` and `teams_send` preview by default. Set `confirm=true` only when Ross explicitly asks to send that message. Never automatically retry an uncertain send result. The Teams gateway must not use these tools to send Teams messages directly. If an MCP tool reports an expired token, run `outlook-cli auth` in a terminal and retry.
- Sending email and Teams messages is enabled but needs `--yes` (`draft send`, `mail send`, `teams send`). Without it the command only previews. Only pass `--yes` when Ross has explicitly asked to send. Default to drafts.
- Use cached numeric indexes only after running the matching list/search command, or when cache freshness is acceptable.
- For ambiguous people, search contacts first, then use the confirmed email address.
- For calendar work, use exact local times like `"2026-06-01 14:00"`; the CLI uses configured local/Outlook time zones.
- Legacy/default config lives at `~/.config/outlook-cli/.env`; account profile env files live at `~/.config/outlook-cli/accounts/<name>.env`.
- Runtime state lives under `~/.local/share/outlook-cli/`. Legacy/default auth uses `session_state/tokens.json` and `session_state/browser_state.json`; profiles use `accounts/<name>/session_state/`.
- Use `outlook-cli account current` or `outlook-cli account list` before account-sensitive work if the intended mailbox is unclear.

## Accounts

Multiple credentials are supported with account profiles. The legacy/global `.env` appears as `(default)` in `account list` when no profile is active.

```bash
outlook-cli account list --json
outlook-cli account current --json
outlook-cli account add wpp --email person@wpp.com --password "password" --switch
outlook-cli account add ikea --email person@ikea.example --password "password"
outlook-cli account switch ikea
outlook-cli account switch default
outlook-cli --account wpp mail unread --json
outlook-cli account remove ikea
```

Profile behavior:
- `account add` creates `~/.config/outlook-cli/accounts/<name>.env`; it does not store credentials in JSON.
- `account switch <name>` writes the active profile selector under `~/.local/share/outlook-cli/`.
- `account switch default` clears the active profile selector and returns to `~/.config/outlook-cli/.env`.
- `--account <name>` is a one-command override; it does not change the active profile.
- Each profile has isolated tokens, browser state, caches, signatures, and gateway state under `~/.local/share/outlook-cli/accounts/<name>/`.

## Health And Auth

Use these before deeper work if auth or config may be stale:

```bash
outlook-cli account current --json
outlook-cli config check --json
outlook-cli auth status --json
outlook-cli auth scopes --json
```

Re-authentication:

```bash
outlook-cli auth
outlook-cli auth --headed
outlook-cli auth clear
```

Headless auth enters the configured email/password for the active account, prints the MFA challenge number when Okta/Microsoft shows one, and waits for approval. If Okta rejects credentials before MFA, update `MS_PASSWORD` in the active account env file (`~/.config/outlook-cli/.env` for `(default)`, or `~/.config/outlook-cli/accounts/<name>.env` for profiles).

## Mail

Read/search commands:

```bash
outlook-cli mail unread --count 50 --json
outlook-cli mail search "search terms" --count 20 --json
outlook-cli mail read 1 --json
outlook-cli mail folders --count 100 --json
```

Message identifiers can be:
- a numeric index from the most recent unread/search result
- a cached ID suffix
- a full Outlook message ID

Useful inspection:

```bash
outlook-cli mail attachments 1 --json
outlook-cli mail links 1 --json
outlook-cli mail links 1 --share-only --json
```

Download only when requested:

```bash
outlook-cli mail download-attachments 1 --dir ./attachments
outlook-cli mail download-attachments 1 --dir ./attachments --include-inline
outlook-cli mail download-links 1 --dir ./attachments
```

Mutations require explicit user approval:

```bash
outlook-cli mail mark-read 1
outlook-cli mail mark-unread 1
outlook-cli mail archive 1
outlook-cli mail move 1 --folder Archive
```

Typical workflows:
- “Find the latest email about X”: `mail search "X" --json`, then `mail read <index> --json`.
- “Get the deck from that email”: `mail attachments <index> --json`, then download the requested attachment.
- “Find SharePoint links in that email”: `mail links <index> --share-only --json`.

## Microsoft 365 Group Inboxes

Use the CLI to read and monitor shared inboxes shown under **Groups** in Outlook.

```bash
outlook-cli groups list --search "Group name" --json
outlook-cli groups threads GROUP_ID --count 10 --json
outlook-cli groups posts GROUP_ID THREAD_ID --json
outlook-cli groups watch GROUP_ID --poll 60 --json
```

Use the full group ID from `groups list` and the full thread ID from `groups threads`.
The active account needs access to the group. The Microsoft Graph token needs `Group-Conversation.Read.All` or an equivalent permission.

The watcher runs in the foreground and polls every 60 seconds by default. It reports new posts and replies from the time it starts. With `--json`, read stdout one line at a time. Each line contains one post's metadata. Use `groups posts` to read the body.

Press Ctrl+C to stop. To check for messages received during a stop, add `--after 2026-11-18T09:00:00Z` with the required start time. Deduplication applies within each run.

## Drafts

Drafts are the safe path for outbound email. To send, use `outlook-cli draft send <n> --yes` or `outlook-cli mail send --to <email> -s "Subject" -b "Body" --yes`, and only when Ross explicitly asks.

```bash
outlook-cli draft create --to person@example.com --subject "Subject" --body "Body text"
outlook-cli draft create --to person@example.com --cc other@example.com --subject "Subject" --body-file ./body.html --html
outlook-cli draft reply 1 --body "Thanks, I will review and come back to you."
outlook-cli draft reply 1 --reply-all --body-file ./reply.txt
outlook-cli draft list --count 20
outlook-cli draft show 1
outlook-cli draft delete 1
```

For generated email text, confirm recipients, subject, and body intent before creating the draft if any part is ambiguous.

## Calendar

Read agenda and event details:

```bash
outlook-cli cal agenda --days 7 --count 20 --json
outlook-cli cal agenda --days 14 --plain
outlook-cli cal agenda --start 2026-11-16 --end 2026-11-20 --json   # past or future range, end date inclusive
```

For a range, `--start` and `--end` take an ISO date or datetime in local time. Give both. Do not add `--days`. A range returns every event unless you give `--count`. For timesheets, use the JSON fields `start`, `end`, `isAllDay`, `isCancelled`, `showAs` and `responseStatus`. The MCP tool `cal_agenda` takes the same `start` and `end` parameters.

```bash
outlook-cli cal show 1 --json
```

Availability/free-busy:

```bash
outlook-cli cal availability \
  --attendee person@example.com \
  --start "2026-06-01 09:00" \
  --end "2026-06-01 17:00" \
  --interval 30 \
  --json
```

For multiple people, repeat `--attendee`:

```bash
outlook-cli cal availability \
  --attendee a@example.com \
  --attendee b@example.com \
  --start "2026-06-01 09:00" \
  --end "2026-06-01 17:00" \
  --json
```

Find meeting slots:

```bash
outlook-cli cal find-time \
  --attendee person@example.com \
  --start "2026-06-01 09:00" \
  --end "2026-06-01 17:00" \
  --duration 30 \
  --count 10 \
  --json
```

Rooms:

```bash
outlook-cli cal rooms --json
outlook-cli cal rooms --room-list rooms@example.com --json
```

Create/update events only when requested:

```bash
outlook-cli cal create "Subject" "2026-06-01 14:00" "2026-06-01 14:30" \
  --attendee person@example.com \
  --location "Meeting room" \
  --body "Agenda"

outlook-cli cal create "Subject" "2026-06-01 14:00" "2026-06-01 14:30" \
  --attendee person@example.com \
  --teams

outlook-cli cal update 1 --start "2026-06-01 15:00" --end "2026-06-01 15:30"
outlook-cli cal update 1 --teams
outlook-cli cal update 1 --no-teams
outlook-cli cal update 1 --add-attendee optional:guest@example.com --remove-attendee previous@example.com
outlook-cli cal delete 1
```

`cal update` and `cal_update` preview changes and expected recipients. Confirm with `--yes` or `confirm=true` only after Ross approves. Use a bare email or `optional:email` for each addition. A bare email adds a required attendee. A single update can change the time and the attendees. Use `--allow-series` or `allow_series=true` only for an approved whole-series change.

Invitation responses:

```bash
outlook-cli cal accept 1 --no-send-response
outlook-cli cal tentative 1 --comment "Tentative for now"
outlook-cli cal decline 1 --comment "Sorry, I cannot make it"
outlook-cli cal cancel 1 --comment "No longer needed"
```

Calendar decision pattern:
- To answer “when is X free?”, use `cal availability`.
- To propose meeting times, use `cal find-time`.
- To inspect current schedule, use `cal agenda`, then `cal show`.
- To book a meeting, first confirm attendees, subject, date/time, duration, Teams/location, and body.

## Contacts

```bash
outlook-cli contact search "name or email" --count 10 --json
outlook-cli contact create --name "Full Name" --email person@example.com --company "Company"
outlook-cli contact update 1 --mobile "+44..."
```

Use `contact search` before emailing or scheduling if the user gives only a name.

## Tasks

```bash
outlook-cli task list --count 50 --json
outlook-cli task create "Follow up with client"
outlook-cli task update 1 --subject "New subject" --due "2026-06-03 17:00" --importance High
outlook-cli task update 1 --status InProgress
outlook-cli task complete 1
outlook-cli task delete 1
```

Valid task statuses: `NotStarted`, `InProgress`, `Completed`, `WaitingOnOthers`, `Deferred`.

## Planner

```bash
outlook-cli planner plans                          # recently used or pinned plans; --group <id> lists one group's plans
outlook-cli planner groups --search triage         # Microsoft 365 groups you belong to (they own plans)
outlook-cli planner pin <plan-id> --yes            # pin a plan to My plans (beta API, your own list only)
outlook-cli planner members <plan-id>            # who can work on the plan (its group members)
outlook-cli planner member-add <plan-id> a@x.com b@x.com --yes   # add people to the plan's group (they get an invitation email and group access)
outlook-cli planner member-remove <plan-id> a@x.com --yes     # remove people from the plan's group (owners and the last member are refused)
outlook-cli planner unpin <plan-id> --yes          # remove a plan from My plans
outlook-cli planner buckets <plan-id>              # columns of a plan
outlook-cli planner tasks --plan <plan-id> --json  # also --bucket <id>; no flag lists tasks assigned to you
outlook-cli planner show <task-id>                 # description and checklist
outlook-cli planner create <plan-id> <bucket-id> "Title" --assign a@x.com --due "2026-11-25 10:00" --priority important
outlook-cli planner update <task-id> --bucket <bucket-id> --percent 50 --yes   # move or edit
outlook-cli planner delete <task-id> --yes
outlook-cli planner bucket-create <plan-id> "Scoping" --yes
outlook-cli planner bucket-update <bucket-id> --name "New" --after <other-bucket-id> --yes   # rename and/or move (or --first)
outlook-cli planner bucket-delete <bucket-id> --yes   # empty buckets only: a bucket with tasks is refused (move or delete the tasks first)
```

Planner uses Microsoft Graph and the existing Graph token. Commands take full IDs from the list commands, not indexes. An ID can start with a dash: put `--` before the positional arguments (`planner show -- <task-id>`) and use `--option=value` for option values.
Writes preview unless you add `--yes`. Writes never retry, and updates send the current etag so a concurrent edit fails.
`--assign` notifies the person. Priorities: `urgent`, `important`, `medium`, `low`. Graph has no Planner comment API, so put notes in `--description`.

## Teams

Send with `outlook-cli teams send <chat-ref> "message" --yes` only when Ross explicitly asks.

Use `outlook-cli teams edit <chat-ref> <message-id> --content "Replacement"` to preview a change to Ross's own message. Pass `--html` for HTML. Review both bodies before you use `--yes` with Ross's approval. MCP `teams_edit` uses full chat and message IDs and requires `confirm=true` to apply the edit. The command refuses other senders, deleted messages, attachments, inline images and mentions.

```bash
outlook-cli teams list --count 20
outlook-cli teams list --count 20 --sort-received
outlook-cli teams search "person or topic" --scan 200 --count 10
outlook-cli teams show 1
outlook-cli teams messages 1 --count 20
outlook-cli teams attachments 1 --scan 50
```

Download Teams attachments or SharePoint/OneDrive links only when requested:

```bash
outlook-cli teams download-attachments 1 --scan 50 --dir ./attachments
outlook-cli teams download-attachments 1 --attachment 2 --dir ./attachments
outlook-cli teams download-attachments 1 --attachment "filename-or-url-substring" --overwrite
```

Teams identifiers can be a chat index from `teams list` or `teams search`, cached ID suffix, or full chat ID.

## Files: OneDrive And SharePoint

Browse:

```bash
outlook-cli files sites
outlook-cli files libraries --site "Client"
outlook-cli files list
outlook-cli files list "Documents"
outlook-cli files list --site "Client"
outlook-cli files list "General" --site "Client" --library "Documents"
outlook-cli files list "General" --site "Client" --library "Documents" --links
outlook-cli files list "General" --site "Client" --library "Documents" --json
outlook-cli files search "budget" --site "Client" --count 20
outlook-cli files search "budget" --site "Client" --library "Documents" --links
outlook-cli files search "budget" --site "Client" --json
```

Download/upload/mutate only when requested:

```bash
outlook-cli files download "Documents/report.pdf" ./downloads/
outlook-cli files download "General/report.pdf" ./downloads/ --site "Client" --library "Documents" --overwrite
outlook-cli files download <drive-item-id> ./downloads/ --site "Client" --library "Documents"
outlook-cli files upload ./deck.pptx "General/New/Reference" --site "Client" --library "Documents" --create-dirs
outlook-cli files upload ./deck.pptx "General/New/Reference" --site "Client" --library "Documents" --create-dirs --yes
outlook-cli files mkdir "Documents/Reports"
outlook-cli files mkdir "Reports" --site "Client" --library "Documents"
outlook-cli files rename "Documents/old.pdf" "new.pdf"
outlook-cli files move "Documents/file.pdf" "Archive"
outlook-cli files copy "Documents/report.pdf" --name "report-copy.pdf" --json
outlook-cli files copy "<sharepoint-file-url>" "Archive" --name "report-copy.pdf"
```

Use `files sites` to discover SharePoint site names before using `--site`. Use `files libraries --site <name>` before SharePoint browsing if the document library is unclear. Site and library matching are partial by name. `files list --site <name>` lists the available document libraries; pass `--library <name>` to browse a library root. When `--library` is omitted for a non-root SharePoint path, the CLI checks all document libraries and asks for `--library` if the path is ambiguous.

Use `--json` for agent-readable file output; list and search results include `id`, `path`, `parentPath`, `library`, and `webUrl`. Use `--links` when a human-readable table should include SharePoint/OneDrive browser links. Browser links open the item in Microsoft 365; `files download` downloads file bytes to local disk and accepts either a relative path or a drive item ID from search/list JSON.

`files upload` previews by default. Use `--create-dirs` to list missing destination folders. Add `--yes` only after Ross approves the upload and any new folders. With MCP `files_upload`, use `create_dirs=true` and review `foldersToCreate` before you set `confirm=true`. Specify the SharePoint library for a new path if the site has multiple libraries. For a file replacement, use `--overwrite` or `overwrite=true` only after approval. Check the destination before you retry a failed upload. New folders can remain after a failure.

For an extra SharePoint host, run `outlook-cli tenant add <name> --host <host.sharepoint.com>`. Ask the user to sign in with `outlook-cli tenant signin <name> --url <folder-url>`. Use the same account profile for sign-in and file access. Do not read or print saved session cookies. If the session expires, ask the user to run the same sign-in command again.

For `files list`, `files download`, `files upload` and `files copy`, use a direct URL or a server-relative path with `--tenant <name>`. For a copy, the flag selects the destination. MCP accepts `tenant` and the same URLs. A browser-session upload or copy previews by default and never overwrites. Use `--create-dirs` or `create_dirs=true` to plan missing folders. Confirm only after the user approves the write. Browser-session transfers are limited to 64 MiB. Do not retry an uncertain write. Check the destination first.

The default Graph `files copy` returns `id`, `name` and `webUrl`. It never overwrites. The destination defaults to the source folder; use a different name for that case. A destination path is relative to the source drive. A destination URL must refer to an existing folder. `--timeout` sets the monitor time limit in seconds (1 to 600, default 60).

Use MCP `files_copy(path, dest=None, name=None, site=None, library=None, timeout=60, confirm=False)` for a preview. Set `confirm=true` only when Ross approves the exact copy. Check the destination after a timeout. Do not retry an uncertain copy automatically.

## Shell Completion

```bash
outlook-cli completion bash
outlook-cli completion zsh
outlook-cli completion fish
outlook-cli completion powershell
outlook-cli completion nushell
```

Bash/zsh/fish/PowerShell completions use `argcomplete` against the live parser. Nushell emits static `extern` definitions; regenerate after upgrading to pick up new commands and flags.

## Mailbox And Signatures

Mailbox settings:

```bash
outlook-cli mailbox show --json
outlook-cli mailbox update --timezone "GMT Standard Time"
outlook-cli mailbox update --auto-reply-status Disabled
outlook-cli mailbox update --auto-reply-status AlwaysEnabled \
  --internal-reply "Internal message" \
  --external-reply "External message"
```

Signature capture from OWA:

```bash
outlook-cli signature fetch
outlook-cli signature fetch --headed
```

Signature files default to:
- `(default)`: `~/.local/share/outlook-cli/signature-new.html` and `~/.local/share/outlook-cli/signature-reply.html`
- profiles: `~/.local/share/outlook-cli/accounts/<name>/signature-new.html` and `~/.local/share/outlook-cli/accounts/<name>/signature-reply.html`

## Output Notes

- `--json` works broadly for mail, calendar, contacts, tasks, mailbox, auth, and config.
- Some Teams/files commands are table/text oriented; parse cautiously or run `--help` for the exact command if unsure.
- Top-level flags usually work before the domain (`outlook-cli --json cal agenda`) and many commands also accept `--json` after the subcommand (`outlook-cli cal agenda --json`).
- Use `--help` on any command before mutating if argument order is uncertain.
