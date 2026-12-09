# Update an Outlook event

`cal update` and the `cal_update` MCP tool preview by default. The preview lists expected invitations, cancel notices and updates. Confirm only after you review the recipients and the new event details.

```bash
outlook-cli cal update 1 \
  --start '2026-12-16 14:00' --end '2026-12-16 14:30' \
  --add-attendee optional:new@example.com --add-attendee required:lead@example.com \
  --remove-attendee previous@example.com --json
```

Repeat the command with `--yes` to apply it. Use `--expected-change-key` with the preview value to refuse a change if the event changed after the preview. The tool also uses the event's ETag if Outlook supplies one. For MCP, pass the full event ID, `add_attendee` and `remove_attendee` arrays, and `confirm=true` after approval. A bare email in the list of additions adds a required attendee.

Only the organiser can edit attendees. The command keeps the address and type of each retained attendee. Outlook owns their response status. The command does not write that status or recreate the meeting. Outlook can change response or notification behaviour after a time change.

For an attendee-only change, expect notices for the attendees that changed. An attendee removed from a distribution list can cause updates to other attendees. When you also change an event field, expect updates for the retained attendees. Outlook can issue additional notices for modified occurrences of a series. The preview does not claim that a message was delivered.

Use `--allow-series` or `allow_series=true` only with explicit approval for the whole series. An occurrence or exception ID only targets that occurrence. If an update times out, check the calendar before you retry.
