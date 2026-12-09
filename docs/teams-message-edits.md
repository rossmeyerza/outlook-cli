# Edit a Teams chat message

Use `teams messages` to find the full message ID. The CLI accepts a chat index, a cached chat ID suffix or the full chat ID. The MCP tool requires the full chat and message IDs.

```bash
outlook-cli teams edit '<chat-id>' '<message-id>' --content 'Updated text'
outlook-cli teams edit '<chat-id>' '<message-id>' --content 'Updated text' --yes
```

The first call shows the old and new bodies. Use `--html` to send the replacement as HTML. Use `--json` for structured output.

For MCP, call `teams_edit(chat_id=..., message_id=..., content=...)` to preview. Set `html=true` for HTML. Set `confirm=true` after the user approves the new body.

Each call checks the author against the active Graph account. The tool edits only messages that the signed-in user sent. It refuses deleted messages, system messages, attachments, inline images and mentions. It changes only the body. It does not send a new message or delete the original.

Read-only and no-send policies prevent edits. The tool does not retry writes. If the result is uncertain, read the message before you retry.
