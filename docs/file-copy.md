# Copy OneDrive and SharePoint files

The default copy runs in Microsoft Graph without a download or upload through the CLI. It does not change the source or replace an existing item.

If the destination uses a [registered SharePoint browser session](sharepoint-browser-sessions.md), the CLI downloads from Graph and uploads through SharePoint REST. That copy previews by default. Confirm it with `--yes` or `confirm=true`. Use `--create-dirs` or `create_dirs=true` to permit new folders in an existing library. The 64 MiB limit applies to this copy. The Graph copy monitor does not apply.

The remaining sections describe the default Graph copy.

## CLI

```bash
outlook-cli files copy <path-or-url> [dest] [--name NAME] [--site SITE] [--library LIBRARY] [--timeout SECONDS] [--json]
outlook-cli files copy "Documents/report.pdf" --name "report-copy.pdf" --json
outlook-cli files copy "<sharepoint-file-url>" "Archive" --name "report-copy.pdf"
outlook-cli files copy "General/report.pdf" --site "Team" --library "Documents" --name "report-copy.pdf"
```

Use a OneDrive path, a OneDrive item ID, or a OneDrive or SharePoint browser URL for the source. For a SharePoint path, specify `--site` and, if necessary, `--library`. Do not pass those flags with a source URL.

`dest` must identify an existing folder. A path is relative to the root of the source drive. Use `/` for that root. You can also pass a folder URL if Graph permits access to it. Omit `dest` to use the source folder. Omit `--name` to keep the original name. If you copy to the source folder, give a different name.

If a destination path does not exist, create the folder with `outlook-cli files mkdir` or `files_mkdir` before the copy.

The command returns `id`, `name` and `webUrl` for the new item. It exits with a non-zero status on failure. It does not copy folders.

## MCP

`files_copy(path, dest=None, name=None, site=None, library=None, timeout=60, confirm=False)` uses the same references and defaults. The preview resolves the source and destination without a write. Use `confirm=true` only after approval of the exact copy. A successful confirmed call returns `copied: true` and the new item's `id`, `name` and `webUrl` under `item`. Restart a running MCP server to load the new tool.

## Conflicts and time limits

Graph receives one copy request with `@microsoft.graph.conflictBehavior=fail`. If the destination has an item with the same name, the copy fails. There is no overwrite option and no delete request.

The copy monitor has a time limit of 60 seconds by default. Set a limit from 1 to 600 seconds. The limit applies to the monitor after Graph accepts the copy, not to reference or result lookups. For longer limits, make sure that your MCP host allows enough time for the call.

Caution: A timeout or lost connection does not cancel a copy. Check the destination before you issue another copy request.
