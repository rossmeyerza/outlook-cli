# Extra SharePoint hosts

Use a browser session if your Microsoft 365 account can open files on another SharePoint Online host. No app registration is necessary. Your organisation can still block Chromium or SharePoint REST. This feature does not bypass access controls.

## Register and sign in

```bash
outlook-cli tenant add partner --host partner.sharepoint.com
outlook-cli tenant list
outlook-cli tenant signin partner --url 'https://partner.sharepoint.com/sites/Project/Shared%20Documents/Reports'
```

Sign in in Chromium with the account that can open the folder. Press Enter in the terminal when the site opens. The command verifies a read through SharePoint REST before it saves the session. If you omit `--url`, the command uses the host root. Use a folder URL if your access does not include the root.

Registrations are local to the user and the active Outlook CLI account profile. Use the same `--account` value for `tenant signin`, `files` and `mcp` when you select a named profile. The command stores only eligible SharePoint cookies in a local file with mode `0600`. It stores them separately from Outlook and Graph tokens. Treat that file as a credential. Do not share the file or add it to version control.

If the session expires, run `outlook-cli tenant signin partner` again. Include the same `--url` if the host root is not accessible. Run `outlook-cli tenant remove partner` to delete the registration and its local session.

## File operations

```bash
folder='https://partner.sharepoint.com/sites/Project/Shared%20Documents/Reports'
outlook-cli files list "$folder" --json
outlook-cli files list '/sites/Project/Shared Documents/Reports' --tenant partner
outlook-cli files download "$folder/report.pdf" ./report.pdf
outlook-cli files upload ./report.pdf "$folder"
outlook-cli files upload ./report.pdf "$folder" --yes
outlook-cli files copy 'Documents/report.pdf' "$folder/Archive" --create-dirs
outlook-cli files copy 'Documents/report.pdf' "$folder/Archive" --create-dirs --yes
```

Use a direct library, folder or file URL on the registered hostname. For a folder, you can also use a library view URL with an `id` that names the folder. Opaque share links, SharePoint pages and this mode's site or library discovery are out of scope. To pass a server-relative path instead of a URL, supply `--tenant` and include the library in the path. For a copy, `--tenant` selects the destination only. `--site` and `--library` continue to apply to the Graph source of a copy.

Uploads and copies to a browser-session destination preview by default. Both refuse file replacement. Use `--create-dirs` in the preview and the confirmed command to create missing folders in an existing library. If a write fails, check the destination before you retry. New folders can remain after a partial failure. A copy downloads one file from Microsoft Graph before it uploads through SharePoint REST. Browser-session transfers are limited to 64 MiB per file.

The MCP server uses the same registry and saved session as the CLI. It never starts Chromium. Use `files_list(path=...)`, `files_download(item=..., dest=...)`, `files_upload(file=..., dest=...)` or `files_copy(path=..., dest=...)`. The tools also accept `tenant` for server-relative paths. Use `create_dirs=true` to plan new folders and `confirm=true` after approval. A download writes a local file. It does not change SharePoint.

With no registered host for the URL and no tenant flag, the normal Graph behaviour stays the same. `files search`, `files sites`, `files libraries`, `files mkdir`, `files rename` and `files move` do not use browser sessions.
