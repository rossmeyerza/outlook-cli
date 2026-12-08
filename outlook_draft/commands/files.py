"""OneDrive and SharePoint file operations via Microsoft Graph API."""

from __future__ import annotations

import json
import logging
from contextlib import closing
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

import httpx
from rich import box
from rich.console import Console
from rich.table import Table

from .. import config
from ..browser_files import browser_copy, browser_download, browser_list, browser_location, browser_upload
from ..errors import CliError, OutlookAPIError, OutlookDraftError
from ..file_copy import DEFAULT_COPY_TIMEOUT, validate_copy_timeout
from ..links import ONEDRIVE_HOSTS, SHAREPOINT_HOSTS, looks_like_share_url
from ..outlook_client import OutlookClient
from ..parser import add_output_args
from ..progress import spinner
from ..sharepoint_tenants import pick_tenant
from ..token_manager import TokenManager

log = logging.getLogger(__name__)
console = Console()

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
UPLOAD_CHUNK_SIZE = 10 * 320 * 1024  # 3.2 MB
ITEM_SELECT = "id,name,size,lastModifiedDateTime,webUrl,file,folder,parentReference"


# ── Graph client (sync, reuses existing token infrastructure) ─────

class _GraphClient(OutlookClient):
    """Compatibility constructor for file operations on Microsoft Graph."""

    def __init__(self, token_manager: TokenManager | None = None):
        super().__init__(
            token_manager or TokenManager(
                token_domain=config.GRAPH_TOKEN_DOMAIN,
                token_label="Microsoft Graph",
            ),
            base_url=config.GRAPH_BASE_URL,
            timeout=60.0,
            json_content_type=False,
            log_retries=False,
        )
        self._upload_progress = lambda current, total: console.print(
            f"[dim]  chunk {current}/{total} uploaded[/]"
        )

    def _ensure(self) -> httpx.Client:
        return self._ensure_client()


# ── Site resolution helper ────────────────────────────────────────

def _search_site(gc: _GraphClient, site_hint: str, groups: list[dict]) -> dict:
    """Find a site that is not one of the user's groups, with a Graph site search."""
    hint = site_hint.casefold()
    found = gc.sp_search_sites(site_hint)

    def names(site: dict) -> list[str]:
        url_name = (site.get("webUrl") or "").rstrip("/").rsplit("/", 1)[-1]
        return [n for n in (site.get("displayName"), site.get("name"), url_name) if n]

    matches = [site for site in found if any(hint in n.casefold() for n in names(site))]
    exact = [site for site in matches if any(hint == n.casefold() for n in names(site))]
    matches = exact or matches
    if len(matches) == 1:
        return matches[0]
    if matches:
        labels = [f"{s.get('displayName')} ({s.get('webUrl')})" for s in matches[:10]]
        raise ValueError(f"Ambiguous site {site_hint!r}, matched: {', '.join(labels)}. Be more specific, or pass the site URL.")
    group_names = [g["displayName"] for g in groups]
    raise ValueError(
        f"No site matching {site_hint!r} in your groups or in a site search. "
        f"Pass the site URL instead. Your group sites: {', '.join(group_names)}"
    )


def _resolve_site_drives(gc: _GraphClient, site_hint: str) -> tuple[dict, str, list[dict]]:
    """Resolve a site hint to (group, site_id, drives).

    site_hint is a site URL, or a name matched case-insensitively against
    the user's group sites, then against a Graph site search. For a site
    that is not a group, the returned group has no id.
    """
    hint = site_hint.strip()
    if hint.startswith("https://"):
        site = gc.sp_site_by_url(hint)
        return {"id": None, "displayName": site.get("displayName") or hint}, site["id"], gc.sp_list_drives(site["id"])

    groups = gc.sp_list_sites()
    hint_lower = hint.lower()
    matches = [g for g in groups if hint_lower in g["displayName"].lower()]

    if not matches:
        site = _search_site(gc, hint, groups)
        return {"id": None, "displayName": site.get("displayName") or hint}, site["id"], gc.sp_list_drives(site["id"])
    if len(matches) > 1:
        names = [g["displayName"] for g in matches]
        raise ValueError(
            f"Ambiguous site {site_hint!r}, matched: {', '.join(names)}. Be more specific."
        )

    group = matches[0]
    site = gc.sp_get_site(group["id"])
    site_id = site["id"]
    drives = gc.sp_list_drives(site_id)
    return group, site_id, drives


def _document_library_drives(drives: list[dict]) -> list[dict]:
    doc_drives = [d for d in drives if d.get("driveType") == "documentLibrary"]
    return doc_drives or drives


def _match_library(drives: list[dict], library_hint: str) -> dict:
    hint_lower = library_hint.lower()
    matches = [d for d in drives if hint_lower in d.get("name", "").lower()]

    if not matches:
        names = [d.get("name", "") for d in drives]
        raise ValueError(
            f"No library matching {library_hint!r}. Available: {', '.join(names)}"
        )
    if len(matches) > 1:
        names = [d.get("name", "") for d in matches]
        raise ValueError(
            f"Ambiguous library {library_hint!r}, matched: {', '.join(names)}. Be more specific."
        )
    return matches[0]


def _item_path_without_library(item: dict, library: str) -> str:
    full_path = _item_path(item, library).strip("/")
    prefix = f"{library.strip('/')}/"
    if library and full_path.casefold().startswith(prefix.casefold()):
        return full_path[len(prefix):]
    return full_path


def _looks_like_drive_item_id(value: str) -> bool:
    value = value.strip()
    return bool(value) and "/" not in value and len(value) >= 20 and value.upper() == value


def _find_od_item(gc: _GraphClient, ref: str) -> dict:
    """Resolve a OneDrive drive item ID or a path relative to the OneDrive root."""
    if _looks_like_drive_item_id(ref):
        try:
            return gc.od_item_by_id(ref.strip())
        except OutlookAPIError:
            pass
    return gc.od_item_by_path(ref)


def _resolve_site(gc: _GraphClient, site_hint: str, library_hint: str | None = None) -> tuple[str, str, str]:
    """Resolve a site hint to (group_id, site_id, drive_id)."""
    group, site_id, drives = _resolve_site_drives(gc, site_hint)
    candidate_drives = _document_library_drives(drives)
    if not candidate_drives:
        raise ValueError(f"No document libraries found for site {site_hint!r}.")
    drive = _match_library(candidate_drives, library_hint) if library_hint else candidate_drives[0]
    return group["id"], site_id, drive["id"]


def _find_sp_item_by_path(
    gc: _GraphClient,
    site_hint: str,
    path: str,
    library_hint: str | None = None,
) -> tuple[dict, dict]:
    """Resolve a SharePoint path, checking all document libraries when needed."""
    _, _, drives = _resolve_site_drives(gc, site_hint)
    candidate_drives = _document_library_drives(drives)
    if library_hint:
        candidate_drives = [_match_library(candidate_drives, library_hint)]
    if not candidate_drives:
        raise ValueError(f"No document libraries found for site {site_hint!r}.")

    errors = []
    matches = []
    for drive in candidate_drives:
        if _looks_like_drive_item_id(path):
            try:
                item = gc.sp_item_by_id(drive["id"], path)
                matches.append((drive, item))
                continue
            except OutlookAPIError as e:
                errors.append(e)

        try:
            item = gc.sp_item_by_path(drive["id"], path)
        except OutlookAPIError as e:
            errors.append(e)
            item = _find_sp_item_by_exact_search(gc, drive, path)
            if item is None:
                continue
            matches.append((drive, item))
            continue
        matches.append((drive, item))

    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        names = [d.get("name", "") for d, _ in matches]
        raise ValueError(
            f"Path {path or '/'} exists in multiple libraries: {', '.join(names)}. "
            "Use --library to choose one."
        )
    if errors:
        raise errors[0]
    raise ValueError(f"Path not found: {path or '/'}")


def _find_sp_item_by_exact_search(gc: _GraphClient, drive: dict, path: str) -> dict | None:
    normalized_path = path.strip("/")
    if not normalized_path:
        return None
    basename = normalized_path.rsplit("/", 1)[-1]
    try:
        candidates = gc.sp_search(drive["id"], basename, 100)
    except OutlookAPIError:
        return None
    for item in candidates:
        if _item_path_without_library(item, drive.get("name", "")).casefold() == normalized_path.casefold():
            return item
    return None


# ── Formatting helpers ────────────────────────────────────────────

def _fmt_size(size: int | None) -> str:
    if size is None:
        return ""
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024:
            return f"{size:.0f} {unit}"
        size /= 1024
    return f"{size:.1f} TB"


def _print_json(value: Any) -> None:
    print(json.dumps(value, indent=2, ensure_ascii=False))


def _item_type(item: dict) -> str:
    return "dir" if "folder" in item else "file"


def _item_path(item: dict, fallback_library: str = "") -> str:
    parent = _parent_path(item, fallback_library)
    name = item.get("name", "")
    return f"{parent}/{name}".strip("/") if parent else name


def _item_summary(item: dict, *, library: str = "") -> dict:
    return {
        "id": item.get("id", ""),
        "name": item.get("name", ""),
        "type": _item_type(item),
        "size": item.get("size"),
        "modified": item.get("lastModifiedDateTime", ""),
        "path": _item_path(item, library),
        "parentPath": _parent_path(item, library),
        "webUrl": item.get("webUrl", ""),
        "library": library,
    }


def _drive_summary(drive: dict) -> dict:
    return {
        "id": drive.get("id", ""),
        "name": drive.get("name", ""),
        "type": drive.get("driveType", ""),
        "webUrl": drive.get("webUrl", ""),
    }


def _site_summary(group: dict) -> dict:
    return {
        "id": group.get("id", ""),
        "name": group.get("displayName", ""),
        "email": group.get("mail", ""),
        "description": group.get("description") or "",
    }


def _print_items(items: list[dict], path: str, location: str, *, show_links: bool = False) -> None:
    table = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    table.add_column("Name")
    table.add_column("Type", width=6)
    table.add_column("Size", justify="right", width=10)
    table.add_column("Modified", width=20)
    if show_links:
        table.add_column("Link", overflow="fold")

    # Folders first, then files
    folders = [i for i in items if "folder" in i]
    files = [i for i in items if "file" in i]

    for item in sorted(folders, key=lambda x: x["name"].lower()):
        table.add_row(
            f"[bold blue]{item['name']}[/]",
            "dir",
            "",
            item.get("lastModifiedDateTime", "")[:10],
            *([item.get("webUrl", "")] if show_links else []),
        )
    for item in sorted(files, key=lambda x: x["name"].lower()):
        table.add_row(
            item["name"],
            "file",
            _fmt_size(item.get("size")),
            item.get("lastModifiedDateTime", "")[:10],
            *([item.get("webUrl", "")] if show_links else []),
        )

    console.print(f"[dim]{location}[/] [cyan]{path or '/'}[/]")
    console.print(table)
    console.print(f"[dim]{len(folders)} folder(s), {len(files)} file(s)[/]")


def _print_libraries(drives: list[dict], site: str, *, show_links: bool = True) -> None:
    table = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    table.add_column("Name")
    table.add_column("Type")
    if show_links:
        table.add_column("URL", overflow="fold")

    for drive in sorted(drives, key=lambda x: x.get("name", "").lower()):
        table.add_row(
            f"[bold blue]{drive.get('name', '')}[/]",
            drive.get("driveType", ""),
            *([drive.get("webUrl", "")] if show_links else []),
        )

    console.print(f"[dim]SharePoint: {site} libraries[/]")
    console.print(table)
    console.print(f"[dim]{len(drives)} library/libraries[/]")


def _parent_path(item: dict, fallback_library: str = "") -> str:
    parent = item.get("parentReference") or {}
    parent_path = parent.get("path") or ""
    marker = "/root:"
    if marker not in parent_path:
        return fallback_library
    relpath = parent_path.split(marker, 1)[1].strip("/")
    if fallback_library and relpath:
        return f"{fallback_library}/{relpath}"
    return relpath or fallback_library


def _print_search_results(items: list[dict], query: str, location: str, *, show_links: bool = False) -> None:
    table = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    table.add_column("Name")
    table.add_column("Type", width=6)
    table.add_column("Size", justify="right", width=10)
    table.add_column("Path")
    table.add_column("Modified", width=20)
    if show_links:
        table.add_column("Link", overflow="fold")

    for item in items:
        table.add_row(
            item.get("name", ""),
            "dir" if "folder" in item else "file",
            "" if "folder" in item else _fmt_size(item.get("size")),
            _parent_path(item, item.get("_library", "")),
            item.get("lastModifiedDateTime", "")[:10],
            *([item.get("webUrl", "")] if show_links else []),
        )

    console.print(f"[dim]{location} search[/] [cyan]{query}[/]")
    console.print(table)
    console.print(f"[dim]{len(items)} result(s)[/]")


def _download_destination(dest: str, remote_name: str) -> Path:
    output = Path(dest or ".").expanduser()
    if output.exists() and output.is_dir():
        return output / remote_name
    if dest.endswith("/") or dest.endswith("\\"):
        output.mkdir(parents=True, exist_ok=True)
        return output / remote_name
    output.parent.mkdir(parents=True, exist_ok=True)
    return output


def _write_download(path: Path, data: bytes, *, overwrite: bool) -> None:
    try:
        with path.open("wb" if overwrite else "xb") as stream:
            stream.write(data)
    except FileExistsError as exc:
        raise FileExistsError(f"{path} already exists. Use --overwrite to replace it.") from exc


# ── Command handlers ──────────────────────────────────────────────

def cmd_files_sites(args) -> None:
    """List SharePoint sites."""
    gc = _GraphClient()
    try:
        with spinner(args, "Loading SharePoint sites..."):
            groups = gc.sp_list_sites()
    except OutlookAPIError as e:
        console.print(f"[red]Error:[/] {e}")
        return
    finally:
        gc.close()

    if not groups:
        if getattr(args, "json", False):
            _print_json([])
            return
        console.print("No SharePoint sites found.")
        return

    if getattr(args, "json", False):
        _print_json([_site_summary(g) for g in sorted(groups, key=lambda x: x["displayName"].lower())])
        return

    table = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    table.add_column("Name")
    table.add_column("Email")
    table.add_column("Description")

    for g in sorted(groups, key=lambda x: x["displayName"].lower()):
        table.add_row(
            g["displayName"],
            g.get("mail", ""),
            (g.get("description") or "")[:60],
        )
    console.print(table)
    console.print(f"[dim]{len(groups)} site(s)[/]")


def cmd_files_libraries(args) -> None:
    """List document libraries in a SharePoint site."""
    site: str = args.site
    gc = _GraphClient()
    try:
        with spinner(args, "Loading SharePoint libraries..."):
            _, _, drives = _resolve_site_drives(gc, site)
            libraries = _document_library_drives(drives)
        if getattr(args, "json", False):
            _print_json([_drive_summary(d) for d in libraries])
            return
        _print_libraries(libraries, site, show_links=getattr(args, "links", True))
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def cmd_files_list(args) -> None:
    target = pick_tenant(args.path, getattr(args, 'tenant', None))
    if target:
        result = browser_list(browser_location(target, args.path, args.site, args.library))
        if args.json:
            _print_json(result)
        else:
            console.print(result['location'], markup=False)
            for item in result['items']:
                line = f"{item['type']}\t{item['name']}"
                console.print(f"{line}\t{item['webUrl']}" if args.links else line, markup=False)
        return
    """List files in OneDrive or a SharePoint site."""
    path: str = getattr(args, "path", "") or ""
    site: str | None = getattr(args, "site", None)
    library: str | None = getattr(args, "library", None)
    show_links: bool = bool(getattr(args, "links", False))

    gc = _GraphClient()
    try:
        with spinner(args, "Loading files..."):
            if site:
                if not path and not library:
                    _, _, drives = _resolve_site_drives(gc, site)
                    libraries = _document_library_drives(drives)
                    if getattr(args, "json", False):
                        _print_json([_drive_summary(d) for d in libraries])
                        return
                    _print_libraries(libraries, site, show_links=True)
                    return
                drive, item = _find_sp_item_by_path(gc, site, path, library)
                drive_id = drive["id"]
                children = gc.sp_list_children(drive_id, item["id"])
                location = f"SharePoint: {site} / {drive.get('name', '')}"
                item_library = drive.get("name", "")
            else:
                item = gc.od_item_by_path(path)
                children = gc.od_list_children(item["id"])
                location = "OneDrive"
                item_library = ""
        if getattr(args, "json", False):
            _print_json([_item_summary(i, library=item_library) for i in children])
            return
        _print_items(children, path, location, show_links=show_links)
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def cmd_files_search(args) -> None:
    """Search files in OneDrive or SharePoint document libraries."""
    query: str = args.query
    count: int = args.count
    site: str | None = getattr(args, "site", None)
    library: str | None = getattr(args, "library", None)
    show_links: bool = bool(getattr(args, "links", False))

    gc = _GraphClient()
    try:
        with spinner(args, "Searching files..."):
            if site:
                _, _, drives = _resolve_site_drives(gc, site)
                candidate_drives = _document_library_drives(drives)
                if library:
                    candidate_drives = [_match_library(candidate_drives, library)]
                results = []
                per_drive_count = count if len(candidate_drives) == 1 else max(count, 25)
                for drive in candidate_drives:
                    for item in gc.sp_search(drive["id"], query, per_drive_count):
                        item["_library"] = drive.get("name", "")
                        results.append(item)
                results = results[:count]
                location = f"SharePoint: {site}"
            else:
                raise ValueError("Search currently requires --site for SharePoint.")
        if getattr(args, "json", False):
            _print_json([_item_summary(i, library=i.get("_library", "")) for i in results])
            return
        _print_search_results(results, query, location, show_links=show_links)
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def require_name(value: str, name: str = "name") -> str:
    """Require a single file or folder name."""
    if (not value.strip() or value in {".", ".."} or any(char in value for char in '/\\:*?"<>|')
            or any(ord(char) < 32 for char in value)):
        raise ValueError(f"{name} must be a non-empty file name without separators or reserved characters.")
    return value


def _upload_drives(gc: OutlookClient, site: str | None, library: str | None) -> list[dict]:
    if not site:
        if library:
            raise ValueError("A library requires an explicit SharePoint site.")
        return [{"id": None, "name": None}]
    _, _, drives = _resolve_site_drives(gc, site)
    drives = _document_library_drives(drives)
    if not drives:
        raise ValueError(f"No document libraries found for site {site!r}.")
    return [_match_library(drives, library)] if library else drives


def _drive_call(gc: OutlookClient, drive_id: str | None, action: str, *args, **kwargs):
    if drive_id is None:
        return getattr(gc, "od_" + action)(*args, **kwargs)
    return getattr(gc, "sp_" + action)(drive_id, *args, **kwargs)


def _folder_at_path(gc: OutlookClient, drive_id: str | None, path: str) -> dict | None:
    try:
        item = _drive_call(gc, drive_id, "item_by_path", path)
    except OutlookAPIError as error:
        if error.status == 404 and path.strip("/"):
            return None
        raise
    if "folder" not in item:
        raise ValueError(f"The destination path {path!r} must refer to an existing folder, not a file.")
    return item


def _missing_folder_message(path: str, location: str) -> str:
    return (f"Destination folder {path!r} does not exist in {location}. "
            "Create it with files_mkdir (CLI: outlook-cli files mkdir).")


def _upload_destination(gc: OutlookClient, dest: str, site: str | None, library: str | None,
                        create_dirs: bool) -> tuple[dict, dict, list[str]]:
    drives = _upload_drives(gc, site, library)
    matches = [(drive, folder) for drive in drives if (folder := _folder_at_path(gc, drive["id"], dest)) is not None]
    if len(matches) > 1:
        raise ValueError(f"Destination {dest or '/'!r} matches multiple libraries. Specify a library.")
    if matches:
        drive, folder = matches[0]
        return drive, folder, []
    if not create_dirs:
        location = f"SharePoint site {site!r}" if site else "OneDrive"
        if library:
            location += f", library {drives[0]['name']!r}"
        raise ValueError(_missing_folder_message(dest, location) + " Or set create_dirs=true (CLI: --create-dirs).")
    if len(drives) != 1:
        raise ValueError("Specify a SharePoint library before you create missing destination folders.")
    drive = drives[0]
    missing = [dest]
    parent = dest.rpartition("/")[0]
    while (folder := _folder_at_path(gc, drive["id"], parent)) is None:
        missing.append(parent)
        parent = parent.rpartition("/")[0]
    return drive, folder, list(reversed(missing))


def plan_file_upload(gc: OutlookClient, file: str, dest: str, site: str | None, library: str | None,
                     *, overwrite: bool, create_dirs: bool) -> tuple[dict, str]:
    """Resolve the upload and return its preview and nearest existing folder ID."""
    if type(overwrite) is not bool or type(create_dirs) is not bool:
        raise ValueError("overwrite and create_dirs must be booleans.")
    source = Path(file).expanduser().absolute()
    if not source.is_file():
        raise ValueError("file must refer to an existing regular local file.")
    require_name(source.name)
    dest = dest.strip("/")
    if dest:
        for part in dest.split("/"):
            require_name(part, "Each destination component")
    drive, folder, missing = _upload_destination(gc, dest, site, library, create_dirs)
    folder_id = folder["id"]
    existing = None
    if not missing:
        children = _drive_call(gc, drive["id"], "list_children", folder_id)
        existing = next((item for item in children if item.get("name", "").casefold() == source.name.casefold()), None)
    return {"operation": "upload", "site": site, "library": drive.get("name", ""), "driveId": drive["id"],
            "destinationPath": dest or "/", "target": None if missing else _item_summary(folder),
            "foldersToCreate": missing, "source": str(source), "name": source.name, "size": source.stat().st_size,
            "existing": _item_summary(existing) if existing else None, "overwrite": overwrite,
            "canApply": not existing or (overwrite and "folder" not in existing),
            "confirmed": False, "uploaded": False}, folder_id


def apply_file_upload(gc: OutlookClient, plan: dict, folder_id: str) -> dict:
    if not plan["canApply"]:
        raise ValueError("The destination exists. Approve overwrite=true (CLI: --overwrite) for a file replacement. "
                         "Folders cannot be replaced.")
    created = []
    folder = None
    step = "upload the file"
    try:
        for path in plan["foldersToCreate"]:
            step = f"create folder {path!r}"
            folder = _drive_call(gc, plan["driveId"], "mkdir", folder_id, path.rsplit("/", 1)[-1])
            folder_id = folder["id"]
            created.append(path)
        step = "upload the file"
        item = _drive_call(gc, plan["driveId"], "upload", folder_id, plan["name"], Path(plan["source"]),
                           overwrite=plan["overwrite"])
    except (OutlookDraftError, OSError) as error:
        if not plan["foldersToCreate"]:
            raise
        raise ValueError(f"Could not {step}. Folders created: {created!r}. "
                         f"Check the destination before you retry. {error}") from error
    return {**plan, "target": _item_summary(folder) if folder else plan["target"],
            "confirmed": True, "uploaded": True, "createdFolders": created, "item": _item_summary(item)}


def _print_browser_write(args, result: dict) -> None:
    if args.json:
        _print_json(result)
    elif result['confirmed']:
        console.print(f"Complete: {result['webUrl']}", markup=False)
    else:
        console.print(f"{result['operation'].title()} preview: {result['source']} to {result['destination']}", markup=False)
        for path in result['foldersToCreate']:
            console.print(f"  Create folder: {path}", markup=False)
        console.print("Use --yes to confirm.")


def cmd_files_upload(args) -> None:
    """Preview an upload or apply an approved upload."""
    tenant = pick_tenant(args.dest, getattr(args, 'tenant', None))
    if tenant:
        target = browser_location(tenant, args.dest, args.site, args.library)
        result = browser_upload(target, args.file, confirm=args.yes, create_dirs=args.create_dirs, overwrite=args.overwrite)
        _print_browser_write(args, result)
        return
    gc = _GraphClient()
    try:
        if args.json:
            gc._upload_progress = None
        plan, folder_id = plan_file_upload(gc, args.file, args.dest, args.site, args.library,
                                           overwrite=args.overwrite, create_dirs=args.create_dirs)
        result = apply_file_upload(gc, plan, folder_id) if args.yes else plan
    except (ValueError, OSError) as error:
        raise CliError(str(error)) from error
    finally:
        gc.close()
    if args.json:
        _print_json(result)
    elif args.yes:
        console.print(f"Uploaded: {result['name']}", markup=False)
        if result["item"].get("webUrl"):
            console.print(f"Link: {result['item']['webUrl']}", markup=False)
    else:
        location = f"{plan['site']} / {plan['library']}" if plan["site"] else "OneDrive"
        console.print(f"Upload preview: {plan['source']} to {location}, folder {plan['destinationPath']!r}", markup=False)
        for path in plan["foldersToCreate"]:
            console.print(f"  Create folder: {path!r}", markup=False)
        if not plan["canApply"]:
            console.print("The destination exists. Use --overwrite only to replace an existing file.")
        elif plan["existing"]:
            console.print("This upload will replace the existing file. Use --yes to confirm.")
        else:
            console.print("Use --yes to confirm.")


def _download_share_url(gc: _GraphClient, url: str) -> tuple[dict, bytes]:
    """Download a file from a SharePoint or OneDrive browser or sharing URL."""
    if not looks_like_share_url(url):
        raise ValueError("Only SharePoint and OneDrive URLs can be downloaded.")
    item = gc.get_share_drive_item(url)
    if "folder" in item:
        raise ValueError("Download currently supports files, not folders.")
    return item, gc.download_share_url(url)


def cmd_files_download(args) -> None:
    """Download a file from OneDrive or SharePoint."""
    remote_path: str = args.path
    dest: str = getattr(args, "dest", ".") or "."
    site: str | None = getattr(args, "site", None)
    overwrite: bool = bool(getattr(args, "overwrite", False))

    tenant = pick_tenant(remote_path, getattr(args, 'tenant', None))
    if tenant:
        target = browser_location(tenant, remote_path, site, getattr(args, 'library', None))
        name, data = browser_download(target)
        try:
            output = _download_destination(dest, name)
            _write_download(output, data, overwrite=overwrite)
        except OSError as error:
            raise CliError(str(error)) from error
        console.print(f"Downloaded {name} to {output}", markup=False)
        return
    gc = _GraphClient()
    try:
        with spinner(args, "Downloading file..."):
            if remote_path.strip().lower().startswith("https://"):
                item, data = _download_share_url(gc, remote_path.strip())
                if site:
                    console.print("[yellow]--site and --library are not used with a URL.[/]")
            elif site:
                library: str | None = getattr(args, "library", None)
                drive, item = _find_sp_item_by_path(gc, site, remote_path, library)
                drive_id = drive["id"]
                if "folder" in item:
                    raise ValueError("Download currently supports files, not folders.")
                data = gc.sp_download(drive_id, item["id"])
            else:
                item = _find_od_item(gc, remote_path)
                if "folder" in item:
                    raise ValueError("Download currently supports files, not folders.")
                data = gc.od_download(item["id"])

            output_path = _download_destination(dest, item["name"])
            _write_download(output_path, data, overwrite=overwrite)
        console.print(f"[green]Downloaded[/] {item['name']} → {output_path} "
                      f"({_fmt_size(len(data))})")
    except (OutlookAPIError, ValueError, FileExistsError, OSError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def cmd_files_mkdir(args) -> None:
    """Create a folder in OneDrive or SharePoint."""
    folder_path: str = args.path
    site: str | None = getattr(args, "site", None)

    # Split into parent path and new folder name
    parts = folder_path.rstrip("/").rsplit("/", 1)
    parent_path = parts[0] if len(parts) == 2 else ""
    name = parts[-1]

    gc = _GraphClient()
    try:
        with spinner(args, "Creating folder..."):
            if site:
                library: str | None = getattr(args, "library", None)
                _, _, drive_id = _resolve_site(gc, site, library)
                parent = gc.sp_item_by_path(drive_id, parent_path)
                result = gc.sp_mkdir(drive_id, parent["id"], name)
            else:
                parent = gc.od_item_by_path(parent_path)
                result = gc.od_mkdir(parent["id"], name)
        console.print(f"[green]Created[/] folder: {result.get('name')}")
        if result.get("webUrl"):
            console.print(f"[dim]Link:[/] {result['webUrl']}")
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def cmd_files_rename(args) -> None:
    """Rename a file or folder."""
    item_path: str = args.path
    new_name: str = args.name
    site: str | None = getattr(args, "site", None)

    gc = _GraphClient()
    try:
        with spinner(args, "Renaming item..."):
            if site:
                library: str | None = getattr(args, "library", None)
                drive, item = _find_sp_item_by_path(gc, site, item_path, library)
                drive_id = drive["id"]
                result = gc.sp_rename(drive_id, item["id"], new_name)
            else:
                item = gc.od_item_by_path(item_path)
                result = gc.od_rename(item["id"], new_name)
        console.print(f"[green]Renamed[/] → {result.get('name')}")
        if result.get("webUrl"):
            console.print(f"[dim]Link:[/] {result['webUrl']}")
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def cmd_files_move(args) -> None:
    """Move a file or folder to a different location."""
    item_path: str = args.path
    dest_path: str = args.dest
    site: str | None = getattr(args, "site", None)

    gc = _GraphClient()
    try:
        with spinner(args, "Moving item..."):
            if site:
                library: str | None = getattr(args, "library", None)
                drive, item = _find_sp_item_by_path(gc, site, item_path, library)
                drive_id = drive["id"]
                dest = gc.sp_item_by_path(drive_id, dest_path)
                result = gc.sp_move(drive_id, item["id"], dest["id"])
            else:
                item = gc.od_item_by_path(item_path)
                dest = gc.od_item_by_path(dest_path)
                result = gc.od_move(item["id"], dest["id"])
        console.print(f"[green]Moved[/] → {result.get('name')}")
        if result.get("webUrl"):
            console.print(f"[dim]Link:[/] {result['webUrl']}")
    except (OutlookAPIError, ValueError) as e:
        console.print(f"[red]Error:[/] {e}")
    finally:
        gc.close()


def _copy_uses_url(ref: str) -> bool:
    if "://" not in ref:
        if "\\" in ref or any(part in {".", ".."} for part in ref.split("/")):
            raise ValueError("Use a path relative to the drive without dot segments or backslashes.")
        return False
    parts = urlsplit(ref)
    host = parts.hostname or ""
    if (parts.scheme != "https" or parts.username is not None or parts.port not in {None, 443}
            or not any(host == domain or host.endswith(f".{domain}") for domain in SHAREPOINT_HOSTS + ONEDRIVE_HOSTS)):
        raise ValueError("Use a SharePoint or OneDrive HTTPS URL.")
    return True


def _copy_source(gc: OutlookClient, path: str, site: str | None, library: str | None) -> tuple[str, dict]:
    if _copy_uses_url(path):
        if site or library:
            raise ValueError("A source URL identifies its own site and library. Omit site and library.")
        item = gc.get_share_drive_item(path)
    elif site:
        drive, item = _find_sp_item_by_path(gc, site, path, library)
        return drive["id"], item
    else:
        if library:
            raise ValueError("A library requires an explicit SharePoint site.")
        item = _find_od_item(gc, path)
    drive_id = (item.get("parentReference") or {}).get("driveId")
    if not drive_id:
        raise ValueError("Graph did not identify the source drive.")
    return drive_id, item


def plan_file_copy(gc: OutlookClient, path: str, dest: str | None, name: str | None,
                   site: str | None, library: str | None, timeout: int) -> dict:
    """Resolve the source file and the destination folder without any writes."""
    validate_copy_timeout(timeout)
    if not path.strip().strip("/"):
        raise ValueError("Specify a source file.")
    if name is not None and (not name.strip() or name in {".", ".."} or name.endswith(".")
                             or any(c in '\\/:*?"<>|' or ord(c) < 32 for c in name)):
        raise ValueError("Specify a valid file name without a path.")
    source_drive, source = _copy_source(gc, path.strip(), site, library)
    if "file" not in source or "folder" in source:
        raise ValueError("Copy supports files, not folders.")
    destination_drive = source_drive
    parent_id = (source.get("parentReference") or {}).get("id")
    if dest is None:
        if not parent_id:
            raise ValueError("Graph did not identify the source folder. Specify a destination folder.")
        folder = gc.sp_item_by_id(source_drive, parent_id)
    elif _copy_uses_url(dest.strip()):
        folder = gc.get_share_drive_item(dest.strip())
        destination_drive = (folder.get("parentReference") or {}).get("driveId")
        if not destination_drive:
            raise ValueError("Graph did not identify the destination drive.")
    else:
        folder = _folder_at_path(gc, source_drive, dest)
        if folder is None:
            raise ValueError(_missing_folder_message(dest, "the source drive"))
    if "folder" not in folder:
        raise ValueError("The destination must be an existing folder.")
    new_name = name if name is not None else source["name"]
    if (destination_drive == source_drive and folder["id"] == parent_id
            and new_name.casefold() == source["name"].casefold()):
        raise ValueError("An item with this name already exists in the destination. Specify a different name.")
    return {"sourceDriveId": source_drive, "source": _item_summary(source), "destinationDriveId": destination_drive,
            "destination": _item_summary(folder), "name": new_name, "timeout": timeout}


def apply_file_copy(gc: OutlookClient, plan: dict) -> dict:
    return gc.copy_drive_file(plan["sourceDriveId"], plan["source"]["id"], plan["destinationDriveId"],
                              plan["destination"]["id"], plan["name"], timeout=plan["timeout"])


def browser_copy_from_graph(tenant, graph, path, dest, name, site, library, *, confirm, create_dirs):
    if pick_tenant(path) or pick_tenant(site):
        raise CliError("Browser-session copy requires a source in the main Graph tenant.")
    target = browser_location(tenant, dest or '')
    return browser_copy(target, graph, lambda client: _copy_source(client, path, site, library),
                        name=name, confirm=confirm, create_dirs=create_dirs)


def cmd_files_copy(args) -> None:
    """Copy a file on the server and report the new item."""
    tenant = pick_tenant(args.dest, getattr(args, 'tenant', None))
    if tenant:
        result = browser_copy_from_graph(tenant, lambda: closing(_GraphClient()), args.path, args.dest,
                                         args.name, args.site, args.library, confirm=args.yes,
                                         create_dirs=args.create_dirs)
        _print_browser_write(args, result)
        return
    if getattr(args, 'create_dirs', False):
        raise CliError("Copy supports --create-dirs only for a registered browser-session destination.")
    gc = _GraphClient()
    try:
        with spinner(args, "Copy in progress..."):
            plan = plan_file_copy(gc, args.path, args.dest, args.name, args.site, args.library, args.timeout)
            result = apply_file_copy(gc, plan)
    except ValueError as error:
        raise CliError(str(error)) from error
    finally:
        gc.close()
    if args.json:
        _print_json(result)
    else:
        console.print(f"Copied: {result['name']}\nID: {result['id']}\nLink: {result['webUrl']}", markup=False)


def register(sub) -> None:
    p_files = sub.add_parser("files", help="Browse and manage OneDrive and SharePoint files")
    add_output_args(p_files)
    files_sub = p_files.add_subparsers(dest="command", required=True)

    _register_cmd_files_sites_p(files_sub)
    _register_cmd_files_libraries_p(files_sub)
    _register_cmd_files_list_p(files_sub)
    _register_cmd_files_search_p(files_sub)
    _register_cmd_files_upload_p(files_sub)
    _register_cmd_files_download_p(files_sub)
    _register_cmd_files_mkdir_p(files_sub)
    _register_cmd_files_rename_p(files_sub)
    _register_cmd_files_move_p(files_sub)
    _register_cmd_files_copy_p(files_sub)


def _register_cmd_files_sites_p(files_sub) -> None:
    cmd_files_sites_p = files_sub.add_parser("sites", help="List SharePoint sites")
    add_output_args(cmd_files_sites_p)
    cmd_files_sites_p.set_defaults(func=cmd_files_sites)


def _register_cmd_files_libraries_p(files_sub) -> None:
    cmd_files_libraries_p = files_sub.add_parser("libraries", help="List SharePoint document libraries")
    add_output_args(cmd_files_libraries_p)
    cmd_files_libraries_p.add_argument("--site", metavar="NAME", required=True, help="SharePoint site name")
    cmd_files_libraries_p.add_argument("--links", action="store_true", help="Show browser links in table output")
    cmd_files_libraries_p.set_defaults(func=cmd_files_libraries)


def _register_cmd_files_list_p(files_sub) -> None:
    cmd_files_list_p = files_sub.add_parser("list", help="List files and folders")
    add_output_args(cmd_files_list_p)
    cmd_files_list_p.add_argument("path", nargs="?", default="", help="Folder path (default: root)")
    cmd_files_list_p.add_argument("--site", metavar="NAME", help="SharePoint site name (partial match)")
    cmd_files_list_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_list_p.add_argument("--links", action="store_true", help="Show browser links in table output")
    cmd_files_list_p.add_argument('--tenant', help='Use a registered SharePoint browser session')
    cmd_files_list_p.set_defaults(func=cmd_files_list)


def _register_cmd_files_search_p(files_sub) -> None:
    cmd_files_search_p = files_sub.add_parser("search", help="Search SharePoint files and folders")
    add_output_args(cmd_files_search_p)
    cmd_files_search_p.add_argument("query", help="Search text")
    cmd_files_search_p.add_argument("--site", metavar="NAME", required=True, help="SharePoint site name")
    cmd_files_search_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_search_p.add_argument("--count", "-n", type=int, default=25, help="Max results")
    cmd_files_search_p.add_argument("--links", action="store_true", help="Show browser links in table output")
    cmd_files_search_p.set_defaults(func=cmd_files_search)


def _register_cmd_files_upload_p(files_sub) -> None:
    cmd_files_upload_p = files_sub.add_parser("upload", help="Upload a file")
    cmd_files_upload_p.add_argument("file", help="Local file path")
    cmd_files_upload_p.add_argument("dest", nargs="?", default="", help="Remote folder path (default: root)")
    cmd_files_upload_p.add_argument("--site", metavar="NAME", help="SharePoint site name")
    cmd_files_upload_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_upload_p.add_argument("--create-dirs", action="store_true", help="Create missing destination folders after confirmation")
    cmd_files_upload_p.add_argument("--overwrite", action="store_true", help="Allow replacement of an existing file")
    cmd_files_upload_p.add_argument("--yes", action="store_true", help="Confirm the upload and any folder creation")
    add_output_args(cmd_files_upload_p)
    cmd_files_upload_p.add_argument('--tenant', help='Use a registered SharePoint browser session')
    cmd_files_upload_p.set_defaults(func=cmd_files_upload)


def _register_cmd_files_download_p(files_sub) -> None:
    cmd_files_download_p = files_sub.add_parser("download", help="Download a file")
    cmd_files_download_p.add_argument("path", help="Remote file path, drive item ID, or SharePoint/OneDrive URL")
    cmd_files_download_p.add_argument("dest", nargs="?", default=".", help="Local output file or directory")
    cmd_files_download_p.add_argument("--site", metavar="NAME", help="SharePoint site name")
    cmd_files_download_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_download_p.add_argument("--overwrite", action="store_true", help="Overwrite files with matching names")
    cmd_files_download_p.add_argument('--tenant', help='Use a registered SharePoint browser session')
    cmd_files_download_p.set_defaults(func=cmd_files_download)


def _register_cmd_files_mkdir_p(files_sub) -> None:
    cmd_files_mkdir_p = files_sub.add_parser("mkdir", help="Create a folder")
    cmd_files_mkdir_p.add_argument("path", help="Folder path to create")
    cmd_files_mkdir_p.add_argument("--site", metavar="NAME", help="SharePoint site name")
    cmd_files_mkdir_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_mkdir_p.set_defaults(func=cmd_files_mkdir)


def _register_cmd_files_rename_p(files_sub) -> None:
    cmd_files_rename_p = files_sub.add_parser("rename", help="Rename a file or folder")
    cmd_files_rename_p.add_argument("path", help="Current path")
    cmd_files_rename_p.add_argument("name", help="New name")
    cmd_files_rename_p.add_argument("--site", metavar="NAME", help="SharePoint site name")
    cmd_files_rename_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_rename_p.set_defaults(func=cmd_files_rename)


def _register_cmd_files_move_p(files_sub) -> None:
    cmd_files_move_p = files_sub.add_parser("move", help="Move a file or folder")
    cmd_files_move_p.add_argument("path", help="Source path")
    cmd_files_move_p.add_argument("dest", help="Destination folder path")
    cmd_files_move_p.add_argument("--site", metavar="NAME", help="SharePoint site name")
    cmd_files_move_p.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    cmd_files_move_p.set_defaults(func=cmd_files_move)


def _register_cmd_files_copy_p(files_sub) -> None:
    parser = files_sub.add_parser("copy", help="Copy a file on OneDrive or SharePoint without overwrite")
    add_output_args(parser)
    parser.add_argument("path", help="Source file path, OneDrive item ID, or SharePoint/OneDrive URL")
    parser.add_argument("dest", nargs="?", help="Destination folder path in the source drive, or a folder URL")
    parser.add_argument("--name", help="New file name (default: source name)")
    parser.add_argument("--site", metavar="NAME", help="SharePoint site name or URL for a source path")
    parser.add_argument("--library", metavar="NAME", help="SharePoint document library name")
    parser.add_argument("--timeout", type=int, default=DEFAULT_COPY_TIMEOUT, help="Copy monitor time limit in seconds (default: 60)")
    parser.add_argument('--tenant', help='Use a registered browser session for the destination')
    parser.add_argument('--yes', action='store_true', help='Confirm a copy to a registered browser-session destination')
    parser.add_argument('--create-dirs', action='store_true', help='Plan missing folders for a browser-session destination')
    parser.set_defaults(func=cmd_files_copy)
