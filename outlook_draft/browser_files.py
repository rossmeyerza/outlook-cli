"""File operations for registered SharePoint hosts."""
from __future__ import annotations

from pathlib import Path

from .errors import CliError
from .safety import check_request
from .sharepoint_session import MAX_BYTES, SharePoint, location, session_client


def browser_location(tenant, ref, site=None, library=None):
    if site or library:
        raise CliError("For a browser session, use a full library path or URL without site or library options.")
    return location(tenant, ref)


def browser_list(target):
    with session_client(target.tenant) as client:
        return SharePoint(client, target).list()


def browser_download(target):
    with session_client(target.tenant) as client:
        return SharePoint(client, target).download()


def _check_size(size):
    if not isinstance(size, int) or not 0 <= size <= MAX_BYTES:
        raise CliError("Browser-session file transfers require a known size of 64 MiB or less.")


def _check_write(target):
    check_request('POST', f'https://{target.tenant.host}/_api/')


def browser_upload(target, file, *, confirm, create_dirs, overwrite):
    if overwrite:
        raise CliError("Browser-session uploads never overwrite an existing file.")
    if confirm:
        _check_write(target)
    source = Path(file).expanduser()
    try:
        if not source.is_file():
            raise CliError("Specify an existing local file.")
        _check_size(source.stat().st_size)
    except OSError:
        raise CliError("Cannot read the local file metadata.") from None
    with session_client(target.tenant) as client:
        sharepoint = SharePoint(client, target)
        plan = {**sharepoint.upload_plan(source.name, create_dirs=create_dirs),
                "source": str(source), "operation": "upload"}
        if not confirm:
            return plan
        try:
            with source.open('rb') as stream:
                data = stream.read(MAX_BYTES + 1)
        except OSError:
            raise CliError("Cannot read the local file. No upload was attempted.") from None
        return sharepoint.upload(plan, data)


def browser_copy(target, graph, resolve_source, *, name, confirm, create_dirs):
    if confirm:
        _check_write(target)
    with session_client(target.tenant) as client:
        sharepoint = SharePoint(client, target)
        with graph() as gc:
            drive_id, item = resolve_source(gc)
            if 'file' not in item or 'folder' in item:
                raise CliError("Copy supports files, not folders.")
            _check_size(item.get('size'))
            plan = {**sharepoint.upload_plan(name if name is not None else item['name'], create_dirs=create_dirs),
                    "source": item.get('webUrl') or item['name'], "operation": "copy", "copied": False}
            if not confirm:
                return plan
            data = gc.sp_download(drive_id, item['id'])
        return {**sharepoint.upload(plan, data), "copied": True}
