"""SharePoint REST file access for an explicitly registered browser session."""
from __future__ import annotations

import json
import re
import time
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import PurePosixPath
from urllib.parse import parse_qs, quote, unquote, urlsplit

import httpx

from .errors import CliError
from .safety import check_request
from .sharepoint_tenants import Tenant

MAX_BYTES = 64 * 1024 * 1024


@dataclass(frozen=True)
class Location:
    tenant: Tenant
    path: str
    site: str
    library_root: str

    @property
    def url(self) -> str:
        return f"https://{self.tenant.host}{quote(self.path, safe='/')}"


def _parts(path: str) -> list[str]:
    parts = path.strip('/').split('/')
    if any(not part or part in {'.', '..'} or re.search(r"[\\\x00-\x1f\x7f]", part) for part in parts):
        raise CliError("Use a SharePoint path without empty segments, dot segments or backslashes.")
    return parts


def _parsed_url(tenant: Tenant, ref: str):
    try:
        url = urlsplit(ref)
        if url.scheme != "https" or url.hostname != tenant.host or url.username is not None or url.port not in {None, 443}:
            raise ValueError
        return url
    except ValueError:
        raise CliError("Use an HTTPS URL on the registered SharePoint hostname.") from None


def location(tenant: Tenant, ref: str) -> Location:
    if '://' in ref or ref.startswith('//'):
        url = _parsed_url(tenant, ref)
        path = unquote(url.path)
        if path.lower().endswith('/forms/allitems.aspx'):
            view_root = path.rsplit('/', 2)[0]
            targets = parse_qs(url.query).get('id', [view_root])
            path = targets[0]
            if len(targets) != 1 or not (path == view_root or path.startswith(view_root + '/')):
                raise CliError("The folder in the library view must be inside that library.")
        elif not path or path.lower().endswith('.aspx') or path.startswith('/:'):
            raise CliError("Use a direct library, folder or file path, not a sharing link or web page.")
    else:
        path = ref
    parts = _parts(path)
    site_size = 2 if parts[0].lower() in {'sites', 'teams', 'personal'} else 0
    if len(parts) <= site_size:
        raise CliError("Include the document library in the SharePoint path.")
    site = '/' + '/'.join(parts[:site_size]) if site_size else ''
    return Location(tenant, '/' + '/'.join(parts), site, '/' + '/'.join(parts[:site_size + 1]))


def session_cookies(state: dict, tenant: Tenant) -> list[dict]:
    return [c for c in state['cookies'] if c['secure'] and c['domain'].lstrip('.') in {tenant.host, 'sharepoint.com'}
            and (c['expires'] == -1 or c['expires'] > time.time())]


def _missing_session(tenant: Tenant) -> CliError:
    return CliError(f"SharePoint session missing or expired. Run '{tenant.signin_hint}' again.")


@contextmanager
def session_client(tenant: Tenant) -> Iterator[httpx.Client]:
    try:
        cookies = session_cookies(json.loads(tenant.session_file.read_text()), tenant)
    except (OSError, KeyError, TypeError, ValueError, AttributeError):
        raise _missing_session(tenant) from None
    if not cookies:
        raise _missing_session(tenant)
    jar = httpx.Cookies()
    for cookie in cookies:
        jar.set(cookie['name'], cookie['value'], domain=cookie['domain'], path=cookie['path'])
    with httpx.Client(cookies=jar, timeout=60, follow_redirects=False, transport=httpx.HTTPTransport(retries=0)) as client:
        yield client


def _literal(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def _check_response(response: httpx.Response, tenant: Tenant, missing_ok: bool = False) -> bool:
    if response.status_code == 401 or response.is_redirect:
        raise _missing_session(tenant)
    if missing_ok and response.status_code == 404:
        return False
    if response.status_code == 403:
        raise CliError(f"SharePoint HTTP 403: access denied or session expired. Check access or run '{tenant.signin_hint}'.")
    if not response.is_success:
        raise CliError(f"SharePoint REST returned HTTP {response.status_code}. Check the destination before any retry.")
    return True


class SharePoint:
    def __init__(self, client: httpx.Client, target: Location):
        self.client = client
        self.target = target
        self.base = f'https://{target.tenant.host}{quote(target.site, safe="/")}/_api/'

    def _request(self, method: str, endpoint: str, *, missing_ok=False, **kwargs):
        url = self.base + endpoint
        check_request(method, url)
        try:
            response = self.client.request(method, url, **kwargs)
        except httpx.HTTPError:
            raise CliError("SharePoint REST request failed. Check for partial changes before any retry.") from None
        return response if _check_response(response, self.target.tenant, missing_ok) else None

    def json(self, method: str, endpoint: str, *, headers=None, **kwargs):
        response = self._request(method, endpoint, headers={"Accept": "application/json;odata=nometadata", **(headers or {})}, **kwargs)
        if response is None:
            return None
        try:
            return response.json()
        except ValueError:
            raise _missing_session(self.target.tenant) from None

    def folder_exists(self, path: str) -> bool:
        result = self.json('GET', 'web/GetFolderByServerRelativePath(decodedurl=@path)',
                           params={'@path': _literal(path), '$select': 'Exists'}, missing_ok=True)
        return result is not None and result.get('Exists') is True

    def file_exists(self, path: str) -> bool:
        result = self.json('GET', 'web/GetFileByServerRelativePath(decodedurl=@path)',
                           params={'@path': _literal(path), '$select': 'Exists'}, missing_ok=True)
        return result is not None and result.get('Exists') is True

    def _children(self, collection: str):
        endpoint = f'web/GetFolderByServerRelativePath(decodedurl=@path)/{collection}'
        params = {'@path': _literal(self.target.path), '$select': 'Name,ServerRelativePath,UniqueId,TimeLastModified'}
        if collection == 'Files':
            params['$select'] += ',Length'
        seen = set()
        while True:
            result = self.json('GET', endpoint, params=params)
            yield from result['value']
            link = result.get('odata.nextLink') or result.get('@odata.nextLink')
            if not link:
                return
            parsed = _parsed_url(self.target.tenant, link)
            if (unquote(parsed.path) != unquote(urlsplit(self.base + endpoint).path)
                    or link in seen or len(seen) >= 1000):
                raise CliError("SharePoint returned an invalid or excessive continuation for this folder.")
            seen.add(link)
            params = {**parse_qs(parsed.query), '@path': _literal(self.target.path)}

    def list(self) -> dict:
        items = []
        for collection in ('Folders', 'Files'):
            for item in self._children(collection):
                path = item['ServerRelativePath']['DecodedUrl']
                items.append({"id": item.get('UniqueId'), "name": item['Name'], "path": path,
                              "parentPath": self.target.path, "type": 'folder' if collection == 'Folders' else 'file',
                              "size": int(item['Length']) if 'Length' in item else None,
                              "lastModifiedDateTime": item.get('TimeLastModified'),
                              "webUrl": f'https://{self.target.tenant.host}{quote(path, safe="/")}'})
        return {"kind": "items", "location": self.target.url, "items": items}

    def download(self) -> tuple[str, bytes]:
        url = self.base + 'web/GetFileByServerRelativePath(decodedurl=@path)/$value'
        check_request('GET', url)
        params = {'@path': _literal(self.target.path)}
        try:
            with self.client.stream('GET', url, params=params) as response:
                _check_response(response, self.target.tenant)
                if (response.headers.get('content-type', '').startswith('text/html')
                        and not self.target.path.lower().endswith(('.htm', '.html'))):
                    raise _missing_session(self.target.tenant)
                data = bytearray()
                for chunk in response.iter_bytes(chunk_size=65536):
                    if len(data) + len(chunk) > MAX_BYTES:
                        raise CliError("Browser-session file transfers are limited to 64 MiB.")
                    data.extend(chunk)
        except httpx.HTTPError:
            raise CliError("SharePoint download failed.") from None
        return PurePosixPath(self.target.path).name, bytes(data)

    def upload_plan(self, name: str, *, create_dirs: bool) -> dict:
        if not name.strip() or name in {'.', '..'} or name.endswith('.') or re.search(r'[\\/:*?"<>|\x00-\x1f\x7f]', name):
            raise CliError("Specify a valid SharePoint file name without a path.")
        folder = self.target.path
        missing = []
        while not self.folder_exists(folder):
            if not create_dirs or folder == self.target.library_root:
                raise CliError("The destination folder does not exist. Use create-dirs for missing folders in an existing library.")
            missing.append(folder)
            folder = folder.rsplit('/', 1)[0]
        file_path = self.target.path + '/' + name
        if not missing and (self.file_exists(file_path) or self.folder_exists(file_path)):
            raise CliError("The destination already exists. Browser-session uploads never overwrite.")
        return {"name": name, "destination": self.target.url, "foldersToCreate": missing[::-1], "confirmed": False}

    def upload(self, plan: dict, data: bytes) -> dict:
        check_request('POST', self.base + 'contextinfo')
        if len(data) > MAX_BYTES:
            raise CliError("Browser-session file transfers are limited to 64 MiB.")
        info = self.json('POST', 'contextinfo')
        context = info.get('d', info)
        digest = context.get('GetContextWebInformation', context).get('FormDigestValue')
        if not digest:
            raise CliError("SharePoint did not return a request digest. No upload was attempted.")
        headers = {'X-RequestDigest': digest}
        for folder in plan['foldersToCreate']:
            self._request('POST', 'web/Folders/AddUsingPath(decodedurl=@path)',
                          params={'@path': _literal(folder)}, headers=headers)
        endpoint = 'web/GetFolderByServerRelativePath(decodedurl=@path)/Files/AddUsingPath(decodedurl=@name,overwrite=false)'
        self._request('POST', endpoint, params={'@path': _literal(self.target.path), '@name': _literal(plan['name'])},
                      headers={**headers, 'Content-Type': 'application/octet-stream'}, content=data)
        return {**plan, "confirmed": True, "webUrl": f"{self.target.url}/{quote(plan['name'], safe='')}"}
