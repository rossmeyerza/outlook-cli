"""Register an extra SharePoint host and sign in with a separate browser session."""
from __future__ import annotations

from urllib.parse import quote

from ..errors import CliError
from ..runtime import console, error_console
from ..sharepoint_session import location, session_cookies
from ..sharepoint_tenants import add_tenant, pick_tenant, remove_tenant, tenants, write_private_json


def _add(args):
    tenant = add_tenant(args.name, args.host)
    console.print(f"Registered {tenant.name}: {tenant.host}. Run '{tenant.signin_hint}'.", markup=False)


def _list(_args):
    for tenant in sorted(tenants().values(), key=lambda value: value.name):
        console.print(f"{tenant.name}\t{tenant.host}", markup=False)


def _remove(args):
    remove_tenant(args.name)
    console.print("Removed the SharePoint host and its local session.")


def _probe_url(tenant, url):
    if url is None:
        return f"https://{tenant.host}/", f"https://{tenant.host}/_api/web", {'$select': 'Id'}
    target = location(tenant, url)
    site = f'https://{tenant.host}{quote(target.site, safe="/")}'
    endpoint = 'web/GetFolderByServerRelativePath(decodedurl=@path)/Files'
    return site, f'{site}/_api/{endpoint}', {'@path': "'" + target.path.replace("'", "''") + "'", '$top': '1'}


def _signin(args):
    from playwright.sync_api import Error, sync_playwright

    tenant = pick_tenant(name=args.name)
    browser_url, probe, params = _probe_url(tenant, args.url)
    try:
        with sync_playwright() as p, p.chromium.launch(headless=False) as browser:
            context = browser.new_context()
            page = context.new_page()
            try:
                page.goto(browser_url, wait_until="domcontentloaded", timeout=30_000)
            except Error:
                error_console.print("Navigation did not complete. Check the browser for the sign-in page or error.")
            error_console.print("Sign in and wait for the SharePoint page. Press Enter here, or type q to cancel.")
            if input().strip():
                raise CliError("Sign-in cancelled. The saved session did not change.")
            response = context.request.get(probe, params=params, max_redirects=0, timeout=30_000,
                                           headers={"Accept": "application/json;odata=nometadata"})
            if not response.ok or 'json' not in response.headers.get('content-type', ''):
                raise CliError(f"SharePoint session verification failed (HTTP {response.status}). The saved session did not change.")
            cookies = session_cookies(context.storage_state(), tenant)
    except (EOFError, Error):
        raise CliError("Could not complete browser sign-in. Check Chromium and run the sign-in command again.") from None
    if not cookies:
        raise CliError("SharePoint did not supply usable cookies. The saved session did not change.")
    write_private_json(tenant.session_file, {"cookies": cookies})
    console.print("Saved the SharePoint session for this account profile.")


def register(sub):
    sub = sub.add_parser("tenant", help="Manage extra SharePoint browser sessions").add_subparsers(dest="command", required=True)
    add = sub.add_parser("add", help="Register a SharePoint Online host")
    add.add_argument("name")
    add.add_argument("--host", required=True)
    add.set_defaults(func=_add)
    sub.add_parser("list", help="List registered SharePoint hosts").set_defaults(func=_list)
    remove = sub.add_parser("remove", help="Delete a registration and its saved session")
    remove.add_argument("name")
    remove.set_defaults(func=_remove)
    signin = sub.add_parser("signin", help="Sign in to a registered SharePoint host in Chromium")
    signin.add_argument("name")
    signin.add_argument("--url", help="Use an accessible document library or folder URL instead of the host root")
    signin.set_defaults(func=_signin)
