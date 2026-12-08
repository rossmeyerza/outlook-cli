from argparse import Namespace
from contextlib import contextmanager
from stat import S_IMODE
from urllib.parse import parse_qs

import httpx
import pytest

from outlook_draft import browser_files, config
from outlook_draft.commands import files as cli_files
from outlook_draft.commands.tenant import _probe_url
from outlook_draft.errors import CliError
from outlook_draft.mcp import files
from outlook_draft.safety import SafetyError, policy
from outlook_draft.sharepoint_session import SharePoint, location, session_client, session_cookies
from outlook_draft.sharepoint_tenants import add_tenant, pick_tenant, remove_tenant, write_private_json

HOST = 'example.sharepoint.com'
LIBRARY = '/sites/Clients/Shared Documents'
ROOT = f'https://{HOST}'
COOKIE = {'secure': True, 'domain': HOST, 'name': 'FedAuth', 'path': '/', 'expires': -1, 'value': 'fixture'}


@pytest.fixture
def tenant(monkeypatch, tmp_path):
    monkeypatch.setattr(config, 'ACTIVE_ACCOUNT', None)
    monkeypatch.setattr(config, 'CONFIG_DIR', tmp_path / 'config')
    monkeypatch.setattr(config, 'ACCOUNTS_CONFIG_DIR', tmp_path / 'config/accounts')
    monkeypatch.setattr(config, 'SESSION_DIR', tmp_path / 'session')
    return add_tenant('guest', HOST)


def test_registration_routing_and_removal(tenant):
    assert pick_tenant(ROOT + LIBRARY) == tenant
    assert pick_tenant(LIBRARY, 'guest') == tenant
    assert pick_tenant('https://unregistered.sharepoint.com' + LIBRARY) is None
    with pytest.raises(CliError, match='does not match'):
        pick_tenant('https://unregistered.sharepoint.com' + LIBRARY, 'guest')
    with pytest.raises(CliError, match='already registered'):
        add_tenant('duplicate', HOST.upper())
    with pytest.raises(CliError, match='hostname'):
        add_tenant('suffix', HOST + '.example.net')
    write_private_json(tenant.session_file, {'cookies': [COOKIE]})
    assert S_IMODE(tenant.session_file.stat().st_mode) == 0o600
    remove_tenant(tenant.name)
    assert not tenant.session_file.exists()
    assert pick_tenant(ROOT + LIBRARY) is None


def test_profile_scope(tenant, monkeypatch, tmp_path):
    monkeypatch.setattr(config, 'ACTIVE_ACCOUNT', 'other')
    monkeypatch.setattr(config, 'SESSION_DIR', tmp_path / 'session-other')
    assert pick_tenant(ROOT + LIBRARY) is None
    assert add_tenant('second', HOST).signin_hint == 'outlook-cli --account other tenant signin second'


def test_location_supports_direct_and_view_paths(tenant):
    path = LIBRARY + "/Budget #1's 100%"
    target = location(tenant, ROOT + LIBRARY.replace(' ', '%20') + '/Budget%20%231%27s%20100%25')
    assert target.path == path
    assert target.library_root == LIBRARY
    form = ROOT + LIBRARY + '/Forms/AllItems.aspx?id=/sites/Clients/Shared%20Documents/Budget%20%231%27s%20100%25'
    assert location(tenant, form) == target
    assert _probe_url(tenant, form)[0] == ROOT + '/sites/Clients'


@pytest.mark.parametrize('ref', [f'http://{HOST}{LIBRARY}', f'https://user@{HOST}{LIBRARY}',
                                 f'https://{HOST}:444{LIBRARY}', f'https://{HOST}{LIBRARY}/%2e%2e/a',
                                 f'https://{HOST}{LIBRARY}/Forms/AllItems.aspx?id=/sites/Other/Library',
                                 f'https://{HOST}/:f:/s/opaque'])
def test_unsafe_or_unsupported_paths(tenant, ref):
    with pytest.raises(CliError):
        location(tenant, ref)


def test_cookies_and_expiry(tenant):
    excluded = [{**COOKIE, 'domain': 'login.microsoftonline.com'}, {**COOKIE, 'expires': 1},
                {**COOKIE, 'secure': False}]
    assert session_cookies({'cookies': [COOKIE, *excluded]}, tenant) == [COOKIE]
    write_private_json(tenant.session_file, {'cookies': excluded})
    with pytest.raises(CliError, match='tenant signin guest'), session_client(tenant):
        pytest.fail('Must not open an expired session')


def test_list_and_download(tenant, monkeypatch, tmp_path):
    def handler(request):
        assert request.url.host == HOST
        assert request.method == 'GET'
        assert '_api/web/Get' in request.url.path
        if request.url.path.endswith('/Folders'):
            return httpx.Response(200, json={'value': []})
        if request.url.path.endswith('/$value'):
            return httpx.Response(200, content=b'download')
        assert request.url.params['@path'] == f"'{LIBRARY}'"
        return httpx.Response(200, json={'value': [{'Name': 'document.txt', 'Length': '8',
                                                    'ServerRelativePath': {'DecodedUrl': LIBRARY + '/document.txt'}}]})

    session = _mock_session(handler)
    monkeypatch.setattr(browser_files, 'session_client', session)
    result = files.files_list(path=ROOT + LIBRARY)
    assert result['items'][0]['size'] == 8
    output = files.files_download(result['items'][0]['webUrl'], str(tmp_path))
    assert output['size'] == 8
    assert (tmp_path / 'document.txt').read_bytes() == b'download'


def _mock_session(handler):
    @contextmanager
    def session(target):
        with httpx.Client(transport=httpx.MockTransport(handler)) as client:
            yield client
    return session


def test_sharepoint_never_follows_signin_redirect(tenant):
    def handler(request):
        assert request.url.host == HOST
        return httpx.Response(302, headers={'Location': 'https://login.microsoftonline.com'})

    with _mock_session(handler)(tenant) as client, pytest.raises(CliError, match='tenant signin guest'):
        SharePoint(client, location(tenant, LIBRARY)).list()


def test_upload_preview_and_confirmed_folder_creation(tenant, monkeypatch, tmp_path):
    local = tmp_path / "Bob's File.txt"
    local.write_bytes(b'test file')
    path = LIBRARY + '/new/child'
    requests = []

    def handler(request):
        requests.append(request)
        if request.method == 'GET':
            folder = request.url.params['@path']
            return httpx.Response(200, json={'Exists': True}) if folder == f"'{LIBRARY}'" else httpx.Response(404)
        if request.url.path.endswith('/contextinfo'):
            return httpx.Response(200, json={'FormDigestValue': 'digest'})
        assert request.headers['X-RequestDigest'] == 'digest'
        return httpx.Response(201)

    monkeypatch.setattr(browser_files, 'session_client', _mock_session(handler))
    with pytest.raises(CliError, match='does not exist'):
        files.files_upload(str(local), path, tenant=tenant.name)
    result = files.files_upload(str(local), path, tenant=tenant.name, create_dirs=True)
    assert not result['confirmed']
    assert result['foldersToCreate'] == [LIBRARY + '/new', path]
    assert all(r.method == 'GET' for r in requests)
    result = files.files_upload(str(local), path, tenant=tenant.name, create_dirs=True, confirm=True)
    assert result['confirmed']
    _, parent, child, upload = [r for r in requests if r.method == 'POST']
    assert parent.url.params['@path'] == f"'{LIBRARY}/new'"
    assert child.url.params['@path'] == f"'{path}'"
    assert 'overwrite=false' in upload.url.path
    assert upload.url.params['@name'] == "'Bob''s File.txt'"
    assert upload.content == b'test file'


def test_upload_cannot_replace_and_readonly_blocks(tenant, monkeypatch, tmp_path):
    source = tmp_path / 'same.txt'
    source.write_text('fixture')

    def handler(request):
        assert request.method == 'GET'
        return httpx.Response(200, json={'Exists': True})

    monkeypatch.setattr(browser_files, 'session_client', _mock_session(handler))
    with pytest.raises(CliError, match='never overwrite'):
        files.files_upload(str(source), ROOT + LIBRARY, confirm=True)
    with pytest.raises(CliError, match='never overwrite'):
        files.files_upload(str(source), ROOT + LIBRARY, overwrite=True)
    with policy(readonly=True), pytest.raises(SafetyError, match='Read-only'):
        files.files_upload(str(source), ROOT + LIBRARY, confirm=True)


def test_copy_preview_then_graph_download_before_rest_upload(tenant, monkeypatch):
    calls = []

    class Graph:
        def sp_download(self, drive_id, item_id):
            assert (drive_id, item_id) == ('d', 'i')
            calls.append('download')
            return b'copy'

    @contextmanager
    def graph():
        yield Graph()

    def handler(request):
        if request.method == 'GET':
            params = parse_qs(request.url.query.decode())
            return httpx.Response(200, json={'Exists': params['@path'][0] == f"'{LIBRARY}'"})
        calls.append('post')
        if request.url.path.endswith('contextinfo'):
            return httpx.Response(200, json={'FormDigestValue': 'digest'})
        assert request.url.params['@name'] == "'new-name.txt'"
        assert request.content == b'copy'
        return httpx.Response(201)

    monkeypatch.setattr(browser_files, 'session_client', _mock_session(handler))
    monkeypatch.setattr(files, 'files_client', graph)
    monkeypatch.setattr(cli_files, '_copy_source', lambda *a: ('d', {'id': 'i', 'name': 'file.txt', 'file': {}, 'size': 4}))
    destination = ROOT + LIBRARY
    assert files.files_copy('file.txt', destination, 'new-name.txt')['copied'] is False
    assert not calls
    assert files.files_copy('file.txt', destination, 'new-name.txt', confirm=True)['copied'] is True
    assert calls == ['download', 'post', 'post']


def test_cli_copy_preview_closes_graph_client(tenant, monkeypatch, capsys):
    closed = []

    class Graph:
        def close(self):
            closed.append(True)

    def handler(request):
        assert request.method == 'GET'
        return httpx.Response(200, json={'Exists': request.url.params['@path'] == f"'{LIBRARY}'"})

    monkeypatch.setattr(browser_files, 'session_client', _mock_session(handler))
    monkeypatch.setattr(cli_files, '_GraphClient', Graph)
    monkeypatch.setattr(cli_files, '_copy_source', lambda *a: ('d', {'id': 'i', 'name': 'file.txt', 'file': {}, 'size': 4}))
    cli_files.cmd_files_copy(Namespace(path='file.txt', dest=ROOT + LIBRARY, name=None, site=None,
                                       library=None, tenant=None, yes=False, create_dirs=False, json=True))
    assert closed == [True]
    assert '"copied": false' in capsys.readouterr().out
