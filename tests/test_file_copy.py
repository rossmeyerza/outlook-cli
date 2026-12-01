"""Check Graph copy status, destination resolution and write controls."""
from __future__ import annotations

from unittest.mock import Mock

import httpx
import pytest
from mcp_fakes import FakeClient, use_client

from outlook_draft import file_copy
from outlook_draft.commands import files as cli_files
from outlook_draft.errors import OutlookAPIError
from outlook_draft.mcp import files
from outlook_draft.outlook_client import OutlookClient
from outlook_draft.safety import SafetyError, policy

MONITOR = "https://tenant.sharepoint.com/_api/v2.0/monitor/job?sig=TEST_CREDENTIAL"
SOURCE = {"id": "source", "name": "note.txt", "file": {}, "parentReference": {"id": "folder", "driveId": "drive"}}
FOLDER = {"id": "folder", "name": "Notes", "folder": {}, "parentReference": {"driveId": "drive"}}
RESULT = {"id": "copy", "name": "copy.txt", "webUrl": "https://tenant.sharepoint.com/path/copy.txt"}


@pytest.fixture
def graph(monkeypatch):
    monkeypatch.setattr(file_copy.time, "sleep", lambda _: None)
    requests = []

    def make(*statuses, submit=None):
        statuses = iter(statuses)

        def respond(request):
            requests.append(request)
            if request.url.host == "tenant.sharepoint.com":
                assert "Authorization" not in request.headers
                return next(statuses)
            assert request.headers["Authorization"] == "Bearer unit-test"
            if request.method == "POST":
                return submit if submit is not None else httpx.Response(202, headers={"Location": MONITOR})
            assert request.url.path == "/v1.0/drives/dest-drive/items/copy"
            return httpx.Response(200, json=RESULT)

        manager = Mock()
        manager.get_token.return_value = "unit-test"
        client = OutlookClient(manager)
        client._client = httpx.Client(transport=httpx.MockTransport(respond), follow_redirects=True)
        return client, requests

    return make


def copy(client, timeout=60):
    return client.copy_drive_file("drive", "source", "dest-drive", "folder", "copy.txt", timeout=timeout)


def test_polls_then_uses_graph_to_read_the_new_item(graph):
    client, requests = graph(
        httpx.Response(202),
        httpx.Response(200, json={"status": "inProgress"}),
        httpx.Response(202, json={"status": "completed", "resourceId": "copy"}),
    )
    assert copy(client) == RESULT
    post = requests[0]
    assert post.url.path == "/v1.0/drives/drive/items/source/copy"
    assert post.url.params["@microsoft.graph.conflictBehavior"] == "fail"
    assert post.content == b'{"parentReference":{"driveId":"dest-drive","id":"folder"},"name":"copy.txt"}'
    assert [request.method for request in requests] == ["POST", "GET", "GET", "GET", "GET"]


@pytest.mark.parametrize("completion", [
    httpx.Response(303, headers={"Location": "https://tenant.sharepoint.com/_api/v2.0/drives/dest-drive/items/copy"}),
    httpx.Response(200, json={"status": "completed", "resourceLocation": "https://graph.microsoft.com/v1.0/drives/dest-drive/items/copy"}),
])
def test_uses_result_location_without_following_it(graph, completion):
    client, requests = graph(completion)
    assert copy(client) == RESULT
    assert [req.url.host for req in requests] == ["graph.microsoft.com", "tenant.sharepoint.com", "graph.microsoft.com"]


@pytest.mark.parametrize(("response", "message"), [
    (httpx.Response(200, json={"status": "failed", "error": {"code": "nameAlreadyExists"}}), "already exists"),
    (httpx.Response(200, json={"status": "failed", "error": {"code": "quotaLimitReached"}}), "quotaLimitReached"),
    (httpx.Response(302, headers={"Location": "https://example.test"}), "monitor request failed"),
    (httpx.Response(200, text="TEST_CREDENTIAL"), "Invalid copy monitor response"),
])
def test_reports_monitor_errors_without_another_write(graph, response, message):
    client, requests = graph(response)
    with pytest.raises(OutlookAPIError, match=message) as error:
        copy(client)
    assert "TEST_CREDENTIAL" not in str(error.value)
    assert [req.method for req in requests] == ["POST", "GET"]


@pytest.mark.parametrize(("status", "message"), [(409, "already exists"), (503, "may still complete")])
def test_does_not_retry_submission(graph, status, message):
    client, requests = graph(submit=httpx.Response(status))
    with pytest.raises(OutlookAPIError, match=message):
        copy(client)
    assert [req.method for req in requests] == ["POST"]


def test_does_not_follow_a_submission_redirect(graph):
    client, requests = graph(submit=httpx.Response(307, headers={"Location": "https://example.test"}))
    with pytest.raises(OutlookAPIError, match="307"):
        copy(client)
    assert [req.method for req in requests] == ["POST"]


def test_does_not_fetch_an_untrusted_monitor_url(graph):
    client, requests = graph(submit=httpx.Response(202, headers={"Location": "https://tenant.sharepoint.com.example.test/"}))
    with pytest.raises(OutlookAPIError, match="supported copy monitor URL"):
        copy(client)
    assert len(requests) == 1


def test_monitor_timeout_does_not_retry_submission(graph, monkeypatch):
    client, requests = graph(httpx.Response(429, headers={"Retry-After": "30"}))
    now = [0.0]
    monkeypatch.setattr(file_copy.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(file_copy.time, "sleep", lambda delay: now.__setitem__(0, now[0] + delay))
    with pytest.raises(OutlookAPIError, match="timed out after 2 seconds.*may still complete"):
        copy(client, timeout=2)
    assert now[0] == 2
    assert [req.method for req in requests] == ["POST", "GET"]


def test_read_only_policy_blocks_copy(graph):
    client, requests = graph()
    with policy(readonly=True), pytest.raises(SafetyError, match="Read-only"):
        copy(client)
    assert requests == []


def test_mcp_defaults_to_same_folder_and_previews_before_confirmation(monkeypatch):
    client = FakeClient(od_item_by_path=SOURCE, sp_item_by_id=FOLDER, copy_drive_file=RESULT)
    use_client(monkeypatch, files, "files_client", client)
    assert files.files_copy("Notes/note.txt", name="copy.txt")["copied"] is False
    assert not any(method == "copy_drive_file" for method, _, _ in client.calls)
    result = files.files_copy("Notes/note.txt", name="copy.txt", timeout=10, confirm=True)
    assert result["item"] == RESULT
    assert client.calls[-1] == ("copy_drive_file", ("drive", "source", "drive", "folder", "copy.txt"), {"timeout": 10})


def test_resolves_share_urls_and_keeps_name_in_another_folder():
    source_url = "https://tenant.sharepoint.com/sites/team/Docs/note.txt"
    destination_url = "https://tenant-my.sharepoint.com/personal/test/Documents/Notes"
    client = FakeClient(get_share_drive_item=lambda ref: SOURCE if ref == source_url else {
        **FOLDER, "id": "other-folder", "parentReference": {"driveId": "other-drive"},
    })
    plan = cli_files.plan_file_copy(client, source_url, destination_url, None, None, None, 60)
    assert plan["sourceDriveId"] == "drive"
    assert plan["destinationDriveId"] == "other-drive"
    assert plan["destination"]["id"] == "other-folder"
    assert plan["name"] == "note.txt"


def test_resolves_relative_destination_from_source_drive():
    client = FakeClient(od_item_by_path=SOURCE, sp_item_by_path={**FOLDER, "id": "other-folder"})
    plan = cli_files.plan_file_copy(client, "Notes/note.txt", "Archive", None, None, None, 60)
    assert client.calls[-1] == ("sp_item_by_path", ("drive", "Archive"), {})
    assert plan["destination"]["id"] == "other-folder"


@pytest.mark.parametrize(("path", "name", "timeout", "message"), [
    ("Notes/note.txt", "../copy.txt", 60, "valid file name"),
    ("Notes/note.txt", "copy.txt", 0, "timeout"),
    ("https://sharepoint.com.example.test/source", "copy.txt", 60, "HTTPS URL"),
    ("Notes/note.txt", "NOTE.txt", 60, "already exists"),
])
def test_rejects_invalid_copy_plan(path, name, timeout, message):
    client = FakeClient(od_item_by_path=SOURCE, sp_item_by_id=FOLDER)
    with pytest.raises(ValueError, match=message):
        cli_files.plan_file_copy(client, path, None, name, None, None, timeout)
