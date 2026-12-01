from __future__ import annotations

from contextlib import nullcontext
from unittest.mock import Mock, call

import pytest
from rich.console import Console
from test_cli_smoke import run_command

from outlook_draft.commands import files as cli_files
from outlook_draft.errors import OutlookAPIError
from outlook_draft.mcp import files as mcp_files

DEST = "Archive/New/Reference"
MISSING = ["Archive/New", DEST]
SITE = "https://example.sharepoint.com/sites/test"


@pytest.fixture
def source(tmp_path):
    path = tmp_path / "sample.txt"
    path.write_text("Sample")
    return path


def folder(id_):
    return {"id": id_, "name": id_, "folder": {}}


@pytest.fixture
def graph(monkeypatch):
    client = Mock()
    client.od_item_by_path.side_effect = [OutlookAPIError(404), OutlookAPIError(404), folder("archive-id")]
    client.od_mkdir.side_effect = [folder("new-id"), folder("reference-id")]
    client.od_upload.return_value = {"id": "file-id", "name": "sample.txt", "file": {}}
    client.sp_site_by_url.return_value = {"id": "site-id"}
    client.sp_list_drives.return_value = [{"id": "drive-id", "name": "Documents"}]
    client.sp_item_by_path.side_effect = [OutlookAPIError(404), OutlookAPIError(404), folder("archive-id")]
    client.sp_mkdir.side_effect = [folder("new-id"), folder("reference-id")]
    client.sp_upload.return_value = client.od_upload.return_value
    monkeypatch.setattr(mcp_files, "files_client", lambda: nullcontext(client))
    monkeypatch.setattr(cli_files, "_GraphClient", lambda: client)
    monkeypatch.setattr(cli_files, "console", Console(width=120, force_terminal=False))
    return client


@pytest.mark.parametrize("site", [None, SITE])
def test_mcp_missing_destination_offers_options(source, graph, site):
    with pytest.raises(ValueError, match="Destination folder.*does not exist.*files_mkdir.*create_dirs=true"):
        mcp_files.files_upload(str(source), DEST, site=site, confirm=True)
    assert not graph.od_mkdir.called and not graph.sp_mkdir.called
    assert not graph.od_upload.called and not graph.sp_upload.called


def test_mcp_sharepoint_preview_lists_only_missing_folders(source, graph):
    plan = mcp_files.files_upload(str(source), DEST, site=SITE, library="Documents", create_dirs=True)
    assert plan["destinationPath"] == DEST
    assert plan["library"] == "Documents"
    assert plan["target"] is None
    assert plan["foldersToCreate"] == MISSING
    assert plan["canApply"] and not plan["confirmed"] and not plan["uploaded"]
    assert graph.sp_item_by_path.call_args_list == [
        call("drive-id", path) for path in (DEST, MISSING[0], "Archive")]
    assert not graph.sp_mkdir.called and not graph.sp_upload.called


def test_mcp_sharepoint_creates_parents_in_order_then_uploads(source, graph):
    result = mcp_files.files_upload(str(source), DEST, site=SITE, library="Documents", create_dirs=True, confirm=True)
    assert result["createdFolders"] == MISSING
    assert result["target"]["id"] == "reference-id"
    assert result["uploaded"] and result["confirmed"]
    assert graph.mock_calls[-3:] == [
        call.sp_mkdir("drive-id", "archive-id", "New"),
        call.sp_mkdir("drive-id", "new-id", "Reference"),
        call.sp_upload("drive-id", "reference-id", source.name, source, overwrite=False),
    ]


def test_cli_previews_missing_folders_without_writes(monkeypatch, capsys, source, graph):
    result = run_command(monkeypatch, capsys, ["files", "upload", str(source), DEST, "--create-dirs"])
    assert result["exit"] == 0
    assert [line for line in result["stdout"].splitlines() if line.startswith("  Create folder:")] == [
        f"  Create folder: {path!r}" for path in MISSING]
    assert result["stdout"].endswith("Use --yes to confirm.\n")
    assert not graph.od_mkdir.called and not graph.od_upload.called


def test_cli_requires_opt_in_to_create_folders(monkeypatch, capsys, source, graph):
    result = run_command(monkeypatch, capsys, ["files", "upload", str(source), DEST, "--yes", "--json"])
    assert result["exit"] == 1
    assert "outlook-cli files mkdir" in result["stderr"] and "--create-dirs" in result["stderr"]
    assert not graph.od_mkdir.called and not graph.od_upload.called


def test_cli_creates_parents_in_order_then_uploads(monkeypatch, capsys, source, graph):
    result = run_command(monkeypatch, capsys, ["files", "upload", str(source), DEST, "--create-dirs", "--yes"])
    assert result["exit"] == 0
    assert "Uploaded: sample.txt" in result["stdout"]
    assert graph.mock_calls[-4:] == [
        call.od_mkdir("archive-id", "New"),
        call.od_mkdir("new-id", "Reference"),
        call.od_upload("reference-id", source.name, source, overwrite=False),
        call.close(),
    ]


def test_cli_replacement_needs_overwrite_flag(monkeypatch, capsys, source, graph):
    graph.od_item_by_path.side_effect = None
    graph.od_item_by_path.return_value = folder("archive-id")
    graph.od_list_children.return_value = [{"id": "existing-id", "name": source.name.upper(), "file": {}}]
    args = ["files", "upload", str(source), "Archive", "--yes", "--json"]
    denied = run_command(monkeypatch, capsys, args)
    assert denied["exit"] == 1 and "--overwrite" in denied["stderr"]
    assert not graph.od_upload.called
    approved = run_command(monkeypatch, capsys, [*args, "--overwrite", "--create-dirs"])
    assert approved["exit"] == 0
    graph.od_upload.assert_called_once_with("archive-id", source.name, source, overwrite=True)
    assert not graph.od_mkdir.called


@pytest.mark.parametrize("dest", ["Archive/../Other", "Archive//New", "Archive/Bad:Name"])
def test_invalid_folder_names_stop_before_graph_reads(source, graph, dest):
    with pytest.raises(ValueError, match="destination component"):
        mcp_files.files_upload(str(source), dest, create_dirs=True, confirm=True)
    assert not graph.mock_calls


def test_missing_sharepoint_destination_needs_unambiguous_library(source, graph):
    graph.sp_list_drives.return_value.append({"id": "drive2", "name": "Other"})
    with pytest.raises(ValueError, match="Specify a SharePoint library"):
        mcp_files.files_upload(str(source), DEST, site=SITE, create_dirs=True, confirm=True)
    assert not graph.sp_mkdir.called and not graph.sp_upload.called


@pytest.mark.parametrize("error", [OutlookAPIError(403), OutlookAPIError(500)])
def test_other_graph_errors_are_not_missing_folders(source, graph, error):
    graph.od_item_by_path.side_effect = error
    with pytest.raises(OutlookAPIError) as result:
        mcp_files.files_upload(str(source), DEST, create_dirs=True, confirm=True)
    assert result.value is error
    assert not graph.od_mkdir.called and not graph.od_upload.called


def test_upload_does_not_treat_missing_drive_root_as_a_folder(source, graph):
    graph.od_item_by_path.side_effect = OutlookAPIError(404)
    with pytest.raises(OutlookAPIError):
        mcp_files.files_upload(str(source), "New", create_dirs=True, confirm=True)
    assert graph.od_item_by_path.call_args_list == [call("New"), call("")]
    assert not graph.od_mkdir.called and not graph.od_upload.called


def test_upload_does_not_create_below_a_file(source, graph):
    graph.od_item_by_path.side_effect = [OutlookAPIError(404), {"id": "file-id", "file": {}}]
    with pytest.raises(ValueError, match="not a file"):
        mcp_files.files_upload(str(source), "Document/Child", create_dirs=True, confirm=True)
    assert not graph.od_mkdir.called and not graph.od_upload.called


def test_folder_conflict_reports_partial_changes_without_retry(source, graph):
    graph.od_mkdir.side_effect = [folder("new-id"), OutlookAPIError(409)]
    with pytest.raises(ValueError, match="Could not create folder.*Reference.*Folders created:.*Archive/New"):
        mcp_files.files_upload(str(source), DEST, create_dirs=True, confirm=True)
    assert graph.od_mkdir.call_count == 2 and not graph.od_upload.called


def test_copy_reports_missing_path_without_a_write(graph):
    graph.od_item_by_path.side_effect = None
    graph.od_item_by_path.return_value = {"id": "file-id", "name": "sample.txt", "file": {},
                                         "parentReference": {"driveId": "drive-id", "id": "archive-id"}}
    with pytest.raises(ValueError, match="does not exist in the source drive.*files_mkdir"):
        mcp_files.files_copy("sample.txt", DEST, confirm=True)
    assert not graph.copy_drive_file.called and not graph.sp_mkdir.called
