from __future__ import annotations

import logging
import math
import time
from datetime import UTC, datetime
from pathlib import Path
from threading import RLock
from typing import Any
from urllib.parse import quote, urlsplit

import httpx

from . import config
from .calendar_time import local_timezone, outlook_timezone_prefer_header
from .concurrency import ordered_map
from .directory import DirectoryMixin
from .errors import OutlookAPIError, TokenExpiredError, TokenNotFoundError
from .file_copy import FileCopyMixin
from .links import encode_share_id
from .mail_compose import MailComposeMixin
from .mail_organise import MailOrganiseMixin
from .mail_query import MailQueryMixin
from .planner import PlannerMixin
from .safety import check_request
from .teams_activity import TeamsChatList, activity_time
from .teams_inline import image_path, message_path
from .token_manager import TokenManager

log = logging.getLogger(__name__)

GRAPH_BASE = config.GRAPH_BASE_URL
AGENDA_SELECT = (
    "id,subject,start,end,location,organizer,isAllDay,isCancelled,showAs,responseStatus,"
    "type,seriesMasterId,recurrence"
)
CALENDAR_VIEW_PAGE_SIZE = 100
UPLOAD_CHUNK_SIZE = 10 * 320 * 1024
ITEM_SELECT = "id,name,size,lastModifiedDateTime,webUrl,file,folder,parentReference"


def _all_day_in_window(event: dict[str, Any], start: datetime, end: datetime) -> bool:
    """Return False for an all-day event whose dates are outside the window.

    Outlook stores all-day events as dates in the time zone of their creator. A view can
    return a neighbouring day's all-day event from a zone east or west of local time.
    Timed events, and events without parsable dates, are always kept.
    """
    if not event.get("IsAllDay"):
        return True
    try:
        event_start = datetime.fromisoformat(event["Start"]["DateTime"][:19])
        event_end = datetime.fromisoformat(event["End"]["DateTime"][:19])
    except (KeyError, TypeError, ValueError):
        return True
    zone = local_timezone()
    window_start = start.astimezone(zone).replace(tzinfo=None)
    window_end = end.astimezone(zone).replace(tzinfo=None)
    return event_start < window_end and event_end > window_start


class OutlookClient(MailComposeMixin, MailOrganiseMixin, MailQueryMixin, DirectoryMixin, PlannerMixin, FileCopyMixin):
    """Sync HTTP client for Outlook and Microsoft Graph operations."""

    def __init__(
        self,
        token_manager: TokenManager,
        *,
        base_url: str = config.OUTLOOK_BASE_URL,
        default_headers: dict[str, str] | None = None,
        timeout: float = 30.0,
        json_content_type: bool = True,
        log_retries: bool = True,
    ):
        self._tm = token_manager
        self._base_url = base_url.rstrip("/")
        self._default_headers = default_headers or {}
        self._timeout = timeout
        self._json_content_type = json_content_type
        self._log_retries = log_retries
        self._upload_progress = None
        self._client: httpx.Client | None = None
        self._client_lock = RLock()
        self._auth_lock = RLock()

    def _ensure_client(self) -> httpx.Client:
        with self._client_lock:
            if self._client is None or self._client.is_closed:
                self._client = httpx.Client(
                    timeout=httpx.Timeout(self._timeout, connect=10.0),
                    follow_redirects=True,
                )
            return self._client

    def close(self) -> None:
        if self._client and not self._client.is_closed:
            self._client.close()

    def _headers(self, extra_headers: dict[str, str] | None = None) -> dict[str, str]:
        with self._auth_lock:
            token = self._tm.get_token(auto_reauth=True)
        headers = {"Authorization": f"Bearer {token}"}
        if self._json_content_type:
            headers["Content-Type"] = "application/json"
        headers.update(self._default_headers)
        if extra_headers:
            headers.update(extra_headers)
        return headers

    def _request(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, str] | None = None,
        json_body: dict | None = None,
        data: bytes | None = None,
        extra_headers: dict[str, str] | None = None,
        max_retries: int = 2,
        follow_redirects: bool | None = None,
    ) -> httpx.Response:
        """Make a request to the API with retry on 401/429/5xx."""
        url = path if path.startswith("https://") else f"{self._base_url}{path}"
        check_request(method, url)
        client = self._ensure_client()
        redirect_options = {} if follow_redirects is None else {"follow_redirects": follow_redirects}

        for attempt in range(max_retries + 1):
            try:
                headers = self._headers(extra_headers)
                resp = client.request(
                    method, url, params=params, json=json_body, content=data, headers=headers, **redirect_options,
                )

                if resp.status_code in (200, 201, 202, 204):
                    return resp

                if resp.status_code == 401:
                    if self._log_retries:
                        log.warning("401 Unauthorized, attempting re-authentication")
                    with self._auth_lock:
                        # A concurrent request may already have refreshed the token.
                        token_changed = self._headers()["Authorization"] != headers["Authorization"]
                        authenticated = token_changed or self._tm.run_reauth(headless=True)
                    if authenticated:
                        continue
                    raise OutlookAPIError(401, "Authentication failed. Run 'outlook-cli auth' to retry.")

                if resp.status_code == 429 or resp.status_code >= 500:
                    if attempt >= max_retries:
                        raise OutlookAPIError(resp.status_code, resp.text[:500])
                    retry_after = float(resp.headers.get("Retry-After", str(2 ** attempt)))
                    if self._log_retries:
                        log.warning("HTTP %d, retrying in %.1fs", resp.status_code, retry_after)
                    time.sleep(retry_after)
                    continue

                raise OutlookAPIError(resp.status_code, resp.text[:500])

            except httpx.HTTPError as e:
                if attempt < max_retries:
                    wait = 2 ** attempt
                    if self._log_retries:
                        log.warning("Network error: %s, retrying in %ds", e, wait)
                    time.sleep(wait)
                    continue
                raise OutlookAPIError(0, str(e)) from e
            except (TokenExpiredError, TokenNotFoundError) as e:
                raise OutlookAPIError(401, f"{e}. Authentication failed. Run 'outlook-cli auth' to retry.") from e

        raise OutlookAPIError(0, "Max retries exceeded")

    # ── OneDrive ──────────────────────────────────────────────────────

    def od_root_id(self) -> str:
        resp = self._request("GET", f"{GRAPH_BASE}/me/drive/root",
                             params={"$select": "id"})
        return resp.json()["id"]

    def od_item_by_path(self, path: str) -> dict[str, Any]:
        """Resolve a path relative to OneDrive root."""
        path = path.strip("/")
        if not path:
            resp = self._request("GET", f"{GRAPH_BASE}/me/drive/root",
                                 params={"$select": ITEM_SELECT})
        else:
            resp = self._request("GET", f"{GRAPH_BASE}/me/drive/root:/{quote(path, safe='/')}",
                                 params={"$select": ITEM_SELECT})
        return resp.json()

    def od_item_by_id(self, item_id: str) -> dict[str, Any]:
        resp = self._request("GET", f"{GRAPH_BASE}/me/drive/items/{quote(item_id, safe='')}",
                             params={"$select": ITEM_SELECT})
        return resp.json()

    def od_list_children(self, item_id: str) -> list[dict]:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(item_id, safe='')}/children"
        params: dict | None = {"$select": ITEM_SELECT, "$top": "200"}
        items = []
        while url:
            resp = self._request("GET", url, params=params)
            data = resp.json()
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
            params = None
        return items

    def od_upload(self, parent_id: str, name: str, local_path: Path, *, overwrite: bool = True) -> dict:
        data = local_path.read_bytes()
        size = len(data)
        if size < 4 * 1024 * 1024:
            url = f"{GRAPH_BASE}/me/drive/items/{quote(parent_id, safe='')}:/{quote(name, safe='')}:/content"
            resp = self._request("PUT", url, data=data,
                                 params={"@microsoft.graph.conflictBehavior": "replace" if overwrite else "fail"},
                                 extra_headers={"Content-Type": "application/octet-stream"}, max_retries=0)
            return resp.json()
        return self._chunked_upload_od(parent_id, name, data, overwrite=overwrite)

    def od_download(self, item_id: str) -> bytes:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(item_id, safe='')}/content"
        resp = self._request("GET", url)
        return resp.content

    def _chunked_upload_od(self, parent_id: str, name: str, data: bytes, *, overwrite: bool = True) -> dict:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(parent_id, safe='')}:/{quote(name, safe='')}:/createUploadSession"
        sess = self._request("POST", url, json_body={
            "item": {"@microsoft.graph.conflictBehavior": "replace" if overwrite else "fail", "name": name}
        }, max_retries=0).json()
        return self._upload_chunks(sess["uploadUrl"], data)

    def od_mkdir(self, parent_id: str, name: str) -> dict:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(parent_id, safe='')}/children"
        resp = self._request("POST", url, json_body={
            "name": name, "folder": {},
            "@microsoft.graph.conflictBehavior": "fail"
        }, max_retries=0)
        return resp.json()

    def od_rename(self, item_id: str, new_name: str) -> dict:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(item_id, safe='')}"
        resp = self._request("PATCH", url, json_body={"name": new_name}, max_retries=0)
        return resp.json()

    def od_move(self, item_id: str, new_parent_id: str, new_name: str | None = None) -> dict:
        url = f"{GRAPH_BASE}/me/drive/items/{quote(item_id, safe='')}"
        body: dict = {"parentReference": {"id": new_parent_id}}
        if new_name:
            body["name"] = new_name
        resp = self._request("PATCH", url, json_body=body, max_retries=0)
        return resp.json()

    # ── SharePoint ────────────────────────────────────────────────────

    def sp_list_sites(self) -> list[dict]:
        """List SharePoint sites via group membership."""
        url = f"{GRAPH_BASE}/me/memberOf/microsoft.graph.group"
        params: dict | None = {
            "$select": "id,displayName,description,mail,groupTypes",
            "$top": "999",
        }
        groups = []
        while url:
            resp = self._request("GET", url, params=params)
            data = resp.json()
            groups.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
            params = None
        # Only M365 Unified groups (have SharePoint sites)
        return [
            g for g in groups
            if "Unified" in g.get("groupTypes", [])
        ]

    def sp_search_sites(self, query: str) -> list[dict]:
        """Search all SharePoint sites the user can read, not only group sites."""
        resp = self._request("GET", f"{GRAPH_BASE}/sites",
                             params={"search": query, "$select": "id,displayName,name,webUrl", "$top": "50"})
        return resp.json().get("value", [])

    def sp_site_by_url(self, site_url: str) -> dict:
        """Resolve a site URL such as https://tenant.sharepoint.com/sites/Name."""
        url = urlsplit(site_url)
        parts = [part for part in url.path.split("/") if part]
        if url.scheme != "https" or not url.hostname or len(parts) < 2 or parts[0].lower() not in {"sites", "teams"}:
            raise ValueError("A site URL must look like https://<tenant>.sharepoint.com/sites/<name>.")
        resp = self._request("GET", f"{GRAPH_BASE}/sites/{url.hostname}:/{parts[0]}/{parts[1]}",
                             params={"$select": "id,displayName,name,webUrl"})
        return resp.json()

    def sp_get_site(self, group_id: str) -> dict:
        resp = self._request("GET", f"{GRAPH_BASE}/groups/{group_id}/sites/root",
                             params={"$select": "id,displayName,webUrl"})
        return resp.json()

    def sp_list_drives(self, site_id: str) -> list[dict]:
        url = f"{GRAPH_BASE}/sites/{site_id}/drives"
        params: dict | None = {"$select": "id,name,driveType,webUrl", "$top": "200"}
        drives = []
        while url:
            resp = self._request("GET", url, params=params)
            data = resp.json()
            drives.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
            params = None
        return drives

    def sp_item_by_path(self, drive_id: str, path: str) -> dict:
        path = path.strip("/")
        if not path:
            resp = self._request("GET", f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/root",
                                 params={"$select": ITEM_SELECT})
        else:
            resp = self._request("GET", f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/root:/{quote(path, safe='/')}",
                                 params={"$select": ITEM_SELECT})
        return resp.json()

    def sp_item_by_id(self, drive_id: str, item_id: str) -> dict:
        resp = self._request("GET", f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}",
                             params={"$select": ITEM_SELECT})
        return resp.json()

    def drive_item_with_sharepoint_ids(self, item_id: str, drive_id: str | None = None) -> dict:
        """Get a drive item with its `sharepointIds`. Without drive_id, use the user's OneDrive."""
        drive = f"drives/{drive_id}" if drive_id else "me/drive"
        resp = self._request("GET", f"{GRAPH_BASE}/{drive}/items/{item_id}",
                             params={"$select": "id,name,webUrl,file,folder,parentReference,sharepointIds"})
        return resp.json()

    def sp_list_children(self, drive_id: str, item_id: str) -> list[dict]:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}/children"
        params: dict | None = {"$select": ITEM_SELECT, "$top": "200"}
        items = []
        while url:
            resp = self._request("GET", url, params=params)
            data = resp.json()
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
            params = None
        return items

    def sp_search(self, drive_id: str, query: str, top: int) -> list[dict]:
        encoded_query = quote(query.replace("'", "''"), safe="")
        url = f"{GRAPH_BASE}/drives/{drive_id}/root/search(q='{encoded_query}')"
        params: dict | None = {"$select": ITEM_SELECT, "$top": str(top)}
        items = []
        while url and len(items) < top:
            resp = self._request("GET", url, params=params)
            data = resp.json()
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
            params = None
        return items[:top]

    def sp_upload(self, drive_id: str, parent_id: str, name: str, local_path: Path, *, overwrite: bool = True) -> dict:
        data = local_path.read_bytes()
        size = len(data)
        if size < 4 * 1024 * 1024:
            url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(parent_id, safe='')}:/{quote(name, safe='')}:/content"
            resp = self._request("PUT", url, data=data,
                                 params={"@microsoft.graph.conflictBehavior": "replace" if overwrite else "fail"},
                                 extra_headers={"Content-Type": "application/octet-stream"}, max_retries=0)
            return resp.json()
        return self._chunked_upload_sp(drive_id, parent_id, name, data, overwrite=overwrite)

    def sp_download(self, drive_id: str, item_id: str) -> bytes:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}/content"
        resp = self._request("GET", url)
        return resp.content

    def _chunked_upload_sp(self, drive_id: str, parent_id: str, name: str, data: bytes, *, overwrite: bool = True) -> dict:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(parent_id, safe='')}:/{quote(name, safe='')}:/createUploadSession"
        sess = self._request("POST", url, json_body={
            "item": {"@microsoft.graph.conflictBehavior": "replace" if overwrite else "fail", "name": name}
        }, max_retries=0).json()
        return self._upload_chunks(sess["uploadUrl"], data)

    def sp_mkdir(self, drive_id: str, parent_id: str, name: str) -> dict:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(parent_id, safe='')}/children"
        resp = self._request("POST", url, json_body={
            "name": name, "folder": {},
            "@microsoft.graph.conflictBehavior": "fail"
        }, max_retries=0)
        return resp.json()

    def sp_rename(self, drive_id: str, item_id: str, new_name: str) -> dict:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}"
        resp = self._request("PATCH", url, json_body={"name": new_name}, max_retries=0)
        return resp.json()

    def sp_move(self, drive_id: str, item_id: str, new_parent_id: str,
                new_name: str | None = None) -> dict:
        url = f"{GRAPH_BASE}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}"
        body: dict = {"parentReference": {"driveId": drive_id, "id": new_parent_id}}
        if new_name:
            body["name"] = new_name
        resp = self._request("PATCH", url, json_body=body, max_retries=0)
        return resp.json()

    # ── Shared helpers ────────────────────────────────────────────────

    def _upload_chunks(self, upload_url: str, data: bytes) -> dict:
        """Upload data in chunks to a pre-created upload session URL."""
        total = len(data)
        chunks = math.ceil(total / UPLOAD_CHUNK_SIZE)
        result = {}
        for i in range(chunks):
            offset = i * UPLOAD_CHUNK_SIZE
            chunk = data[offset: offset + UPLOAD_CHUNK_SIZE]
            end = offset + len(chunk) - 1
            headers = {
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {offset}-{end}/{total}",
            }
            check_request("PUT", upload_url)
            try:
                resp = self._ensure_client().put(upload_url, content=chunk, headers=headers)
            except httpx.HTTPError:
                # Upload URLs contain credentials. Do not include them in errors.
                raise OutlookAPIError(0, "The upload result is uncertain. Check the destination before any retry.") from None
            if resp.status_code in (200, 201, 202):
                result = resp.json()
            else:
                raise OutlookAPIError(resp.status_code, "A file chunk failed. Check the destination before any retry.")
            if self._upload_progress:
                self._upload_progress(i + 1, chunks)
        if not result.get("id"):
            raise OutlookAPIError(0, "The upload has no final item ID. Check the destination before any retry.")
        return result


    def list_unread(self, top: int = 20) -> list[dict[str, Any]]:
        """List unread emails, most recent first."""
        resp = self._request(
            "GET",
            "/me/mailFolders/inbox/messages",
            params={
                "$filter": "IsRead eq false",
                "$top": str(top),
                "$select": "id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,bodyPreview",
                "$orderby": "receivedDateTime desc",
            },
        )
        return resp.json().get("value", [])

    # ── Draft operations ──────────────────────────────────────────────

    def create_draft(
        self,
        *,
        subject: str,
        body: str,
        to: list[str],
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        content_type: str = "Text",
        importance: str = "Normal",
    ) -> dict[str, Any]:
        """Create a new email draft in the Drafts folder.

        Args:
            subject: Email subject line.
            body: Email body content.
            to: List of recipient email addresses.
            cc: Optional list of CC addresses.
            bcc: Optional list of BCC addresses.
            content_type: 'Text' or 'HTML'.
            importance: 'Low', 'Normal', or 'High'.

        Returns:
            The created message object from Outlook.
        """
        def _addr(email: str) -> dict:
            return {"EmailAddress": {"Address": email.strip()}}

        payload: dict[str, Any] = {
            "Subject": subject,
            "Body": {
                "ContentType": content_type,
                "Content": body,
            },
            "ToRecipients": [_addr(a) for a in to],
            "Importance": importance,
        }
        if cc:
            payload["CcRecipients"] = [_addr(a) for a in cc]
        if bcc:
            payload["BccRecipients"] = [_addr(a) for a in bcc]

        resp = self._request("POST", "/me/messages", json_body=payload, max_retries=0)
        return resp.json()

    def create_reply_draft(
        self,
        message_id: str,
        *,
        reply_all: bool = False,
    ) -> dict[str, Any]:
        """Create a reply draft tied to an existing message."""
        action = "createReplyAll" if reply_all else "createReply"
        resp = self._request("POST", f"/me/messages/{message_id}/{action}", max_retries=0)
        return resp.json()

    def list_drafts(self, top: int = 20) -> list[dict[str, Any]]:
        """List messages in the Drafts folder."""
        resp = self._request(
            "GET",
            "/me/mailfolders/drafts/messages",
            params={
                "$top": str(top),
                "$select": "id,subject,toRecipients,createdDateTime,importance,bodyPreview",
                "$orderby": "createdDateTime desc",
            },
        )
        return resp.json().get("value", [])

    def get_draft(self, message_id: str) -> dict[str, Any]:
        """Get a single draft message by ID."""
        resp = self._request("GET", f"/me/messages/{message_id}")
        return resp.json()

    def delete_draft(self, message_id: str) -> None:
        """Delete a draft message."""
        self._request("DELETE", f"/me/messages/{message_id}")

    # ── Calendar ───────────────────────────────────────────────────────

    def _calendar_headers(self) -> dict[str, str]:
        return {"Prefer": outlook_timezone_prefer_header()}

    def get_agenda(self, days: int = 7, top: int = 20) -> list[dict[str, Any]]:
        """Get upcoming calendar events."""
        from datetime import timedelta
        now = datetime.now(UTC)
        start = now.isoformat()
        end = (now + timedelta(days=days)).isoformat()

        resp = self._request(
            "GET",
            "/me/calendarview",
            params={
                "startDateTime": start,
                "endDateTime": end,
                "$top": str(top),
                "$select": AGENDA_SELECT,
                "$orderby": "start/dateTime",
            },
            extra_headers=self._calendar_headers(),
        )
        return resp.json().get("value", [])

    def get_calendar_view(
        self, start: datetime, end: datetime, top: int | None = None
    ) -> list[dict[str, Any]]:
        """Get calendar events between two aware datetimes, past or future.

        Follows @odata.nextLink pages. With top=None, returns every event in the range.
        """
        page_size = min(top, CALENDAR_VIEW_PAGE_SIZE) if top else CALENDAR_VIEW_PAGE_SIZE
        url: str | None = "/me/calendarview"
        params: dict[str, str] | None = {
            "startDateTime": start.astimezone(UTC).isoformat(),
            "endDateTime": end.astimezone(UTC).isoformat(),
            "$top": str(page_size),
            "$select": AGENDA_SELECT,
            "$orderby": "start/dateTime",
        }
        events: list[dict[str, Any]] = []
        while url and (top is None or len(events) < top):
            resp = self._request("GET", url, params=params, extra_headers=self._calendar_headers())
            data = resp.json()
            events.extend(e for e in data.get("value", []) if _all_day_in_window(e, start, end))
            url = data.get("@odata.nextLink") or data.get("odata.nextLink")
            params = None
        return events if top is None else events[:top]

    def get_event(self, event_id: str) -> dict[str, Any]:
        """Get a single calendar event by ID, including body."""
        resp = self._request(
            "GET",
            f"/me/events/{quote(event_id, safe='')}",
            params={
                "$select": (
                    "id,subject,start,end,location,organizer,isAllDay,isCancelled,showAs,responseStatus,"
                    "body,attendees,type,seriesMasterId,recurrence,"
                    "isOnlineMeeting,onlineMeetingProvider,onlineMeeting,isOrganizer,changeKey"
                ),
            },
            extra_headers=self._calendar_headers(),
        )
        return resp.json()

    def find_rooms(self, room_list: str | None = None) -> list[dict[str, Any]]:
        """Find available rooms, optionally within a room list."""
        params = {"roomList": room_list} if room_list else None
        resp = self._request("GET", "/me/findRooms", params=params)
        return resp.json().get("value", [])

    def get_schedule(
        self,
        *,
        schedules: list[str],
        start_dt: str,
        end_dt: str,
        interval_minutes: int = 30,
    ) -> list[dict[str, Any]]:
        """Get free/busy availability for users or rooms."""
        payload = {
            "Schedules": schedules,
            "StartTime": {"DateTime": start_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
            "EndTime": {"DateTime": end_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
            "AvailabilityViewInterval": interval_minutes,
        }
        resp = self._request("POST", "/me/calendar/getSchedule", json_body=payload)
        return resp.json().get("value", [])

    def find_meeting_times(
        self,
        *,
        attendees: list[str],
        start_dt: str,
        end_dt: str,
        duration_minutes: int = 30,
        max_candidates: int = 10,
    ) -> list[dict[str, Any]]:
        """Ask Outlook to suggest meeting times for attendees."""
        payload = {
            "Attendees": [
                {"EmailAddress": {"Address": email}, "Type": "Required"}
                for email in attendees
            ],
            "TimeConstraint": {
                "Timeslots": [
                    {
                        "Start": {"DateTime": start_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
                        "End": {"DateTime": end_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
                    }
                ]
            },
            "MeetingDuration": f"PT{duration_minutes}M",
            "MaxCandidates": max_candidates,
        }
        resp = self._request("POST", "/me/findMeetingTimes", json_body=payload)
        return resp.json().get("MeetingTimeSuggestions", [])

    def create_event(
        self,
        subject: str,
        start_dt: str,
        end_dt: str,
        location: str | None = None,
        body: str | None = None,
        attendees: list[str] | None = None,
        is_online_meeting: bool = False,
        online_meeting_provider: str = "teamsForBusiness",
    ) -> dict[str, Any]:
        """Create a calendar event using the configured Outlook timezone."""
        payload: dict[str, Any] = {
            "Subject": subject,
            "Start": {"DateTime": start_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
            "End": {"DateTime": end_dt, "TimeZone": config.OUTLOOK_TIMEZONE},
        }
        if location:
            payload["Location"] = {"DisplayName": location}
        if body:
            payload["Body"] = {"ContentType": "Text", "Content": body}
        if attendees:
            payload["Attendees"] = [
                {"EmailAddress": {"Address": a}, "Type": "Required"}
                for a in attendees
            ]
        if is_online_meeting:
            payload["IsOnlineMeeting"] = True
            payload["OnlineMeetingProvider"] = online_meeting_provider
        resp = self._request("POST", "/me/events", json_body=payload)
        return resp.json()

    def update_event(
        self,
        event_id: str,
        *,
        subject: str | None = None,
        start_dt: str | None = None,
        end_dt: str | None = None,
        location: str | None = None,
        body: str | None = None,
        is_online_meeting: bool | None = None,
        online_meeting_provider: str = "teamsForBusiness",
        attendees: list[dict[str, Any]] | None = None,
        if_match: str | None = None,
    ) -> dict[str, Any]:
        """Update a calendar event without automatic retries."""
        payload: dict[str, Any] = {}
        if subject is not None:
            payload["Subject"] = subject
        if start_dt is not None:
            payload["Start"] = {"DateTime": start_dt, "TimeZone": config.OUTLOOK_TIMEZONE}
        if end_dt is not None:
            payload["End"] = {"DateTime": end_dt, "TimeZone": config.OUTLOOK_TIMEZONE}
        if location is not None:
            payload["Location"] = {"DisplayName": location}
        if body is not None:
            payload["Body"] = {"ContentType": "Text", "Content": body}
        if is_online_meeting is not None:
            payload["IsOnlineMeeting"] = bool(is_online_meeting)
            if is_online_meeting:
                payload["OnlineMeetingProvider"] = online_meeting_provider
        if attendees is not None:
            payload["Attendees"] = attendees
        headers = {"If-Match": if_match} if if_match else None
        resp = self._request("PATCH", f"/me/events/{quote(event_id, safe='')}", json_body=payload,
                             extra_headers=headers, max_retries=0)
        return resp.json() if resp.content else {}

    def delete_event(self, event_id: str) -> None:
        """Delete a calendar event from the user's calendar."""
        self._request("DELETE", f"/me/events/{quote(event_id, safe='')}", max_retries=0)

    def cancel_event(self, event_id: str, *, comment: str = "") -> None:
        """Cancel a calendar event as organizer and notify attendees."""
        self._request("POST", f"/me/events/{quote(event_id, safe='')}/cancel", json_body={"Comment": comment}, max_retries=0)

    def respond_to_event(
        self,
        event_id: str,
        response: str,
        *,
        comment: str = "",
        send_response: bool = True,
    ) -> None:
        """Accept, decline, or tentatively accept a calendar event."""
        if response not in {"accept", "decline", "tentativelyAccept"}:
            raise ValueError(f"Unsupported event response: {response}")
        payload = {"Comment": comment, "SendResponse": send_response}
        self._request("POST", f"/me/events/{event_id}/{response}", json_body=payload)

    # ── Tasks ──────────────────────────────────────────────────────────

    def list_tasks(self, top: int = 20) -> list[dict[str, Any]]:
        """List incomplete tasks."""
        resp = self._request(
            "GET",
            "/me/tasks",
            params={
                "$filter": "status ne 'Completed'",
                "$top": str(top),
                "$select": "id,subject,status,dueDateTime,importance",
                "$orderby": "createdDateTime desc",
            },
        )
        return resp.json().get("value", [])

    def get_task(self, task_id: str) -> dict[str, Any]:
        """Read a task before a confirmed change."""
        return self._request("GET", f"/me/tasks/{quote(task_id, safe='')}").json()

    def create_task(self, subject: str) -> dict[str, Any]:
        """Create a new task."""
        resp = self._request(
            "POST",
            "/me/tasks",
            json_body={"Subject": subject},
        )
        return resp.json()

    def complete_task(self, task_id: str) -> None:
        """Mark a task as complete."""
        self._request(
            "PATCH",
            f"/me/tasks/{task_id}",
            json_body={"Status": "Completed"},
        )

    def delete_task(self, task_id: str) -> None:
        """Delete a task."""
        self._request("DELETE", f"/me/tasks/{quote(task_id, safe='')}", max_retries=0)

    # ── Email search / read ────────────────────────────────────────────

    def search_messages(
        self, query: str, top: int = 20
    ) -> list[dict[str, Any]]:
        """Search emails by keyword. Returns messages sorted by relevance."""
        resp = self._request(
            "GET",
            "/me/messages",
            params={
                "$search": f'"{query}"',
                "$top": str(top),
                "$select": "id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,bodyPreview",
            },
        )
        return resp.json().get("value", [])

    def get_message(self, message_id: str) -> dict[str, Any]:
        """Get a single email message by ID, including full body."""
        resp = self._request(
            "GET",
            f"/me/messages/{message_id}",
            params={
                "$select": "id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,hasAttachments,importance,isRead",
            },
        )
        return resp.json()

    def update_message_read_state(self, message_id: str, *, is_read: bool) -> None:
        """Mark a message read or unread."""
        self._request("PATCH", f"/me/messages/{message_id}", json_body={"IsRead": is_read})

    def send_message(self, message_id: str) -> None:
        """Send an existing draft message."""
        self._request("POST", f"/me/messages/{message_id}/send", max_retries=0)

    def send_mail(
        self,
        *,
        subject: str,
        body: str,
        to: list[str],
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        content_type: str = "Text",
        save_to_sent_items: bool = True,
        importance: str = "Normal",
        attachments: list[dict[str, Any]] | None = None,
    ) -> None:
        """Send a new email immediately."""
        def _addr(email: str) -> dict:
            return {"EmailAddress": {"Address": email.strip()}}

        message: dict[str, Any] = {
            "Subject": subject,
            "Body": {"ContentType": content_type, "Content": body},
            "ToRecipients": [_addr(a) for a in to],
            "Importance": importance,
        }
        if cc:
            message["CcRecipients"] = [_addr(a) for a in cc]
        if bcc:
            message["BccRecipients"] = [_addr(a) for a in bcc]
        if attachments:
            message["Attachments"] = attachments
        self._request(
            "POST",
            "/me/sendmail",
            json_body={"Message": message, "SaveToSentItems": save_to_sent_items},
            max_retries=0,
        )

    def list_mail_folders(self, top: int = 100) -> list[dict[str, Any]]:
        """List top-level mail folders."""
        resp = self._request(
            "GET",
            "/me/mailfolders",
            params={
                "$top": str(top),
                "$select": "id,displayName,parentFolderId,totalItemCount,unreadItemCount",
            },
        )
        return resp.json().get("value", [])

    def get_mail_folder(self, folder_id: str) -> dict[str, Any]:
        """Resolve a full folder ID beyond a limited folder list."""
        return self._request("GET", f"/me/mailfolders/{quote(folder_id, safe='')}").json()

    def create_mail_folder(self, name: str, parent_id: str | None = None) -> dict[str, Any]:
        """Create a mail folder at the top level or under a parent folder."""
        name = name.strip()
        if not name or any(ord(char) < 32 or ord(char) == 127 for char in name):
            raise ValueError("Folder name must be non-empty and contain no control characters.")
        if parent_id is not None and not parent_id.strip():
            raise ValueError("Parent folder ID must be non-empty.")
        path = "/me/mailfolders"
        if parent_id is not None:
            path += f"/{quote(parent_id, safe='')}/childfolders"
        return self._request(
            "POST", path, json_body={"DisplayName": name}, max_retries=0,
        ).json()

    def move_message(self, message_id: str, destination_id: str) -> dict[str, Any]:
        """Move a message to another mail folder."""
        resp = self._request(
            "POST",
            f"/me/messages/{message_id}/move",
            json_body={"DestinationId": destination_id},
        )
        return resp.json()

    def archive_message(self, message_id: str) -> dict[str, Any]:
        """Move a message to the archive folder."""
        return self.move_message(message_id, "archive")

    def get_share_drive_item(self, share_url: str) -> dict[str, Any]:
        """Resolve a SharePoint/OneDrive sharing URL to a Graph driveItem."""
        share_id = encode_share_id(share_url)
        resp = self._request("GET", f"/shares/{share_id}/driveItem")
        return resp.json()

    def download_share_url(self, share_url: str) -> bytes:
        """Download the bytes behind a SharePoint/OneDrive sharing URL.

        Uses Graph `/shares/{id}/driveItem/content`, which redirects to a
        short-lived signed download URL that does not require an SPO token.
        """
        share_id = encode_share_id(share_url)
        resp = self._request("GET", f"/shares/{share_id}/driveItem/content")
        return resp.content

    def list_message_attachments(self, message_id: str) -> list[dict[str, Any]]:
        """List message attachments."""
        resp = self._request(
            "GET",
            f"/me/messages/{message_id}/attachments",
            params={"$select": "id,name,contentType,size,isInline"},
        )
        return resp.json().get("value", [])

    def get_message_attachment(self, message_id: str, attachment_id: str) -> dict[str, Any]:
        """Get a message attachment, including contentBytes for file attachments."""
        resp = self._request("GET", f"/me/messages/{message_id}/attachments/{attachment_id}")
        return resp.json()

    # ── Teams chats / messages ────────────────────────────────────────

    def get_current_user(self) -> dict[str, Any]:
        """Get the current Graph user profile."""
        resp = self._request(
            "GET",
            "/me",
            params={"$select": "id,displayName,mail,userPrincipalName"},
        )
        return resp.json()

    def list_teams_chats(self, top: int = 20) -> TeamsChatList:
        """List Teams chats with has_more paging metadata; remains list-compatible."""
        chats: list[dict[str, Any]] = []
        page_size = min(max(top, 1), 50)
        path = "/me/chats"
        params: dict[str, str] | None = {
            "$top": str(page_size),
            "$select": "id,topic,chatType,createdDateTime,lastUpdatedDateTime,webUrl",
            "$expand": "lastMessagePreview,members",
            "$orderby": "lastMessagePreview/createdDateTime desc",
        }

        next_link = None
        while len(chats) < top and path:
            resp = self._request("GET", path, params=params)
            data = resp.json()
            chats.extend(data.get("value", []))
            next_link = data.get("@odata.nextLink")
            if not next_link:
                break
            path = next_link
            params = None

        chats = TeamsChatList(chats[:top], has_more=len(chats) > top or bool(next_link))
        missing = [chat for chat in chats if not chat.get("lastMessagePreview")]
        with ordered_map(self._teams_activity_preview, missing) as previews:
            for chat, preview in zip(missing, previews, strict=False):
                chat["lastMessagePreview"] = preview
        chats.sort(key=activity_time, reverse=True)
        return chats

    def _teams_activity_preview(self, chat: dict[str, Any]) -> dict[str, Any]:
        """Read one message only when Graph did not return a preview."""
        try:
            messages = self.list_teams_messages(chat["id"], top=1)
        except OutlookAPIError as exc:
            log.warning("Cannot read Teams activity for %s: %s", chat["id"], exc)
            return {}
        return max(messages, key=lambda message: message.get("createdDateTime") or "", default={})

    def get_teams_chat(self, chat_id: str) -> dict[str, Any]:
        """Get a Teams chat by ID."""
        resp = self._request(
            "GET",
            f"/chats/{chat_id}",
            params={
                "$select": "id,topic,chatType,createdDateTime,lastUpdatedDateTime,webUrl,tenantId",
            },
        )
        return resp.json()

    def list_teams_chat_members(self, chat_id: str, top: int = 50) -> list[dict[str, Any]]:
        """List members in a Teams chat, following Graph paging."""
        members: list[dict[str, Any]] = []
        path = f"/chats/{chat_id}/members"
        params: dict[str, str] | None = None

        while len(members) < top and path:
            resp = self._request("GET", path, params=params)
            data = resp.json()
            members.extend(data.get("value", []))
            next_link = data.get("@odata.nextLink")
            if not next_link:
                break
            path = next_link
            params = None

        return members[:top]

    def _list_chat_messages_newest_first(self, chat_id: str, top: int) -> list[dict[str, Any]]:
        """Fetch the newest `top` messages in a chat, following Graph paging.

        Graph returns at most 50 messages per page. Request creation-date
        order explicitly to select the most recently created messages.
        """
        messages: list[dict[str, Any]] = []
        path = f"/chats/{chat_id}/messages"
        params: dict[str, str] | None = {
            "$top": str(min(max(top, 1), 50)),
            "$orderby": "createdDateTime desc",
        }

        while len(messages) < top and path:
            resp = self._request(
                "GET",
                path,
                params=params,
                extra_headers={"Prefer": "include-unknown-enum-members"},
            )
            data = resp.json()
            messages.extend(data.get("value", []))
            next_link = data.get("@odata.nextLink")
            if not next_link:
                break
            path = next_link
            params = None

        return messages[:top]

    def get_teams_message(self, chat_id: str, message_id: str) -> dict[str, Any]:
        return self._request("GET", message_path(chat_id, message_id)).json()

    def update_teams_message(self, chat_id: str, message_id: str, content: str, *, content_type: str) -> None:
        """Replace only the message body without automatic retries."""
        self._request("PATCH", message_path(chat_id, message_id),
                      json_body={"body": {"contentType": content_type, "content": content}}, max_retries=0)

    def get_teams_inline_image(self, chat_id: str, message_id: str, image_id: str) -> bytes:
        return self._request("GET", image_path(chat_id, message_id, image_id)).content

    def list_teams_messages(self, chat_id: str, top: int = 20) -> list[dict[str, Any]]:
        """List the newest messages for a Teams chat."""
        return self._list_chat_messages_newest_first(chat_id, top)

    def list_teams_message_metadata(self, chat_id: str, top: int = 10) -> list[dict[str, Any]]:
        """List Teams message metadata for sorting, newest first.

        Graph does not allow `$select` on this endpoint in this tenant, so this
        fetches the normal message objects and callers only inspect metadata.
        """
        return self._list_chat_messages_newest_first(chat_id, top)

    def send_teams_message(self, chat_id: str, content: str, *, content_type: str = "text") -> dict[str, Any]:
        """Send a message to a Teams chat without automatic retries."""
        resp = self._request(
            "POST",
            f"/chats/{chat_id}/messages",
            json_body={"body": {"contentType": content_type, "content": content}},
            max_retries=0,
        )
        return resp.json()

    def get_directory_user(self, ref: str) -> dict[str, Any] | None:
        """Find a directory user by object ID, UPN or primary email address.

        Returns None when no user matches. Callers must check userType before a new chat.
        """
        select = "id,displayName,mail,userPrincipalName,userType"
        try:
            resp = self._request("GET", f"/users/{quote(ref, safe='@')}", params={"$select": select})
            return resp.json()
        except OutlookAPIError as exc:
            if exc.status != 404:
                raise
        # The primary email address can differ from the UPN.
        escaped = ref.replace("'", "''")
        resp = self._request(
            "GET",
            "/users",
            params={"$filter": f"mail eq '{escaped}'", "$select": select, "$top": "2"},
        )
        users = resp.json().get("value", [])
        return users[0] if len(users) == 1 else None

    def create_teams_chat(
        self,
        self_user_id: str,
        member_user_ids: list[str],
        *,
        topic: str | None = None,
    ) -> dict[str, Any]:
        """Create a Teams chat without automatic retries.

        One member makes a 1:1 chat. Graph returns the existing 1:1 chat if there
        is one. Two or more members make a new group chat each time.
        """
        if not member_user_ids:
            raise ValueError("A chat needs at least one other member.")
        chat_type = "oneOnOne" if len(member_user_ids) == 1 else "group"
        if topic and chat_type == "oneOnOne":
            raise ValueError("A 1:1 chat cannot have a topic.")
        members = [
            {
                "@odata.type": "#microsoft.graph.aadUserConversationMember",
                "roles": ["owner"],
                "user@odata.bind": f"{config.GRAPH_BASE_URL}/users('{user_id}')",
            }
            for user_id in [self_user_id, *member_user_ids]
        ]
        payload: dict[str, Any] = {"chatType": chat_type, "members": members}
        if topic:
            payload["topic"] = topic
        resp = self._request("POST", "/chats", json_body=payload, max_retries=0)
        return resp.json()

    def _send_teams_message_internal(self, chat_id: str, content: str, *, content_type: str = "text") -> dict[str, Any]:
        """Send a Teams message — internal use by gateway only.

        Not exposed via the CLI parser. Only the gateway command calls this.
        """
        resp = self._request(
            "POST",
            f"/chats/{chat_id}/messages",
            json_body={"body": {"contentType": content_type, "content": content}},
        )
        return resp.json()

    def _soft_delete_teams_message_internal(self, chat_id: str, message_id: str, user_id: str) -> None:
        """Soft-delete a Teams chat message — internal use by gateway only."""
        self._request(
            "POST",
            f"/users/{user_id}/chats/{chat_id}/messages/{message_id}/softDelete",
        )

    def _onedrive_item_by_path_internal(self, path: str) -> dict[str, Any]:
        """Resolve a OneDrive item by root-relative path for gateway publishing."""
        path = path.strip("/")
        if not path:
            resp = self._request("GET", "/me/drive/root", params={"$select": "id,name,folder,webUrl"})
        else:
            resp = self._request(
                "GET",
                f"/me/drive/root:/{path}",
                params={"$select": "id,name,folder,webUrl"},
            )
        return resp.json()

    def _onedrive_create_folder_internal(self, parent_id: str, name: str) -> dict[str, Any]:
        """Create a OneDrive folder for gateway publishing."""
        resp = self._request(
            "POST",
            f"/me/drive/items/{parent_id}/children",
            json_body={
                "name": name,
                "folder": {},
                "@microsoft.graph.conflictBehavior": "fail",
            },
        )
        return resp.json()

    def _onedrive_upload_file_internal(self, remote_path: str, data: bytes) -> dict[str, Any]:
        """Upload bytes to OneDrive by root-relative path for gateway publishing."""
        resp = self._request(
            "PUT",
            f"/me/drive/root:/{remote_path.strip('/')}:/content",
            data=data,
            extra_headers={"Content-Type": "application/octet-stream"},
            max_retries=1,
        )
        return resp.json()

    def _onedrive_create_share_link_internal(
        self,
        item_id: str,
        *,
        link_type: str = "view",
        scope: str = "organization",
    ) -> dict[str, Any]:
        """Create a OneDrive sharing link for gateway-published files."""
        resp = self._request(
            "POST",
            f"/me/drive/items/{item_id}/createLink",
            json_body={"type": link_type, "scope": scope},
        )
        return resp.json()

    # ── People / contacts ─────────────────────────────────────────────

    def search_people(self, query: str, top: int = 10) -> list[dict[str, Any]]:
        """Search contacts and directory by name or email.

        Returns people sorted by relevance, including org directory
        users and implicit contacts from past emails.
        """
        resp = self._request(
            "GET",
            "/me/people",
            params={"$search": f'"{query}"', "$top": str(top)},
        )
        return resp.json().get("value", [])

    def get_contact(self, contact_id: str) -> dict[str, Any]:
        """Read a personal contact before a confirmed change."""
        return self._request("GET", f"/me/contacts/{quote(contact_id, safe='')}").json()

    def create_contact(
        self,
        *,
        display_name: str,
        email: str,
        given_name: str | None = None,
        surname: str | None = None,
        company: str | None = None,
        mobile_phone: str | None = None,
    ) -> dict[str, Any]:
        """Create a personal Outlook contact."""
        payload: dict[str, Any] = {
            "DisplayName": display_name,
            "EmailAddresses": [{"Address": email, "Name": display_name}],
        }
        if given_name is not None:
            payload["GivenName"] = given_name
        if surname is not None:
            payload["Surname"] = surname
        if company is not None:
            payload["CompanyName"] = company
        if mobile_phone is not None:
            payload["MobilePhone1"] = mobile_phone
        resp = self._request("POST", "/me/contacts", json_body=payload, max_retries=0)
        return resp.json()

    def update_contact(
        self,
        contact_id: str,
        *,
        display_name: str | None = None,
        email: str | None = None,
        given_name: str | None = None,
        surname: str | None = None,
        company: str | None = None,
        mobile_phone: str | None = None,
    ) -> dict[str, Any]:
        """Update a personal Outlook contact."""
        payload: dict[str, Any] = {}
        if display_name is not None:
            payload["DisplayName"] = display_name
        if email is not None:
            payload["EmailAddresses"] = [{"Address": email, "Name": display_name or email}]
        if given_name is not None:
            payload["GivenName"] = given_name
        if surname is not None:
            payload["Surname"] = surname
        if company is not None:
            payload["CompanyName"] = company
        if mobile_phone is not None:
            payload["MobilePhone1"] = mobile_phone
        resp = self._request("PATCH", f"/me/contacts/{quote(contact_id, safe='')}", json_body=payload, max_retries=0)
        return resp.json() if resp.content else {}

    # ── Mailbox settings ──────────────────────────────────────────────

    def get_mailbox_settings(self) -> dict[str, Any]:
        """Get mailbox settings."""
        resp = self._request("GET", "/me/mailboxSettings")
        return resp.json()

    def update_mailbox_settings(
        self,
        *,
        time_zone: str | None = None,
        automatic_replies: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Update mailbox settings."""
        payload: dict[str, Any] = {}
        if time_zone is not None:
            payload["TimeZone"] = time_zone
        if automatic_replies is not None:
            payload["AutomaticRepliesSetting"] = automatic_replies
        resp = self._request("PATCH", "/me/mailboxSettings", json_body=payload)
        return resp.json() if resp.content else {}

    def update_task(
        self,
        task_id: str,
        *,
        subject: str | None = None,
        due_dt: str | None = None,
        importance: str | None = None,
        status: str | None = None,
    ) -> dict[str, Any]:
        """Update a task."""
        payload: dict[str, Any] = {}
        if subject is not None:
            payload["Subject"] = subject
        if due_dt is not None:
            payload["DueDateTime"] = {"DateTime": due_dt, "TimeZone": config.OUTLOOK_TIMEZONE}
        if importance is not None:
            payload["Importance"] = importance
        if status is not None:
            payload["Status"] = status
        resp = self._request("PATCH", f"/me/tasks/{quote(task_id, safe='')}", json_body=payload, max_retries=0)
        return resp.json() if resp.content else {}

    def update_draft(
        self,
        message_id: str,
        *,
        subject: str | None = None,
        body: str | None = None,
        content_type: str | None = None,
        to: list[str] | None = None,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        importance: str | None = None,
    ) -> dict[str, Any]:
        """Update fields on an existing draft."""
        def _addr(email: str) -> dict:
            return {"EmailAddress": {"Address": email.strip()}}

        payload: dict[str, Any] = {}
        if subject is not None:
            payload["Subject"] = subject
        if body is not None:
            ct = content_type or "Text"
            payload["Body"] = {"ContentType": ct, "Content": body}
        if to is not None:
            payload["ToRecipients"] = [_addr(a) for a in to]
        if cc is not None:
            payload["CcRecipients"] = [_addr(a) for a in cc]
        if bcc is not None:
            payload["BccRecipients"] = [_addr(a) for a in bcc]
        if importance is not None:
            payload["Importance"] = importance

        resp = self._request("PATCH", f"/me/messages/{message_id}", json_body=payload)
        return resp.json()
