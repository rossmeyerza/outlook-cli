"""Microsoft Graph copy submission and status checks."""
from __future__ import annotations

import re
import time
from urllib.parse import quote, unquote, urlsplit

import httpx

from .config import GRAPH_BASE_URL
from .errors import OutlookAPIError

DEFAULT_COPY_TIMEOUT = 60
POLL_INTERVAL = 1.0
_CONFLICT = "An item with this name already exists in the destination. Nothing was overwritten."
_UNCERTAIN = "Check the destination before you retry. The copy may still complete."


def validate_copy_timeout(timeout: int) -> None:
    if type(timeout) is not int or not 1 <= timeout <= 600:
        raise ValueError("Copy timeout must be an integer from 1 to 600 seconds.")


def _service_url(url: str) -> bool:
    if not isinstance(url, str):
        return False
    try:
        parts = urlsplit(url)
        host = parts.hostname or ""
        return (
            parts.scheme == "https" and parts.username is None and parts.port in {None, 443}
            and (host in {"graph.microsoft.com", "api.onedrive.com", "onedrive.live.com"}
                 or host.endswith((".sharepoint.com", ".sharepoint-df.com")))
        )
    except ValueError:
        return False


def _resource_id(url: str) -> str | None:
    if _service_url(url):
        match = re.search(r"/items/([^/]+)/?$", urlsplit(url).path)
        if match:
            return unquote(match[1])
    return None


def _copy_status(response: httpx.Response) -> str | None:
    code = response.status_code
    if code == 409:
        raise OutlookAPIError(409, _CONFLICT)
    if code == 303:
        item_id = _resource_id(response.headers.get("Location", ""))
        if item_id:
            return item_id
        raise OutlookAPIError(303, "Copy completed, but the monitor did not identify the new item.")
    if code in {429, 503} or (code == 202 and not response.content):
        return None
    if code not in {200, 202}:
        raise OutlookAPIError(code, f"Copy monitor request failed. {_UNCERTAIN}")
    try:
        data = response.json()
        status = data["status"].casefold()
    except (KeyError, TypeError, ValueError, AttributeError):
        raise OutlookAPIError(code, f"Invalid copy monitor response. {_UNCERTAIN}") from None
    if status in {"notstarted", "waiting", "inprogress", "updating"}:
        return None
    if status in {"completed", "succeeded"}:
        item_id = data.get("resourceId") or _resource_id(data.get("resourceLocation") or "")
        if isinstance(item_id, str) and item_id:
            return item_id
        raise OutlookAPIError(code, "Copy completed, but the monitor did not identify the new item.")
    error = data.get("error")
    error_code = error.get("code", "") if isinstance(error, dict) else ""
    if error_code == "nameAlreadyExists":
        raise OutlookAPIError(409, _CONFLICT)
    if status in {"failed", "cancelled", "canceled", "deletepending"}:
        detail = f" ({error_code})" if isinstance(error_code, str) and re.fullmatch(r"\w{1,80}", error_code) else ""
        raise OutlookAPIError(code, f"Copy did not complete: {status}{detail}.")
    raise OutlookAPIError(code, f"Unknown copy monitor status. {_UNCERTAIN}")


def _poll_copy(client: httpx.Client, response: httpx.Response, timeout: int) -> str:
    url = response.headers.get("Location", "")
    if not _service_url(url):
        raise OutlookAPIError(202, f"Graph did not return a supported copy monitor URL. {_UNCERTAIN}")
    deadline = time.monotonic() + timeout
    delay = 0.0
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise OutlookAPIError(0, f"Copy monitor timed out after {timeout} seconds. {_UNCERTAIN}")
        if delay:
            time.sleep(min(delay, remaining))
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                continue
        try:
            # The monitor URL is short-lived. Do not send a Graph token or follow redirects.
            response = client.get(url, timeout=min(remaining, 10.0), follow_redirects=False)
        except httpx.TimeoutException:
            delay = POLL_INTERVAL
            continue
        except httpx.HTTPError:
            raise OutlookAPIError(0, f"Could not reach the copy monitor. {_UNCERTAIN}") from None
        if item_id := _copy_status(response):
            return item_id
        retry_after = response.headers.get("Retry-After", "")
        delay = max(POLL_INTERVAL, int(retry_after)) if re.fullmatch(r"[0-9]{1,9}", retry_after) else POLL_INTERVAL


class FileCopyMixin:
    def copy_drive_file(self, drive_id: str, item_id: str, destination_drive_id: str,
                        parent_id: str, name: str, *, timeout: int = DEFAULT_COPY_TIMEOUT) -> dict:
        """Submit one copy request and return the new drive item after completion."""
        validate_copy_timeout(timeout)
        url = f"{GRAPH_BASE_URL}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}/copy"
        body = {"parentReference": {"driveId": destination_drive_id, "id": parent_id}, "name": name}
        try:
            response = self._request("POST", url, params={"@microsoft.graph.conflictBehavior": "fail"},
                                     json_body=body, max_retries=0, follow_redirects=False)
        except OutlookAPIError as error:
            if error.status == 409:
                raise OutlookAPIError(409, _CONFLICT) from None
            if error.status == 0 or error.status >= 500:
                raise OutlookAPIError(error.status, f"Graph did not confirm the request. {_UNCERTAIN}") from None
            raise
        if response.status_code != 202:
            raise OutlookAPIError(response.status_code, f"Unexpected copy response. {_UNCERTAIN}")
        new_id = _poll_copy(self._ensure_client(), response, timeout)
        if drive_id == destination_drive_id and new_id == item_id:
            raise OutlookAPIError(202, "The copy monitor returned the source item ID, not a new item.")
        try:
            item = self.sp_item_by_id(destination_drive_id, new_id)
        except OutlookAPIError as error:
            raise OutlookAPIError(error.status, "Copy completed, but Graph did not return the new item. Check the destination.") from error
        if not all(item.get(key) for key in ("id", "name", "webUrl")):
            raise OutlookAPIError(202, "Copy completed, but Graph returned incomplete details for the new item.")
        return {key: item[key] for key in ("id", "name", "webUrl")}
