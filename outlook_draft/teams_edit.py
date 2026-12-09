"""Preview and apply a body edit to a Teams message owned by the active user."""
from __future__ import annotations

import re

from .safety import check_request
from .teams_inline import message_path
from .teams_media import PreparedMedia, validate_content

_STRUCTURED_TAG = re.compile(r"<\s*/?\s*(at|attachment|img)\b", re.IGNORECASE)


def _check_message(message: dict, me: dict) -> dict:
    me_id = me.get("id")
    sender = message.get("from") or {}
    user_id = (sender.get("user") or {}).get("id")
    if not me_id or not user_id or me_id.casefold() != user_id.casefold() or sender.get("application"):
        raise ValueError("You can only edit a Teams message sent by the signed-in user.")
    if message.get("messageType") != "message" or message.get("deletedDateTime"):
        raise ValueError("You cannot edit a deleted or system Teams message.")
    body = message.get("body") or {}
    kind, content = body.get("contentType"), body.get("content")
    if (kind not in {"text", "html"} or not isinstance(content, str) or message.get("attachments")
            or message.get("mentions") or (kind == "html" and _STRUCTURED_TAG.search(content))):
        raise ValueError("This edit supports text and HTML bodies without attachments, inline images or mentions.")
    return {"contentType": kind, "content": content}


def edit_message(client, chat_id: str, message_id: str, content: str, *, html: bool, confirm: bool) -> dict:
    path = message_path(chat_id, message_id)
    validate_content(content, PreparedMedia())
    if html and _STRUCTURED_TAG.search(content):
        raise ValueError("The replacement HTML must not contain attachments, inline images or mentions.")
    if confirm is True:
        check_request("PATCH", path)
    me = client.get_current_user()
    message = client.get_teams_message(chat_id, message_id)
    if message.get("id") != message_id or (message.get("chatId") and message["chatId"] != chat_id):
        raise ValueError("Graph returned a different chat or message ID. No edit was attempted.")
    old_body = _check_message(message, me)
    new_body = {"contentType": "html" if html else "text", "content": content}
    if confirm is True:
        client.update_teams_message(chat_id, message_id, content, content_type=new_body["contentType"])
    return {"chat_id": chat_id, "message_id": message_id, "oldBody": old_body, "newBody": new_body,
            "confirmed": confirm is True, "edited": confirm is True}
