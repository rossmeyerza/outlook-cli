from __future__ import annotations

import argparse
import json
import sys
from contextlib import closing
from pathlib import Path
from typing import Any

from rich.panel import Panel
from rich.table import Table
from rich.text import Text

from .. import config, runtime, teams_new
from ..cache import TEAMS_CACHE, load_cache, save_cache
from ..concurrency import ordered_map
from ..errors import CliError, OutlookAPIError
from ..formatting import format_datetime, html_to_text
from ..links import extract_links_from_html, looks_like_share_url
from ..parser import _add_yes_arg, add_output_args
from ..progress import spinner
from ..teams_activity import activity_fields, activity_time, is_system_event
from ..teams_edit import edit_message
from ..teams_inline import inline_image_ids, is_supported_image
from . import teams_media as media_commands
from .files import _write_download

JsonDict = dict[str, Any]
SELF_CHAT_ID = "48:notes"


def _member_label(member: JsonDict) -> str:
    return member.get("displayName") or member.get("email") or member.get("userId") or member.get("id", "")


def _normalize_search_text(value: str) -> str:
    return " ".join(value.casefold().split())


def _matches_query(values: list[str], query: str) -> bool:
    normalized_query = _normalize_search_text(query)
    if not normalized_query:
        return False

    haystack = _normalize_search_text(" ".join(value for value in values if value))
    if not haystack:
        return False
    if normalized_query in haystack:
        return True

    terms = normalized_query.split()
    return bool(terms) and all(term in haystack for term in terms)


def _member_search_values(member: JsonDict) -> list[str]:
    return [
        member.get("displayName") or "",
        member.get("email") or "",
        member.get("userId") or "",
        member.get("id") or "",
    ]


def _chat_match_reasons(chat: JsonDict, members: list[JsonDict], query: str) -> list[str]:
    reasons: list[str] = []
    topic = chat.get("topic") or ""
    if topic and _matches_query([topic], query):
        reasons.append("topic")

    member_matches: list[str] = []
    for member in members:
        if _matches_query(_member_search_values(member), query):
            label = _member_label(member)
            if label and label not in member_matches:
                member_matches.append(label)

    if member_matches:
        suffix = f" +{len(member_matches) - 2}" if len(member_matches) > 2 else ""
        reasons.append("member: " + ", ".join(member_matches[:2]) + suffix)

    return reasons


def _chat_title(chat: JsonDict, members: list[JsonDict] | None = None) -> str:
    if chat.get("id") == SELF_CHAT_ID:
        return "Self chat"
    if chat.get("topic"):
        return chat["topic"]

    names: list[str] = []
    self_email = config.MS_EMAIL.lower()
    self_only = False
    if members:
        member_emails = [
            (member.get("email") or "").lower()
            for member in members
            if member.get("email")
        ]
        self_only = bool(member_emails) and all(email == self_email for email in member_emails)
    if self_only:
        return "Self chat"

    for member in members or []:
        email = (member.get("email") or "").lower()
        label = _member_label(member)
        if label and email != self_email and label not in names:
            names.append(label)

    if names:
        suffix = f" +{len(names) - 3}" if len(names) > 3 else ""
        return ", ".join(names[:3]) + suffix

    chat_type = chat.get("chatType", "chat")
    short_id = chat.get("id", "")[-8:]
    return f"{chat_type} {short_id}".strip()


def _resolve_teams_chat_id(args: argparse.Namespace, ref: str) -> str:
    cached = load_cache(TEAMS_CACHE)
    console = runtime.console

    if ref.isdigit():
        idx = int(ref)
        if cached and 1 <= idx <= len(cached):
            return cached[idx - 1]["Id"]
        if not cached:
            console.print("[red]No Teams chats cached. Run 'outlook-cli teams list' or 'outlook-cli teams search <query>' first.[/]")
        else:
            console.print(f"[red]Index {idx} out of range. Only {len(cached)} chats cached.[/]")
        raise CliError("")

    if len(ref) < 40 and cached:
        matches = [item for item in cached if item["Id"].endswith(ref)]
        if len(matches) == 1:
            return matches[0]["Id"]
        if len(matches) > 1:
            raise CliError(f"[red]Ambiguous Teams chat ID suffix '{ref}'. Use a longer ID.[/]")

    return ref


def find_self_chat(client: Any, *, top: int = 500) -> tuple[JsonDict, list[JsonDict]] | None:
    """Find the Teams chat whose membership is only the current user."""
    current_user = client.get_current_user()
    self_id = current_user.get("id", "")
    self_email = (
        current_user.get("mail")
        or current_user.get("userPrincipalName")
        or config.MS_EMAIL
        or ""
    ).lower()
    self_member = {
        "displayName": current_user.get("displayName") or "Self",
        "email": self_email,
        "userId": self_id,
    }

    try:
        messages = client.list_teams_message_metadata(SELF_CHAT_ID, top=1)
        latest = messages[0].get("createdDateTime", "") if messages else ""
        return (
            {
                "id": SELF_CHAT_ID,
                "topic": "Self chat",
                "chatType": "oneOnOne",
                "lastUpdatedDateTime": latest,
                "webUrl": "",
            },
            [self_member],
        )
    except OutlookAPIError:
        pass

    chats = client.list_teams_chats(top=top)
    chats.sort(key=lambda chat: chat.get("lastUpdatedDateTime") or "", reverse=True)
    for chat in chats:
        if chat.get("chatType") != "oneOnOne":
            continue
        try:
            members = client.list_teams_chat_members(chat["id"], top=10)
        except OutlookAPIError:
            continue
        if not members:
            continue

        member_ids = [member.get("userId") for member in members if member.get("userId")]
        member_emails = [
            (member.get("email") or "").lower()
            for member in members
            if member.get("email")
        ]
        ids_match = bool(self_id and member_ids) and all(user_id == self_id for user_id in member_ids)
        emails_match = bool(self_email and member_emails) and all(email == self_email for email in member_emails)
        if ids_match or emails_match:
            return chat, members
    return None


def _teams_sender(message: JsonDict) -> str:
    from_obj = message.get("from") or {}
    for key in ("user", "application", "device"):
        entity = from_obj.get(key) or {}
        label = entity.get("displayName") or entity.get("id")
        if label:
            return label
    return "System" if is_system_event(message) else "Unknown"


def _message_user_id(message: JsonDict) -> str:
    from_obj = message.get("from") or {}
    user = from_obj.get("user") or {}
    return user.get("id", "")


def _is_received_user_message(message: JsonDict, self_user_id: str) -> bool:
    if message.get("deletedDateTime"):
        return False
    if message.get("messageType") != "message":
        return False
    sender_id = _message_user_id(message)
    return not sender_id or sender_id != self_user_id


def _latest_received_message_time(
    client: Any, chat: dict, self_user_id: str
) -> str:
    """Return the timestamp of the latest message not sent by self.

    Uses lastMessagePreview from the chat object to avoid an extra API call
    in the common case. Only falls back to fetching messages if the last
    message was sent by the current user.
    """
    preview = chat.get("lastMessagePreview") or {}
    preview_time = preview.get("createdDateTime", "")
    preview_sender_id = (
        (preview.get("from") or {}).get("user") or {}
    ).get("id", "")

    # If last message wasn't from self, we can use the preview timestamp directly
    if preview_time and preview_sender_id and preview_sender_id != self_user_id:
        return preview_time

    # If no preview or last message was from self, fetch recent messages
    try:
        messages = client.list_teams_message_metadata(chat["id"], top=50)
    except OutlookAPIError:
        return preview_time  # fall back to preview time rather than empty
    received = [
        message.get("createdDateTime", "")
        for message in messages
        if _is_received_user_message(message, self_user_id)
    ]
    return max(received) if received else ""


def _teams_body(args: argparse.Namespace, message: JsonDict) -> str:
    if message.get("deletedDateTime"):
        return "[deleted message]"
    if is_system_event(message):
        return "[system event]"

    body = message.get("body") or {}
    content = body.get("content") or ""
    if body.get("contentType") == "html":
        content = html_to_text(content)
    content = content.strip()

    if content:
        return content
    if message.get("attachments") or message.get("hostedContents") or "<img" in (body.get("content") or "") or "<attachment" in (body.get("content") or ""):
        return "[attachment or rich content]"
    return "[empty message]"


def _list_members(client: Any, chat: JsonDict) -> list[JsonDict]:
    if "members" in chat and not chat.get("members@odata.nextLink"):
        return chat["members"]
    if chat.get("topic"):
        return []
    try:
        return client.list_teams_chat_members(chat["id"], top=10)
    except OutlookAPIError:
        return []


def _search_members(client: Any, chat: JsonDict, query: str, top: int) -> tuple[list[JsonDict], bool]:
    if _matches_query([chat.get("topic") or ""], query):
        return [], False
    if "members" in chat and not chat.get("members@odata.nextLink"):
        return chat["members"], False
    try:
        return client.list_teams_chat_members(chat["id"], top=top), False
    except OutlookAPIError:
        return [], True


def cmd_teams_list(args: argparse.Namespace) -> None:
    client = runtime.get_graph_client()
    try:
        with spinner(args, "Loading Teams chats..."):
            chats = client.list_teams_chats(top=args.count)
            if getattr(args, 'sort_received', False):
                # Slow path: fetch messages per chat to find last received
                try:
                    current_user = client.get_current_user()
                    self_user_id = current_user.get("id", "")
                except OutlookAPIError:
                    self_user_id = ""
                with ordered_map(
                    lambda chat: _latest_received_message_time(client, chat, self_user_id), chats,
                ) as timestamps:
                    for chat, timestamp in zip(chats, timestamps, strict=False):
                        chat["_lastReceivedMessageDateTime"] = timestamp
                chats.sort(
                    key=lambda chat: chat.get("_lastReceivedMessageDateTime") or "",
                    reverse=True,
                )
            else:
                chats.sort(key=activity_time, reverse=True)
        save_cache(TEAMS_CACHE, chats, id_key="id")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to list Teams chats: {e}[/]") from e
    finally:
        client.close()

    _render_chat_list(args, chats)


def _render_chat_list(args: argparse.Namespace, chats: list[JsonDict]) -> None:
    console = runtime.console
    if not chats:
        console.print("[dim]No Teams chats found.[/]")
        return

    table = Table(title=f"Teams chats ({len(chats)})")
    table.add_column("#", style="dim", width=3)
    table.add_column("Last message", style="dim", width=12)
    table.add_column("Chat", ratio=1, min_width=14)
    table.add_column("Sender", width=14)
    table.add_column("Preview", width=30, min_width=12, no_wrap=True, overflow="ellipsis")

    client = runtime.get_graph_client()
    try:
        with (
            spinner(args, "Resolving Teams chat participants..."),
            ordered_map(lambda chat: _list_members(client, chat), chats) as memberships,
        ):
            for i, (chat, members) in enumerate(zip(chats, memberships, strict=False), 1):
                table.add_row(
                    str(i),
                    format_datetime(chat.get("_lastReceivedMessageDateTime") or activity_time(chat)),
                    Text(_chat_title(chat, members) + "\n" + chat.get("chatType", "")),
                    Text(activity_fields(chat)["lastSender"]),
                    Text(activity_fields(chat)["preview"]),
                )
    finally:
        client.close()

    console.print(table)
    _render_stable_ids(chats)
    console.print("[dim]Use 'outlook-cli teams messages <ID>' for a stable chat reference.[/]")


def cmd_teams_search(args: argparse.Namespace) -> None:
    client = runtime.get_graph_client()
    query = " ".join(args.query).strip() if isinstance(args.query, list) else args.query.strip()
    if not query:
        raise CliError("[red]Provide a search query.[/]")

    scan_count = max(args.scan, 1)
    result_count = max(args.count, 1)
    member_count = max(args.member_count, 1)
    results: list[tuple[JsonDict, list[JsonDict], list[str]]] = []
    scanned = 0
    member_errors = 0
    try:
        with spinner(args, f"Scanning up to {scan_count} Teams chats by topic and participants..."):
            chats = client.list_teams_chats(top=scan_count)
            chats.sort(key=activity_time, reverse=True)
            scan_limited = getattr(chats, "has_more", False)
            if getattr(args, "one_on_one", False):
                chats = [chat for chat in chats if chat.get("chatType") == "oneOnOne"]

            with ordered_map(
                lambda chat: _search_members(client, chat, query, member_count), chats,
            ) as memberships:
                for chat, (members, failed) in zip(chats, memberships, strict=False):
                    scanned += 1
                    member_errors += int(failed)
                    reasons = _chat_match_reasons(chat, members, query)
                    if reasons:
                        results.append((chat, members, reasons))
                        if len(results) > result_count:
                            break
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to search Teams chats: {e}[/]") from e
    finally:
        client.close()
    matched_chats = [chat for chat, _, _ in results[:result_count]]
    save_cache(TEAMS_CACHE, matched_chats, id_key="id")
    _render_search_results(query, results[:result_count], scanned, member_errors)
    if scan_limited:
        runtime.console.print(f"[yellow]Results may be truncated: Graph has more chats beyond --scan {scan_count}. Increase --scan.[/]")
    if len(results) > result_count:
        runtime.console.print(f"[yellow]Matching results truncated at --count {result_count}. Increase --count.[/]")
    if getattr(args, "command", "") == "with" and len(results) == 1:
        args.chat_id = results[0][0]["id"]
        cmd_teams_messages(args)


def _render_search_results(query: str, results: list, scanned: int, member_errors: int) -> None:
    console = runtime.console
    if not results:
        console.print(f"[dim]No Teams chats matched '{query}' in {scanned} scanned chats.[/]")
        console.print("[dim]Increase --scan to search more chats.[/]")
        return

    table = Table(title=f"Teams chats matching '{query}' ({len(results)})")
    table.add_column("#", style="dim", width=3)
    table.add_column("Last message", style="dim", width=12)
    table.add_column("Chat / match", ratio=1, min_width=14)
    table.add_column("Sender", width=14)
    table.add_column("Preview", width=30, min_width=12, no_wrap=True, overflow="ellipsis")

    for i, (chat, members, reasons) in enumerate(results, 1):
        table.add_row(
            str(i),
            format_datetime(activity_time(chat)),
            Text(_chat_title(chat, members) + "\n" + chat.get("chatType", "") + ": " + "; ".join(reasons)),
            Text(activity_fields(chat)["lastSender"]),
            Text(activity_fields(chat)["preview"]),
        )

    console.print(table)
    _render_stable_ids([chat for chat, _, _ in results])
    console.print(
        f"[dim]Scanned {scanned} chats. Use 'outlook-cli teams show <n>' or "
        "'outlook-cli teams messages <n>' to inspect a result.[/]"
    )
    if member_errors:
        console.print(f"[dim]Could not read members for {member_errors} chats.[/]")


def _render_stable_ids(chats: list[JsonDict]) -> None:
    for index, chat in enumerate(chats, 1):
        runtime.console.print(f"{index}: {chat.get('id', '')}", markup=False, highlight=False, overflow="fold")


def cmd_teams_show(args: argparse.Namespace) -> None:
    console = runtime.console
    client = runtime.get_graph_client()
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    try:
        if chat_id == SELF_CHAT_ID:
            found = find_self_chat(client)
            if not found:
                raise OutlookAPIError(404, "Teams self-chat not found")
            chat, members = found
        else:
            chat = client.get_teams_chat(chat_id)
            members = client.list_teams_chat_members(chat_id, top=50)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch Teams chat: {e}[/]") from e
    finally:
        client.close()

    member_list = ", ".join(_member_label(member) for member in members if _member_label(member))
    lines = [
        f"[bold]Title:[/] {_chat_title(chat, members)}",
        f"[bold]Type:[/] {chat.get('chatType', '')}",
        f"[bold]Created:[/] {chat.get('createdDateTime', '')}",
        f"[bold]Updated:[/] {chat.get('lastUpdatedDateTime', '')}",
        f"[bold]Web URL:[/] {chat.get('webUrl', '')}",
        f"[bold]ID:[/] [dim]{chat.get('id', '')}[/]",
    ]
    if member_list:
        lines.append(f"[bold]Members:[/] {member_list}")

    console.print(Panel("\n".join(lines), title="Teams chat", border_style="blue"))


def cmd_teams_self(args: argparse.Namespace) -> None:
    console = runtime.console
    client = runtime.get_graph_client()
    try:
        found = find_self_chat(client)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to read Teams self-chat: {e}[/]") from e
    finally:
        client.close()

    if not found:
        console.print("[yellow]No Teams self-chat found in Microsoft Graph.[/]")
        return

    chat, members = found
    member_list = ", ".join(_member_label(member) for member in members if _member_label(member))
    lines = [
        f"[bold]Title:[/] {_chat_title(chat, members)}",
        f"[bold]Type:[/] {chat.get('chatType', '')}",
        f"[bold]Updated:[/] {chat.get('lastUpdatedDateTime', '')}",
        f"[bold]Web URL:[/] {chat.get('webUrl', '')}",
        f"[bold]ID:[/] [dim]{chat.get('id', '')}[/]",
    ]
    if member_list:
        lines.append(f"[bold]Members:[/] {member_list}")
    console.print(Panel("\n".join(lines), title="Teams self-chat", border_style="green"))


def cmd_teams_send(args: argparse.Namespace) -> None:
    if getattr(args, "attach", None) or getattr(args, "image", None):
        return media_commands.cmd_send(args)
    if not args.message.strip():
        raise CliError("Provide message text, --attach or --image.")
    console = runtime.console
    if not getattr(args, "yes", False):
        console.print(f"[yellow]Not sent.[/] Would send to chat {args.chat_id}: {args.message}")
        console.print("[dim]Re-run with --yes to send.[/]")
        sys.exit(2)
    client = runtime.get_graph_client()
    try:
        chat_id = _resolve_teams_chat_id(args, args.chat_id)
        client.send_teams_message(
            chat_id,
            args.message,
            content_type="html" if args.html else "text",
        )
        console.print("[green]Teams message sent.[/]")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to send Teams message: {e}[/]") from e
    finally:
        client.close()


def cmd_teams_edit(args: argparse.Namespace) -> None:
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    try:
        with closing(runtime.get_graph_client()) as client, spinner(args, "Checking Teams message..."):
            result = edit_message(client, chat_id, args.message_id, args.content, html=args.html, confirm=args.yes)
    except (OutlookAPIError, ValueError) as error:
        raise CliError(str(error)) from error
    if args.json:
        runtime.print_json(result)
    elif result['edited']:
        runtime.console.print("Teams message updated.")
    else:
        old, new = result['oldBody'], result['newBody']
        runtime.console.print(f"Teams edit preview: chat {chat_id}, message {args.message_id}", markup=False)
        runtime.console.print(f"Old ({old['contentType']}): {old['content']}", markup=False, highlight=False)
        runtime.console.print(f"New ({new['contentType']}): {new['content']}", markup=False, highlight=False)
        runtime.console.print("Use --yes to confirm.")


def cmd_teams_new(args: argparse.Namespace) -> None:
    if getattr(args, "attach", None) or getattr(args, "image", None):
        return media_commands.cmd_new(args)
    if not args.message.strip():
        raise CliError("Provide message text, --attach or --image.")
    console = runtime.console
    refs = teams_new.split_refs(args.to)
    content_type = "html" if args.html else "text"
    client = runtime.get_graph_client()
    try:
        with spinner(args, "Looking up recipients..."):
            me, users = teams_new.resolve_recipients(client, refs)
        teams_new.validate_new_chat(users, args.message, args.topic)
        chat_type = teams_new.chat_type_for(users)
        kind = "1:1 chat" if chat_type == "oneOnOne" else "new group chat"
        names = ", ".join(teams_new.user_label(user) for user in users)
        if not getattr(args, "yes", False):
            console.print(f"[yellow]Not sent.[/] Would start a {kind} with {names}")
            if args.topic:
                console.print(f"Topic: {args.topic}")
            console.print(f"Message: {args.message}")
            if chat_type == "group":
                console.print("[dim]Each run makes another group chat, even with the same people.[/]")
            console.print("[dim]Re-run with --yes to send.[/]")
            sys.exit(2)
        chat, _ = teams_new.start_chat(
            client, me, users, args.message, content_type=content_type, topic=args.topic,
        )
        console.print(f"[green]Teams message sent[/] in a {kind} with {names}.")
        console.print(f"[dim]Chat ID: {chat.get('id', '')}[/]")
    except ValueError as exc:
        raise CliError(f"[red]{exc}[/]") from exc
    except teams_new.ChatCreatedSendFailed as exc:
        raise CliError(f"[red]{exc}[/]") from exc
    except OutlookAPIError as exc:
        raise CliError(f"[red]Failed to start the Teams chat: {exc}[/]") from exc
    finally:
        client.close()


def _collect_message_links_and_attachments(messages: list[JsonDict]) -> list[JsonDict]:
    items: list[JsonDict] = []
    for message in messages:
        if message.get("messageType") != "message":
            continue
        if message.get("deletedDateTime"):
            continue
        sender = _teams_sender(message)
        created = message.get("createdDateTime", "")
        for attachment in message.get("attachments") or []:
            if attachment.get("contentType") != "reference":
                continue
            url = attachment.get("contentUrl") or ""
            if not url:
                continue
            items.append({
                "created": created,
                "sender": sender,
                "name": attachment.get("name") or url,
                "url": url,
                "source": "attachment",
            })
        body = message.get("body") or {}
        if (body.get("contentType") or "").lower() != "html":
            continue
        for link in extract_links_from_html(body.get("content") or ""):
            if not looks_like_share_url(link["url"]):
                continue
            items.append({
                "created": created,
                "sender": sender,
                "name": link.get("label") or link["url"],
                "url": link["url"],
                "source": "body",
            })
    items.sort(key=lambda item: item["created"], reverse=True)
    return items


def _resolve_chat_attachment_index(items: list[JsonDict], ref: str | None) -> list[JsonDict]:
    if not ref:
        return items
    if ref.isdigit():
        idx = int(ref)
        if 1 <= idx <= len(items):
            return [items[idx - 1]]
    matches = [item for item in items if item["url"] == ref]
    if matches:
        return matches
    return [item for item in items if ref.lower() in (item["name"] or "").lower()]


def cmd_teams_attachments(args: argparse.Namespace) -> None:
    """List Teams attachments and SharePoint/OneDrive links in a chat."""
    console = runtime.console
    client = runtime.get_graph_client()
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    try:
        messages = client.list_teams_messages(chat_id, top=args.scan)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch Teams messages: {e}[/]") from e
    finally:
        client.close()

    items = _collect_message_links_and_attachments(messages)
    if not items:
        console.print("[dim]No attachments or share links found in this chat.[/]")
        return

    table = Table(title=f"Teams attachments ({len(items)})")
    table.add_column("#", style="dim", width=3)
    table.add_column("When", style="dim", width=12)
    table.add_column("From", width=20)
    table.add_column("Source", width=10)
    table.add_column("Name", ratio=1, overflow="fold")
    table.add_column("URL", ratio=2, overflow="fold")
    for i, item in enumerate(items, 1):
        table.add_row(
            str(i),
            format_datetime(item["created"]),
            item["sender"],
            item["source"],
            item["name"],
            item["url"],
        )
    console.print(table)


def cmd_teams_download_attachments(args: argparse.Namespace) -> None:
    """Download Teams attachments/share links via Graph."""
    console = runtime.console
    client = runtime.get_graph_client()
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    try:
        messages = client.list_teams_messages(chat_id, top=args.scan)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch Teams messages: {e}[/]") from e
    finally:
        client.close()

    items = _collect_message_links_and_attachments(messages)
    selected = _resolve_chat_attachment_index(items, args.attachment)
    if not selected:
        console.print("[dim]No attachments matched.[/]")
        return

    out_dir = Path(args.dir).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)

    graph = runtime.get_graph_client()
    downloaded: list[Path] = []
    try:
        for item in selected:
            url = item["url"]
            try:
                metadata = graph.get_share_drive_item(url)
                content = graph.download_share_url(url)
            except OutlookAPIError as e:
                console.print(f"[yellow]Skipped {url}: {e}[/]")
                continue
            filename = (metadata.get("name") or item["name"] or "download").strip()
            filename = filename.replace("/", "_").replace("\\", "_") or "download"
            path = out_dir / filename
            if path.exists() and not args.overwrite:
                stem, suffix = path.stem, path.suffix
                n = 2
                while (out_dir / f"{stem}-{n}{suffix}").exists():
                    n += 1
                path = out_dir / f"{stem}-{n}{suffix}"
            path.write_bytes(content)
            downloaded.append(path)
    finally:
        graph.close()

    if not downloaded:
        console.print("[dim]Nothing downloaded.[/]")
        return
    for path in downloaded:
        console.print(f"[green]Downloaded:[/] {path}")


def cmd_teams_messages(args: argparse.Namespace) -> None:
    console = runtime.console
    client = runtime.get_graph_client()
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    try:
        if chat_id == SELF_CHAT_ID:
            chat = {"id": SELF_CHAT_ID, "topic": "Self chat", "chatType": "oneOnOne"}
            members = []
        else:
            chat = client.get_teams_chat(chat_id)
            members = client.list_teams_chat_members(chat_id, top=20)
        message_id = getattr(args, "message_id", None)
        messages = ([client.get_teams_message(chat_id, message_id)] if message_id is not None
                    else client.list_teams_messages(chat_id, top=args.count))
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch Teams messages: {e}[/]") from e
    finally:
        client.close()

    messages.sort(key=lambda item: item.get("createdDateTime", ""), reverse=True)
    if getattr(args, "json", False):
        print(json.dumps([
            {"id": message.get("id", ""), "created": message.get("createdDateTime", ""),
             "sender": _teams_sender(message), "text": _teams_body(args, message),
             "inlineImageIds": inline_image_ids(message, chat_id)} for message in messages
        ]))
        return
    if not messages:
        console.print("[dim]No messages found in this Teams chat.[/]")
        return

    table = Table(title=f"Messages, {_chat_title(chat, members)}")
    table.add_column("Time", style="dim", width=12)
    table.add_column("Sender", width=24)
    table.add_column("Message", ratio=1)

    for message in messages:
        body = _teams_body(args, message)
        if image_ids := inline_image_ids(message, chat_id):
            body += f"\nMessage ID: {message.get('id', '')}\nInline image IDs: " + ", ".join(image_ids)
        table.add_row(format_datetime(message.get("createdDateTime", "")), Text(_teams_sender(message)), Text(body))

    console.print(table)


def download_inline_image(client, chat_id: str, message_id: str, image_id: str, path: Path, *, overwrite: bool) -> str:
    if not overwrite and (path.exists() or path.is_symlink()):
        raise CliError(f"Output file already exists: {path}")
    data = client.get_teams_inline_image(chat_id, message_id, image_id)
    if not is_supported_image(data):
        raise CliError("Teams did not return a supported raster image.")
    try:
        _write_download(path, data, overwrite=overwrite)
    except OSError as exc:
        raise CliError(f"Could not save Teams image: {exc}") from exc
    return str(path)


def cmd_teams_download_inline_image(args: argparse.Namespace) -> None:
    chat_id = _resolve_teams_chat_id(args, args.chat_id)
    with closing(runtime.get_graph_client()) as client:
        path = download_inline_image(client, chat_id, args.message_id, args.image_id,
                                     Path(args.output).expanduser().absolute(), overwrite=args.overwrite)
    runtime.console.print(Text(path))


def register(sub) -> None:
    p_teams = sub.add_parser("teams", help="Browse Teams chats and messages")
    teams_sub = p_teams.add_subparsers(dest="command", required=True)


    _register_cmd_teams_list_cmd(teams_sub)
    _register_cmd_teams_search_cmd(teams_sub)
    _register_cmd_teams_with_cmd(teams_sub)
    _register_cmd_teams_show_cmd(teams_sub)
    _register_cmd_teams_self_cmd(teams_sub)
    _register_cmd_teams_messages_cmd(teams_sub)
    download = teams_sub.add_parser("download-inline-image", help="Download one Teams inline image")
    download.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    download.add_argument("message_id", help="Full Teams message ID")
    download.add_argument("image_id", help="Hosted image ID from teams messages")
    download.add_argument("--output", "-o", required=True, help="Path to the local output file")
    download.add_argument("--overwrite", action="store_true", help="Replace an existing local file")
    download.set_defaults(func=cmd_teams_download_inline_image)
    _register_cmd_teams_attachments_cmd(teams_sub)
    _register_cmd_teams_download_attachments_cmd(teams_sub)
    _register_cmd_teams_send_cmd(teams_sub)
    _register_cmd_teams_edit_cmd(teams_sub)
    _register_cmd_teams_new_cmd(teams_sub)


def _register_cmd_teams_list_cmd(teams_sub) -> None:
    cmd_teams_list_cmd = teams_sub.add_parser("list", help="List Teams chats")
    cmd_teams_list_cmd.add_argument("--count", "-n", type=int, default=20, help="Max chats")
    cmd_teams_list_cmd.add_argument("--sort-received", action="store_true",
        help="Sort by last received message (slower — makes one API call per chat)")
    cmd_teams_list_cmd.set_defaults(func=cmd_teams_list)


def _register_cmd_teams_search_cmd(teams_sub) -> None:
    cmd_teams_search_cmd = teams_sub.add_parser("search", help="Search Teams chats by topic or participant")
    cmd_teams_search_cmd.add_argument("query", nargs="+", help="Name, email, or chat topic to search for")
    cmd_teams_search_cmd.add_argument("--count", "-n", type=int, default=20, help="Max matching chats")
    cmd_teams_search_cmd.add_argument("--scan", type=int, default=200, help="Max chats to scan")
    cmd_teams_search_cmd.add_argument("--one-on-one", action="store_true", help="Only person-to-person chats")
    cmd_teams_search_cmd.add_argument("--member-count", type=int, default=100, help="Max members to inspect per chat")
    cmd_teams_search_cmd.set_defaults(func=cmd_teams_search)


def _register_cmd_teams_with_cmd(teams_sub) -> None:
    command = teams_sub.add_parser("with", help="Find a person's 1:1 chat; read messages if unique")
    command.add_argument("query", nargs="+", help="Participant name or email")
    command.add_argument("--scan", type=int, default=200, help="Max chats to scan")
    command.add_argument("--count", "-n", type=int, default=20, help="Max matches and messages")
    command.set_defaults(func=cmd_teams_search, one_on_one=True, member_count=100)


def _register_cmd_teams_show_cmd(teams_sub) -> None:
    cmd_teams_show_cmd = teams_sub.add_parser("show", help="Show Teams chat details")
    cmd_teams_show_cmd.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    cmd_teams_show_cmd.set_defaults(func=cmd_teams_show)


def _register_cmd_teams_self_cmd(teams_sub) -> None:
    cmd_teams_self_cmd = teams_sub.add_parser("self", help="Show your Teams self-chat")
    cmd_teams_self_cmd.set_defaults(func=cmd_teams_self)


def _register_cmd_teams_messages_cmd(teams_sub) -> None:
    cmd_teams_messages_cmd = teams_sub.add_parser("messages", help="Read Teams chat messages")
    cmd_teams_messages_cmd.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    cmd_teams_messages_cmd.add_argument("--count", "-n", type=int, default=20, help="Max messages")
    cmd_teams_messages_cmd.add_argument("--message-id", help="Read one message by full ID")
    cmd_teams_messages_cmd.add_argument("--json", action="store_true", default=argparse.SUPPRESS,
                                        help="Return JSON with full image IDs")
    cmd_teams_messages_cmd.set_defaults(func=cmd_teams_messages)


def _register_cmd_teams_attachments_cmd(teams_sub) -> None:
    cmd_teams_attachments_cmd = teams_sub.add_parser(
        "attachments",
        help="List Teams attachments and SharePoint/OneDrive links in a chat",
    )
    cmd_teams_attachments_cmd.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    cmd_teams_attachments_cmd.add_argument(
        "--scan",
        type=int,
        default=50,
        help="How many recent messages to scan for attachments and links",
    )
    cmd_teams_attachments_cmd.set_defaults(
        func=cmd_teams_attachments,
    )


def _register_cmd_teams_download_attachments_cmd(teams_sub) -> None:
    cmd_teams_download_attachments_cmd = teams_sub.add_parser(
        "download-attachments",
        help="Download Teams attachments/share links via Graph",
    )
    cmd_teams_download_attachments_cmd.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    cmd_teams_download_attachments_cmd.add_argument(
        "--attachment",
        "-a",
        help="Attachment index from `teams attachments`, full URL, or substring match",
    )
    cmd_teams_download_attachments_cmd.add_argument(
        "--scan",
        type=int,
        default=50,
        help="How many recent messages to scan for attachments and links",
    )
    cmd_teams_download_attachments_cmd.add_argument("--dir", "-d", default="attachments", help="Output directory")
    cmd_teams_download_attachments_cmd.add_argument("--overwrite", action="store_true", help="Overwrite files with matching names")
    cmd_teams_download_attachments_cmd.set_defaults(
        func=cmd_teams_download_attachments,
    )


def _register_cmd_teams_edit_cmd(teams_sub) -> None:
    parser = teams_sub.add_parser("edit", help="Edit a Teams message you sent")
    parser.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    parser.add_argument("message_id", help="Full message ID from teams messages")
    parser.add_argument("--content", required=True, help="Replacement text or HTML")
    parser.add_argument("--html", action="store_true", help="Treat the replacement as HTML")
    parser.add_argument("--yes", action="store_true", help="Confirm the message edit")
    add_output_args(parser)
    parser.set_defaults(func=cmd_teams_edit)


def _register_cmd_teams_send_cmd(teams_sub) -> None:
    cmd_teams_send_cmd = teams_sub.add_parser("send", help="Send a Teams chat message (requires --yes)")
    cmd_teams_send_cmd.add_argument("chat_id", help="Chat index, cached ID suffix, or full ID")
    cmd_teams_send_cmd.add_argument("message", nargs="?", default="", help="Message text or HTML")
    media_commands.add_media_args(cmd_teams_send_cmd)
    add_output_args(cmd_teams_send_cmd)
    cmd_teams_send_cmd.add_argument("--html", action="store_true", help="Treat message as HTML")
    _add_yes_arg(cmd_teams_send_cmd)
    cmd_teams_send_cmd.set_defaults(func=cmd_teams_send)


def _register_cmd_teams_new_cmd(teams_sub) -> None:
    command = teams_sub.add_parser(
        "new",
        help="Start a Teams chat with people and send the first message (requires --yes)",
        description=(
            "One recipient opens your 1:1 chat with that person (Graph reuses an existing one). "
            "Two or more recipients make a new group chat on each run."
        ),
    )
    command.add_argument(
        "--to", required=True, action="append",
        help="Email, UPN, user ID or a unique name (repeatable, comma-separated ok)",
    )
    command.add_argument("message", nargs="?", default="", help="Message text or HTML")
    media_commands.add_media_args(command)
    add_output_args(command)
    command.add_argument("--topic", help="Group chat name (group chats only)")
    command.add_argument("--html", action="store_true", help="Treat message as HTML")
    _add_yes_arg(command)
    command.set_defaults(func=cmd_teams_new)
