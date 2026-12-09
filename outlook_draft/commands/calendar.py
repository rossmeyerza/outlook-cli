from __future__ import annotations

import argparse
import logging
from datetime import datetime
from typing import Any

from rich.panel import Panel
from rich.table import Table

from .. import runtime
from ..availability import (
    availability_report,
    check_interval,
    find_slots_report,
    interval_for_duration,
    make_options,
)
from ..cache import CAL_CACHE, save_cache
from ..calendar_time import calendar_window, outlook_datetime, parse_local_datetime
from ..calendar_updates import attendee_changes, change_event
from ..errors import CliError, OutlookAPIError
from ..formatting import html_to_text
from ..parser import add_output_args
from ..progress import spinner
from ..references import _resolve_cal_id

JsonDict = dict[str, Any]


log = logging.getLogger(__name__)


def _parse_event_dt(value: str) -> datetime | None:
    if not value:
        return None
    try:
        return datetime.fromisoformat(value[:23])
    except Exception:
        log.debug("Best-effort operation failed", exc_info=True)
        return None


def _agenda_row(event: JsonDict) -> tuple[str, str]:
    start = event.get("Start", {}).get("DateTime", "")
    end = event.get("End", {}).get("DateTime", "")
    parsed_start = _parse_event_dt(start)
    parsed_end = _parse_event_dt(end)
    if not parsed_start:
        return start[:10], start[11:16]

    date_str = parsed_start.strftime("%a %b %d")
    if event.get("IsAllDay", False):
        return date_str, "All Day"
    if parsed_end:
        return date_str, f"{parsed_start.strftime('%H:%M')}-{parsed_end.strftime('%H:%M')}"
    return date_str, parsed_start.strftime("%H:%M")


def _event_when(event: JsonDict) -> str:
    start = event.get("Start", {}).get("DateTime", "")
    end = event.get("End", {}).get("DateTime", "")
    parsed_start = _parse_event_dt(start)
    parsed_end = _parse_event_dt(end)
    if not parsed_start:
        return start
    if event.get("IsAllDay"):
        return f"{parsed_start.strftime('%A, %b %d, %Y')} (All Day)"
    if parsed_end:
        return f"{parsed_start.strftime('%A, %b %d, %Y %H:%M')} - {parsed_end.strftime('%H:%M')}"
    return parsed_start.strftime("%A, %b %d, %Y %H:%M")


def _event_recurrence(event: JsonDict) -> dict[str, Any]:
    recurrence = event.get("Recurrence") or {}
    pattern = recurrence.get("Pattern") or {}
    range_info = recurrence.get("Range") or {}
    return {
        "type": event.get("Type", ""),
        "seriesMasterId": event.get("SeriesMasterId", ""),
        "pattern": pattern,
        "range": range_info,
    }


def _event_summary(event: JsonDict, index: int | None = None) -> dict[str, Any]:
    date_str, time_str = _agenda_row(event)
    organizer = event.get("Organizer", {}).get("EmailAddress", {})
    return {
        "index": index,
        "id": event.get("Id", ""),
        "subject": event.get("Subject", ""),
        "date": date_str,
        "time": time_str,
        "start": event.get("Start", {}),
        "end": event.get("End", {}),
        "location": event.get("Location", {}).get("DisplayName", ""),
        "organizer": {
            "name": organizer.get("Name", ""),
            "address": organizer.get("Address", ""),
        },
        "isAllDay": event.get("IsAllDay", False),
        "isCancelled": event.get("IsCancelled", False),
        "showAs": event.get("ShowAs", ""),
        "responseStatus": (event.get("ResponseStatus") or {}).get("Response", ""),
        "recurrence": _event_recurrence(event),
    }


def _print_plain_agenda(args: argparse.Namespace, events: list[JsonDict]) -> None:
    for i, event in enumerate(events, 1):
        summary = _event_summary(event, i)
        cancelled = " [cancelled]" if summary["isCancelled"] else ""
        location = f" | {summary['location']}" if summary["location"] else ""
        runtime.console.print(
            f"{i}. {summary['date']} {summary['time']} | {summary['subject'] or '(no subject)'}"
            f"{location}{cancelled}"
        )


def _agenda_window(args: argparse.Namespace) -> tuple[datetime, datetime] | None:
    try:
        return calendar_window(args.days, args.start, args.end, prefix="--")
    except ValueError as exc:
        raise CliError(f"[red]{exc}[/]", 2) from exc


def _load_agenda(args: argparse.Namespace, window: tuple[datetime, datetime] | None) -> list[JsonDict]:
    client = runtime.get_client()
    try:
        with spinner(args, "Loading calendar agenda..."):
            if window is None:
                days = 7 if args.days is None else args.days
                count = 20 if args.count is None else args.count
                return client.get_agenda(days=days, top=count)
            return client.get_calendar_view(start=window[0], end=window[1], top=args.count)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch calendar: {e}[/]") from e
    finally:
        client.close()


def cmd_cal_agenda(args: argparse.Namespace) -> None:
    """List calendar events for the next days, or for an explicit range."""
    window = _agenda_window(args)
    events = _load_agenda(args, window)

    save_cache(CAL_CACHE, events)

    if args.json:
        runtime.print_json([_event_summary(event, i) for i, event in enumerate(events, 1)])
        return

    if not events:
        runtime.console.print("[dim]No upcoming events.[/]" if window is None else "[dim]No events in this range.[/]")
        return

    if window is not None and args.count is not None and len(events) >= args.count:
        runtime.console.print(f"[yellow]Showing the first {args.count} events. Remove --count to show all.[/]")

    if args.plain:
        _print_plain_agenda(args, events)
        return

    label = f"next {7 if args.days is None else args.days} days" if window is None else f"{args.start} to {args.end}"
    table = Table(title=f"Agenda ({label})")
    table.add_column("#", style="dim", width=3)
    table.add_column("Date", width=12)
    table.add_column("Time", width=12)
    table.add_column("Subject", ratio=2, min_width=22)
    table.add_column("Location", ratio=1, min_width=18)
    table.add_column("Status", width=10)

    for i, event in enumerate(events, 1):
        date_str, time_str = _agenda_row(event)
        status = "[red]Cancelled[/]" if event.get("IsCancelled", False) else ""
        style = "dim" if event.get("IsCancelled", False) else ""
        table.add_row(
            str(i),
            date_str,
            time_str,
            event.get("Subject", "(no subject)"),
            event.get("Location", {}).get("DisplayName", ""),
            status,
            style=style,
        )

    runtime.console.print(table)
    runtime.console.print("[dim]Use 'outlook-cli cal show <n>' to see event details.[/]")


def cmd_cal_show(args: argparse.Namespace) -> None:
    """Show event details."""
    client = runtime.get_client()
    event_id = _resolve_cal_id(client, args.event_id)
    try:
        with spinner(args, "Loading calendar event..."):
            event = client.get_event(event_id)
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to fetch event: {e}[/]") from e
    finally:
        client.close()

    if args.json:
        data = _event_summary(event)
        data["attendees"] = event.get("Attendees", [])
        data["body"] = event.get("Body", {})
        runtime.print_json(data)
        return

    organizer = event.get("Organizer", {}).get("EmailAddress", {})
    attendees = event.get("Attendees", [])
    recurrence = _event_recurrence(event)
    lines = [
        f"[bold]Subject:[/] {event.get('Subject', '')}",
        f"[bold]When:[/] {_event_when(event)}",
        f"[bold]Where:[/] {event.get('Location', {}).get('DisplayName', '')}",
        f"[bold]Organizer:[/] {organizer.get('Name', '')} <{organizer.get('Address', '')}>",
    ]
    if recurrence["type"]:
        lines.append(f"[bold]Type:[/] {recurrence['type']}")
    if recurrence["seriesMasterId"]:
        lines.append(f"[bold]Series master ID:[/] [dim]{recurrence['seriesMasterId']}[/]")
    if recurrence["pattern"]:
        lines.append(f"[bold]Recurrence:[/] {recurrence['pattern']}")
    if event.get("IsCancelled"):
        lines.insert(0, "[red bold]*** CANCELLED ***[/]")

    if attendees:
        attendee_lines = []
        for attendee in attendees:
            email = attendee.get("EmailAddress", {})
            name = email.get("Name", email.get("Address", ""))
            response = attendee.get("Status", {}).get("Response", "None")
            if response == "Accepted":
                marker = "[green]✓[/]"
            elif response == "Declined":
                marker = "[red]✗[/]"
            elif response == "TentativelyAccepted":
                marker = "[yellow]?[/]"
            else:
                marker = "[dim]-[/]"
            attendee_lines.append(f"{marker} {name}")
        lines.append(f"[bold]Attendees:[/] {', '.join(attendee_lines)}")

    body = event.get("Body", {})
    content = body.get("Content", "")
    if body.get("ContentType") == "HTML":
        content = html_to_text(content)

    lines.append("")
    lines.append(content[:3000])
    runtime.console.print(Panel("\n".join(lines), title="Event", border_style="magenta"))


def _parse_local_datetimes(args: argparse.Namespace) -> tuple[datetime, datetime]:
    try:
        return parse_local_datetime(args.start), parse_local_datetime(args.end)
    except Exception as e:
        log.debug("Best-effort operation failed", exc_info=True)
        runtime.console.print(f"[red]Failed to parse dates: {e}[/]")
        raise CliError("Try formats like: '2026-04-10 14:00' or 'tomorrow 2pm'") from e


def _parse_event_datetimes(args: argparse.Namespace) -> tuple[str, str]:
    start_dt, end_dt = _parse_local_datetimes(args)
    return outlook_datetime(start_dt), outlook_datetime(end_dt)


def cmd_cal_create(args: argparse.Namespace) -> None:
    """Create a calendar event."""
    start_local, end_local = _parse_event_datetimes(args)

    client = runtime.get_client()
    try:
        with spinner(args, "Creating calendar event..."):
            client.create_event(
                subject=args.subject,
                start_dt=start_local,
                end_dt=end_local,
                location=args.location,
                body=args.body,
                attendees=args.attendees,
                is_online_meeting=args.teams,
            )
        runtime.console.print(f"[green]Created event:[/] {args.subject}")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to create event: {e}[/]") from e
    finally:
        client.close()


def cmd_cal_rooms(args: argparse.Namespace) -> None:
    client = runtime.get_client()
    try:
        with spinner(args, "Finding rooms..."):
            rooms = client.find_rooms(room_list=args.room_list)
    except OutlookAPIError as e:
        message = str(e)
        if "findRooms" in message and "Resource not found" in message:
            runtime.console.print(
                "[yellow]Room discovery is not available through this Outlook REST token/tenant.[/] "
                "Use `cal availability` or `cal find-time` with known room email addresses instead."
            )
        else:
            runtime.console.print(f"[red]Failed to find rooms: {e}[/]")
        raise CliError("") from e
    finally:
        client.close()
    if args.json:
        runtime.print_json(rooms)
        return
    table = Table(title=f"Rooms ({len(rooms)})")
    table.add_column("#", style="dim", width=3)
    table.add_column("Name", ratio=1)
    table.add_column("Address", ratio=1)
    for i, room in enumerate(rooms, 1):
        table.add_row(str(i), room.get("Name", ""), room.get("Address", ""))
    runtime.console.print(table)


def _slot_options(args: argparse.Namespace):
    try:
        return make_options(args.day_start, args.day_end, not args.weekends, not args.tentative_busy)
    except ValueError as e:
        raise CliError(f"[red]{e}[/]") from e


def _fetch_free_busy(args: argparse.Namespace, start_dt: datetime, end_dt: datetime, interval: int) -> list[JsonDict]:
    client = runtime.get_client()
    try:
        with spinner(args, "Checking availability..."):
            return client.get_schedule(
                schedules=args.attendee,
                start_dt=outlook_datetime(start_dt),
                end_dt=outlook_datetime(end_dt),
                interval_minutes=interval,
            )
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to get availability: {e}[/]") from e
    finally:
        client.close()


def _flags(slot: JsonDict) -> tuple[str, str]:
    """Short names for the table; JSON output keeps the full addresses."""

    def names(addresses: list[str]) -> str:
        return ", ".join(a.split("@")[0] for a in addresses) or "-"

    return names(slot["tentative"]), names(slot["outsideWorkingHours"])


def _print_report_header(report: JsonDict) -> None:
    for item in report["unknown"]:
        runtime.console.print(f"[yellow]{item['schedule']}: no data ({item['error']})[/]")
    if report.get("warning"):
        runtime.console.print(f"[yellow]{report['warning']}[/]")


def _print_availability(report: JsonDict) -> None:
    _print_report_header(report)
    for attendee in report["attendees"]:
        runtime.console.print(f"[bold]{attendee['schedule']}[/] (working hours: {attendee['workingHours']})")
        for item in attendee["ranges"]:
            runtime.console.print(f"  {item['status']:<16} {item['label']}")
        if not attendee["ranges"]:
            runtime.console.print("  free for the whole window")
    table = Table(title=f"Common free time ({report['dayStart']}-{report['dayEnd']} {report['timezone']})")
    table.add_column("#", style="dim", width=3)
    table.add_column("When", ratio=2)
    table.add_column("Tentative", ratio=1)
    table.add_column("Outside working hours", ratio=1)
    for i, window in enumerate(report["commonFree"], 1):
        table.add_row(str(i), window["label"], *_flags(window))
    runtime.console.print(table)


def cmd_cal_availability(args: argparse.Namespace) -> None:
    start_dt, end_dt = _parse_local_datetimes(args)
    try:
        interval = check_interval(args.interval)
    except ValueError as e:
        raise CliError(f"[red]{e}[/]") from e
    options = _slot_options(args)
    items = _fetch_free_busy(args, start_dt, end_dt, interval)
    if args.raw:
        runtime.print_json(items)
        return
    report = availability_report(items, start_dt, interval, options)
    if args.json:
        runtime.print_json(report)
        return
    _print_availability(report)


def _print_outlook_suggestions(suggestions: list[JsonDict]) -> None:
    table = Table(title=f"Outlook suggestions ({len(suggestions)})")
    table.add_column("#", style="dim", width=3)
    table.add_column("Start", ratio=1)
    table.add_column("End", ratio=1)
    table.add_column("Confidence", width=12)
    for i, suggestion in enumerate(suggestions, 1):
        slot = suggestion.get("MeetingTimeSlot", {})
        table.add_row(
            str(i),
            slot.get("Start", {}).get("DateTime", ""),
            slot.get("End", {}).get("DateTime", ""),
            str(suggestion.get("Confidence", "")),
        )
    runtime.console.print(table)


def _cmd_cal_find_time_outlook(args: argparse.Namespace, start_dt: datetime, end_dt: datetime) -> None:
    client = runtime.get_client()
    try:
        with spinner(args, "Finding meeting times..."):
            suggestions = client.find_meeting_times(
                attendees=args.attendee,
                start_dt=outlook_datetime(start_dt),
                end_dt=outlook_datetime(end_dt),
                duration_minutes=args.duration,
                max_candidates=args.count,
            )
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to find meeting times: {e}[/]") from e
    finally:
        client.close()
    if args.json:
        runtime.print_json(suggestions)
        return
    _print_outlook_suggestions(suggestions)


def cmd_cal_find_time(args: argparse.Namespace) -> None:
    start_dt, end_dt = _parse_local_datetimes(args)
    if args.outlook:
        _cmd_cal_find_time_outlook(args, start_dt, end_dt)
        return
    try:
        interval = interval_for_duration(args.duration)
    except ValueError as e:
        raise CliError(f"[red]{e}[/]") from e
    options = _slot_options(args)
    items = _fetch_free_busy(args, start_dt, end_dt, interval)
    report = find_slots_report(items, start_dt, interval, args.duration, args.count, options)
    if args.json:
        runtime.print_json(report)
        return
    _print_report_header(report)
    table = Table(title=f"Meeting slots, best first ({report['timezone']})")
    table.add_column("#", style="dim", width=3)
    table.add_column("When", ratio=2)
    table.add_column("Clear", width=6)
    table.add_column("Tentative", ratio=1)
    table.add_column("Outside working hours", ratio=1)
    for i, slot in enumerate(report["slots"], 1):
        table.add_row(str(i), slot["label"], "yes" if slot["clear"] else "no", *_flags(slot))
    runtime.console.print(table)


def _print_update(result: dict) -> None:
    console = runtime.console
    label = "Updated event" if result["updated"] else "Calendar update preview"
    console.print(f"{label}: {result['event']['subject']} ({result['scope']})", markup=False)
    for field, value in result['changes'].items():
        console.print(f"  {field}: {value}", markup=False)
    for action, people in result['notifications'].items():
        if people:
            addresses = ', '.join(p['address'] + (f" ({p['type']})" if p['type'] else '') for p in people)
            console.print(f"  {action}: {addresses}", markup=False)
    if not result['willNotifyAttendees']:
        console.print("  No attendee notifications expected.")
    for reason in result['reasons']:
        console.print(reason, markup=False)
    if not result['confirmed'] and result['canApply']:
        console.print("Use --yes to confirm. Use --expected-change-key to check the preview version.")
        if result['changeKey']:
            console.print(f"  Change key: {result['changeKey']}", markup=False)


def cmd_cal_update(args: argparse.Namespace) -> None:
    fields = {key: value for key, value in dict(subject=args.subject, location=args.location, body=args.body,
              is_online_meeting=args.teams).items() if value is not None}
    if (args.start is None) != (args.end is None):
        raise CliError("Provide both --start and --end when changing time.")
    if args.start is not None:
        start, end = _parse_local_datetimes(args)
        if end <= start:
            raise CliError("The end time must be later than the start time.")
        fields.update(start_dt=outlook_datetime(start), end_dt=outlook_datetime(end))
    try:
        edits = attendee_changes(args.add_attendee, args.remove_attendee)
        if not fields and not edits:
            raise ValueError("Supply at least one event field or attendee change.")
        client = runtime.get_client()
        try:
            event_id = _resolve_cal_id(client, args.event_id)
            with spinner(args, "Checking calendar update..."):
                result = change_event(client, event_id, fields, edits, confirm=args.yes,
                                      allow_series=args.allow_series, expected_change_key=args.expected_change_key)
        finally:
            client.close()
    except (OutlookAPIError, ValueError) as error:
        raise CliError(str(error)) from error
    result['event'] = _event_summary(result['event'])
    if args.json:
        runtime.print_json(result)
    else:
        _print_update(result)


def cmd_cal_delete(args: argparse.Namespace) -> None:
    """Delete a calendar event."""
    client = runtime.get_client()
    event_id = _resolve_cal_id(client, args.event_id)
    try:
        with spinner(args, "Deleting calendar event..."):
            event = client.get_event(event_id)
            client.delete_event(event_id)
        runtime.console.print(f"[green]Deleted event:[/] {event.get('Subject', event_id)}")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to delete event: {e}[/]") from e
    finally:
        client.close()


def _respond_to_event(args: argparse.Namespace, response: str, label: str) -> None:
    client = runtime.get_client()
    event_id = _resolve_cal_id(client, args.event_id)
    try:
        with spinner(args, f"{label} calendar event..."):
            event = client.get_event(event_id)
            client.respond_to_event(
                event_id,
                response,
                comment=args.comment or "",
                send_response=args.send_response,
            )
        runtime.console.print(f"[green]{label} event:[/] {event.get('Subject', event_id)}")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to {label.lower()} event: {e}[/]") from e
    finally:
        client.close()


def cmd_cal_accept(args: argparse.Namespace) -> None:
    """Accept a calendar event."""
    _respond_to_event(args, "accept", "Accepted")


def cmd_cal_decline(args: argparse.Namespace) -> None:
    """Decline a calendar event."""
    _respond_to_event(args, "decline", "Declined")


def cmd_cal_tentative(args: argparse.Namespace) -> None:
    """Tentatively accept a calendar event."""
    _respond_to_event(args, "tentativelyAccept", "Tentatively accepted")


def cmd_cal_cancel(args: argparse.Namespace) -> None:
    """Cancel a calendar event as organizer."""
    client = runtime.get_client()
    event_id = _resolve_cal_id(client, args.event_id)
    try:
        with spinner(args, "Cancelling calendar event..."):
            event = client.get_event(event_id)
            client.cancel_event(event_id, comment=args.comment or "")
        runtime.console.print(f"[green]Cancelled event:[/] {event.get('Subject', event_id)}")
    except OutlookAPIError as e:
        raise CliError(f"[red]Failed to cancel event: {e}[/]") from e
    finally:
        client.close()


def register(sub) -> None:
    p_cal = sub.add_parser("cal", help="Manage calendar events")
    add_output_args(p_cal)
    cal_sub = p_cal.add_subparsers(dest="command", required=True)

    _register_cmd_cal_agenda_parser(cal_sub)
    _register_cmd_cal_show_parser(cal_sub)
    _register_cmd_cal_create_cmd(cal_sub)
    _register_cmd_cal_rooms_cmd(cal_sub)
    _register_cmd_cal_availability_cmd(cal_sub)
    _register_cmd_cal_find_time_cmd(cal_sub)
    _register_cmd_cal_update_cmd(cal_sub)
    _register_cmd_cal_delete_cmd(cal_sub)
    _register_cmd_cal_accept_cmd(cal_sub)
    _register_cmd_cal_decline_cmd(cal_sub)
    _register_cmd_cal_tentative_cmd(cal_sub)
    _register_cmd_cal_cancel_cmd(cal_sub)


def _register_cmd_cal_agenda_parser(cal_sub) -> None:
    cmd_cal_agenda_parser = cal_sub.add_parser("agenda", help="List upcoming calendar events, or events in a date range")
    add_output_args(cmd_cal_agenda_parser)
    cmd_cal_agenda_parser.add_argument("--days", "-d", type=int, default=None, help="Days to look ahead (default 7)")
    cmd_cal_agenda_parser.add_argument(
        "--start", help="Range start: ISO date or datetime, can be in the past (needs --end)"
    )
    cmd_cal_agenda_parser.add_argument(
        "--end", help="Range end: ISO date (inclusive) or datetime (needs --start)"
    )
    cmd_cal_agenda_parser.add_argument(
        "--count", "-n", type=int, default=None, help="Max events (default 20; no limit with --start/--end)"
    )
    cmd_cal_agenda_parser.add_argument("--plain", action="store_true", help="Output plain text instead of a table")
    cmd_cal_agenda_parser.set_defaults(func=cmd_cal_agenda)


def _register_cmd_cal_show_parser(cal_sub) -> None:
    cmd_cal_show_parser = cal_sub.add_parser("show", help="Show event details")
    add_output_args(cmd_cal_show_parser)
    cmd_cal_show_parser.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_show_parser.set_defaults(func=cmd_cal_show)


def _register_cmd_cal_create_cmd(cal_sub) -> None:
    cmd_cal_create_cmd = cal_sub.add_parser("create", help="Create an event")
    cmd_cal_create_cmd.add_argument("subject", help="Event subject")
    cmd_cal_create_cmd.add_argument("start", help="Start time (e.g. '2026-04-10 14:00')")
    cmd_cal_create_cmd.add_argument("end", help="End time (e.g. '2026-04-10 15:00')")
    cmd_cal_create_cmd.add_argument("--location", "-l", help="Location")
    cmd_cal_create_cmd.add_argument("--body", "-b", help="Event description")
    cmd_cal_create_cmd.add_argument("--attendee", dest="attendees", action="append", help="Attendee email (repeatable)")
    cmd_cal_create_cmd.add_argument(
        "--teams",
        action="store_true",
        help="Create as a Teams meeting (adds Teams join link)",
    )
    cmd_cal_create_cmd.set_defaults(func=cmd_cal_create)


def _register_cmd_cal_rooms_cmd(cal_sub) -> None:
    cmd_cal_rooms_cmd = cal_sub.add_parser("rooms", help="Find rooms")
    add_output_args(cmd_cal_rooms_cmd)
    cmd_cal_rooms_cmd.add_argument("--room-list", help="Optional room list email/address")
    cmd_cal_rooms_cmd.set_defaults(func=cmd_cal_rooms)


def _add_slot_args(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--day-start", default="08:00", help="Earliest local slot time (HH:MM)")
    parser.add_argument("--day-end", default="18:00", help="Latest local slot end time (HH:MM)")
    parser.add_argument("--weekends", action="store_true", help="Include Saturday and Sunday")
    parser.add_argument("--tentative-busy", action="store_true", help="Treat tentative time as busy")


def _register_cmd_cal_availability_cmd(cal_sub) -> None:
    cmd = cal_sub.add_parser("availability", help="Get decoded free/busy and common free time")
    add_output_args(cmd)
    cmd.add_argument("--attendee", required=True, action="append", help="Attendee email (repeatable)")
    cmd.add_argument("--start", required=True, help="Start time")
    cmd.add_argument("--end", required=True, help="End time")
    cmd.add_argument("--interval", type=int, default=30, help="Availability interval minutes")
    _add_slot_args(cmd)
    cmd.add_argument("--raw", action="store_true", help="Print Outlook's raw getSchedule JSON")
    cmd.set_defaults(func=cmd_cal_availability)


def _register_cmd_cal_find_time_cmd(cal_sub) -> None:
    cmd = cal_sub.add_parser("find-time", help="Find meeting slots where nobody is busy")
    add_output_args(cmd)
    cmd.add_argument("--attendee", required=True, action="append", help="Attendee email (repeatable)")
    cmd.add_argument("--start", required=True, help="Window start time")
    cmd.add_argument("--end", required=True, help="Window end time")
    cmd.add_argument("--duration", type=int, default=30, help="Meeting duration minutes")
    cmd.add_argument("--count", "-n", type=int, default=10, help="Max suggestions")
    _add_slot_args(cmd)
    cmd.add_argument("--outlook", action="store_true", help="Use Outlook's own findMeetingTimes suggestions")
    cmd.set_defaults(func=cmd_cal_find_time)


def _register_cmd_cal_update_cmd(cal_sub) -> None:
    cmd_cal_update_cmd = cal_sub.add_parser("update", help="Update an event")
    cmd_cal_update_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_update_cmd.add_argument("--subject", help="New event subject")
    cmd_cal_update_cmd.add_argument("--start", help="New start time")
    cmd_cal_update_cmd.add_argument("--end", help="New end time")
    cmd_cal_update_cmd.add_argument("--location", help="New location, use empty string to clear")
    cmd_cal_update_cmd.add_argument("--body", help="New event body, use empty string to clear")
    cmd_cal_update_cmd.add_argument("--add-attendee", action="append", metavar="[TYPE:]EMAIL",
                                    help="Add an attendee (required by default, optional:EMAIL for optional). Repeat this flag.")
    cmd_cal_update_cmd.add_argument("--remove-attendee", action="append", metavar="EMAIL",
                                    help="Remove an attendee by email. Repeat this flag.")
    cmd_cal_update_cmd.add_argument("--yes", action="store_true", help="Confirm the update and attendee notifications")
    cmd_cal_update_cmd.add_argument("--allow-series", action="store_true", help="Permit an update to the whole series")
    cmd_cal_update_cmd.add_argument("--expected-change-key", help="Refuse an event that changed after the preview")
    add_output_args(cmd_cal_update_cmd)
    cmd_cal_update_group = cmd_cal_update_cmd.add_mutually_exclusive_group()
    cmd_cal_update_group.add_argument(
        "--teams",
        dest="teams",
        action="store_true",
        default=None,
        help="Make the event a Teams meeting",
    )
    cmd_cal_update_group.add_argument(
        "--no-teams",
        dest="teams",
        action="store_false",
        help="Remove the Teams meeting flag",
    )
    cmd_cal_update_cmd.set_defaults(func=cmd_cal_update)


def _register_cmd_cal_delete_cmd(cal_sub) -> None:
    cmd_cal_delete_cmd = cal_sub.add_parser("delete", help="Delete an event")
    cmd_cal_delete_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_delete_cmd.set_defaults(func=cmd_cal_delete)


def _register_cmd_cal_accept_cmd(cal_sub) -> None:
    cmd_cal_accept_cmd = cal_sub.add_parser("accept", help="Accept an event invitation")
    cmd_cal_accept_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_accept_cmd.add_argument("--comment", "-m", help="Optional response comment")
    cmd_cal_accept_cmd.add_argument(
        "--no-send-response",
        dest="send_response",
        action="store_false",
        help="Do not send a response email to the organizer",
    )
    cmd_cal_accept_cmd.set_defaults(
        func=cmd_cal_accept,
        send_response=True,
    )


def _register_cmd_cal_decline_cmd(cal_sub) -> None:
    cmd_cal_decline_cmd = cal_sub.add_parser("decline", help="Decline an event invitation")
    cmd_cal_decline_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_decline_cmd.add_argument("--comment", "-m", help="Optional response comment")
    cmd_cal_decline_cmd.add_argument(
        "--no-send-response",
        dest="send_response",
        action="store_false",
        help="Do not send a response email to the organizer",
    )
    cmd_cal_decline_cmd.set_defaults(
        func=cmd_cal_decline,
        send_response=True,
    )


def _register_cmd_cal_tentative_cmd(cal_sub) -> None:
    cmd_cal_tentative_cmd = cal_sub.add_parser("tentative", help="Tentatively accept an event invitation")
    cmd_cal_tentative_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_tentative_cmd.add_argument("--comment", "-m", help="Optional response comment")
    cmd_cal_tentative_cmd.add_argument(
        "--no-send-response",
        dest="send_response",
        action="store_false",
        help="Do not send a response email to the organizer",
    )
    cmd_cal_tentative_cmd.set_defaults(
        func=cmd_cal_tentative,
        send_response=True,
    )


def _register_cmd_cal_cancel_cmd(cal_sub) -> None:
    cmd_cal_cancel_cmd = cal_sub.add_parser("cancel", help="Cancel an event you organize")
    cmd_cal_cancel_cmd.add_argument("event_id", help="Event index (from agenda) or full ID")
    cmd_cal_cancel_cmd.add_argument("--comment", "-m", help="Optional cancellation comment")
    cmd_cal_cancel_cmd.set_defaults(func=cmd_cal_cancel)
