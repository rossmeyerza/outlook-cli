"""Plan and apply calendar updates for the CLI and MCP."""
from __future__ import annotations

import re
from dataclasses import dataclass


@dataclass(frozen=True)
class AttendeeChanges:
    additions: dict[str, dict]
    removals: dict[str, str]

    def __bool__(self) -> bool:
        return bool(self.additions or self.removals)


def _email(value: str) -> str:
    value = value.strip()
    pattern = r"[^@\s,;<>:\x00-\x1f\x7f]+@[^@\s,;<>:\x00-\x1f\x7f]+\.[^@\s,;<>:\x00-\x1f\x7f]+"
    if not re.fullmatch(pattern, value):
        raise ValueError("Use an attendee email address, not a display name or an address list.")
    return value


def attendee_changes(add: list[str] | None, remove: list[str] | None) -> AttendeeChanges:
    additions, removals = {}, {}
    for value in add or []:
        kind, separator, email = value.strip().partition(":")
        if not separator:
            kind, email = "required", kind
        if kind.lower() not in {"optional", "required"}:
            raise ValueError("Use required:email or optional:email for an attendee type.")
        email = _email(email)
        key = email.casefold()
        if key in additions:
            raise ValueError("Specify each new attendee only once.")
        additions[key] = {"EmailAddress": {"Address": email}, "Type": kind.capitalize()}
    for value in remove or []:
        email = _email(value)
        key = email.casefold()
        if key in removals or key in additions:
            raise ValueError("Specify each attendee only once, as an addition or a removal.")
        removals[key] = email
    return AttendeeChanges(additions, removals)


def event_scope(event: dict) -> str:
    kind = event.get("Type")
    if kind == "SeriesMaster":
        return "series"
    if kind in {"Occurrence", "Exception"}:
        return "occurrence"
    if kind == "SingleInstance" and not event.get("SeriesMasterId") and not event.get("Recurrence"):
        return "single"
    return "unknown"


def _person(attendee: dict) -> dict:
    address = attendee.get("EmailAddress") or {}
    return {"name": address.get("Name", ""), "address": address.get("Address", ""),
            "type": attendee.get("Type", ""), "response": (attendee.get("Status") or {}).get("Response", "")}


def _roster(current: list[dict], edits: AttendeeChanges) -> tuple[list[dict], list[dict], list[dict]]:
    previous = {}
    for attendee in current:
        address = _person(attendee)["address"].casefold()
        if not address or address in previous or not attendee.get("Type"):
            raise ValueError("The existing attendee list is incomplete or ambiguous. No change was made.")
        previous[address] = attendee
    for address in edits.additions:
        if address in previous:
            raise ValueError(f"{_person(previous[address])['address']} is already an attendee.")
    for key, address in edits.removals.items():
        if key not in previous:
            raise ValueError(f"{address} is not an attendee of this event.")
    added = list(edits.additions.values())
    removed = [previous[key] for key in edits.removals]
    return [attendee for key, attendee in previous.items() if key not in edits.removals] + added, added, removed


def _reasons(event: dict, attendees_known: bool, edits: AttendeeChanges, allow_series: bool) -> list[str]:
    reasons = []
    scope = event_scope(event)
    if scope == "unknown":
        reasons.append("Cannot determine the event scope safely.")
    if scope == "series" and allow_series is not True:
        reasons.append("This event is a whole series. Explicitly allow the whole series before confirmation.")
    if not attendees_known:
        reasons.append("Attendee data is unavailable. Review the event before any change.")
    if event.get("IsCancelled"):
        reasons.append("The event is already cancelled.")
    if edits and event.get("IsOrganizer") is not True:
        reasons.append("Only the organiser can add or remove attendees.")
    elif event.get("Attendees") and type(event.get("IsOrganizer")) is not bool:
        reasons.append("Cannot determine whether this update notifies attendees.")
    return reasons


def _notifications(event: dict, fields: dict, final: list, added: list, removed: list) -> dict:
    if event.get("IsOrganizer") is not True:
        return {"invitations": [], "cancellations": [], "updates": [], "possibleExtraUpdates": []}
    added_people = [_person(a) for a in added]
    added_keys = {a["address"].casefold() for a in added_people}
    retained = [p for a in final if (p := _person(a))["address"].casefold() not in added_keys]
    return {"invitations": added_people, "cancellations": [_person(a) for a in removed],
            "updates": retained if fields else [], "possibleExtraUpdates": retained if removed and not fields else []}


def change_event(client, event_id: str, fields: dict, edits: AttendeeChanges, *, confirm: bool,
                 allow_series: bool, expected_change_key: str | None) -> dict:
    if not fields and not edits:
        raise ValueError("Supply at least one event field or attendee change.")
    event = client.get_event(event_id)
    known = isinstance(event.get("Attendees"), list)
    current = event["Attendees"] if known else []
    reasons = _reasons(event, known, edits, allow_series)
    final, added, removed = _roster(current, edits) if edits and known else (current, [], [])
    notify = _notifications(event, fields, final, added, removed)
    key = event.get("ChangeKey", "")
    result = {"id": event_id, "operation": "update", "event": event, "scope": event_scope(event),
              "isOrganizer": event.get("IsOrganizer"), "attendeeCount": len(current) if known else None,
              "attendees": [_person(a) for a in current], "changeKey": key, "changes": fields,
              "notifications": notify, "willNotifyAttendees": any(notify.values()), "canApply": not reasons,
              "reasons": reasons, "confirmed": False, "updated": False}
    if edits:
        result["attendeesAfter"] = [_person(a) for a in final]
    if not confirm:
        return result
    if reasons:
        raise ValueError(" ".join(reasons))
    if expected_change_key is not None and expected_change_key != key:
        raise ValueError("The event changed after the preview. Review a fresh preview.")
    payload = dict(fields)
    if edits:
        # Outlook owns response status. Do not write it back or change retained identities or types.
        payload["attendees"] = [{"EmailAddress": a["EmailAddress"], "Type": a["Type"]} for a in final]
    if etag := event.get("@odata.etag") or event.get("odata.etag"):
        payload["if_match"] = etag
    updated = client.update_event(event_id, **payload)
    return {**result, "confirmed": True, "updated": True, "event": updated or event}
