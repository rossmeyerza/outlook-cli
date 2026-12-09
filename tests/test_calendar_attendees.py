from argparse import Namespace
from contextlib import nullcontext
from unittest.mock import Mock

import pytest

from outlook_draft.commands import calendar as cli
from outlook_draft.mcp import calendar as mcp
from outlook_draft.outlook_client import OutlookClient

RETAINED = {"EmailAddress": {"Address": "retained@example.test", "Name": "Retained"}, "Type": "Required",
            "Status": {"Response": "Accepted", "Time": "2026-11-01T10:00:00Z"}}
REMOVED = {"EmailAddress": {"Address": "removed@example.test"}, "Type": "Optional",
           "Status": {"Response": "TentativelyAccepted"}}
EVENT = {"Id": "a-calendar-id", "Subject": "Example meeting", "Type": "SingleInstance", "IsOrganizer": True,
         "ChangeKey": "version", "Attendees": [RETAINED, REMOVED]}


@pytest.fixture
def client(monkeypatch):
    client = Mock()
    client.get_event.return_value = EVENT
    client.update_event.return_value = EVENT
    monkeypatch.setattr(mcp, 'outlook_client', lambda: nullcontext(client))
    monkeypatch.setattr(cli.runtime, 'get_client', lambda: client)
    return client


def test_preview_attendee_only_and_preserve_retained(client):
    inputs = dict(add_attendee=['optional:new@example.test'], remove_attendee=['REMOVED@example.test'])
    preview = mcp.cal_update(EVENT['Id'], **inputs)
    assert not preview['updated'] and not preview['confirmed']
    client.update_event.assert_not_called()
    assert preview['attendeesAfter'][0]['response'] == 'Accepted'
    assert preview['notifications']['invitations'][0]['type'] == 'Optional'
    assert preview['notifications']['cancellations'][0]['address'] == 'removed@example.test'
    assert preview['notifications']['updates'] == []
    assert preview['notifications']['possibleExtraUpdates'][0]['address'] == 'retained@example.test'
    result = mcp.cal_update(EVENT['Id'], **inputs, confirm=True, expected_change_key='version')
    assert result['updated']
    client.update_event.assert_called_once_with(EVENT['Id'], attendees=[
        {"EmailAddress": RETAINED["EmailAddress"], "Type": "Required"},
        {"EmailAddress": {"Address": "new@example.test"}, "Type": "Optional"},
    ])
    assert EVENT['Attendees'][0]['Status']['Response'] == 'Accepted'


def test_cli_combines_time_and_attendees_in_one_change(client, capsys):
    args = Namespace(event_id=EVENT['Id'], subject=None, start='2026-12-15 14:00', end='2026-12-15 14:30',
                     location=None, body=None, teams=None, add_attendee=['new@example.test'], remove_attendee=None,
                     yes=False, allow_series=False, expected_change_key=None, json=True, no_spinner=True)
    cli.cmd_cal_update(args)
    assert 'retained@example.test' in capsys.readouterr().out
    client.update_event.assert_not_called()
    args.yes = True
    cli.cmd_cal_update(args)
    assert client.update_event.call_count == 1
    assert set(client.update_event.call_args.kwargs) == {'start_dt', 'end_dt', 'attendees'}


@pytest.mark.parametrize('overrides,reason', [({'IsOrganizer': False}, 'Only the organiser'),
    ({'Attendees': None}, 'Attendee data is unavailable'), ({'Type': 'SeriesMaster'}, 'whole series'),
    ({'IsCancelled': True}, 'already cancelled')])
def test_attendee_update_guards(client, overrides, reason):
    client.get_event.return_value = {**EVENT, **overrides}
    with pytest.raises(ValueError, match=reason):
        mcp.cal_update(EVENT['Id'], add_attendee=['new@example.test'], confirm=True)
    client.update_event.assert_not_called()


@pytest.mark.parametrize('args,reason', [({'add_attendee': ['invalid']}, 'email address'),
    ({'add_attendee': ['RETAINED@example.test']}, 'already an attendee'),
    ({'add_attendee': ['new@example.test'], 'remove_attendee': ['NEW@example.test']}, 'only once'),
    ({'remove_attendee': ['unknown@example.test']}, 'not an attendee')])
def test_invalid_attendee_changes_do_not_patch(client, args, reason):
    with pytest.raises(ValueError, match=reason):
        mcp.cal_update(EVENT['Id'], **args, confirm=True)
    client.update_event.assert_not_called()


def test_calendar_client_one_patch_with_attendees_times_and_etag():
    client = OutlookClient(Mock())
    client._request = Mock(return_value=Mock(content=b''))
    client.update_event('event/id', start_dt='start', end_dt='end', attendees=[], if_match='etag')
    request = client._request.call_args
    assert request.args == ('PATCH', '/me/events/event%2Fid')
    assert set(request.kwargs['json_body']) == {'Start', 'End', 'Attendees'}
    assert request.kwargs['json_body']['Attendees'] == []
    assert request.kwargs['extra_headers'] == {'If-Match': 'etag'}
    assert request.kwargs['max_retries'] == 0
