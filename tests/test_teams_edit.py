from argparse import Namespace
from contextlib import nullcontext
from unittest.mock import Mock

import pytest

from outlook_draft.commands import teams as cli
from outlook_draft.mcp import sending, server
from outlook_draft.outlook_client import OutlookClient
from outlook_draft.safety import SafetyError, policy

CHAT = '19:abc@thread.v2'
MESSAGE = '1791234567890'
BODY = {'contentType': 'text', 'content': 'Original content'}


@pytest.fixture
def client(monkeypatch):
    client = Mock()
    client.get_current_user.return_value = {'id': 'my-id'}
    client.get_teams_message.return_value = {
        'id': MESSAGE, 'chatId': CHAT, 'from': {'user': {'id': 'MY-ID'}},
        'messageType': 'message', 'body': BODY,
    }
    monkeypatch.setattr(sending, 'graph_client', lambda: nullcontext(client))
    monkeypatch.setattr(cli.runtime, 'get_graph_client', lambda: client)
    monkeypatch.setattr(cli, '_resolve_teams_chat_id', lambda _args, ref: CHAT if ref == '1' else ref)
    return client


def test_teams_edit_preview_and_confirm_html(client):
    new = '<strong>New content</strong>'
    preview = sending.teams_edit(CHAT, MESSAGE, new, html=True)
    assert preview['oldBody'] == BODY
    assert preview['newBody'] == {'contentType': 'html', 'content': new}
    assert not preview['confirmed'] and not preview['edited']
    client.update_teams_message.assert_not_called()
    result = sending.teams_edit(CHAT, MESSAGE, new, html=True, confirm=True)
    assert result['edited'] and result['confirmed']
    client.update_teams_message.assert_called_once_with(CHAT, MESSAGE, new, content_type='html')
    assert client.get_teams_message.call_count == 2


def test_cli_resolves_chat_and_previews_both_bodies(client, capsys):
    args = Namespace(chat_id='1', message_id=MESSAGE, content='Replacement', html=False,
                     yes=False, json=False, no_spinner=True)
    cli.cmd_teams_edit(args)
    preview = capsys.readouterr().out
    assert 'Original content' in preview and 'Replacement' in preview
    client.update_teams_message.assert_not_called()
    args.yes = True
    cli.cmd_teams_edit(args)
    client.update_teams_message.assert_called_once_with(CHAT, MESSAGE, 'Replacement', content_type='text')


@pytest.mark.parametrize('overrides,reason', [({'from': {'user': {'id': 'another-id'}}}, 'signed-in user'),
    ({'from': {'application': {'id': 'bot'}}}, 'signed-in user'), ({'from': None}, 'signed-in user'),
    ({'id': 'other-message'}, 'different chat or message'), ({'chatId': 'other-chat'}, 'different chat or message'),
    ({'deletedDateTime': 'yesterday'}, 'deleted or system'), ({'messageType': 'systemEventMessage'}, 'deleted or system'),
    ({'mentions': [{'id': 0}]}, 'without attachments'), ({'attachments': [{'id': 'a'}]}, 'without attachments')])
def test_refuses_non_owned_or_unsupported_messages(client, overrides, reason):
    client.get_teams_message.return_value.update(overrides)
    with pytest.raises(ValueError, match=reason):
        sending.teams_edit(CHAT, MESSAGE, 'Replacement', confirm=True)
    client.update_teams_message.assert_not_called()


@pytest.mark.parametrize('content,html,reason', [('  ', False, 'must not be empty'),
    ('😀' * 5010, False, 'client limit'), ('<at id="1">Guest</at>', True, 'must not contain')])
def test_content_guard_runs_before_reads(client, content, html, reason):
    with pytest.raises(ValueError, match=reason):
        sending.teams_edit(CHAT, MESSAGE, content, html=html, confirm=True)
    client.get_teams_message.assert_not_called()


@pytest.mark.parametrize('flag', ['readonly', 'no_send'])
def test_policy_blocks_confirmation_and_hides_mcp_tool(client, flag):
    with policy(**{flag: True}):
        assert not server._tool_enabled('teams_edit')
        with pytest.raises(SafetyError):
            sending.teams_edit(CHAT, MESSAGE, 'Replacement', confirm=True)
    client.get_teams_message.assert_not_called()
    client.update_teams_message.assert_not_called()


def test_graph_patch_body_only_no_retry():
    client = OutlookClient(Mock())
    client._request = Mock()
    assert client.update_teams_message(CHAT, MESSAGE, '<b>Hello</b>', content_type='html') is None
    request = client._request.call_args
    assert request.args == ('PATCH', f'/chats/19%3Aabc%40thread.v2/messages/{MESSAGE}')
    assert request.kwargs == {'json_body': {'body': {'contentType': 'html', 'content': '<b>Hello</b>'}}, 'max_retries': 0}
