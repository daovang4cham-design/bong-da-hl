"""Telegram sendMessage / sendDocument stay behind the environment and dry-run."""
import requests

from src.run_evening import main as evening_main
from src.telegram_send import FOOTER, deliver


class _Response:
    status_code = 200


def test_dry_run_prints_and_does_not_call(monkeypatch, capsys):
    monkeypatch.setenv('TELEGRAM_BOT_TOKEN', 'secret-token')
    monkeypatch.setenv('TELEGRAM_CHAT_ID', '123')

    def fail(*_args, **_kwargs):
        raise AssertionError('Telegram was called during dry-run')

    monkeypatch.setattr(requests, 'post', fail)
    deliver('Bản tin thử', dry_run=True)
    printed = capsys.readouterr().out
    assert 'Bản tin thử' in printed
    assert FOOTER in printed
    assert 'bỏ qua' in printed


def test_missing_secrets_do_not_call(monkeypatch, capsys):
    monkeypatch.delenv('TELEGRAM_BOT_TOKEN', raising=False)
    monkeypatch.delenv('TELEGRAM_CHAT_ID', raising=False)
    calls = []
    monkeypatch.setattr(requests, 'post', lambda *_a, **_k: calls.append(1))
    result = deliver('Chỉ in ra', dry_run=False)
    assert result['sent'] is False
    assert calls == []
    assert 'Chỉ in ra' in capsys.readouterr().out


def test_evening_with_no_matches_is_silent(monkeypatch, capsys):
    monkeypatch.setattr('src.run_evening.read_csv', lambda _path: [])
    assert evening_main(['--dry-run']) == 0
    printed = capsys.readouterr().out
    assert 'Cập nhật tối' not in printed


def test_send_message_and_document(monkeypatch, tmp_path):
    monkeypatch.setenv('TELEGRAM_BOT_TOKEN', 'secret-token')
    monkeypatch.setenv('TELEGRAM_CHAT_ID', '99')
    calls = []

    def fake_post(url, **_kwargs):
        calls.append(url)
        assert 'secret-token' in url
        return _Response()

    monkeypatch.setattr(requests, 'post', fake_post)
    workbook = tmp_path / 'bong-da-2026-12-17.xlsx'
    workbook.write_bytes(b'PK\x03\x04')
    result = deliver('Bản tin có file', document=str(workbook), dry_run=False)
    assert result['sent'] is True
    assert any(url.endswith('/sendMessage') for url in calls)
    assert any(url.endswith('/sendDocument') for url in calls)
