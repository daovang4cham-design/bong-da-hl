"""Telegram delivery. Tokens are read from the environment and never logged."""
import logging
import os

import requests

log = logging.getLogger(__name__)

FOOTER = 'Đây là phân tích, không phải cam kết thắng. Đội hình chính thức thường có khoảng 1 tiếng trước giờ đá.'
API = 'https://api.telegram.org/bot{token}/{method}'


def credentials():
    token = (os.environ.get('TELEGRAM_BOT_TOKEN') or '').strip()
    chat = (os.environ.get('TELEGRAM_CHAT_ID') or '').strip()
    if token and chat:
        return token, chat
    return None


def _chunks(text, limit=3900):
    if len(text) <= limit:
        return [text]
    parts = []
    current = ''
    for line in text.split('\n'):
        piece = line if not current else current + '\n' + line
        if len(piece) <= limit:
            current = piece
            continue
        if current:
            parts.append(current)
        current = line[:limit]
    if current:
        parts.append(current)
    return parts


def deliver(text, document=None, dry_run=False, session=None):
    """Send a message and, when a verified workbook exists, the file.

    Missing credentials or dry-run prints the message and does not call Telegram.
    """
    if FOOTER not in text:
        text = text.rstrip() + '\n\n' + FOOTER
    creds = credentials()
    if dry_run or not creds:
        reason = 'dry-run' if dry_run else 'thiếu TELEGRAM_BOT_TOKEN hoặc TELEGRAM_CHAT_ID'
        print(text)
        if document:
            print(f'Đính kèm (không gửi): {document}')
        print(f'TELEGRAM: bỏ qua ({reason})')
        return {'sent': False, 'reason': reason}
    token, chat = creds
    http = session or requests
    for part in _chunks(text):
        response = http.post(API.format(token=token, method='sendMessage'), json={'chat_id': chat, 'text': part}, timeout=30)
        if response.status_code != 200:
            raise RuntimeError(f'Telegram sendMessage lỗi HTTP {response.status_code}')
    if document:
        caption = FOOTER if len(FOOTER) <= 1000 else FOOTER[:1000]
        with open(document, 'rb') as handle:
            response = http.post(
                API.format(token=token, method='sendDocument'),
                data={'chat_id': chat, 'caption': caption},
                files={'document': handle},
                timeout=60,
            )
        if response.status_code != 200:
            raise RuntimeError(f'Telegram sendDocument lỗi HTTP {response.status_code}')
    log.info('đã gửi Telegram')
    return {'sent': True}
