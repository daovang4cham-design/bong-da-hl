"""Vietnam time helpers. Asia/Saigon is UTC+7 and has no daylight saving."""
from datetime import datetime, time, timedelta, timezone

try:
    from zoneinfo import ZoneInfo
    VN = ZoneInfo('Asia/Saigon')
except Exception:  # pragma: no cover
    VN = timezone(timedelta(hours=7))

WEEKDAY = ['thứ Hai', 'thứ Ba', 'thứ Tư', 'thứ Năm', 'thứ Sáu', 'thứ Bảy', 'Chủ nhật']


def now_vn(moment=None):
    moment = moment or datetime.now(timezone.utc)
    if moment.tzinfo is None:
        moment = moment.replace(tzinfo=timezone.utc)
    return moment.astimezone(VN)


def window_bounds(moment=None):
    """Return (now in Vietnam, 22:00 Vietnam time on the next calendar day)."""
    current = now_vn(moment)
    tomorrow = (current + timedelta(days=1)).date()
    end = datetime.combine(tomorrow, time(22, 0), tzinfo=VN)
    return current, end


def kickoff_vn_from_utc(utc_text):
    """Accept 'YYYY-MM-DD HH:MM' or 'YYYY-MM-DDTHH:MM'."""
    text = utc_text[:16].replace('T', ' ')
    utc = datetime.strptime(text, '%Y-%m-%d %H:%M').replace(tzinfo=timezone.utc)
    return utc.astimezone(VN)


def vn_phrase(moment):
    local = moment.astimezone(VN) if moment.tzinfo else kickoff_vn_from_utc(moment.strftime('%Y-%m-%d %H:%M'))
    return f"{local.strftime('%H:%M')} {WEEKDAY[local.weekday()]} {local.strftime('%d/%m/%Y')}"


def vn_number(value, digits=1):
    return f'{value:.{digits}f}'.replace('.', ',')
