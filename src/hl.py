"""Live Hyperliquid HIP-4 football markets. Read-only public info endpoint."""
import logging
from datetime import datetime, timedelta, timezone

from src.http_util import request_json, session
from src.names import club_rank

log = logging.getLogger(__name__)
INFO_URL = 'https://api.hyperliquid.xyz/info'


def _post(body, sess):
    return request_json('POST', INFO_URL, sess=sess, json=body, retries=6, timeout=20)


def _book(coin, sess):
    payload = _post({'type': 'l2Book', 'coin': coin}, sess) or {}
    levels = payload.get('levels') or [[], []]
    bids = levels[0] if len(levels) > 0 else []
    asks = levels[1] if len(levels) > 1 else []

    def top(rows):
        if not rows:
            return None
        try:
            return float(rows[0]['px'])
        except (KeyError, TypeError, ValueError):
            return None

    def depth(rows):
        total = 0.0
        for row in rows[:5]:
            try:
                total += float(row['sz'])
            except (KeyError, TypeError, ValueError):
                continue
        return total

    return top(bids), top(asks), depth(asks), depth(bids)


def _description_map(text):
    out = {}
    for part in (text or '').split('|'):
        if ':' in part:
            key, value = part.split(':', 1)
            out[key] = value
    return out


def _leg_name(outcome):
    description = outcome.get('description') or ''
    if description.startswith('participant:'):
        return description.split(':', 1)[1]
    name = outcome.get('name') or ''
    if 'Draw' in name:
        return 'Hòa'
    return name or description or 'Kết quả'


def fetch_markets(now_utc=None, end_utc=None, sess=None):
    """Football markets kicking off in (now, end], with Yes and No books.

    Outcome order on HIP-4 sports questions is home, draw, away.
    """
    sess = sess or session()
    now_utc = now_utc or datetime.now(timezone.utc).replace(tzinfo=None)
    if now_utc.tzinfo is not None:
        now_utc = now_utc.astimezone(timezone.utc).replace(tzinfo=None)
    if end_utc is None:
        end_utc = now_utc + timedelta(hours=36)
    if end_utc.tzinfo is not None:
        end_utc = end_utc.astimezone(timezone.utc).replace(tzinfo=None)
    meta = _post({'type': 'outcomeMeta'}, sess)
    if not meta or 'questions' not in meta:
        raise RuntimeError('Hyperliquid không trả về danh sách thị trường')
    outcomes = {item['outcome']: item for item in meta.get('outcomes') or []}
    fetched = now_utc.strftime('%Y-%m-%d %H:%M:%S')
    markets = []
    for question in meta['questions']:
        if question.get('name') != 'template:sportsContestResult':
            continue
        fields = _description_map(question.get('description'))
        if (fields.get('sport') or 'Soccer').lower() not in ('soccer', 'football'):
            continue
        try:
            start = datetime.strptime(fields['scheduledStart'], '%Y%m%d-%H%M')
        except (KeyError, ValueError):
            log.warning('bỏ thị trường thiếu giờ: %s', question.get('question'))
            continue
        if not (now_utc < start <= end_utc):
            continue
        legs = []
        try:
            for outcome_id in question.get('namedOutcomes') or []:
                outcome = outcomes.get(outcome_id) or {}
                bid, ask, ask_depth, bid_depth = _book(f'#{outcome_id * 10}', sess)
                no_bid, no_ask, no_depth, _no_bid_depth = _book(f'#{outcome_id * 10 + 1}', sess)
                legs.append({
                    'outcome': outcome_id,
                    'name': _leg_name(outcome),
                    'desc': outcome.get('description') or '',
                    'bid': bid,
                    'ask': ask,
                    'ask_depth5': ask_depth,
                    'bid_depth5': bid_depth,
                    'no_bid': no_bid,
                    'no_ask': no_ask,
                    'no_depth5': no_depth,
                })
        except Exception as exc:
            log.warning('không lấy được giá %s – %s: %s', fields.get('participantA'), fields.get('participantB'), exc)
            continue
        if len(legs) < 3:
            log.warning('thiếu cửa kết quả: %s – %s', fields.get('participantA'), fields.get('participantB'))
            continue
        markets.append({
            'question': question.get('question'),
            'comp': fields.get('competition') or '',
            'stage': fields.get('stage') or '',
            'A': fields.get('participantA') or legs[0]['name'],
            'B': fields.get('participantB') or legs[2]['name'],
            'start_utc': start.strftime('%Y-%m-%d %H:%M:%S'),
            'start_vn': (start + timedelta(hours=7)).strftime('%Y-%m-%d %H:%M:%S'),
            'legs': legs,
            'fetched': fetched,
        })
    markets.sort(key=lambda market: (club_rank(market['A'], market['B']), market['start_utc']))
    log.info('Hyperliquid: %s trận trong khung giờ', len(markets))
    return markets


def in_price_band(ask):
    if ask is None:
        return False
    price = round(float(ask), 5)
    return 0.40 <= price <= 0.60


def qualifies(market):
    """At least one team-win Yes ask is inside [0.40, 0.60]. Draw is ignored."""
    legs = market.get('legs') or []
    if len(legs) < 3:
        return False
    return in_price_band(legs[0].get('ask')) or in_price_band(legs[2].get('ask'))


def select_markets(markets, limit=None):
    chosen = [market for market in markets if qualifies(market)]
    chosen.sort(key=lambda market: (club_rank(market['A'], market['B']), market['start_utc']))
    if limit is not None:
        return chosen[:limit]
    return chosen
