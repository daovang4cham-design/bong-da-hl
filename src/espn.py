"""ESPN public standings, used only as a cross-check of the league table."""
import logging

from src.http_util import FetchError, request_json, session
from src.names import same_team

log = logging.getLogger(__name__)


def standings(slug, sess=None):
    if not slug:
        return []
    url = f'https://site.api.espn.com/apis/v2/sports/soccer/{slug}/standings'
    try:
        payload = request_json('GET', url, sess=sess or session(), retries=3, timeout=25)
    except FetchError as exc:
        log.warning('ESPN không có bảng %s: %s', slug, exc)
        return []
    rows = []
    for child in payload.get('children') or []:
        entries = ((child.get('standings') or {}).get('entries')) or []
        for entry in entries:
            stats = {item.get('name'): item.get('value') for item in entry.get('stats') or []}
            team = entry.get('team') or {}
            rows.append({
                'name': team.get('displayName') or team.get('name') or '',
                'rank': stats.get('rank'),
                'points': stats.get('points'),
                'played': stats.get('gamesPlayed'),
                'wins': stats.get('wins'),
                'draws': stats.get('ties'),
                'losses': stats.get('losses'),
            })
    return rows


def find_team(rows, name):
    for row in rows:
        if same_team(row.get('name') or '', name):
            return row
    return None
