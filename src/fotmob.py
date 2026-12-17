"""FotMob public pages (the JSON embedded in the HTML)."""
import json
import logging
import re
from pathlib import Path

from src.http_util import FetchError, request_text, session
from src.names import same_team

log = logging.getLogger(__name__)

# Competition text from Hyperliquid -> FotMob league id.
_COMPETITION_IDS = (
    ('efl cup', 133),
    ('carabao', 133),
    ('copa del rey', 138),
    ('coppa', 141),
    ('fa cup', 132),
    ('champions league', 42),
    ('europa league', 73),
    ('premier league', 47),
    ('la liga', 87),
    ('serie a', 55),
    ('bundesliga', 54),
    ('ligue 1', 53),
    ('eredivisie', 57),
    ('primeira', 61),
)

LEAGUE_META = {
    47: {'key': 'EPL', 'long': 'Premier League (Anh)', 'short': 'Premier League', 'espn': 'eng.1', 'top5': True},
    87: {'key': 'LaLiga', 'long': 'La Liga (Tây Ban Nha)', 'short': 'La Liga', 'espn': 'esp.1', 'top5': True},
    55: {'key': 'SerieA', 'long': 'Serie A (Ý)', 'short': 'Serie A', 'espn': 'ita.1', 'top5': True},
    54: {'key': 'Bundesliga', 'long': 'Bundesliga (Đức)', 'short': 'Bundesliga', 'espn': 'ger.1', 'top5': True},
    53: {'key': 'Ligue1', 'long': 'Ligue 1 (Pháp)', 'short': 'Ligue 1', 'espn': 'fra.1', 'top5': True},
    133: {'key': 'EFL', 'long': 'EFL Cup (Carabao Cup)', 'short': 'EFL Cup', 'espn': None, 'cup': True},
    138: {'key': 'CopaRey', 'long': 'Copa del Rey', 'short': 'Copa del Rey', 'espn': None, 'cup': True},
    141: {'key': 'Coppa', 'long': 'Coppa Italia', 'short': 'Coppa Italia', 'espn': None, 'cup': True},
    132: {'key': 'FACup', 'long': 'FA Cup', 'short': 'FA Cup', 'espn': None, 'cup': True},
    42: {'key': 'UCL', 'long': 'Champions League', 'short': 'Champions League', 'espn': 'uefa.champions', 'europe': True},
    73: {'key': 'UEL', 'long': 'Europa League', 'short': 'Europa League', 'espn': 'uefa.europa', 'europe': True},
    57: {'key': 'Eredivisie', 'long': 'Eredivisie (Hà Lan)', 'short': 'Eredivisie', 'espn': 'ned.1', 'top5': False},
    61: {'key': 'Primeira', 'long': 'Primeira Liga (Bồ Đào Nha)', 'short': 'Primeira Liga', 'espn': 'por.1', 'top5': False},
}


def competition_league_id(name):
    text = (name or '').lower()
    if '2. bundesliga' in text or 'bundesliga 2' in text or '2nd bundesliga' in text:
        return None
    for needle, league_id in _COMPETITION_IDS:
        if needle in text:
            return league_id
    return None


class FotMob:
    def __init__(self, cache_dir=None, sess=None):
        self.cache_dir = Path(cache_dir) if cache_dir else None
        if self.cache_dir:
            self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.sess = sess or session()
        self._mem = {}

    def page(self, url):
        if url in self._mem:
            return self._mem[url]
        cache_path = None
        if self.cache_dir:
            cache_path = self.cache_dir / f'{abs(hash(url))}.json'
            if cache_path.exists():
                data = json.loads(cache_path.read_text(encoding='utf-8'))
                self._mem[url] = data
                return data
        html = request_text(url, sess=self.sess)
        match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
        if not match:
            raise FetchError(f'FotMob không có dữ liệu: {url}')
        data = json.loads(match.group(1))['props']['pageProps']
        self._mem[url] = data
        if cache_path:
            cache_path.write_text(json.dumps(data), encoding='utf-8')
        return data

    def league(self, league_id):
        return self.page(f'https://www.fotmob.com/leagues/{league_id}/overview/x')

    def match(self, match_id):
        return self.page(f'https://www.fotmob.com/match/{match_id}')

    def team(self, team_id):
        page = self.page(f'https://www.fotmob.com/teams/{team_id}/overview/x')
        if 'fallback' in page and f'team-{team_id}' in page['fallback']:
            return page['fallback'][f'team-{team_id}']
        return page


def fixtures_of(league_page):
    return ((league_page or {}).get('fixtures') or {}).get('allMatches') or []


def parse_utc(text):
    return (text or '')[:16]


def find_fixture(fixtures, home, away, start_utc):
    """Match a Hyperliquid kickoff to a FotMob fixture. Times are UTC to the minute."""
    target = start_utc[:16].replace('T', ' ')
    for fixture in fixtures:
        home_name = (fixture.get('home') or {}).get('name') or ''
        away_name = (fixture.get('away') or {}).get('name') or ''
        if not (same_team(home_name, home) and same_team(away_name, away)):
            continue
        stamp = parse_utc((fixture.get('status') or {}).get('utcTime')).replace('T', ' ')
        if stamp == target:
            return fixture
    return None


def xg_pair(match_page):
    """Return (home xG, away xG) from the full-match stats block, or (None, None)."""
    try:
        groups = match_page['content']['stats']['Periods']['All']['stats']
    except (KeyError, TypeError):
        return None, None
    for group in groups:
        for stat in group.get('stats') or []:
            if stat.get('key') != 'expected_goals':
                continue
            values = stat.get('stats')
            if not values or any(value is None for value in values):
                continue
            try:
                return float(values[0]), float(values[1])
            except (TypeError, ValueError):
                continue
    return None, None


def regular_time_score(match_page):
    """90-minute score. Extra time and penalties do not change it.

    A full-time FotMob scoreStr is already the 90-minute score. After extra time or
    penalties, goals with a minute above 90 and shootout events are left out.
    """
    header = (match_page or {}).get('header') or {}
    status = header.get('status') or {}
    if not status.get('finished') and not (match_page.get('general') or {}).get('finished'):
        return None
    reason = status.get('reason') or {}
    short = reason.get('shortKey') or ''
    long = reason.get('longKey') or ''
    try:
        events = match_page['content']['matchFacts']['events']['events']
    except (KeyError, TypeError):
        events = []
    went_beyond = short in ('penalties_short', 'aet_short', 'extratime_short') or 'penalt' in long or 'extratime' in long or 'aet' in long
    if went_beyond and events:
        home = away = 0
        counted = False
        for event in events:
            if event.get('type') != 'Goal' or event.get('isPenaltyShootoutEvent'):
                continue
            minute = event.get('time') or 0
            try:
                minute = int(minute)
            except (TypeError, ValueError):
                minute = 0
            if minute > 90:
                continue
            counted = True
            if event.get('isHome'):
                home += 1
            else:
                away += 1
        if counted or any(event.get('type') == 'Goal' for event in events):
            return f'{home}-{away}'
    score = (status.get('scoreStr') or '').replace(' ', '')
    if not score or '-' not in score:
        return None
    left, right = score.split('-', 1)
    try:
        return f'{int(left)}-{int(right)}'
    except ValueError:
        return None


def table_side(league_page, team_id, which):
    table = (((league_page or {}).get('table') or [{}])[0].get('data') or {}).get('table') or {}
    rows = table.get(which) or []
    for row in rows:
        if str(row.get('id')) == str(team_id):
            return row
    return None


def season_xg(league_page, team_id):
    table = (((league_page or {}).get('table') or [{}])[0].get('data') or {}).get('table') or {}
    for row in table.get('xg') or []:
        if str(row.get('id')) == str(team_id):
            try:
                return float(row['xg']), float(row['xgConceded']), int(row['played'])
            except (KeyError, TypeError, ValueError):
                return None
    return None
