"""Build one synthetic match on top of the real paper log and require ERRORS: 0."""
import csv
import json
import shutil
import subprocess
import sys
from pathlib import Path

from src.daypack import write_day
from src.excel.build_daily_v2 import build
from src.model import predict, rates_from_xg
from src.paperlog import FIELDS, make_pick_row, upsert, write_csv

ROOT = Path(__file__).resolve().parents[1]


def _rates(for_total, against_total, played=15):
    per_for = for_total / played
    per_against = against_total / played
    last6 = [(per_for, per_against)] * 6
    return rates_from_xg(for_total, against_total, played, last6)


def _fixture(home_id, home, away_id, away, score, when):
    return {
        'id': abs(hash((home, away, when))) % 10_000_000,
        'home': {'id': str(home_id), 'name': home},
        'away': {'id': str(away_id), 'name': away},
        'status': {'finished': True, 'utcTime': when, 'scoreStr': score, 'reason': {'shortKey': 'fulltime_short'}},
    }


def test_workbook_verifies_clean(tmp_path):
    home_rates = _rates(30, 15)
    away_rates = _rates(18, 24)
    model = predict(home_rates, away_rates, ppg_home=2.0, ppg_away=1.1)
    model['fm_id'] = 900001
    model['home'] = 'Alpha'
    model['away'] = 'Beta'
    legs = [
        {'outcome': 1, 'name': 'Alpha', 'desc': 'participant:Alpha', 'bid': 0.44, 'ask': 0.45,
         'ask_depth5': 100, 'bid_depth5': 80, 'no_bid': 0.54, 'no_ask': 0.55, 'no_depth5': 90},
        {'outcome': 2, 'name': 'Hòa', 'desc': '', 'bid': 0.25, 'ask': 0.27,
         'ask_depth5': 40, 'bid_depth5': 30, 'no_bid': 0.72, 'no_ask': 0.74, 'no_depth5': 50},
        {'outcome': 3, 'name': 'Beta', 'desc': 'participant:Beta', 'bid': 0.27, 'ask': 0.29,
         'ask_depth5': 60, 'bid_depth5': 40, 'no_bid': 0.70, 'no_ask': 0.72, 'no_depth5': 70},
    ]
    from src.excel.xlsx_v2 import no_option
    option = no_option(model, 'Alpha', 'Beta', legs, None)
    opponents = ['Gamma', 'Delta', 'Epsilon', 'Zeta', 'Eta', 'Theta', 'Iota', 'Kappa']
    home_form = []
    away_form = []
    for index, name in enumerate(opponents):
        home_form.append({
            'date': f'2026-08-{index + 1:02d}', 'comp': 'Premier League',
            'home': 'Alpha', 'away': name, 'score': '2-0',
        })
        away_form.append({
            'date': f'2026-08-{index + 1:02d}', 'comp': 'Premier League',
            'home': name, 'away': 'Beta', 'score': '1-0',
        })
    l6 = []
    for index, name in enumerate(opponents[:6]):
        l6.append({
            'id': 1000 + index, 'date': f'2026-09-{index + 1:02d}', 'opp': name, 'ha': 'H',
            'home': 'Alpha', 'away': name, 'score': '2-0', 'xgf': 2.0, 'xga': 1.0,
        })
    away_l6 = []
    for index, name in enumerate(opponents[:6]):
        away_l6.append({
            'id': 2000 + index, 'date': f'2026-09-{index + 1:02d}', 'opp': name, 'ha': 'A',
            'home': name, 'away': 'Beta', 'score': '1-0', 'xgf': 1.2, 'xga': 1.6,
        })
    league_matches = [
        _fixture(101, 'Alpha', 301, 'Gamma', '2 - 0', '2026-10-01T15:00:00Z'),
        _fixture(101, 'Alpha', 302, 'Delta', '1 - 0', '2026-10-08T15:00:00Z'),
        _fixture(101, 'Alpha', 303, 'Epsilon', '3 - 1', '2026-10-15T15:00:00Z'),
        _fixture(401, 'Gamma', 202, 'Beta', '0 - 1', '2026-10-01T15:00:00Z'),
        _fixture(402, 'Delta', 202, 'Beta', '1 - 1', '2026-10-08T15:00:00Z'),
        _fixture(403, 'Epsilon', 202, 'Beta', '0 - 2', '2026-10-15T15:00:00Z'),
    ]
    league_page = {'fixtures': {'allMatches': league_matches}, 'table': []}
    table = {'pos': 1, 'pl': 15, 'w': 10, 'd': 3, 'l': 2, 'sc': '30-15', 'pts': 33}
    away_table = {'pos': 14, 'pl': 15, 'w': 4, 'd': 4, 'l': 7, 'sc': '18-24', 'pts': 16}
    venue_h = {'pos': 1, 'pl': 8, 'w': 6, 'd': 1, 'l': 1, 'sc': '16-6', 'pts': 19}
    venue_a = {'pos': 14, 'pl': 7, 'w': 1, 'd': 2, 'l': 4, 'sc': '6-12', 'pts': 5}
    data = {
        'fm_id': 900001,
        'comp': 'Premier League',
        'round': '16',
        'utc': '2026-12-17T20:00:00.000Z',
        'home': {'name': 'Alpha', 'id': '101'},
        'away': {'name': 'Beta', 'id': '202'},
        'h_table': table, 'a_table': away_table, 'h_venue': venue_h, 'a_venue': venue_a,
        'h_nteams': 20, 'a_nteams': 20,
        'h_l6lg': l6, 'a_l6lg': away_l6,
        'h_last6': home_form, 'a_last6': away_form,
        'h_form': '4-3-3', 'a_form': '4-4-2',
        'h_xi': ['A1', 'A2'], 'a_xi': ['B1', 'B2'],
        'h_coach': 'HLV Alpha', 'a_coach': 'HLV Beta',
        'h_out': [], 'a_out': [],
    }
    market = {
        'question': 1, 'comp': 'English Premier League', 'stage': 'Matchday 16',
        'A': 'Alpha', 'B': 'Beta', 'start_utc': '2026-12-17 20:00:00', 'start_vn': '2026-12-18 03:00:00',
        'legs': legs, 'fetched': '2026-12-17 03:00:00',
    }
    outside = {
        'question': 2, 'comp': 'EFL Cup', 'stage': 'Quarter-finals',
        'A': 'Fleetwood Town', 'B': 'Everton', 'start_utc': '2026-12-17 20:00:00',
        'start_vn': '2026-12-18 03:00:00',
        'legs': [
            {'ask': 0.08, 'bid': 0.07, 'no_ask': 0.93, 'no_bid': 0.92, 'ask_depth5': 1, 'bid_depth5': 1, 'no_depth5': 1, 'name': 'Fleetwood', 'desc': '', 'outcome': 9},
            {'ask': 0.16, 'bid': 0.15, 'no_ask': 0.85, 'no_bid': 0.84, 'ask_depth5': 1, 'bid_depth5': 1, 'no_depth5': 1, 'name': 'Hòa', 'desc': '', 'outcome': 10},
            {'ask': 0.76, 'bid': 0.75, 'no_ask': 0.25, 'no_bid': 0.24, 'ask_depth5': 1, 'bid_depth5': 1, 'no_depth5': 1, 'name': 'Everton', 'desc': '', 'outcome': 11},
        ],
        'fetched': '2026-12-17 03:00:00',
    }
    match_page = {
        'general': {'matchId': 900001, 'homeTeam': {'name': 'Alpha', 'id': 101}, 'awayTeam': {'name': 'Beta', 'id': 202},
                    'matchTimeUTCDate': '2026-12-17T20:00:00.000Z', 'leagueName': 'Premier League'},
        'header': {'status': {'finished': False}},
        'content': {
            'matchFacts': {'infoBox': {'Stadium': {'name': 'San Alpha', 'city': 'Ha Noi'}, 'Referee': {'text': 'Nguyen Van A'}},
                           'events': {'events': []}},
            'h2h': {'matches': []},
        },
    }
    team = lambda name: {'details': {'name': name, 'shortName': name}, 'fixtures': {'allFixtures': {'fixtures': []}}}
    bundle = {
        'mid': 900001,
        'market': market,
        'data': data,
        'model': model,
        'no': option,
        'content': {
            'short': ['Alpha', 'Beta'],
            'code': 'ALP-BET',
            'why': 'Alpha được chọn vì tạo nhiều cơ hội hơn và đứng cao hơn trên bảng.',
            'absent': 'Alpha: không thấy vắng ai. Beta: không thấy vắng ai.',
            'extra': ['Alpha thắng 8/8 trận gần nhất ở mọi giải; Beta thắng 0/8.'],
            'caveat': None,
            'xi': 'Chưa chốt đội hình. Đội hình chính thức thường có khoảng 1 tiếng trước giờ đá.',
            'vn': '03:00 thứ Sáu 18/12/2026 (Premier League)',
            'lg': 'Premier League – vòng 16',
            'squad_h': 'Không thấy cầu thủ vắng trên FotMob.',
            'squad_a': 'Không thấy cầu thủ vắng trên FotMob.',
            'fit': 'Hai đội nghỉ hơn 3 ngày.',
            'mot': 'Trận thuộc Premier League. Hyperliquid chỉ tính 90 phút cộng bù giờ.',
            'cards': 'chưa có dữ liệu',
            'home_league_key': 'EPL',
            'away_league_key': 'EPL',
            'match_league_key': 'EPL',
            'same_league': True,
            'sources': ['https://www.fotmob.com/match/900001', 'https://www.fotmob.com/leagues/47/overview/x'],
        },
        'match_page': match_page,
        'teams': {'101': team('Alpha'), '202': team('Beta')},
        'leagues': {'EPL': league_page},
    }
    work = tmp_path / 'run'
    day = write_day(work / 'day', [bundle], [market, outside], '22:00 thứ Bảy 19/12')
    paper = list(csv.DictReader((ROOT / 'data' / 'paper-log.csv').open(encoding='utf-8')))
    row = make_pick_row('2026-12-17', 'Alpha', 'Beta', model, legs, option)
    merged = upsert(paper, [row])
    log_path = work / 'paper-log.csv'
    combo_path = work / 'combo-log.csv'
    kick_path = work / 'kickoff-log.csv'
    write_csv(log_path, merged, FIELDS)
    shutil.copy(ROOT / 'data' / 'combo-log.csv', combo_path)
    shutil.copy(ROOT / 'data' / 'kickoff-log.csv', kick_path)
    xlsx = work / 'bong-da-2026-12-17.xlsx'
    build(day, '2026-12-17', xlsx, log_path, kick_path, combo_path, recalc=True)
    script = ROOT / 'src' / 'excel' / 'verify_daily_v2.py'
    proc = subprocess.run(
        [sys.executable, str(script), str(xlsx), '--log', str(log_path), '--combo', str(combo_path)],
        cwd=str(day),
        capture_output=True,
        text=True,
    )
    print(proc.stdout)
    print(proc.stderr)
    assert 'ERRORS: 0' in proc.stdout
    assert proc.returncode == 0
    # Building again with the same pick does not duplicate the paper row.
    again = upsert(merged, [row])
    assert sum(item['match'] == 'Alpha – Beta' and item['date'] == '2026-12-17' for item in again) == 1
    saved = json.loads((day / 'model.json').read_text(encoding='utf-8'))
    assert saved[0]['fm_id'] == 900001
