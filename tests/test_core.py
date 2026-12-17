"""Baseline tallies, price filter, gap bands, No-leg math, combo rule, settlement, idempotency."""
import csv
from pathlib import Path

import pytest

from src.analyze import _absence, _stage_vi
from src.combo import calibrate_leg, load_bins, price_after_fees, select_combo
from src.excel.form_rows import check_form_row_v2, team_form_rows_v2
from src.excel.xlsx_v2 import conf_of_gap, no_option
from src.fotmob import regular_time_score
from src.hl import in_price_band, qualifies, select_markets
from src.names import club_rank, same_team
from src.paperlog import apply_score, read_csv, result_from_score, upsert

ROOT = Path(__file__).resolve().parents[1]
PAPER = ROOT / 'data' / 'paper-log.csv'


def test_baseline_tallies():
    rows = list(csv.DictReader(PAPER.open(encoding='utf-8')))
    settled = [row for row in rows if row['correct'] in ('0', '1')]
    assert len(settled) == 54
    assert sum(row['correct'] == '1' for row in settled) == 24
    assert sum(row['no_correct'] == '1' for row in settled) == 45
    assert sum(row['no_correct'] in ('0', '1') for row in settled) == 54

    def band(name):
        group = [row for row in settled if row['confidence'] == name]
        return sum(row['correct'] == '1' for row in group), len(group)

    assert band('cao') == (11, 25)
    assert band('trung bình') == (9, 13)
    assert band('thấp / khó đoán') == (4, 16)


def test_price_band_is_inclusive_and_ignores_the_draw():
    assert in_price_band(0.40)
    assert in_price_band(0.60)
    assert not in_price_band(0.3999)
    assert not in_price_band(0.6001)
    assert not qualifies({'legs': [{'ask': 0.39}, {'ask': 0.50}, {'ask': 0.61}]})
    assert qualifies({'legs': [{'ask': 0.40}, {'ask': 0.10}, {'ask': 0.90}]})
    assert qualifies({'legs': [{'ask': 0.10}, {'ask': 0.20}, {'ask': 0.60}]})


def test_big_clubs_sort_first():
    markets = [
        {'A': 'Fleetwood Town', 'B': 'Everton', 'start_utc': '2026-12-17 18:00:00',
         'legs': [{'ask': 0.45}, {'ask': 0.20}, {'ask': 0.50}]},
        {'A': 'Real Madrid', 'B': 'Osasuna', 'start_utc': '2026-12-17 21:00:00',
         'legs': [{'ask': 0.55}, {'ask': 0.25}, {'ask': 0.22}]},
        {'A': 'Leeds United', 'B': 'Fulham', 'start_utc': '2026-12-17 15:00:00',
         'legs': [{'ask': 0.70}, {'ask': 0.20}, {'ask': 0.15}]},
    ]
    chosen = select_markets(markets)
    assert [item['A'] for item in chosen] == ['Real Madrid', 'Fleetwood Town']
    assert club_rank('Real Madrid', 'Getafe') < club_rank('Fleetwood Town', 'Everton')


def test_gap_bands_match_the_published_cuts():
    assert conf_of_gap(15) == 'cao'
    assert conf_of_gap(15.0) == 'cao'
    assert conf_of_gap(14.99) == 'trung bình'
    assert conf_of_gap(8) == 'trung bình'
    assert conf_of_gap(7.99) == 'thấp / khó đoán'


def test_no_weaker_team_uses_rounded_complement():
    model = {'model': [0.455, 0.246, 0.299], 'disp': [0.455, 0.246, 0.299], 'gap': 15.6, 'pick': 0}
    legs = [{'no_ask': 0.40}, {'no_ask': 0.70}, {'no_ask': 0.79744}]
    option = no_option(model, 'Napoli', 'Fiorentina', legs, None)
    assert option['team'] == 'Fiorentina'
    assert option['weak'] == 2
    assert option['prob'] == pytest.approx(0.701)
    assert abs(option['prob'] - (model['disp'][1] + model['disp'][0])) < 1e-9
    tied = {'model': [0.40, 0.20, 0.40], 'disp': [0.400, 0.200, 0.400], 'gap': 0, 'pick': 0}
    away = no_option(tied, 'Nhà', 'Khách', [{'no_ask': 0.5}, {}, {'no_ask': 0.5}], None)
    assert away['team'] == 'Khách'


def test_combo_judges_calibrated_total_not_one_cheap_leg():
    bins = load_bins()
    cheap = {'mid': 1, 'leg': 'No Nho', 'kind': 'No', 'team_win': 0.20, 'prob': 0.85, 'ask': 0.15, 'open': True}
    drag = {'mid': 2, 'leg': 'Yes Yeu', 'kind': 'Yes', 'team_win': 0.22, 'prob': 0.22, 'ask': 0.70, 'open': True}
    assert select_combo([cheap]) is None
    product = calibrate_leg('No', 0.20, bins) * calibrate_leg('Yes', 0.22, bins)
    effective = price_after_fees(0.15 * 0.70)
    picked = select_combo([cheap, drag])
    if product - effective >= 0.03:
        assert picked is not None
        assert picked['p'] == pytest.approx(product)
    else:
        assert picked is None
    left = {'mid': 3, 'leg': 'No A', 'kind': 'No', 'team_win': 0.25, 'prob': 0.80, 'ask': 0.55, 'open': True}
    right = {'mid': 4, 'leg': 'No B', 'kind': 'No', 'team_win': 0.28, 'prob': 0.75, 'ask': 0.55, 'open': True}
    safe = calibrate_leg('No', 0.25, bins) * calibrate_leg('No', 0.28, bins)
    safe_price = price_after_fees(0.55 * 0.55)
    chosen = select_combo([left, right])
    if safe - safe_price >= 0.03:
        assert chosen is not None
        assert chosen['margin'] == pytest.approx(safe - safe_price)
        assert abs(chosen['p'] - (0.80 * 0.75)) > 1e-6 or chosen['p'] == pytest.approx(safe)
    else:
        assert chosen is None


def test_regular_time_score_ignores_penalties_and_extra_time():
    page = {
        'general': {'finished': True},
        'header': {'status': {'finished': True, 'scoreStr': '2 - 1', 'reason': {'shortKey': 'penalties_short', 'longKey': 'afterpenalties'}}},
        'content': {'matchFacts': {'events': {'events': [
            {'type': 'Goal', 'time': 24, 'isHome': False, 'isPenaltyShootoutEvent': False},
            {'type': 'Goal', 'time': 72, 'isHome': True, 'isPenaltyShootoutEvent': False},
            {'type': 'Goal', 'time': 105, 'isHome': True, 'isPenaltyShootoutEvent': False},
            {'type': 'PenaltyShootout', 'time': 121, 'isHome': False, 'isPenaltyShootoutEvent': True},
        ]}}},
    }
    assert regular_time_score(page) == '1-1'
    full = {
        'general': {'finished': True},
        'header': {'status': {'finished': True, 'scoreStr': '4 - 2', 'reason': {'shortKey': 'fulltime_short', 'longKey': 'finished'}}},
        'content': {'matchFacts': {'events': {'events': []}}},
    }
    assert regular_time_score(full) == '4-2'


def test_apply_score_sets_yes_and_no():
    row = {
        'match': 'Alpha – Beta', 'outcome': 'Alpha thắng', 'no_team': 'Beta',
        'score': '', 'result': '', 'correct': '', 'no_correct': '', 'reviewed': '',
    }
    updated = apply_score(row, '1-0', '2026-12-18')
    assert updated['result'] == 'Alpha thắng'
    assert updated['correct'] == '1'
    assert updated['no_correct'] == '1'
    assert result_from_score('Alpha – Beta', '1-1') == 'Hòa'
    lost = apply_score(row, '0-1', '2026-12-18')
    assert lost['correct'] == '0'
    assert lost['no_correct'] == '0'


def test_upsert_is_idempotent():
    base = [{'date': '2026-12-01', 'match': 'A – B', 'model_home': '0.5'}]
    new = [{'date': '2026-12-17', 'match': 'Alpha – Beta', 'model_home': '0.4'}]
    once = upsert(base, new)
    twice = upsert(once, new)
    assert twice == once
    assert sum(row['match'] == 'Alpha – Beta' for row in twice) == 1
    replaced = upsert(twice, [{'date': '2026-12-17', 'match': 'Alpha – Beta', 'model_home': '0.41'}])
    assert sum(row['match'] == 'Alpha – Beta' for row in replaced) == 1
    assert replaced[-1]['model_home'] == '0.41' or any(row['model_home'] == '0.41' for row in replaced)


def test_names_do_not_confuse_neighbours():
    assert same_team('AC Milan', 'Milan')
    assert same_team('Manchester City', 'Man City')
    assert same_team('Inter Milan', 'Inter')
    assert not same_team('Real Madrid', 'Real Sociedad')
    assert not same_team('Manchester City', 'Manchester United')
    assert same_team('AFC Bournemouth', 'Bournemouth')


def test_form_row_result_follows_the_team():
    data = {
        'home': {'name': 'Alpha'},
        'away': {'name': 'Beta'},
        'h_last6': [
            {'date': '2026-12-01', 'comp': 'League', 'home': 'Alpha', 'away': 'Gamma', 'score': '2-0'},
            {'date': '2026-12-08', 'comp': 'League', 'home': 'Delta', 'away': 'Alpha', 'score': '1-1', 'pen': True, 'res': 1},
        ],
    }
    rows = team_form_rows_v2(data, 'h')
    assert rows[0][5] == 'Thắng'
    assert rows[1][5] == 'Thắng (luân lưu)'
    assert check_form_row_v2(rows[0], 'Alpha') is None
    assert check_form_row_v2(rows[1], 'Alpha') is None
    bad = list(rows[0])
    bad[5] = 'Thua'
    assert check_form_row_v2(bad, 'Alpha')


def test_absence_text_stays_in_vietnamese():
    assert _stage_vi('Matchday 16') == 'vòng 16'
    assert _stage_vi('Quarter-finals') == 'tứ kết'
    _penalty, bits = _absence([{'name': 'Ajer', 'unavailability': {'type': 'injury', 'expectedReturn': 'Doubtful'}}])
    assert bits == ['Ajer chưa chắc']
    _penalty, dated = _absence([{'name': 'Wilson', 'unavailability': {'type': 'injury', 'expectedReturn': 'Late December 2026'}}])
    assert dated == ['Wilson (chấn thương, dự kiến trở lại cuối tháng 12/2026)']


def test_saved_log_still_reads():
    rows = read_csv(PAPER)
    assert len(rows) == 54
