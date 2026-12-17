"""Model v2: Poisson goals from season xG and the last six league matches.

The arithmetic matches the checked daily calculator: 50/50 xG blend, home advantage
0.25, points-per-game prior k=0.2, absence cap 0.3, scorelines 0-0 through 10-10.
"""
import json
import math
from pathlib import Path

from src.excel.xlsx_v2 import conf_of_gap, largest_remainder

ROOT = Path(__file__).resolve().parents[1]
CONFIG_PATH = ROOT / 'data' / 'model-config.json'

TOP5_LEAGUE_IDS = {47, 87, 55, 54, 53}


def load_config(path=None):
    return json.loads(Path(path or CONFIG_PATH).read_text(encoding='utf-8'))


def pois(lam, goals):
    return math.exp(-lam) * lam ** goals / math.factorial(goals)


def rates_from_xg(season_for, season_against, played, last6):
    """last6 is a list of (xG for, xG against) for the team, oldest to newest."""
    if played <= 0:
        raise ValueError('played must be positive')
    season_for_pg = season_for / played
    season_against_pg = season_against / played
    sample = list(last6[-6:])
    if not sample:
        sample = [(season_for_pg, season_against_pg)]
    while len(sample) < 6:
        sample.append((season_for_pg, season_against_pg))
    last_for = sum(item[0] for item in sample) / 6
    last_against = sum(item[1] for item in sample) / 6
    return {
        'sf': season_for_pg,
        'sa': season_against_pg,
        'lf': last_for,
        'la': last_against,
        'n6': min(6, len(last6)) if last6 else 0,
        'att': (season_for_pg + last_for) / 2,
        'dfn': (season_against_pg + last_against) / 2,
    }


def outcome_probs(lambda_home, lambda_away):
    home = draw = away = 0.0
    for goals_home in range(11):
        for goals_away in range(11):
            probability = pois(lambda_home, goals_home) * pois(lambda_away, goals_away)
            if goals_home > goals_away:
                home += probability
            elif goals_home == goals_away:
                draw += probability
            else:
                away += probability
    total = home + draw + away
    return [home / total, draw / total, away / total]


def gap_and_pick(probs):
    order = sorted(range(3), key=lambda index: -probs[index])
    gap = (probs[order[0]] - probs[order[1]]) * 100
    return gap, order[0], conf_of_gap(gap)


def clip_adjustment(home_adj, away_adj, cap):
    home_adj = max(-0.15, min(0.05, home_adj))
    away_adj = max(-0.15, min(0.05, away_adj))
    total = abs(home_adj) + abs(away_adj)
    if total > cap and total > 0:
        scale = cap / total
        home_adj *= scale
        away_adj *= scale
    return home_adj, away_adj


def predict(home_rates, away_rates, *, ppg_home, ppg_away, config=None, home_adv=None,
            home_adj=0.0, away_adj=0.0, adj_note='', ppg_enabled=True,
            home_scale=(1.0, 1.0), away_scale=(1.0, 1.0)):
    """Return the model record used by the workbook.

    home_scale / away_scale are (attack multiplier, defence-against multiplier),
    used for the documented lower-division cup adjustment.
    """
    config = config or load_config()
    cap = config['absence_fatigue_adj_max_total_goals']
    adv = config['home_adv_goals'] if home_adv is None else home_adv
    k = config['ppg_prior']['k']
    att_h = home_rates['att'] * home_scale[0]
    def_h = home_rates['dfn'] * home_scale[1]
    att_a = away_rates['att'] * away_scale[0]
    def_a = away_rates['dfn'] * away_scale[1]
    ppg_shift = ((ppg_home - ppg_away) * k / 2) if ppg_enabled else 0.0
    home_adj, away_adj = clip_adjustment(home_adj, away_adj, cap)
    lambda_home = (att_h + def_a) / 2 + adv / 2 + ppg_shift / 2 + home_adj
    lambda_away = (att_a + def_h) / 2 - adv / 2 - ppg_shift / 2 + away_adj
    probs = outcome_probs(lambda_home, lambda_away)
    gap, pick, conf = gap_and_pick(probs)
    return {
        'hadv': adv,
        'hadv_note': '',
        'h': home_rates,
        'a': away_rates,
        'att': {'attH': att_h, 'defH': def_h, 'attA': att_a, 'defA': def_a},
        'ppgH': ppg_home,
        'ppgA': ppg_away,
        'ppg_shift': ppg_shift,
        'adj': [home_adj, away_adj, adj_note or 'Không trừ thêm bàn.'],
        'lh': lambda_home,
        'la': lambda_away,
        'model': probs,
        'disp': largest_remainder(probs),
        'pick': pick,
        'gap': gap,
        'conf': conf,
    }
