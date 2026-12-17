"""Totalis combo check.

A combo is one ticket of 2 or 3 legs from different matches. The win probability is the
product of the calibrated leg probabilities. That product is compared with the payout
implied by the Hyperliquid asks after Totalis fees. A single cheap leg is never a reason
to propose the ticket.
"""
import json
import math
from itertools import combinations
from pathlib import Path

from src.excel.xlsx_v2 import combo_gross_needed, combo_net_multiple

ROOT = Path(__file__).resolve().parents[1]
CALIB_PATH = ROOT / 'data' / 'calib_bins.json'
MIN_MARGIN = 0.03


def load_bins(path=None):
    payload = json.loads(Path(path or CALIB_PATH).read_text(encoding='utf-8'))
    bins = [row for row in payload['bins'] if row.get('n', 0) > 0 and 'iso' in row and 'model' in row]
    bins.sort(key=lambda row: row['model'])
    if len(bins) < 2:
        raise ValueError('calib_bins.json has no usable bins')
    return bins


def interp(probability, bins, key='iso'):
    """Linear interpolation on bin model-means, same as the 348-match calibration."""
    xs = [row['model'] for row in bins]
    ys = [row[key] for row in bins]
    if probability <= xs[0]:
        return ys[0]
    if probability >= xs[-1]:
        return ys[-1]
    for index in range(len(xs) - 1):
        if xs[index] <= probability <= xs[index + 1]:
            span = xs[index + 1] - xs[index]
            if span <= 0:
                return ys[index]
            weight = (probability - xs[index]) / span
            return ys[index] + weight * (ys[index + 1] - ys[index])
    return ys[-1]


def calibrate_leg(kind, team_win, bins):
    """kind 'Yes' calibrates that team's win chance; 'No' calibrates one minus it."""
    calibrated = interp(team_win, bins, 'iso')
    probability = calibrated if kind == 'Yes' else 1 - calibrated
    return min(max(probability, 1e-6), 1 - 1e-6)


def price_after_fees(fair_price):
    """Implied break-even probability of a combo bought at the product of asks."""
    if fair_price <= 0:
        return None
    net_multiple = combo_net_multiple(1 / fair_price)
    if net_multiple <= 0:
        return None
    return 1 / net_multiple


def select_combo(legs, bins=None, min_margin=MIN_MARGIN):
    """Pick at most one combo.

    Each leg dict needs: mid, leg, kind ('Yes' or 'No'), team_win (display probability
    that the referenced team wins), prob (raw leg probability), ask, open (bool).
    """
    bins = bins if bins is not None else load_bins()
    usable = []
    for leg in legs:
        if not leg.get('open', True):
            continue
        if leg.get('ask') is None or leg['ask'] <= 0:
            continue
        enriched = dict(leg)
        enriched['raw_prob'] = leg['prob']
        enriched['prob'] = calibrate_leg(leg['kind'], leg['team_win'], bins)
        usable.append(enriched)
    candidates = []
    for size in (2, 3):
        for group in combinations(usable, size):
            mids = [leg['mid'] for leg in group]
            if len(set(mids)) != len(mids):
                continue
            probability = math.prod(leg['prob'] for leg in group)
            fair = math.prod(leg['ask'] for leg in group)
            effective = price_after_fees(fair)
            if effective is None:
                continue
            margin = probability - effective
            candidates.append({
                'legs': group,
                'p': probability,
                'fair': fair,
                'eff': effective,
                'margin': margin,
                'be_net': 1 / probability,
                'be_gross': combo_gross_needed(1 / probability),
            })
    candidates.sort(key=lambda item: -item['margin'])
    qualified = [item for item in candidates if item['margin'] >= min_margin]
    return qualified[0] if qualified else None
