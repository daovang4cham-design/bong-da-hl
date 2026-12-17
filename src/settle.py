"""Settle open paper and combo rows from 90-minute scores."""
import logging
import re

from src.fotmob import regular_time_score
from src.paperlog import apply_score

log = logging.getLogger(__name__)
_LEG = re.compile(r'^(.*?)\s+\((.+?) – (.+?)\)$')


def needs_score(row):
    return not row.get('score') or row.get('correct') not in ('0', '1') or row.get('no_correct') not in ('0', '1')


def settle_paper(rows, index, fetch_match, reviewed):
    """Update unsettled rows in memory. fetch_match(fm_id) returns a FotMob match page or None."""
    by_key = {(item['date'], item['match']): item for item in index}
    changed = []
    out = []
    for row in rows:
        if not needs_score(row):
            out.append(row)
            continue
        pointer = by_key.get((row['date'], row['match']))
        if not pointer or not pointer.get('fm_id'):
            out.append(row)
            continue
        try:
            page = fetch_match(pointer['fm_id'])
        except Exception as exc:
            log.warning('không lấy được tỷ số %s: %s', row['match'], exc)
            out.append(row)
            continue
        if not page:
            out.append(row)
            continue
        score = regular_time_score(page)
        if not score:
            out.append(row)
            continue
        updated = apply_score(row, score, reviewed)
        out.append(updated)
        changed.append(updated)
        log.info('chốt %s %s -> %s', updated['match'], score, 'Đúng' if updated['correct'] == '1' else 'Sai')
    return out, changed


def _leg_parts(text):
    match = _LEG.match(text.strip())
    if not match:
        return None
    return match.group(1).strip(), f'{match.group(2).strip()} – {match.group(3).strip()}'


def _leg_hit(label, paper_row):
    if not paper_row or not paper_row.get('score'):
        return None
    result = paper_row.get('result') or ''
    home, away = paper_row['match'].split(' – ')
    home_goals, away_goals = [int(part) for part in paper_row['score'].split('-')]
    if label.startswith('No '):
        team = label[3:].strip()
        won = (team == home and home_goals > away_goals) or (team == away and away_goals > home_goals)
        return not won
    outcome = label.replace(' (Yes)', '').strip()
    return outcome == result


def settle_combos(combo_rows, paper_rows):
    """Fill combo result/correct once every leg's match has a 90-minute score."""
    by_match = {}
    for row in paper_rows:
        if row.get('score'):
            by_match[row['match']] = row
    changed = []
    out = []
    for row in combo_rows:
        if row.get('correct') in ('0', '1'):
            out.append(row)
            continue
        parts = [_leg_parts(piece) for piece in (row.get('legs') or '').split('+')]
        if not parts or any(part is None for part in parts):
            out.append(row)
            continue
        hits = []
        scores = []
        for label, match in parts:
            paper = by_match.get(match)
            hit = _leg_hit(label, paper)
            if hit is None:
                hits = None
                break
            hits.append(hit)
            scores.append(f"{match} {paper['score']}")
        if hits is None:
            out.append(row)
            continue
        updated = dict(row)
        updated['result'] = '; '.join(scores)
        updated['correct'] = '1' if all(hits) else '0'
        out.append(updated)
        changed.append(updated)
    return out, changed
