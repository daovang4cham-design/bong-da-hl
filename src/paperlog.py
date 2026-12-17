"""Paper-tracking log. Research only: no stakes are sent anywhere."""
import csv
from pathlib import Path

FIELDS = [
    'date', 'match', 'outcome', 'pick', 'model_home', 'model_draw', 'model_away',
    'confidence', 'hl_ask', 'pinnacle_fair', 'model_prob', 'score', 'result', 'correct',
    'reviewed', 'no_team', 'no_model_prob', 'no_ask', 'no_correct',
]
INDEX_FIELDS = ['date', 'match', 'fm_id', 'kickoff_utc', 'hl_question']
COMBO_FIELDS = ['date', 'legs', 'combo_model_prob', 'fair_price', 'breakeven_multiple', 'result', 'correct']


def read_csv(path):
    path = Path(path)
    if not path.exists() or path.stat().st_size == 0:
        return []
    with path.open(newline='', encoding='utf-8') as handle:
        return list(csv.DictReader(handle))


def write_csv(path, rows, fields):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w', newline='', encoding='utf-8') as handle:
        writer = csv.DictWriter(handle, fieldnames=fields, extrasaction='ignore')
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, '') for key in fields})


def upsert(rows, new_rows):
    """Replace existing (date, match) rows. A second run the same day does not duplicate."""
    incoming = {(row['date'], row['match']): row for row in new_rows}
    seen = set()
    out = []
    for row in rows:
        key = (row['date'], row['match'])
        if key in incoming:
            if key not in seen:
                out.append(incoming[key])
                seen.add(key)
            continue
        out.append(row)
    for key, row in incoming.items():
        if key not in seen:
            out.append(row)
            seen.add(key)
    return out


def upsert_index(rows, new_rows):
    return upsert(rows, new_rows)


def sync_combo(rows, date, new_row):
    kept = [row for row in rows if row.get('date') != date]
    if new_row:
        kept.append(new_row)
    return kept


def make_pick_row(date, home, away, model, legs, no):
    pick = model['pick']
    disp = model['disp']
    names = [f'{home} thắng', 'Hòa', f'{away} thắng']
    short = [home, 'Hòa', away]
    ask = legs[pick].get('ask')
    return {
        'date': date,
        'match': f'{home} – {away}',
        'outcome': names[pick],
        'pick': short[pick],
        'model_home': disp[0],
        'model_draw': disp[1],
        'model_away': disp[2],
        'confidence': model['conf'],
        'hl_ask': '' if ask is None else ask,
        'pinnacle_fair': '',
        'model_prob': disp[pick],
        'score': '',
        'result': '',
        'correct': '',
        'reviewed': '',
        'no_team': no['team'],
        'no_model_prob': no['prob'],
        'no_ask': no['ask'],
        'no_correct': '',
    }


def result_from_score(match, score):
    home, away = match.split(' – ')
    home_goals, away_goals = [int(part) for part in score.split('-')]
    if home_goals > away_goals:
        return f'{home} thắng'
    if away_goals > home_goals:
        return f'{away} thắng'
    return 'Hòa'


def apply_score(row, score, reviewed):
    """Fill a paper row from a 90-minute score. Returns the updated row."""
    updated = dict(row)
    result = result_from_score(row['match'], score)
    home, away = row['match'].split(' – ')
    home_goals, away_goals = [int(part) for part in score.split('-')]
    updated['score'] = score
    updated['result'] = result
    updated['correct'] = '1' if row['outcome'] == result else '0'
    no_team = row.get('no_team') or ''
    weak_won = (no_team == home and home_goals > away_goals) or (no_team == away and away_goals > home_goals)
    updated['no_correct'] = '0' if weak_won else '1'
    updated['reviewed'] = reviewed
    return updated


def tallies(rows):
    settled = [row for row in rows if row.get('correct') in ('0', '1')]
    bands = {
        'cao': [0, 0],
        'trung bình': [0, 0],
        'thấp / khó đoán': [0, 0],
    }
    yes = 0
    no = 0
    no_n = 0
    for row in settled:
        yes += row['correct'] == '1'
        bands[row['confidence']][1] += 1
        bands[row['confidence']][0] += row['correct'] == '1'
        if row.get('no_correct') in ('0', '1'):
            no_n += 1
            no += row['no_correct'] == '1'
    return {
        'n': len(settled),
        'yes': yes,
        'no': no,
        'no_n': no_n,
        'bands': bands,
    }
