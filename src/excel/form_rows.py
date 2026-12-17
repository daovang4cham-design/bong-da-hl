"""Form table rows for the daily workbook (home–away score, result from the team's view)."""


def _goals(score):
    text = str(score).replace(' ', '')
    left, right = text.split('-', 1)
    return int(left), int(right.split('(')[0])


def _label(home_goals, away_goals, is_home, pen=False, res=None):
    team_goals, opp_goals = (home_goals, away_goals) if is_home else (away_goals, home_goals)
    if home_goals == away_goals and pen:
        if res in (1, '1', 'win', 'W'):
            return 'Thắng (luân lưu)'
        if res in (-1, '-1', 'loss', 'L'):
            return 'Thua (luân lưu)'
        return 'Hòa (luân lưu)'
    if team_goals > opp_goals:
        return 'Thắng'
    if team_goals < opp_goals:
        return 'Thua'
    return 'Hòa'


def team_form_rows_v2(data, side):
    """Rows: date, competition, home – away, home–away score, Nhà/Khách, result for this team."""
    team = data['home']['name'] if side == 'h' else data['away']['name']
    rows = []
    for match in data.get(side + '_last6') or []:
        home, away = match['home'], match['away']
        home_goals, away_goals = _goals(match['score'])
        is_home = home == team
        if away == team:
            is_home = False
        score = f'{home_goals}-{away_goals}'
        label = _label(home_goals, away_goals, is_home, pen=bool(match.get('pen')), res=match.get('res'))
        rows.append([
            match['date'],
            match['comp'],
            f'{home} – {away}',
            score,
            'Nhà' if is_home else 'Khách',
            label,
        ])
    return rows


def check_form_row_v2(row, team):
    """Return an error string when the result label disagrees with the home–away score."""
    if not row or len(row) < 6:
        return 'form row too short'
    fixture, score, venue, result = row[2], row[3], row[4], row[5]
    if ' – ' not in str(fixture):
        return f'fixture {fixture}'
    home, away = str(fixture).split(' – ', 1)
    if team not in (home, away):
        return f'{team} not in {fixture}'
    is_home = team == home
    if (venue == 'Nhà') != is_home:
        return f'venue {venue} for {team} in {fixture}'
    try:
        home_goals, away_goals = _goals(score)
    except (TypeError, ValueError):
        return f'score {score}'
    pen = '(luân lưu)' in str(result)
    base = str(result).replace(' (luân lưu)', '')
    if base not in ('Thắng', 'Hòa', 'Thua'):
        return f'result {result}'
    if home_goals == away_goals and pen:
        return None
    expected = _label(home_goals, away_goals, is_home, pen=False)
    if base != expected or pen:
        return f'{result} != {expected} ({score}, {"Nhà" if is_home else "Khách"})'
    return None
