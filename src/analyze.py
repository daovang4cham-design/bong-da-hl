"""Turn one Hyperliquid market into model inputs and workbook content."""
import logging
from datetime import datetime

from src.clock import kickoff_vn_from_utc, vn_number, vn_phrase
from src.espn import find_team, standings
from src.excel.xlsx_v2 import no_option
from src.fotmob import (
    LEAGUE_META,
    competition_league_id,
    find_fixture,
    fixtures_of,
    season_xg,
    table_side,
    xg_pair,
)
from src.model import TOP5_LEAGUE_IDS, load_config, predict, rates_from_xg
from src.names import fold

log = logging.getLogger(__name__)

SRC_COMMON = (
    'Số liệu xG, bảng xếp hạng, lịch và đối đầu lấy từ trang công khai của FotMob. '
    'Bảng xếp hạng được đối chiếu với ESPN khi giải đó có trên ESPN. '
    'Giờ đá là giờ Việt Nam (UTC+7). Hyperliquid chỉ tính 90 phút cộng bù giờ, không tính hiệp phụ hay luân lưu. '
    'Lực lượng lấy từ danh sách vắng trên FotMob trong ngày làm bản tin. '
    'Phần trăm tính từ xG, phong độ, sân nhà/sân khách, bảng điểm và lực lượng. '
    'Combo được hiệu chỉnh thêm theo 348 trận đã đá. Không lấy tỷ lệ bên ngoài làm đầu vào.'
)


def _code(home, away):
    def bit(name):
        letters = ''.join(ch for ch in fold(name).upper() if ch.isalpha())
        return (letters[:3] or 'DOI')
    return f'{bit(home)}-{bit(away)}'


def _table_dict(row):
    return {
        'pos': row.get('idx'),
        'pl': row.get('played'),
        'w': row.get('wins'),
        'd': row.get('draws'),
        'l': row.get('losses'),
        'sc': row.get('scoresStr'),
        'pts': row.get('pts'),
    }


def _finished_before(fixtures, team_id, before_utc):
    rows = []
    for fixture in fixtures:
        status = fixture.get('status') or {}
        if not status.get('finished'):
            continue
        if (status.get('reason') or {}).get('longKey') == 'aborted':
            continue
        home_id = str((fixture.get('home') or {}).get('id'))
        away_id = str((fixture.get('away') or {}).get('id'))
        if str(team_id) not in (home_id, away_id):
            continue
        stamp = (status.get('utcTime') or '')[:16]
        if before_utc and stamp >= before_utc[:16]:
            continue
        rows.append(fixture)
    rows.sort(key=lambda fixture: fixture['status']['utcTime'])
    return rows


def _form_rows(team_page, team_id, canonical, before_utc):
    fixtures = ((team_page.get('fixtures') or {}).get('allFixtures') or {}).get('fixtures') or []
    done = _finished_before(fixtures, team_id, before_utc)
    rows = []
    for fixture in done[-8:]:
        status = fixture['status']
        reason = status.get('reason') or {}
        home = (fixture.get('home') or {}).get('name')
        away = (fixture.get('away') or {}).get('name')
        if str((fixture.get('home') or {}).get('id')) == str(team_id):
            home = canonical
        else:
            away = canonical
        score = (status.get('scoreStr') or '').replace(' ', '')
        if '-' not in score:
            continue
        rows.append({
            'date': status['utcTime'][:10],
            'comp': (fixture.get('tournament') or {}).get('name') or '',
            'home': home,
            'away': away,
            'score': score,
            'pen': reason.get('shortKey') == 'penalties_short',
            'res': None,
        })
    return rows


def _common_ok(rows):
    if len(rows) < 2:
        return False
    common = set.intersection(*[{row['home'], row['away']} for row in rows])
    return len(common) == 1


def _rest_days(form_rows, kickoff_utc):
    if not form_rows:
        return None
    last = datetime.strptime(form_rows[-1]['date'], '%Y-%m-%d')
    kick = datetime.strptime(kickoff_utc[:10], '%Y-%m-%d')
    return (kick - last).days


_MONTHS = {
    'january': '1', 'february': '2', 'march': '3', 'april': '4', 'may': '5', 'june': '6',
    'july': '7', 'august': '8', 'september': '9', 'october': '10', 'november': '11', 'december': '12',
}


def _return_vi(text):
    if not text or 'doubt' in text.lower():
        return ''
    parts = text.lower().replace(',', ' ').split()
    when = 'cuối' if 'late' in parts else ('đầu' if 'early' in parts else ('giữa' if 'mid' in parts else ''))
    month = next((number for word, number in _MONTHS.items() if word in parts), '')
    year = next((word for word in parts if word.isdigit() and len(word) == 4), '')
    if not month:
        return ''
    label = f'tháng {month}' + (f'/{year}' if year else '')
    prefix = f'{when} ' if when else ''
    return f', dự kiến trở lại {prefix}{label}'


def _stage_vi(stage):
    text = (stage or '').strip()
    low = text.lower()
    named = (
        ('quarter-final', 'tứ kết'),
        ('semi-final', 'bán kết'),
        ('round of 16', 'vòng 16 đội'),
        ('round of 32', 'vòng 32 đội'),
        ('round of 64', 'vòng 64 đội'),
        ('final', 'chung kết'),
    )
    for needle, label in named:
        if needle in low:
            return label
    if 'matchday' in low:
        number = ''.join(ch for ch in text if ch.isdigit())
        return f'vòng {number}' if number else 'vòng đấu'
    return text


def _absence(players):
    penalty = 0.0
    bits = []
    for player in players or []:
        info = player.get('unavailability') or {}
        kind = (info.get('type') or '').lower()
        name = player.get('name') or 'một cầu thủ'
        returning = info.get('expectedReturn') or ''
        doubtful = 'doubt' in kind or 'doubt' in returning.lower()
        if doubtful:
            penalty += 0.01
            bits.append(f'{name} chưa chắc')
        else:
            penalty += 0.03
            if 'suspend' in kind:
                label = 'treo giò'
            elif 'injur' in kind:
                label = 'chấn thương'
            else:
                label = 'vắng'
            bits.append(f'{name} ({label}{_return_vi(returning)})')
    return min(penalty, 0.15), bits


def _squad_text(bits, empty):
    if not bits:
        return empty
    shown = bits[:8]
    text = '; '.join(shown)
    if len(bits) > 8:
        text += f'; và {len(bits) - 8} người khác'
    return text


def _xg_last6(fotmob, league_page, team_id, canonical, before_utc):
    prior = _finished_before(fixtures_of(league_page), team_id, before_utc)
    collected = []
    for fixture in reversed(prior):
        if len(collected) >= 6:
            break
        try:
            page = fotmob.match(fixture['id'])
        except Exception as exc:
            log.warning('bỏ qua xG trận %s: %s', fixture.get('id'), exc)
            continue
        home_xg, away_xg = xg_pair(page)
        if home_xg is None:
            continue
        is_home = str((fixture.get('home') or {}).get('id')) == str(team_id)
        opponent = (fixture.get('away') if is_home else fixture.get('home') or {}).get('name')
        home_name = canonical if is_home else (fixture.get('home') or {}).get('name')
        away_name = (fixture.get('away') or {}).get('name') if is_home else canonical
        collected.append({
            'id': fixture.get('id'),
            'date': fixture['status']['utcTime'][:10],
            'opp': opponent,
            'ha': 'H' if is_home else 'A',
            'home': home_name,
            'away': away_name,
            'score': (fixture['status'].get('scoreStr') or '').replace(' ', ''),
            'xgf': home_xg if is_home else away_xg,
            'xga': away_xg if is_home else home_xg,
        })
    collected.reverse()
    return collected


def _espn_note(sess, meta, team_name, fotmob_row):
    if not meta or not meta.get('espn') or not fotmob_row:
        return None
    try:
        rows = standings(meta['espn'], sess=sess)
    except Exception as exc:
        log.warning('ESPN %s: %s', meta.get('espn'), exc)
        return None
    found = find_team(rows, team_name)
    if not found:
        log.info('ESPN không thấy %s ở %s', team_name, meta.get('espn'))
        return None
    try:
        same_points = int(found['points']) == int(fotmob_row['pts'])
        same_rank = int(found['rank']) == int(fotmob_row['idx'])
    except (TypeError, ValueError):
        return None
    if same_points and same_rank:
        return f"ESPN khớp FotMob: {team_name} hạng {int(found['rank'])}, {int(found['points'])} điểm."
    log.warning('ESPN lệch %s: ESPN hạng %s %s điểm, FotMob hạng %s %s điểm', team_name, found['rank'], found['points'], fotmob_row.get('idx'), fotmob_row.get('pts'))
    return f"ESPN ghi {team_name} hạng {int(found['rank'])}, {int(found['points'])} điểm (FotMob hạng {fotmob_row.get('idx')}, {fotmob_row.get('pts')} điểm)."


def analyze_market(market, fotmob, sess=None, config=None):
    """Return a bundle dict, or (None, reason)."""
    config = config or load_config()
    league_id = competition_league_id(market.get('comp'))
    if not league_id:
        return None, f"chưa có bảng giải cho {market.get('comp') or 'trận này'}"
    try:
        league_page = fotmob.league(league_id)
    except Exception as exc:
        return None, f'không mở được trang giải ({exc})'
    fixture = find_fixture(fixtures_of(league_page), market['A'], market['B'], market['start_utc'])
    if not fixture:
        return None, 'không tìm thấy trận trên FotMob đúng giờ'
    match_id = int(fixture['id'])
    try:
        match_page = fotmob.match(match_id)
    except Exception as exc:
        return None, f'không mở được trang trận ({exc})'
    general = match_page.get('general') or {}
    home = general.get('homeTeam') or {}
    away = general.get('awayTeam') or {}
    if not home.get('id') or not away.get('id'):
        return None, 'trang trận thiếu tên đội'
    try:
        home_team = fotmob.team(home['id'])
        away_team = fotmob.team(away['id'])
    except Exception as exc:
        return None, f'không mở được trang đội ({exc})'
    home_league_id = (home_team.get('details') or {}).get('primaryLeagueId') or league_id
    away_league_id = (away_team.get('details') or {}).get('primaryLeagueId') or league_id
    try:
        home_league = league_page if int(home_league_id) == int(league_id) else fotmob.league(home_league_id)
        away_league = league_page if int(away_league_id) == int(league_id) else fotmob.league(away_league_id)
        if int(home_league_id) != int(league_id) and int(home_league_id) == int(away_league_id):
            away_league = home_league
    except Exception as exc:
        return None, f'không mở được giải quốc nội ({exc})'
    before = (general.get('matchTimeUTCDate') or market['start_utc'])[:16]
    home_name = (home_team.get('details') or {}).get('name') or home.get('name')
    away_name = (away_team.get('details') or {}).get('name') or away.get('name')
    home_short = (home_team.get('details') or {}).get('shortName') or home_name
    away_short = (away_team.get('details') or {}).get('shortName') or away_name
    home_form = _form_rows(home_team, home['id'], home_name, before)
    away_form = _form_rows(away_team, away['id'], away_name, before)
    if not _common_ok(home_form) or not _common_ok(away_form):
        return None, 'chưa đủ trận gần đây để lập bảng phong độ'
    home_xg = season_xg(home_league, home['id'])
    away_xg = season_xg(away_league, away['id'])
    if not home_xg or not away_xg:
        return None, 'giải quốc nội chưa có xG'
    home_l6 = _xg_last6(fotmob, home_league, home['id'], home_name, before)
    away_l6 = _xg_last6(fotmob, away_league, away['id'], away_name, before)
    if len(home_l6) < 3 or len(away_l6) < 3:
        return None, 'chưa đủ trận có xG'
    home_table = table_side(home_league, home['id'], 'all')
    away_table = table_side(away_league, away['id'], 'all')
    home_venue = table_side(home_league, home['id'], 'home')
    away_venue = table_side(away_league, away['id'], 'away')
    if not all([home_table, away_table, home_venue, away_venue]):
        return None, 'thiếu bảng xếp hạng sân nhà/sân khách'
    if not home_table.get('played') or not away_table.get('played'):
        return None, 'đội chưa đá trận nào ở giải'
    home_rates = rates_from_xg(home_xg[0], home_xg[1], home_xg[2], [(row['xgf'], row['xga']) for row in home_l6])
    away_rates = rates_from_xg(away_xg[0], away_xg[1], away_xg[2], [(row['xgf'], row['xga']) for row in away_l6])
    lineup = (match_page.get('content') or {}).get('lineup') or {}
    home_xi = lineup.get('homeTeam') or {}
    away_xi = lineup.get('awayTeam') or {}
    home_pen, home_bits = _absence(home_xi.get('unavailable'))
    away_pen, away_bits = _absence(away_xi.get('unavailable'))
    home_rest = _rest_days(home_form, before)
    away_rest = _rest_days(away_form, before)
    if home_rest is not None and home_rest <= 2:
        home_pen = min(0.15, home_pen + 0.03)
        home_bits.append(f'chỉ nghỉ {home_rest} ngày')
    elif home_rest == 3:
        home_pen = min(0.15, home_pen + 0.02)
        home_bits.append('nghỉ 3 ngày')
    if away_rest is not None and away_rest <= 2:
        away_pen = min(0.15, away_pen + 0.03)
        away_bits.append(f'chỉ nghỉ {away_rest} ngày')
    elif away_rest == 3:
        away_pen = min(0.15, away_pen + 0.02)
        away_bits.append('nghỉ 3 ngày')
    same_league = int(home_league_id) == int(away_league_id)
    home_scale = (1.0, 1.0)
    away_scale = (1.0, 1.0)
    scale_note = ''
    match_meta = LEAGUE_META.get(int(league_id), {})
    home_meta = LEAGUE_META.get(int(home_league_id), {'key': f'L{home_league_id}', 'long': 'giải nhà', 'short': 'giải nhà', 'espn': None, 'top5': int(home_league_id) in TOP5_LEAGUE_IDS})
    away_meta = LEAGUE_META.get(int(away_league_id), {'key': f'L{away_league_id}', 'long': 'giải khách', 'short': 'giải khách', 'espn': None, 'top5': int(away_league_id) in TOP5_LEAGUE_IDS})
    if not same_league and not match_meta.get('europe'):
        home_top = home_meta.get('top5') or int(home_league_id) in TOP5_LEAGUE_IDS
        away_top = away_meta.get('top5') or int(away_league_id) in TOP5_LEAGUE_IDS
        if home_top and not away_top:
            away_scale = (0.65, 1.40)
            scale_note = f'{away_short} ở giải thấp hơn nên xG tạo nhân 0,65 và xG để lọt nhân 1,40. '
        elif away_top and not home_top:
            home_scale = (0.65, 1.40)
            scale_note = f'{home_short} ở giải thấp hơn nên xG tạo nhân 0,65 và xG để lọt nhân 1,40. '
    if match_meta.get('europe') and not same_league:
        for rates, tid, meta, label in (
            (home_rates, home['id'], home_meta, home_short),
            (away_rates, away['id'], away_meta, away_short),
        ):
            if meta.get('top5'):
                continue
            euro = season_xg(league_page, tid)
            if not euro or not euro[2]:
                continue
            per_for = euro[0] / euro[2]
            per_against = euro[1] / euro[2]
            rates['att'] = 0.5 * rates['att'] + 0.5 * per_for
            rates['dfn'] = 0.5 * rates['dfn'] + 0.5 * per_against
            rates['ucl_f'] = per_for
            rates['ucl_a'] = per_against
            scale_note += f'{label} không thuộc 5 giải lớn nên lấy thêm xG ở {match_meta.get("short")}. '
    if len(home_l6) < 6 or len(away_l6) < 6:
        scale_note += 'Một đội chưa đủ 6 trận có xG, phần thiếu lấy theo xG cả mùa. '
    adj_note = (
        f'{scale_note}{home_short}: trừ {vn_number(home_pen, 2)} bàn ({_squad_text(home_bits, "không thấy vắng ai")}). '
        f'{away_short}: trừ {vn_number(away_pen, 2)} bàn ({_squad_text(away_bits, "không thấy vắng ai")}).'
    )
    model = predict(
        home_rates, away_rates,
        ppg_home=home_table['pts'] / home_table['played'],
        ppg_away=away_table['pts'] / away_table['played'],
        config=config,
        home_adj=-home_pen,
        away_adj=-away_pen,
        adj_note=adj_note,
        ppg_enabled=same_league,
        home_scale=home_scale,
        away_scale=away_scale,
    )
    model['fm_id'] = match_id
    model['home'] = home_short
    model['away'] = away_short
    kick = kickoff_vn_from_utc(before.replace('T', ' '))
    phrase = vn_phrase(kick)
    stage = _stage_vi(market.get('stage') or '')
    comp = match_meta.get('long') or market.get('comp') or general.get('leagueName') or ''
    info_lg = comp if not stage else f'{comp} – {stage}'
    pick_team = [home_short, 'Hòa', away_short][model['pick']]
    if model['pick'] == 1:
        pick_text = 'Hòa'
    else:
        pick_text = f'{pick_team} thắng'
    band = {'cao': 'lớn', 'trung bình': 'vừa', 'thấp / khó đoán': 'nhỏ'}[model['conf']]
    why = (
        f"{pick_text} vì mô hình cho {vn_number(model['disp'][model['pick']] * 100, 1)}%, "
        f"cách biệt {band} ({vn_number(model['gap'], 1)} điểm). "
        f"{home_short} tạo {vn_number(home_rates['sf'], 2)} xG mỗi trận và để lọt {vn_number(home_rates['sa'], 2)}; "
        f"{away_short} tạo {vn_number(away_rates['sf'], 2)} và để lọt {vn_number(away_rates['sa'], 2)}."
    )
    absent = f"{home_short}: {_squad_text(home_bits, 'không thấy vắng ai')}. {away_short}: {_squad_text(away_bits, 'không thấy vắng ai')}."
    espn_bits = []
    for meta, tname, row in ((home_meta, home_name, home_table), (away_meta, away_name, away_table)):
        note = _espn_note(sess, meta, tname, row)
        if note:
            espn_bits.append(note)
    extra = []
    home_wins = sum(1 for row in home_form if _won(row, home_name))
    away_wins = sum(1 for row in away_form if _won(row, away_name))
    extra.append(f'{home_short} thắng {home_wins}/{len(home_form)} trận gần nhất ở mọi giải; {away_short} thắng {away_wins}/{len(away_form)}.')
    if espn_bits:
        extra.extend(espn_bits)
    if model['conf'] == 'cao' and (home_pen >= 0.09 or away_pen >= 0.09):
        caveat = 'hai đội đều có nhiều người vắng hoặc phải nghỉ ngắn'
    else:
        caveat = None
    xi_home = ', '.join(player.get('name') for player in (home_xi.get('starters') or []) if player.get('name'))
    xi_away = ', '.join(player.get('name') for player in (away_xi.get('starters') or []) if player.get('name'))
    if xi_home or xi_away:
        lineup_kind = {
            'predicted': 'dự kiến', 'actual': 'đã chốt', 'confirmed': 'đã chốt', 'last': 'đội hình trận trước',
        }.get((lineup.get('lineupType') or '').lower(), 'chưa chốt')
        xi_txt = (
            f"Theo FotMob lúc làm bản tin ({lineup_kind}). "
            f"{home_short} ({home_xi.get('formation') or '?'}): {xi_home or 'chưa có'}. "
            f"{away_short} ({away_xi.get('formation') or '?'}): {xi_away or 'chưa có'}."
        )
    else:
        xi_txt = 'Chưa có đội hình. Đội hình chính thức thường có khoảng 1 tiếng trước giờ đá.'
    def coach(block):
        person = block.get('coach')
        if isinstance(person, dict):
            return person.get('name') or 'chưa rõ'
        return person or 'chưa rõ'
    data = {
        'fm_id': match_id,
        'comp': general.get('leagueName') or comp,
        'round': general.get('leagueRoundName') or stage,
        'utc': (general.get('matchTimeUTCDate') or (before + ':00Z')),
        'home': {'name': home_name, 'id': str(home['id'])},
        'away': {'name': away_name, 'id': str(away['id'])},
        'h_table': _table_dict(home_table),
        'a_table': _table_dict(away_table),
        'h_venue': _table_dict(home_venue),
        'a_venue': _table_dict(away_venue),
        'h_nteams': len((((home_league.get('table') or [{}])[0].get('data') or {}).get('table') or {}).get('all') or []) or home_table.get('idx') or 20,
        'a_nteams': len((((away_league.get('table') or [{}])[0].get('data') or {}).get('table') or {}).get('all') or []) or away_table.get('idx') or 20,
        'h_l6lg': home_l6,
        'a_l6lg': away_l6,
        'h_last6': home_form,
        'a_last6': away_form,
        'h_form': home_xi.get('formation'),
        'a_form': away_xi.get('formation'),
        'h_xi': [player.get('name') for player in (home_xi.get('starters') or []) if player.get('name')],
        'a_xi': [player.get('name') for player in (away_xi.get('starters') or []) if player.get('name')],
        'h_coach': coach(home_xi),
        'a_coach': coach(away_xi),
        'h_out': [(player.get('name'), (player.get('unavailability') or {}).get('type')) for player in (home_xi.get('unavailable') or [])],
        'a_out': [(player.get('name'), (player.get('unavailability') or {}).get('type')) for player in (away_xi.get('unavailable') or [])],
    }
    if not str(data['utc']).endswith('Z') and 'T' in str(data['utc']):
        data['utc'] = str(data['utc'])
    no = no_option(model, home_short, away_short, market['legs'], caveat)
    content = {
        'short': [home_short, away_short],
        'code': _code(home_short, away_short),
        'why': why,
        'absent': absent,
        'extra': extra,
        'caveat': caveat,
        'xi': xi_txt,
        'vn': f"{phrase} ({info_lg})",
        'lg': info_lg,
        'squad_h': _squad_text(home_bits, 'Không thấy cầu thủ vắng trên FotMob.'),
        'squad_a': _squad_text(away_bits, 'Không thấy cầu thủ vắng trên FotMob.'),
        'fit': (
            f"{home_short} nghỉ {home_rest if home_rest is not None else 'chưa rõ'} ngày; "
            f"{away_short} nghỉ {away_rest if away_rest is not None else 'chưa rõ'} ngày."
        ),
        'mot': f"Trận thuộc {info_lg}. Hyperliquid chỉ tính 90 phút cộng bù giờ, không tính hiệp phụ hay luân lưu.",
        'cards': 'chưa có dữ liệu',
        'home_league_key': home_meta.get('key') or f'L{home_league_id}',
        'away_league_key': away_meta.get('key') or f'L{away_league_id}',
        'match_league_key': home_meta.get('key') if same_league else (match_meta.get('key') or home_meta.get('key')),
        'same_league': same_league,
        'sources': [
            f'https://www.fotmob.com/match/{match_id}',
            f'https://www.fotmob.com/leagues/{int(home_league_id)}/overview/x',
        ],
    }
    if int(away_league_id) != int(home_league_id):
        content['sources'].append(f'https://www.fotmob.com/leagues/{int(away_league_id)}/overview/x')
    if home_meta.get('espn'):
        content['sources'].append(f"https://www.espn.com/soccer/standings/_/league/{home_meta['espn']}")
    if away_meta.get('espn') and away_meta.get('espn') != home_meta.get('espn'):
        content['sources'].append(f"https://www.espn.com/soccer/standings/_/league/{away_meta['espn']}")
    leagues = {}
    for key, page in (
        (content['home_league_key'], home_league),
        (content['away_league_key'], away_league),
    ):
        leagues[key] = page
    # Keep the Hyperliquid kickoff string aligned with FotMob to the minute.
    aligned = dict(market)
    aligned['start_utc'] = before.replace('T', ' ') + ':00'
    return {
        'mid': match_id,
        'market': aligned,
        'data': data,
        'model': model,
        'no': no,
        'content': content,
        'match_page': match_page,
        'teams': {str(home['id']): home_team, str(away['id']): away_team},
        'leagues': leagues,
        'league_meta': {'home': home_meta, 'away': away_meta, 'match': match_meta},
    }, None


def _won(row, team):
    home_goals, away_goals = [int(part) for part in row['score'].replace(' ', '').split('-')[:2]]
    team_goals, opp_goals = (home_goals, away_goals) if row['home'] == team else (away_goals, home_goals)
    return team_goals > opp_goals
