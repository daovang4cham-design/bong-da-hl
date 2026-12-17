#!/usr/bin/env python3
"""Build the v2 daily workbook from a prepared day folder.

The day folder must contain data.json, model.json, hl.json and content.py.
Nothing here changes a model number: percentages come from model.json.
"""
import csv
import datetime
import json
import os
import sys
import unicodedata
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
if str(REPO) not in sys.path:
    sys.path.insert(0, str(REPO))

from src.combo import load_bins, select_combo
from src.excel import xlsx_v2 as X2
from src.excel.form_rows import check_form_row_v2, team_form_rows_v2
from src.paperlog import COMBO_FIELDS, sync_combo, write_csv


def _fold(text):
    return ''.join(ch for ch in unicodedata.normalize('NFKD', text) if not unicodedata.combining(ch))


def _hlkey(name):
    name = _fold(name).replace('OGC ', '').replace('Stade Rennais', 'Rennes')
    for prefix in ('FC ', 'SK ', 'AS ', 'LOSC ', 'AC ', 'RC '):
        if name.startswith(prefix):
            name = name[len(prefix):]
    return name.split(' ')[0]


def _load(day, name):
    return json.loads((Path(day) / name).read_text(encoding='utf-8'))


def build(day, date, out, log_path, kick_path, combo_path, calib_path=None, recalc=True):
    """Create the workbook. Returns a small summary dict. Raises if a check fails."""
    day = Path(day).resolve()
    out = Path(out).resolve()
    log_path = Path(log_path).resolve()
    kick_path = Path(kick_path).resolve()
    combo_path = Path(combo_path).resolve()
    previous = os.getcwd()
    os.chdir(day)
    sys.path.insert(0, str(day))
    sys.modules.pop('content', None)
    try:
        import content as content_module
        return _build(day, date, out, log_path, kick_path, combo_path, calib_path, recalc, content_module)
    finally:
        os.chdir(previous)


def _build(day, date, out, log_path, kick_path, combo_path, calib_path, recalc, content_module):
    from openpyxl import Workbook

    stamp = datetime.datetime.strptime(date, '%Y-%m-%d')
    date_label = stamp.strftime('%d/%m/%Y')
    data = {row['fm_id']: row for row in _load(day, 'data.json')}
    models = {row['fm_id']: row for row in _load(day, 'model.json')}
    short_names = content_module.SHORTN
    info = content_module.INFO
    league_names = content_module.LGN
    bullets = content_module.X
    summaries = content_module.SUMM
    league_for_match = getattr(content_module, 'LGF', None) or {}
    league_for_side = getattr(content_module, 'LGFS', {})
    league_files = {}
    for path in day.glob('fm_*.json'):
        league_files[path.stem[3:]] = json.loads(path.read_text(encoding='utf-8'))
    if not league_for_match:
        league_for_match = {}
        for mid in data:
            for key, payload in league_files.items():
                if any(str(item.get('id')) == str(mid) for item in payload['fixtures']['allMatches']):
                    league_for_match[mid] = key
                    break
            if mid not in league_for_match:
                raise RuntimeError(f'không thấy giải của trận {mid}')
    X2.mark_penalties(data, str(day))
    h2h = {}
    for mid in data:
        page = json.loads((day / f'md_{mid}.json').read_text(encoding='utf-8'))
        matches = ((page['content'].get('h2h') or {}).get('matches') or [])
        h2h[mid] = [item for item in matches if item['status'].get('finished')][:5]
    for mid, note in getattr(content_module, 'H2H_EMPTY', {}).items():
        if mid in h2h and not h2h[mid]:
            h2h[mid] = [note]
    markets = _load(day, 'hl.json')
    linked = {}
    for market in markets:
        for mid in data:
            home_name = _fold(data[mid]['home']['name'])
            away_name = _fold(data[mid]['away']['name'])
            if _hlkey(market['A']) in home_name and _hlkey(market['B']) in away_name:
                linked[mid] = market
    # Short display names can differ from the FotMob name. Fall back to the short name.
    for mid in data:
        if mid in linked:
            continue
        home_short, away_short = short_names[mid]
        for market in markets:
            if _hlkey(market['A']) in _fold(home_short) and _hlkey(market['B']) in _fold(away_short):
                linked[mid] = market
                break
    if set(linked) != set(data):
        raise RuntimeError(f'thiếu giá Hyperliquid cho {set(data) - set(linked)}')
    qualified = [market for market in markets if any(0.40 <= market['legs'][index]['ask'] <= 0.60 for index in (0, 2))]
    order = sorted(data, key=lambda key: (data[key]['utc'], key))
    if getattr(content_module, 'ORDER_IDS', None):
        if sorted(content_module.ORDER_IDS) != sorted(data):
            raise RuntimeError('ORDER_IDS không khớp danh sách trận')
        order = list(content_module.ORDER_IDS)
    for mid in order:
        kick = X2.kickoff_vn(data[mid]['utc'])
        text = info[mid]['vn']
        if not (text.startswith(kick.strftime('%H:%M')) and kick.strftime('%d/%m/%Y') in text):
            raise RuntimeError(f'giờ đá không khớp lời dẫn: {mid} {kick} {text}')
        if linked[mid]['start_utc'][:16].replace(' ', 'T') != data[mid]['utc'][:16]:
            raise RuntimeError(f'giờ FotMob khác Hyperliquid: {mid}')
        if mid not in summaries or not summaries[mid].get('why') or not summaries[mid].get('absent'):
            raise RuntimeError(f'thiếu lý do hoặc danh sách vắng: {mid}')
        model = models[mid]
        model['disp'] = X2.largest_remainder(model['model'])
        model['asks'] = [leg['ask'] for leg in linked[mid]['legs']]
        if abs(sum(model['disp']) - 1) > 1e-9:
            raise RuntimeError(f'phần trăm không cộng đủ 100: {mid}')
        if model['conf'] != X2.conf_of_gap(model['gap']):
            raise RuntimeError(f'mức cách biệt không khớp: {mid}')
        if model['pick'] != max(range(3), key=lambda index: model['model'][index]):
            raise RuntimeError(f'cửa chọn không phải cửa cao nhất: {mid}')

    no_options = {
        mid: X2.no_option(models[mid], *short_names[mid], linked[mid]['legs'], getattr(content_module, 'CAVEAT', {}).get(mid))
        for mid in order
    }
    fetched = markets[0].get('fetched') if markets else None
    now_utc = datetime.datetime.strptime(fetched[:19], '%Y-%m-%d %H:%M:%S') if fetched else datetime.datetime.utcnow()

    def still_open(mid):
        kick = datetime.datetime.strptime(data[mid]['utc'][:16], '%Y-%m-%dT%H:%M')
        return (kick - now_utc) <= datetime.timedelta(days=7)

    legs = []
    for mid in order:
        option = no_options[mid]
        home, away = short_names[mid]
        model = models[mid]
        if option['main'] == 'No' or model['pick'] == 1:
            legs.append({
                'mid': mid,
                'leg': f"No {option['team']}",
                'prob': option['prob'],
                'ask': option['ask'],
                'kind': 'No',
                'team_win': model['disp'][option['weak']],
                'open': still_open(mid),
            })
        else:
            label = [f'{home} thắng', 'Hòa', f'{away} thắng'][model['pick']]
            legs.append({
                'mid': mid,
                'leg': f'{label} (Yes)',
                'prob': model['disp'][model['pick']],
                'ask': model['asks'][model['pick']],
                'kind': 'Yes',
                'team_win': model['disp'][model['pick']],
                'open': still_open(mid),
            })
    best = select_combo(legs, load_bins(calib_path) if calib_path else None)
    if best and len(legs) >= 2:
        joined = ' + '.join(f"{leg['leg']} ({short_names[leg['mid']][0]} – {short_names[leg['mid']][1]})" for leg in best['legs'])
        received = 10 * X2.combo_net_multiple(1 / best['fair'])
        combo_text = (
            f"{joined}: em {X2.P(best['p'])} sau khi hiệu chỉnh theo các trận cũ (các trận được tính độc lập). "
            f"Chỉ vào nếu Totalis báo trả từ {X2.vn(best['be_gross'], 2)} lần tiền đặt trở lên "
            f"(ví dụ đặt 10 USDC, cả {len(best['legs'])} chân đúng nhận khoảng {X2.vn(received, 1)} USDC sau phí "
            f"nếu mức trả ước tính là {X2.vn(1 / best['fair'], 2)} lần)."
        )
        combo_row = {
            'date': date,
            'legs': joined,
            'combo_model_prob': best['p'],
            'fair_price': best['fair'],
            'breakeven_multiple': best['be_gross'],
            'result': '',
            'correct': '',
        }
    else:
        if len(legs) < 2:
            combo_text = 'Hôm nay không có combo đáng chọn – chỉ có 1 trận đạt điều kiện, combo cần ít nhất 2 trận khác nhau.'
        else:
            combo_text = 'Hôm nay không có combo đáng chọn – không combo nào có % đã hiệu chỉnh cao hơn giá ước tính cả phí ít nhất 3 điểm %.'
        combo_row = None
    existing_combo = []
    if combo_path.exists():
        existing_combo = list(csv.DictReader(combo_path.open(encoding='utf-8')))
    write_csv(combo_path, sync_combo(existing_combo, date, combo_row), COMBO_FIELDS)

    def pick_name(mid):
        home, away = short_names[mid]
        return [f'{home} thắng', 'Hòa', f'{away} thắng'][models[mid]['pick']]

    def table_text(row):
        return f"hạng {row['pos']} ({row['pts']} điểm, {row['w']}T {row['d']}H {row['l']}B, bàn {row['sc']})"

    def venue_last(mid, side, count=3):
        record = data[mid]
        team = record['home'] if side == 'h' else record['away']
        team_id = str(team['id'])
        league_key = league_for_side.get(mid, {}).get(side, league_for_match[mid])
        played = [
            item for item in league_files[league_key]['fixtures']['allMatches']
            if item['status'].get('finished') and str(item['home' if side == 'h' else 'away']['id']) == team_id
        ]
        played.sort(key=lambda item: item['status']['utcTime'])
        lines = []
        for item in played[-count:]:
            home_goals, away_goals = [int(part) for part in item['status']['scoreStr'].replace(' ', '').split('-')]
            team_goals, opp_goals = (home_goals, away_goals) if side == 'h' else (away_goals, home_goals)
            word = 'thắng' if team_goals > opp_goals else ('thua' if team_goals < opp_goals else 'hòa')
            opponent = (item['away'] if side == 'h' else item['home'])['name']
            lines.append(f"{word} {opponent} ({item['home']['name']} {home_goals}-{away_goals} {item['away']['name']})")
        return '; '.join(lines)

    def why_lines(mid):
        model = models[mid]
        record = data[mid]
        home, away = short_names[mid]
        home_league = f" ở {league_names[league_for_side[mid]['h']][1]}" if mid in league_for_side else ''
        away_league = f" ở {league_names[league_for_side[mid]['a']][1]}" if mid in league_for_side else ''
        lines = [
            f"Bảng xếp hạng: {home} {table_text(record['h_table'])}{home_league} so với {away} {table_text(record['a_table'])}{away_league}.",
            (
                f"Sân nhà của {home}: {record['h_venue']['w']}T {record['h_venue']['d']}H {record['h_venue']['l']}B, "
                f"bàn {record['h_venue']['sc']} ({record['h_venue']['pl']} trận); 3 trận sân nhà gần nhất: {venue_last(mid, 'h')}. "
                f"Sân khách của {away}: {record['a_venue']['w']}T {record['a_venue']['d']}H {record['a_venue']['l']}B, "
                f"bàn {record['a_venue']['sc']} ({record['a_venue']['pl']} trận); 3 trận sân khách gần nhất: {venue_last(mid, 'a')}."
            ),
        ]
        if model['h'].get('sf') is not None and model['a'].get('sf') is not None:
            lines.append(
                f"xG mỗi trận (cả mùa): {home} tạo {X2.vn(model['h']['sf'], 2)}, để lọt {X2.vn(model['h']['sa'], 2)}; "
                f"{away} tạo {X2.vn(model['a']['sf'], 2)}, để lọt {X2.vn(model['a']['sa'], 2)}. "
                f"6 trận gần nhất: {home} tạo {X2.vn(model['h']['lf'], 2)} / để lọt {X2.vn(model['h']['la'], 2)}; "
                f"{away} tạo {X2.vn(model['a']['lf'], 2)} / để lọt {X2.vn(model['a']['la'], 2)}."
            )
        lines.extend(bullets[mid])
        lines.append(
            f"Chênh lệch giữa lựa chọn đứng đầu ({pick_name(mid)} {X2.P(model['disp'][model['pick']])}) và kết quả đứng thứ hai: "
            f"{X2.vn(model['gap'], 1)} điểm % (số chưa làm tròn {X2.vn(model['gap'], 2)}) → {X2.band_label(model['conf'])}."
        )
        return lines

    def steps(mid):
        model = models[mid]
        home, away = short_names[mid]
        text = [
            'Bước 1: Sức tấn công/phòng ngự mỗi đội = 50% xG trung bình cả mùa + 50% xG trung bình 6 trận gần nhất (mục E).',
            (
                f"Bước 2: Bàn dự kiến {home} = (tấn công {home} {X2.vn(model['att']['attH'], 2)} + để lọt của {away} {X2.vn(model['att']['defA'], 2)})/2 "
                f"+ {X2.vn(model.get('hadv', 0.25) / 2, 4).rstrip('0')} (lợi thế sân nhà{model.get('hadv_note', '')}) "
                f"+ {X2.vn(model['ppg_shift'] / 2, 3)} (chênh điểm/trận) + {X2.vn(model['adj'][0], 2)} (lực lượng/thể lực) = {X2.vn(model['lh'], 2)}"
            ),
            (
                f"Bước 3: Bàn dự kiến {away} = (tấn công {away} {X2.vn(model['att']['attA'], 2)} + để lọt của {home} {X2.vn(model['att']['defH'], 2)})/2 "
                f"− {X2.vn(model.get('hadv', 0.25) / 2, 4).rstrip('0')} − ({X2.vn(model['ppg_shift'] / 2, 3)}) (chênh điểm/trận) "
                f"+ {X2.vn(model['adj'][1], 2)} (lực lượng/thể lực) = {X2.vn(model['la'], 2)}"
            ),
            'Điều chỉnh lực lượng/thể lực (tổng độ lớn tối đa 0,3 bàn): ' + model['adj'][2],
            (
                f"Bước 4: Dùng phân phối Poisson cho mọi tỷ số 0-0 đến 10-10, cộng lại: {home} thắng {X2.P(model['disp'][0])}, "
                f"hòa {X2.P(model['disp'][1])}, {away} thắng {X2.P(model['disp'][2])} (làm tròn để tổng = 100%)."
            ),
            (
                f"Bước 5: Chọn kết quả có % cao nhất. Hơn kết quả thứ hai {X2.vn(model['gap'], 2)} điểm (số chưa làm tròn) "
                f"→ {X2.band_label(model['conf'])} (lớn: từ 15 điểm; vừa: 8–15; nhỏ: dưới 8)."
            ),
        ]
        return [line.replace('+ -', '− ') for line in text]

    log_rows = X2.load_log(str(log_path))
    live = X2.live_rates(log_rows)
    prepared = {}
    for mid in order:
        record = data[mid]
        home, away = short_names[mid]
        page = json.loads((day / f'md_{mid}.json').read_text(encoding='utf-8'))
        info_box = page['content']['matchFacts'].get('infoBox', {})
        stadium = info_box.get('Stadium') or {}
        referee = (info_box.get('Referee') or {}).get('text') or 'chưa có dữ liệu'
        aliased = X2.alias_team(record)
        form = {side: team_form_rows_v2(aliased, side) for side in 'ha'}
        for side, team_name in (('h', aliased['home']['name']), ('a', aliased['away']['name'])):
            for row in form[side]:
                error = check_form_row_v2(row, team_name)
                if error:
                    raise RuntimeError(f'bảng phong độ lệch: {mid} {error}')
        h2h_rows = []
        for item in h2h[mid]:
            if isinstance(item, str):
                h2h_rows.append([item, '', '', '', ''])
                continue
            penalties = (item['status'].get('reason') or {}).get('shortKey') == 'penalties_short'
            h2h_rows.append([
                item['time']['utcTime'][:10],
                item['league']['name'],
                item['home']['name'],
                item['status']['scoreStr'].replace(' ', '') + (' (luân lưu)' if penalties else ''),
                item['away']['name'],
            ])
        league_key = league_for_match[mid]
        sources = list(info[mid]['src']) + [f"https://www.espn.com/soccer/standings/_/league/{league_names[league_key][2]}"]
        prepared[mid] = {
            'mid': mid,
            'm': models[mid],
            'd': record,
            'I': info[mid],
            'h': home,
            'a': away,
            'lgn': league_names[league_key],
            'pickname': pick_name(mid),
            'live': live,
            'venue_txt': f"{stadium.get('name') or 'chưa có dữ liệu'} ({stadium.get('city') or ''}) – sân {home}. Trọng tài: {referee}",
            'why': why_lines(mid),
            'steps': steps(mid),
            'form': form,
            'venue_last_h': venue_last(mid, 'h'),
            'venue_last_a': venue_last(mid, 'a'),
            'h2h': h2h_rows,
            'xi_txt': getattr(content_module, 'XI_TXT', {}).get(mid) or 'Chưa có đội hình.',
            'hl': linked[mid],
            'no': no_options[mid],
            'sources': sources,
            'access_date': date_label,
            'src_common': content_module.SRC_COMMON,
            'date_short': date_label,
        }
        for key in ('c_title', 'c_extra', 'e_title', 'e_extra', 'venue_labels', 'steps_extra', 'e_att_label', 'e_def_label'):
            if mid in getattr(content_module, 'EXTRA', {}):
                prepared[mid][key] = content_module.EXTRA[mid].get(key)

    kick_rows = list(csv.DictReader(kick_path.open(encoding='utf-8'))) if kick_path.exists() else []
    seen = {(row['match'], row['kickoff_vn']) for row in kick_rows}
    for mid in order:
        home, away = short_names[mid]
        name = f'{home} – {away}'
        kickoff = X2.kickoff_vn(data[mid]['utc']).strftime('%Y-%m-%d %H:%M')
        if (name, kickoff) not in seen:
            kick_rows.append({'match': name, 'kickoff_vn': kickoff})
            seen.add((name, kickoff))
    kick_path.parent.mkdir(parents=True, exist_ok=True)
    with kick_path.open('w', newline='', encoding='utf-8') as handle:
        writer = csv.DictWriter(handle, fieldnames=['match', 'kickoff_vn'])
        writer.writeheader()
        writer.writerows(sorted(kick_rows, key=lambda row: (row['kickoff_vn'], row['match'])))
    kick_map = {}
    for row in log_rows:
        times = sorted(item['kickoff_vn'] for item in kick_rows if item['match'] == row['match'])
        later = [item for item in times if item[:10] >= row['date']] or times
        if later:
            kick_map[(row['date'], row['match'])] = later[0]

    workbook = Workbook()
    context = {'date_label': date_label, 'window': getattr(content_module, 'WINDOW', None), 'n_qual': len(qualified), 'order': order, 'rows': []}
    for mid in order:
        home, away = short_names[mid]
        context['rows'].append({
            'kick': X2.kickoff_vn(data[mid]['utc']),
            'lg': league_names[league_for_match[mid]][0],
            'h': home,
            'a': away,
            'pickname': pick_name(mid),
            'm': models[mid],
            'why': summaries[mid]['why'],
            'absent': summaries[mid]['absent'],
            'code': info[mid]['code'],
            'no': no_options[mid],
        })
    outside = [market for market in markets if market not in qualified]
    left_out = [market for market in qualified if market not in linked.values()]
    note = 'Các trận khác trong khung giờ không đạt điều kiện giá 0,40–0,60: ' + ', '.join(f"{market['A']} – {market['B']}" for market in outside) + '.'
    if left_out:
        note += ' Đạt điều kiện nhưng không đưa vào: ' + ', '.join(f"{market['A']} – {market['B']}" for market in left_out) + '.'
    if not outside and not left_out:
        note = ''
    context['others_note'] = note
    context['combo_text'] = combo_text
    tracking, totals, missing = X2.write_tracking(workbook, log_rows, kick_map, date_label)
    X2.write_summary(workbook, context, totals)
    for mid in order:
        X2.write_match_sheet(workbook, prepared[mid])
    combo_rows = list(csv.DictReader(combo_path.open(encoding='utf-8'))) if combo_path.exists() else []
    finished = [row for row in combo_rows if row.get('correct') in ('0', '1')]
    combo_sheet = {
        'date_label': date_label,
        'verdict_text': combo_text,
        'log_rows': combo_rows,
        'tally': (sum(row['correct'] == '1' for row in finished), len(finished)),
        'rules': [
            'Mỗi chân lấy từ 1 trận khác nhau (không 2 chân cùng trận). Ưu tiên 2 chân, tối đa 3. Chân an toàn hơn là "No đội yếu hơn", hoặc Yes khi cách biệt lớn và không có lưu ý.',
            'Chỉ lấy trận còn trong vòng 7 ngày trước giờ đá.',
            '% của em cho cả combo là % đã hiệu chỉnh của từng chân nhân với nhau. So tổng này với mức trả của cả vé, không chọn vì một chân trông rẻ.',
            'Phí Totalis cho combo: 1,5% tiền đặt khi vào và 1% tiền lời nếu thắng. Số lần trả thật là mức hiện trên app trước khi đặt.',
            'Chỉ đáng cân nhắc khi % đã hiệu chỉnh cao hơn giá sau phí ít nhất 3 điểm %.',
        ],
        'legs': [],
        'combos': [],
        'notes': ['Combo chỉ ăn khi mọi chân đều đúng. Sai một chân là mất tiền đặt. Đây là phân tích, không phải cam kết thắng.'],
    }
    shown = []
    for leg in legs:
        match = next((item for item in (best['legs'] if best else []) if item['mid'] == leg['mid']), None)
        shown.append({
            'leg': leg['leg'],
            'match': ' – '.join(short_names[leg['mid']]),
            'prob': match['prob'] if match else leg['prob'],
            'ask': leg['ask'],
            'kick': X2.kickoff_vn(data[leg['mid']]['utc']),
            'open': 'Có' if still_open(leg['mid']) else 'Chưa',
            'note': f"Nguồn: trang trận {info[leg['mid']]['code']}. Giá lấy lúc làm bản tin {date_label}.",
        })
    combo_sheet['legs'] = shown
    if best:
        combo_sheet['combos'] = [
            ('Các chân', ' + '.join(leg['leg'] for leg in best['legs']), 'mỗi chân 1 trận khác nhau', None),
            ('% của em (cả combo, đã hiệu chỉnh)', best['p'], 'nhân % đã hiệu chỉnh của các chân', '0.0%'),
            ('Giá ước tính (tích giá)', best['fair'], 'nhân giá mua trên Hyperliquid', '0.000'),
            ('Số lần trả ước tính (trước phí)', 1 / best['fair'], '1 / giá ước tính', '0.00'),
            ('Số lần nhận được sau phí Totalis', X2.combo_net_multiple(1 / best['fair']), 'trừ 1,5% tiền đặt và 1% tiền lời', '0.00'),
            ('Giá ước tính sau phí', best['eff'], '1 / số lần nhận được sau phí', '0.000'),
            ('Chênh lệch: % của em − giá sau phí', best['margin'], 'phải từ 3 điểm % trở lên', '0.0%'),
            ('Mức tối thiểu nên nhận (lần, trước phí)', best['be_gross'], 'hòa vốn theo % đã hiệu chỉnh, đã tính phí', '0.00'),
        ]
    X2.write_combo_sheet(workbook, combo_sheet)
    workbook._sheets = [workbook['Tổng hợp']] + [workbook[info[mid]['code']] for mid in order] + [workbook['Combo'], workbook['Theo dõi']]
    if 'Sheet' in workbook.sheetnames:
        del workbook['Sheet']
    workbook.active = 0
    out.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(out)
    if recalc:
        X2.lo_recalc(out)
    print('saved', out)
    if missing:
        print('WARNING: no kickoff time for', missing)
    return {'out': str(out), 'combo_text': combo_text, 'combo': combo_row, 'missing': missing, 'order': order}


def main(argv=None):
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument('--day', required=True)
    parser.add_argument('--date', required=True)
    parser.add_argument('--out', required=True)
    parser.add_argument('--log', required=True)
    parser.add_argument('--kick', required=True)
    parser.add_argument('--combo', required=True)
    parser.add_argument('--no-recalc', action='store_true')
    args = parser.parse_args(argv)
    build(args.day, args.date, args.out, args.log, args.kick, args.combo, recalc=not args.no_recalc)


if __name__ == '__main__':
    main()
