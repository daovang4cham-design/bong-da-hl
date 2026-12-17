#!/usr/bin/env python3
"""Evening lineup and price check for matches logged this morning."""
import argparse
import logging
import sys
from datetime import timedelta, timezone
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
if str(REPO) not in sys.path:
    sys.path.insert(0, str(REPO))

from src.clock import now_vn, vn_phrase, window_bounds
from src.fotmob import FotMob
from src.hl import fetch_markets
from src.http_util import session
from src.names import same_team
from src.paperlog import read_csv
from src.report import evening_message
from src.telegram_send import deliver

log = logging.getLogger('evening')


def _absent_text(match_page):
    lineup = ((match_page or {}).get('content') or {}).get('lineup') or {}
    chunks = []
    labels = []
    for side, key in (('nhà', 'homeTeam'), ('khách', 'awayTeam')):
        block = lineup.get(key) or {}
        names = []
        for player in block.get('unavailable') or []:
            info = player.get('unavailability') or {}
            kind = (info.get('type') or 'vắng').lower()
            flag = 'chưa chắc' if 'doubt' in kind else 'vắng'
            if player.get('name'):
                names.append(f"{player['name']} ({flag})")
        chunks.append(f"{side}: {', '.join(names) if names else 'không thấy vắng ai'}")
        if block.get('starters'):
            labels.append(side)
    kind = lineup.get('lineupType') or ''
    lineup_text = ''
    if kind:
        lineup_text = f"FotMob ghi '{kind}'"
        if labels:
            lineup_text += ' (đã có danh sách cầu thủ)'
    return '; '.join(chunks), lineup_text


def _money(value, fallback='chưa có'):
    if value is None or value == '':
        return fallback
    try:
        return f'{float(value):.3f}'.replace('.', ',')
    except (TypeError, ValueError):
        return fallback


def main(argv=None):
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
    parser = argparse.ArgumentParser(description='Cập nhật tối đội hình và giá')
    parser.add_argument('--dry-run', action='store_true')
    args = parser.parse_args(argv)
    current, _end = window_bounds()
    date = current.strftime('%Y-%m-%d')
    date_label = current.strftime('%d/%m/%Y')
    rows = [row for row in read_csv(REPO / 'data' / 'paper-log.csv') if row.get('date') == date]
    if not rows:
        log.info('hôm nay không có trận trong sổ, không gửi tin')
        return 0
    index = {(row['date'], row['match']): row for row in read_csv(REPO / 'data' / 'match-index.csv')}
    http = session()
    fotmob = FotMob(sess=http)
    start = (current - timedelta(days=1)).astimezone(timezone.utc).replace(tzinfo=None)
    end = (current + timedelta(days=2)).astimezone(timezone.utc).replace(tzinfo=None)
    try:
        markets = fetch_markets(start, end, sess=http)
    except Exception as exc:
        log.warning('không lấy lại được giá: %s', exc)
        markets = []
    updates = []
    for row in rows:
        pointer = index.get((row['date'], row['match']), {})
        home, away = row['match'].split(' – ')
        market = None
        for item in markets:
            if pointer.get('hl_question') and str(item.get('question')) == str(pointer.get('hl_question')):
                market = item
                break
            if same_team(item['A'], home) and same_team(item['B'], away):
                market = item
                break
        yes_price = 'chưa lấy lại được'
        no_price = 'chưa lấy lại được'
        if market:
            pick = row.get('pick') or ''
            if pick == 'Hòa':
                yes_price = _money(market['legs'][1].get('ask'))
            elif same_team(pick, home):
                yes_price = _money(market['legs'][0].get('ask'))
            elif same_team(pick, away):
                yes_price = _money(market['legs'][2].get('ask'))
            weak = 0 if same_team(row.get('no_team'), home) else 2
            no_price = _money(market['legs'][weak].get('no_ask'))
        absent, lineup_text = 'chưa lấy lại được danh sách vắng', ''
        if pointer.get('fm_id'):
            try:
                absent, lineup_text = _absent_text(fotmob.match(pointer['fm_id']))
            except Exception as exc:
                log.warning('FotMob %s: %s', row['match'], exc)
        kick = ''
        for item in read_csv(REPO / 'data' / 'kickoff-log.csv'):
            if item['match'] == row['match'] and item['kickoff_vn'][:10] >= row['date']:
                kick = item['kickoff_vn'][11:16]
                break
        updates.append({
            'kick': kick,
            'match': row['match'],
            'yes_price': yes_price,
            'morning_yes': _money(row.get('hl_ask')),
            'no_team': row.get('no_team') or '',
            'no_price': no_price,
            'morning_no': _money(row.get('no_ask')),
            'absent': absent,
            'lineup': lineup_text,
        })
    deliver(evening_message(date_label, updates), dry_run=args.dry_run)
    log.info('cửa sổ tối đến %s', vn_phrase(now_vn()))
    return 0


if __name__ == '__main__':
    sys.exit(main())
