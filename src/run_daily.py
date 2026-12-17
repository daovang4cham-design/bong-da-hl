#!/usr/bin/env python3
"""Morning briefing: settle open picks, analyze the next window, send Telegram."""
import argparse
import logging
import shutil
import subprocess
import sys
import tempfile
from datetime import timezone
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
if str(REPO) not in sys.path:
    sys.path.insert(0, str(REPO))

from src.analyze import analyze_market
from src.clock import now_vn, vn_phrase, window_bounds
from src.daypack import write_day
from src.espn import standings
from src.excel.build_daily_v2 import build
from src.fotmob import FotMob, competition_league_id, find_fixture, fixtures_of
from src.hl import fetch_markets, qualifies, select_markets
from src.http_util import session
from src.paperlog import (
    COMBO_FIELDS,
    FIELDS,
    INDEX_FIELDS,
    make_pick_row,
    read_csv,
    upsert,
    write_csv,
)
from src.report import morning_message
from src.settle import settle_combos, settle_paper
from src.telegram_send import deliver

log = logging.getLogger('briefing')


def _verify(xlsx, day, log_path, combo_path):
    script = REPO / 'src' / 'excel' / 'verify_daily_v2.py'
    proc = subprocess.run(
        [sys.executable, str(script), str(xlsx), '--log', str(log_path), '--combo', str(combo_path)],
        cwd=str(day),
        capture_output=True,
        text=True,
    )
    sys.stdout.write(proc.stdout)
    if proc.stderr:
        sys.stderr.write(proc.stderr)
    return proc.returncode == 0 and 'ERRORS: 0' in proc.stdout


def _touch_sources(markets, chosen, fotmob, http):
    """Resolve in-window matches and one ESPN table so a quiet day still proves the feeds."""
    try:
        table = standings('eng.1', sess=http)
        log.info('ESPN Premier League: %s đội', len(table))
    except Exception as exc:
        log.warning('ESPN: %s', exc)
    for market in markets:
        if market in chosen:
            continue
        league_id = competition_league_id(market.get('comp'))
        if not league_id:
            log.info('ngoài khoảng giá, chưa gắn giải: %s – %s (%s)', market['A'], market['B'], market.get('comp'))
            continue
        try:
            fixture = find_fixture(fixtures_of(fotmob.league(league_id)), market['A'], market['B'], market['start_utc'])
            log.info('FotMob %s – %s: %s', market['A'], market['B'], fixture.get('id') if fixture else 'không thấy đúng giờ')
        except Exception as exc:
            log.warning('FotMob %s – %s: %s', market['A'], market['B'], exc)


def main(argv=None):
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
    parser = argparse.ArgumentParser(description='Bản tin bóng đá buổi sáng')
    parser.add_argument('--dry-run', action='store_true', help='In bản tin, không gửi Telegram và không ghi data/')
    args = parser.parse_args(argv)
    current, end = window_bounds()
    date = current.strftime('%Y-%m-%d')
    date_label = current.strftime('%d/%m/%Y')
    window_label = vn_phrase(end)
    data = REPO / 'data'
    paper_path = data / 'paper-log.csv'
    combo_path = data / 'combo-log.csv'
    kick_path = data / 'kickoff-log.csv'
    index_path = data / 'match-index.csv'
    rows = read_csv(paper_path)
    combos = read_csv(combo_path)
    index = read_csv(index_path)
    http = session()
    fotmob = FotMob(sess=http)

    def fetch_match(match_id):
        return fotmob.match(match_id)

    rows, settled = settle_paper(rows, index, fetch_match, date)
    combos, _combo_settled = settle_combos(combos, rows)
    if not args.dry_run:
        write_csv(paper_path, rows, FIELDS)
        write_csv(combo_path, combos, COMBO_FIELDS)
    now_utc = current.astimezone(timezone.utc).replace(tzinfo=None)
    end_utc = end.astimezone(timezone.utc).replace(tzinfo=None)
    markets = fetch_markets(now_utc, end_utc, sess=http)
    chosen = select_markets(markets)
    _touch_sources(markets, chosen, fotmob, http)
    bundles = []
    failed = []
    for market in chosen:
        try:
            bundle, reason = analyze_market(market, fotmob, sess=http)
        except Exception as exc:
            log.exception('lỗi phân tích %s – %s', market['A'], market['B'])
            bundle, reason = None, str(exc)
        if bundle is None:
            failed.append({'A': market['A'], 'B': market['B'], 'reason': reason})
            continue
        bundles.append(bundle)
        log.info('xong %s – %s', bundle['content']['short'][0], bundle['content']['short'][1])
    new_rows = []
    new_index = []
    for bundle in bundles:
        home, away = bundle['content']['short']
        new_rows.append(make_pick_row(date, home, away, bundle['model'], bundle['market']['legs'], bundle['no']))
        new_index.append({
            'date': date,
            'match': f'{home} – {away}',
            'fm_id': bundle['mid'],
            'kickoff_utc': bundle['data']['utc'][:19],
            'hl_question': bundle['market'].get('question') or '',
        })
    merged = upsert(rows, new_rows)
    merged_index = upsert(index, new_index)
    skipped = [{'A': market['A'], 'B': market['B']} for market in markets if not qualifies(market)]
    xlsx = None
    combo_text = None
    published_log = merged
    if bundles:
        work = Path(tempfile.mkdtemp(prefix='bongda-'))
        log.info('thư mục làm việc %s', work)
        tmp_log = work / 'paper-log.csv'
        tmp_combo = work / 'combo-log.csv'
        tmp_kick = work / 'kickoff-log.csv'
        write_csv(tmp_log, merged, FIELDS)
        write_csv(tmp_combo, combos, COMBO_FIELDS)
        if kick_path.exists():
            shutil.copy(kick_path, tmp_kick)
        else:
            write_csv(tmp_kick, [], ['match', 'kickoff_vn'])
        hl_markets = []
        aligned = {str(bundle['market'].get('question')): bundle['market'] for bundle in bundles}
        for market in markets:
            hl_markets.append(aligned.get(str(market.get('question')), market))
        day = write_day(work / 'day', bundles, hl_markets, window_label)
        xlsx = work / f'bong-da-{date}.xlsx'
        try:
            summary = build(day, date, xlsx, tmp_log, tmp_kick, tmp_combo)
        except Exception:
            log.exception('không tạo được file Excel')
            return 1
        if not _verify(xlsx, day, tmp_log, tmp_combo):
            log.error('file Excel không đạt kiểm tra, không gửi')
            return 1
        combo_text = summary['combo_text']
        published_log = read_csv(tmp_log)
        if not args.dry_run:
            out = REPO / 'output' / xlsx.name
            out.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(xlsx, out)
            write_csv(paper_path, published_log, FIELDS)
            write_csv(combo_path, read_csv(tmp_combo), COMBO_FIELDS)
            write_csv(kick_path, read_csv(tmp_kick), ['match', 'kickoff_vn'])
            write_csv(index_path, merged_index, INDEX_FIELDS)
            xlsx = out
    else:
        combo_text = None
    message = morning_message(date_label, window_label, published_log, settled, bundles, skipped, combo_text, failed)
    deliver(message, xlsx if bundles else None, dry_run=args.dry_run)
    return 0


if __name__ == '__main__':
    sys.exit(main())
