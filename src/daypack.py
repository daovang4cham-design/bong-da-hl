"""Write the day folder the Excel builder and verifier read."""
import json
from pathlib import Path

from src.analyze import SRC_COMMON
from src.fotmob import LEAGUE_META


def _dump(path, payload):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False), encoding='utf-8')


def _clean_match_page(page):
    page = json.loads(json.dumps(page, default=str))
    content = page.setdefault('content', {})
    facts = content.setdefault('matchFacts', {})
    facts.setdefault('infoBox', {})
    facts.setdefault('events', {'events': []})
    h2h = content.get('h2h')
    matches = []
    if isinstance(h2h, dict):
        for item in h2h.get('matches') or []:
            try:
                if not item['status'].get('finished'):
                    continue
                item['home']['name']
                item['away']['name']
                item['status']['scoreStr']
                item['time']['utcTime']
                item['league']['name']
            except (KeyError, TypeError):
                continue
            matches.append(item)
    content['h2h'] = {'matches': matches}
    return page


def write_day(day_dir, bundles, all_markets, window_label):
    day = Path(day_dir)
    day.mkdir(parents=True, exist_ok=True)
    data = [bundle['data'] for bundle in bundles]
    models = []
    for bundle in bundles:
        model = dict(bundle['model'])
        model['fm_id'] = bundle['mid']
        models.append(model)
    _dump(day / 'data.json', data)
    _dump(day / 'model.json', models)
    _dump(day / 'hl.json', all_markets)
    leagues = {}
    lgn = {}
    short = {}
    info = {}
    summ = {}
    extra_lines = {}
    caveat = {}
    xi = {}
    lgf = {}
    lgfs = {}
    extra = {}
    order = []
    for bundle in bundles:
        mid = bundle['mid']
        order.append(mid)
        content = bundle['content']
        short[str(mid)] = content['short']
        info[str(mid)] = {
            'code': content['code'],
            'lg': content['lg'],
            'vn': content['vn'],
            'squad_h': content['squad_h'],
            'squad_a': content['squad_a'],
            'fit': content['fit'],
            'mot': content['mot'],
            'cards': content['cards'],
            'src': content['sources'],
        }
        summ[str(mid)] = {'why': content['why'], 'absent': content['absent']}
        extra_lines[str(mid)] = content['extra']
        if content.get('caveat'):
            caveat[str(mid)] = content['caveat']
        xi[str(mid)] = content['xi']
        lgf[str(mid)] = content['home_league_key'] if content.get('same_league') else content['home_league_key']
        if not content.get('same_league'):
            lgfs[str(mid)] = {'h': content['home_league_key'], 'a': content['away_league_key']}
            extra[str(mid)] = {'c_title': 'C. Bảng xếp hạng (mỗi đội theo giải của mình)'}
        for key, page in bundle['leagues'].items():
            leagues[key] = page
            meta = None
            for item in LEAGUE_META.values():
                if item.get('key') == key:
                    meta = item
                    break
            espn = (meta or {}).get('espn') or 'eng.1'
            lgn[key] = [
                (meta or {}).get('long') or key,
                (meta or {}).get('short') or key,
                espn,
            ]
        _dump(day / f'md_{mid}.json', _clean_match_page(bundle['match_page']))
        for team_id, team_page in bundle['teams'].items():
            _dump(day / f'team_{team_id}.json', team_page)
    for key, page in leagues.items():
        slim = {'fixtures': page.get('fixtures') or {'allMatches': []}, 'table': page.get('table') or []}
        _dump(day / f'fm_{key}.json', slim)
    payload = {
        'SRC_COMMON': SRC_COMMON,
        'WINDOW': window_label,
        'ORDER_IDS': order,
        'SHORTN': short,
        'INFO': info,
        'SUMM': summ,
        'X': extra_lines,
        'LGN': lgn,
        'LGF': lgf,
        'LGFS': lgfs,
        'CAVEAT': caveat,
        'XI_TXT': xi,
        'EXTRA': extra,
        'H2H_EMPTY': {},
    }
    _dump(day / 'content.json', payload)
    (day / 'content.py').write_text(
        'import json\n'
        'from pathlib import Path\n'
        '_raw = json.loads(Path(__file__).with_name("content.json").read_text(encoding="utf-8"))\n'
        '\n'
        'def _keys(obj):\n'
        '    if isinstance(obj, dict):\n'
        '        return {int(k) if str(k).isdigit() else k: _keys(v) for k, v in obj.items()}\n'
        '    if isinstance(obj, list):\n'
        '        return [_keys(v) for v in obj]\n'
        '    return obj\n'
        '\n'
        '_data = _keys(_raw)\n'
        'for _name, _value in _data.items():\n'
        '    globals()[_name] = _value\n',
        encoding='utf-8',
    )
    return day
