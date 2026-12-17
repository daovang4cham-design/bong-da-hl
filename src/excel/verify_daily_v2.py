#!/usr/bin/env python3
"""Consistency checks for a daily workbook built with build_daily_v2.py.
Run from the day folder:  python3 ../excel/verify_daily_v2.py ../excel/bong-da-YYYY-MM-DD.xlsx [--orig ../excel/old.xlsx] [--pdf]
Exit code 1 if any error."""
import argparse, csv, datetime, glob, json, math, os, re, subprocess, sys, collections
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE)); sys.path.insert(0, os.getcwd())
import openpyxl
import xlsx_v2 as X2
from form_rows import check_form_row_v2
import content as C

ap = argparse.ArgumentParser(); ap.add_argument('xlsx'); ap.add_argument('--orig'); ap.add_argument('--pdf', action='store_true'); ap.add_argument('--log', default='../paper-log.csv'); ap.add_argument('--combo', default='../combo-log.csv')
args = ap.parse_args()
errs = []; info = []
def E(*a): errs.append(a)

wb = openpyxl.load_workbook(args.xlsx); wv = openpyxl.load_workbook(args.xlsx, data_only=True)
D = {r['fm_id']: r for r in json.load(open('data.json'))}; M = {m['fm_id']: m for m in json.load(open('model.json'))}
HLALL = json.load(open('hl.json'))
import unicodedata as _ud
def _fold(t): return ''.join(c for c in _ud.normalize('NFKD', t) if not _ud.combining(c))   # 2026-12-09: accent-insensitive (Atlético/Atletico, Fenerbahçe/Fenerbahce)
def _hlkey(n):   # 2026-12-08: strip club prefixes such as 'FC ' (FC Barcelona)
    n = _fold(n).replace('OGC ', '').replace('Stade Rennais', 'Rennes')   # 2026-12-10: HL 'Stade Rennais FC', 'AC Milan', 'RC Celta'
    for p in ('FC ', 'SK ', 'AS ', 'LOSC ', 'AC ', 'RC '):
        if n.startswith(p): n = n[len(p):]
    return n.split(' ')[0]
log = list(csv.DictReader(open(args.log))); LOGM = {x['match']: x for x in log}
SHORTN, INFO = C.SHORTN, C.INFO
S = wb['Tổng hợp']; SV = wv['Tổng hợp']

# ---- locate main table
hdr_row = next(r for r in range(1, 40) if S.cell(r, 1).value == 'Giờ đá (UTC+7)' and S.cell(r, 3).value)
EXPECT_HDR = ['Giờ đá (UTC+7)', 'Giải', 'Trận (nhà – khách)', 'Em chọn', 'Nhà %', 'Hòa %', 'Khách %', 'Mức cách biệt', 'Lý do (1 câu)', 'Vắng quan trọng',
              '% của em vs giá HL đúng cửa em chọn', 'Cửa khác đang rẻ hơn ước tính – không phải lựa chọn chính (nếu có)', 'Chi tiết']
if [S.cell(hdr_row, c).value for c in range(1, 14)] != EXPECT_HDR: E('summary header differs', [S.cell(hdr_row, c).value for c in range(1, 14)])
rows = []; r = hdr_row + 1
while S.cell(r, 3).value and ' – ' in str(S.cell(r, 3).value) and S.cell(r, 5).value is not None:
    rows.append(r); r += 1
if len(rows) != len(D): E('summary rows', len(rows), 'matches', len(D))
bymid = {}
for mid in D:
    h, a = SHORTN[mid]; bymid[f'{h} – {a}'] = mid
def lr(p): return X2.largest_remainder(p)
for r in rows:
    name = S.cell(r, 3).value; mid = bymid.get(name)
    if not mid: E('unknown match', name); continue
    m = M[mid]; h, a = SHORTN[mid]
    v = [S.cell(r, c).value for c in range(1, 14)]
    disp = lr(m['model'])
    probs = [v[4], v[5], v[6]]
    if abs(sum(probs) - 1) > 1e-9: E('sum != 100%', name, sum(probs))
    if any(abs(p - q) > 1e-9 for p, q in zip(probs, disp)): E('prob != model.json', name, probs, disp)
    exp_pick = [h + ' thắng', 'Hòa', a + ' thắng'][max(range(3), key=lambda i: m['model'][i])]
    if v[3] != exp_pick: E('pick', name, v[3], exp_pick)
    if v[3] != [h + ' thắng', 'Hòa', a + ' thắng'][probs.index(max(probs))] and max(probs) != sorted(probs)[-2]: E('pick vs rounded probs', name)
    # band vs unrounded gap
    srt = sorted(m['model'], reverse=True); gap = (srt[0] - srt[1]) * 100
    if abs(gap - m['gap']) > 1e-6: E('gap != recomputed', name, gap, m['gap'])
    lab = X2.BAND_LABEL['cao' if gap >= 15 else ('trung bình' if gap >= 8 else 'thấp / khó đoán')]
    if not str(v[7]).startswith(lab): E('band label', name, v[7], lab)
    gtxt = re.search(r'\(([\d,]+) điểm %\)', str(v[7]))
    if not gtxt or abs(float(gtxt[1].replace(',', '.')) - gap) > 0.051: E('gap text', name, v[7], gap)
    # kickoff
    ko = X2.kickoff_vn(D[mid]['utc'])
    if not isinstance(v[0], datetime.datetime) or v[0] != ko: E('kickoff', name, v[0], ko)
    if not INFO[mid]['vn'].startswith(ko.strftime('%H:%M')): E('INFO time', name)
    # price text for the pick
    q = next(q for q in HLALL if _hlkey(q['A']) in _fold(D[mid]['home']['name']) and _hlkey(q['B']) in _fold(D[mid]['away']['name']))
    pk = m['pick']; ask = q['legs'][pk]['ask']
    if X2.pr(ask) not in str(v[10]) or X2.P(disp[pk]) not in str(v[10]): E('own price text', name, v[10])
    others = [i for i in range(3) if i != pk and m['model'][i] - q['legs'][i]['ask'] >= 0.05]
    cellL = str(v[11])
    if others:
        if not cellL.startswith('Không phải lựa chọn chính'): E('others disclaimer missing', name, cellL)
        for i in others:
            if X2.pr(q['legs'][i]['ask']) not in cellL or X2.P(disp[i]) not in cellL: E('others text', name, cellL)
        if sum(1 for i in range(3) if i != pk and ([h + ' thắng', 'Hòa', a + ' thắng'][i] in cellL)) != len(others): E('others legs count', name, cellL)
    elif cellL != 'Không có': E('others should be none', name, cellL)
    if [h + ' thắng', 'Hòa', a + ' thắng'][pk] in cellL: E('pick appears in other-cheaper cell', name)
    fill = S.cell(r, 12).fill.fgColor.rgb
    if fill and str(fill).endswith('FFF2CC'): E('yellow on non-pick cell', name)
    # paper-log
    L = LOGM.get(name)
    if not L: E('not in paper-log', name)
    else:
        if [float(L['model_home']), float(L['model_draw']), float(L['model_away'])] != probs or L['outcome'] != v[3]: E('paper-log mismatch', name, L)
        if L['confidence'] != ('cao' if gap >= 15 else ('trung bình' if gap >= 8 else 'thấp / khó đoán')): E('paper-log band', name, L['confidence'])
        if abs(float(L['hl_ask']) - ask) > 1e-9: E('paper-log ask', name, L['hl_ask'], ask)
    # internal link
    hl = S.cell(r, 13).hyperlink
    if not hl or (hl.location or '').strip("'!A1") .strip("'") != INFO[mid]['code'] and INFO[mid]['code'] not in (hl.location or ''): E('hyperlink', name, hl and hl.location)
    if INFO[mid]['code'] not in wb.sheetnames: E('sheet missing', INFO[mid]['code'])
    # match sheet agrees with summary
    ws = wb[INFO[mid]['code']]; found = False
    for row in ws.iter_rows(values_only=True):
        if row[0] == v[3] and row[1:4] == tuple(probs): found = True
    if not found: E('match sheet B != summary', name)
    # form rows
    team_names = {}
    for row in ws.iter_rows(min_row=1, values_only=True):
        if row[5] and isinstance(row[5], str) and re.match(r'^(Thắng|Hòa|Thua)( \(luân lưu\))?$', row[5]) and row[3] and re.match(r'^\d+-\d+', str(row[3])):
            team = None
            fx = row[2]; home, away = fx.split(' – ')
            cand = [t for t in (home, away) if t in (D[mid]['home']['name'], D[mid]['away']['name'], home, away)]
            ish = row[4] == 'Nhà'; team = home if ish else away
            err = check_form_row_v2(list(row[:6]), team)
            if err: E('form row', name, row, err)
            info.append(('form-ok', name))
    # section letters A..K in order
    secs = [str(row[0])[:2] for row in ws.iter_rows(values_only=True) if row[0] and re.match(r'^[A-K]\. ', str(row[0]))]
    if secs != [f'{c}.' for c in 'ABCDEFGHIJK']: E('sections', name, secs)
print('summary rows', len(rows), 'form rows checked', len(info))
T = wb['Theo dõi']; TV = wv['Theo dõi']

# ---- 2026-12-15: "No đội yếu hơn" column, Combo sheet, No tallies
if S.cell(hdr_row, 14).value != X2.NO_HDR: E('summary No header', S.cell(hdr_row, 14).value)
for r in rows:
    name = S.cell(r, 3).value; mid = bymid.get(name)
    if not mid: continue
    m = dict(M[mid]); h, a = SHORTN[mid]; m['disp'] = lr(m['model'])
    q = next(q for q in HLALL if _hlkey(q['A']) in _fold(D[mid]['home']['name']) and _hlkey(q['B']) in _fold(D[mid]['away']['name']))
    weak = 0 if m['model'][0] < m['model'][2] else 2; team = (h, None, a)[weak]
    nprob = round(1 - m['disp'][weak], 3); nask = q['legs'][weak]['no_ask']
    if abs(nprob - (m['disp'][1] + m['disp'][2 - weak])) > 1e-9: E('No % != stronger win + draw', name)
    cell = str(S.cell(r, 14).value)
    if not cell.startswith(f'No {team} ') or X2.P(nprob) not in cell or X2.pr(nask) not in cell: E('No cell text', name, cell[:120])
    be = X2.single_breakeven(nask); diff = round(nprob * 100 - be * 100, 1)
    if diff >= 3 and 'đáng cân nhắc' not in cell: E('No verdict should be đáng cân nhắc', name)
    if diff < 0 and 'đắt hơn giá trị' not in cell: E('No verdict should say too expensive', name)
    band = X2.conf_of_gap(m['gap']); cav = getattr(C, 'CAVEAT', {}).get(mid)
    exp_main = 'No' if (band != 'cao' or cav) else 'Yes'
    if f'Lựa chọn chính: {exp_main}' not in cell: E('main option', name, exp_main)
    L = LOGM.get(name)
    if L and (L['no_team'] != team or abs(float(L['no_model_prob']) - nprob) > 1e-9 or abs(float(L['no_ask']) - nask) > 1e-9): E('paper-log No fields', name, L['no_team'], L['no_model_prob'], L['no_ask'])
    ws = wb[INFO[mid]['code']]
    if not any(isinstance(c.value, str) and c.value.startswith('Cửa "No đội yếu hơn" trên Totalis – No ' + team) and X2.P(nprob) in c.value for row in ws.iter_rows() for c in row): E('match sheet No text', name)
if 'Combo' not in wb.sheetnames: E('Combo sheet missing')
else:
    CS = wb['Combo']; ctext = str(CS.cell(5, 1).value)
    stext = next((str(c.value) for row in S.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('Combo ưu tiên trên Totalis: ')), None)
    if not stext or ctext not in stext: E('combo text summary != Combo sheet', ctext[:80], (stext or '')[:80])
    if len(rows) < 2 and not ctext.startswith('Hôm nay không có combo đáng chọn'): E('combo with < 2 matches')
    clog = list(csv.DictReader(open(args.combo))) if os.path.exists(args.combo) else []
    today = [x for x in clog if x['date'] == datetime.datetime.strptime(Path(args.xlsx).stem[-10:], '%Y-%m-%d').strftime('%Y-%m-%d')]
    if ctext.startswith('Hôm nay không có combo') and today: E('combo-log has a combo today but sheet says none')
    if not ctext.startswith('Hôm nay không có combo') and len(today) != 1: E('combo proposed but not logged once in combo-log', len(today))
    for x in clog:
        legs = [t.strip() for t in x['legs'].split('+')]
        if len(legs) < 2 or len(legs) > 3: E('combo legs count', x)
nexp = {'all': [0, 0]}; nband = {k: [0, 0] for k in X2.CONF_KEYS}
for x in log:
    if x.get('no_correct') in ('0', '1'):
        c = x['no_correct'] == '1'; nexp['all'][1] += 1; nexp['all'][0] += c; nband[x['confidence']][1] += 1; nband[x['confidence']][0] += c
        if x['score']:
            gh, ga = [int(t) for t in x['score'].split('-')]; h_, a_ = x['match'].split(' – ')
            weak_won = (gh > ga) if x['no_team'] == h_ else (ga > gh)
            if (not weak_won) != c: E('log no_correct vs score', x['match'])
    elif x['score']: E('finished row without no_correct', x['match'])
for lab, (c, n) in [(X2.NO_LABEL, nexp['all'])] + [(X2.NO_LABEL + ' – ' + X2.BAND_LABEL[k], nband[k]) for k in X2.CONF_KEYS]:
    rr = next((r for r in range(1, 30) if TV.cell(r, 1).value == lab), None)
    if not rr: E('No tally row missing', lab); continue
    if TV.cell(rr, 3).value != n or TV.cell(rr, 5).value != c: E('No tally', lab, TV.cell(rr, 3).value, TV.cell(rr, 5).value, 'expected', n, c)
print('No tally', nexp['all'], {k: v for k, v in nband.items()})

# ---- cached values + formulas
n_formula = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('='):
                n_formula += 1
                cv = wv[ws.title][c.coordinate].value
                if cv is None: E('formula without cached value', ws.title, c.coordinate, c.value)
print('formulas', n_formula)
T = wb['Theo dõi']; TV = wv['Theo dõi']
exp = {'all': [0, 0]}; bandc = {k: [0, 0] for k in X2.CONF_KEYS}
for x in log:
    if x['correct'] in ('0', '1'):
        c = x['correct'] == '1'; exp['all'][1] += 1; exp['all'][0] += c; bandc[x['confidence']][1] += 1; bandc[x['confidence']][0] += c
hr = next(r for r in range(1, 20) if T.cell(r, 1).value == 'Nhóm')
labels = ['Tất cả'] + [X2.BAND_LABEL[k] for k in X2.CONF_KEYS]; expv = [exp['all']] + [bandc[k] for k in X2.CONF_KEYS]
for i, (lab, (c, n)) in enumerate(zip(labels, expv)):
    r = hr + 1 + i
    if TV.cell(r, 1).value != lab: E('tally label', lab, TV.cell(r, 1).value)
    if TV.cell(r, 3).value != n or TV.cell(r, 5).value != c: E('tally', lab, TV.cell(r, 3).value, TV.cell(r, 5).value, 'expected', n, c)
    rate = TV.cell(r, 6).value
    if (n and abs(rate - c / n) > 1e-9): E('tally rate', lab, rate)
    if not str(T.cell(r, 3).value).startswith('='): E('tally not a formula', lab)
# Summary legend live cells
for i, k in enumerate(X2.CONF_KEYS):
    rr = next(r for r in range(1, 30) if S.cell(r, 1).value == X2.BAND_LABEL[k])
    c, n = bandc[k]
    if SV.cell(rr, 9).value != f'{c}/{n}': E('legend live count', k, SV.cell(rr, 9).value, f'{c}/{n}')
    b = X2.BT[k]
    if abs(SV.cell(rr, 5).value - b['rate']) > 1e-9: E('legend backtest rate', k)
# tracking detail vs log
dh = next(r for r in range(hr, 40) if T.cell(r, 1).value == 'Giờ đá (UTC+7)')
seen = []
r = dh + 1
while T.cell(r, 2).value and ' – ' in str(T.cell(r, 2).value):
    name = T.cell(r, 2).value; L = LOGM[name]; seen.append(name)
    if [T.cell(r, c).value for c in (4, 5, 6)] != [float(L['model_home']), float(L['model_draw']), float(L['model_away'])]: E('tracking probs', name)
    ok = T.cell(r, 11).value; exp_ok = {'1': 'Đúng', '0': 'Sai'}.get(L['correct'], None)
    if (ok or None) != exp_ok: E('tracking Đúng/Sai', name, ok, exp_ok)
    if L['score']:
        gh, ga = [int(t) for t in L['score'].split('-')]
        h_, a_ = name.split(' – ')
        res = f'{h_} thắng' if gh > ga else (f'{a_} thắng' if ga > gh else 'Hòa')
        if res != L['result']: E('log result vs score', name, L['score'], L['result'])
        if (L['outcome'] == res) != (L['correct'] == '1'): E('log correct vs outcome', name)
        if T.cell(r, 9).value != L['score']: E('tracking score', name)
    fill = (T.cell(r, 11).fill.fgColor.rgb or '')
    if ok == 'Đúng' and not str(fill).endswith('C6EFCE'): E('Đúng not green', name)
    if ok == 'Sai' and not str(fill).endswith('FFC7CE'): E('Sai not red', name)
    if not isinstance(T.cell(r, 1).value, datetime.datetime): E('tracking kickoff not datetime', name, T.cell(r, 1).value)
    r += 1
if sorted(seen) != sorted(LOGM): E('tracking rows != paper-log', len(seen), len(LOGM))
print('tracking rows', len(seen))

# ---- text hygiene
BAD = [r'Draw\s*[–-]\s*No', r'api\.hyperliquid', r'Thấp / khó đoán – may rủi', r'may rủi / khó đoán', r'tin cậy', r'Tin cậy', r'[Pp]innacle', r'Ghi chú về giá', r'Đáng chú ý về giá']
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                for b in BAD:
                    if re.search(b, c.value): E('forbidden text', ws.title, c.coordinate, b, c.value[:80])
                if c.fill and c.fill.fgColor and str(c.fill.fgColor.rgb).endswith('FFF2CC'): E('yellow fill', ws.title, c.coordinate)
# every url cell is a hyperlink
for mid in D:
    ws = wb[INFO[mid]['code']]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('http') and not c.hyperlink: E('url not clickable', ws.title, c.coordinate)
# prose scores 'A x-y B' in parentheses must be a real fixture with that home/away order
fixt = []
for f in glob.glob('fm_*.json'):
    for x in json.load(open(f))['fixtures']['allMatches']:
        if x['status'].get('finished') and x['status'].get('scoreStr'): fixt.append((x['home']['name'], x['away']['name'], x['status']['scoreStr'].replace(' ', '')))
for mid in D:
    for s in 'ha':
        for x in D[mid][s + '_last6']: fixt.append((x['home'], x['away'], x['score'].replace(' ', '')))
    md = json.load(open(f'md_{mid}.json'))
    for y in ((md['content'].get('h2h') or {}).get('matches') or []):   # 2026-12-08: h2h can be False
        if y['status'].get('scoreStr'): fixt.append((y['home']['name'], y['away']['name'], y['status']['scoreStr'].replace(' ', '')))
def nm(t): return re.sub(r'[^a-z0-9 ]', '', t.lower().replace('nottm', 'nottingham').replace('manchester', 'man'))
def match_name(a, b): a, b = nm(a), nm(b); return a == b or a.startswith(b.split(' ')[0]) or b.startswith(a.split(' ')[0]) or a in b or b in a
pat = re.compile(r'([A-Za-zÀ-ỹ\.\' ]+?) (\d+)-(\d+) ([A-Za-zÀ-ỹ\.\' ]+?)(?=[\);,\.]|$)')
nprose = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and ws.title not in ('Theo dõi', 'Tổng hợp'):
                for mm in re.finditer(r'\(([^()]*?\d+-\d+[^()]*?)\)', c.value):
                    for p in re.finditer(r'([A-Z][\w\.\' ]*?) (\d+)-(\d+) ([A-Z][\w\.\']*(?: [A-Z][\w\.\']*)*)', mm[1]):
                        h_, g1, g2, a_ = p[1].strip(), p[2], p[3], p[4].strip(); nprose += 1
                        h_ = h_.split(': ')[-1].split(', ')[-1]
                        if not any(match_name(h_, H) and match_name(a_, A) and sc == f'{g1}-{g2}' for H, A, sc in fixt):
                            E('prose score not a home–away fixture', ws.title, c.coordinate, p[0])
print('prose scores checked', nprose)

# ---- identical numbers vs original
if args.orig:
    wo = openpyxl.load_workbook(args.orig)
    def nums(ws, skip_dt=True):
        out = collections.Counter()
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool): out[round(float(c.value), 6)] += 1
        return out
    for mid in D:
        code = INFO[mid]['code']; a, b = nums(wo[code]), nums(wb[code])
        miss = a - b; extra = b - a
        if miss or extra: E('numbers differ vs original', code, 'only-in-orig', dict(miss), 'only-in-v2', dict(extra))
    # summary numbers: probs + gap + asks
    SO = wo['Tổng hợp']; r0 = 5
    while SO.cell(r0, 3).value and ' – ' in str(SO.cell(r0, 3).value) and SO.cell(r0, 5).value is not None:
        name = SO.cell(r0, 3).value; ov = [SO.cell(r0, c).value for c in range(1, 15)]
        rv = next(rr for rr in rows if S.cell(rr, 3).value == name); nv = [S.cell(rv, c).value for c in range(1, 14)]
        if ov[4:7] != nv[4:7]: E('summary probs differ vs original', name, ov[4:7], nv[4:7])
        mid = bymid[name]; q = next(q for q in HLALL if _hlkey(q['A']) in _fold(D[mid]['home']['name']) and _hlkey(q['B']) in _fold(D[mid]['away']['name']))
        if [ov[9], ov[10], ov[11]] != [l['ask'] for l in q['legs']]: E('asks differ vs original', name)
        if abs(ov[8] - M[mid]['gap']) > 0.051: E('gap differ vs original', name, ov[8], M[mid]['gap'])
        if ov[3] != nv[3]: E('pick differs vs original', name, ov[3], nv[3])
        r0 += 1
    # tracking: same rows and values
    TO = wo['Theo dõi']; orows = {}
    r = 4
    while TO.cell(r, 2).value and ' – ' in str(TO.cell(r, 2).value):
        orows[TO.cell(r, 2).value] = [TO.cell(r, c).value for c in range(1, 12)]; r += 1
    r = dh + 1
    while T.cell(r, 2).value and ' – ' in str(T.cell(r, 2).value):
        name = T.cell(r, 2).value; o = orows[name]
        nvv = [T.cell(r, c).value for c in range(1, 12)]
        if o[3:6] != nvv[3:6] or o[2] != nvv[2] or (o[7] != nvv[7]) or (o[10] or None) != (nvv[10] or None) or (o[8] != nvv[8]): E('tracking row differs vs original', name, o, nvv)
        r += 1
    print('compared with original:', args.orig)

# ---- pages
if args.pdf:
    out = Path('/tmp/v2pdf'); out.mkdir(exist_ok=True)
    pdf = X2.to_pdf(args.xlsx, out)
    n = int(re.search(r'Pages:\s+(\d+)', subprocess.run(['pdfinfo', str(pdf)], capture_output=True, text=True).stdout)[1])
    texts = subprocess.run(['pdftotext', '-layout', str(pdf), '-'], capture_output=True, text=True).stdout.split('\f')
    starts = {}
    for i, t in enumerate(texts[:n]):
        for ws in wb.worksheets:
            first = ws.cell(1, 1).value
            if first and first in t[:400] and ws.title not in starts and (ws.title == 'Tổng hợp' or ws.title == 'Theo dõi' or '← Về trang Tổng hợp' in t[:600]):
                starts[ws.title] = i
    order = sorted(starts.items(), key=lambda kv: kv[1]); pages = {}
    for j, (t, i0) in enumerate(order): pages[t] = (order[j + 1][1] if j + 1 < len(order) else n) - i0
    print('PDF pages total', n, pages)
    for t, p in pages.items():
        if t == 'Tổng hợp' and p != 1: E('summary pages', p)
        if t not in ('Tổng hợp', 'Theo dõi') and p > 2: E('match sheet pages > 2', t, p)

print('ERRORS:', len(errs))
for e in errs: print('  ', e)
sys.exit(1 if errs else 0)
