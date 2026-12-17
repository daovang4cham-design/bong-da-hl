"""Shared Excel template v2 (redesign of 2026-12-05) for the daily football workbook.

Pure presentation: it never computes or changes a model number. Everything numeric is
passed in (model.json, hl.json, paper-log.csv, model-config.json).

Layout rules (from the 05/12 audit):
  * one score convention everywhere: home–away
  * confidence labels are 'Cách biệt lớn / vừa / nhỏ' (gap between the pick and the 2nd-best outcome,
    unrounded: >=15 / 8–15 / <8 points) with backtest + live tracked hit rates
  * price columns: '% của em vs giá HL đúng cửa em chọn' and a separate, clearly-labelled
    'Cửa khác đang rẻ hơn ước tính – không phải lựa chọn chính' (never highlighted as a pick)
  * print: Summary 1 page wide (landscape), every match sheet <= 2 pages, tracking sheet 1 page wide
  * tracking totals are formulas (cached values added by LibreOffice recalc in finalize())
"""
import csv, json, math, os, re, shutil, subprocess, tempfile, datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

ROOT = Path(__file__).resolve().parents[2]
CFG = json.load(open(ROOT / 'data' / 'model-config.json'))

# ------------------------------------------------------------------ bands
CONF_KEYS = ['cao', 'trung bình', 'thấp / khó đoán']           # keys used in model.json / paper-log.csv
BAND_LABEL = {'cao': 'Cách biệt lớn', 'trung bình': 'Cách biệt vừa', 'thấp / khó đoán': 'Cách biệt nhỏ'}
BAND_COND = {'cao': '15 điểm % trở lên', 'trung bình': 'từ 8 đến dưới 15 điểm %', 'thấp / khó đoán': 'dưới 8 điểm %'}

def conf_of_gap(g):
    return 'cao' if g >= 15 else ('trung bình' if g >= 8 else 'thấp / khó đoán')

def band_label(conf):
    return BAND_LABEL[conf]

def gap_str(g):
    """Gap shown with 1 decimal, but never in a way that crosses a band edge (14.96 -> '14,96')."""
    s = round(g, 1)
    if conf_of_gap(s) != conf_of_gap(g):
        return vn(math.floor(g * 100) / 100, 2)
    return vn(s, 1)

def band_stats():
    """Backtest hit rate per band from model-config.json (backtest_with_v2.by_conf, e.g. '101/152=66.4%')."""
    by = CFG['backtest_with_v2']['by_conf']; n_all = CFG['backtest_with_v2']['n']
    out = {}
    for key, ck in (('cao', 'cao'), ('trung bình', 'trung binh'), ('thấp / khó đoán', 'thap')):
        m = re.match(r'^(\d+)/(\d+)=([\d.]+)%$', by[ck])
        out[key] = dict(k=int(m[1]), n=int(m[2]), rate=float(m[3]) / 100)
    out['_all'] = dict(n=n_all, rate=CFG['backtest_with_v2']['acc'])
    return out
BT = band_stats()

# ------------------------------------------------------------------ formatting helpers
vn = lambda x, d=1: f"{x:.{d}f}".replace('.', ',')
P = lambda x: vn(x * 100, 1) + '%'            # 0.462 -> '46,2%'
def pr(x): return vn(x, 3)                    # price 0.47 -> '0,470'
def bt_text(conf):
    b = BT[conf]; return f"{b['k']}/{b['n']} = {vn(b['rate']*100,1)}%"
WEEKDAY = ['thứ Hai', 'thứ Ba', 'thứ Tư', 'thứ Năm', 'thứ Sáu', 'thứ Bảy', 'Chủ nhật']

TIT = Font(bold=True, size=14, color="1F3864"); SEC = Font(bold=True, size=12, color="FFFFFF"); B = Font(bold=True)
GREY_I = Font(italic=True, color="595959"); LINK = Font(color="0563C1", underline="single")
SECF = PatternFill("solid", fgColor="2F5597"); HF = PatternFill("solid", fgColor="D9E2F3"); LF = PatternFill("solid", fgColor="F2F2F2")
PF = PatternFill("solid", fgColor="E2EFDA")       # green = the pick (only ever used for the pick)
OKF = PatternFill("solid", fgColor="C6EFCE"); OKFONT = Font(bold=True, color="006100")
BADF = PatternFill("solid", fgColor="FFC7CE"); BADFONT = Font(bold=True, color="9C0006")
th = Side(style="thin", color="BFBFBF"); BOX = Border(left=th, right=th, top=th, bottom=th)
WR = Alignment(wrap_text=True, vertical="top"); CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)

def lines(text, width):
    if text is None: return 1
    n = 0
    for para in str(text).split('\n'):
        n += max(1, math.ceil(len(para) / max(1.0, width * 1.0)))
    return n

def put(ws, r, c, v, font=None, fill=None, fmt=None, border=True, al=None):
    x = ws.cell(r, c, v); x.alignment = al or WR
    if font: x.font = font
    if fill: x.fill = fill
    if fmt: x.number_format = fmt
    if border: x.border = BOX
    return x

class Grid:
    """A sheet with fixed column widths; every writer tracks the row cursor and sets row heights itself."""
    def __init__(self, ws, widths):
        self.ws, self.w = ws, widths
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
        self.n = len(widths)
    def width(self, c, sp=1): return sum(self.w[c - 1:c - 1 + sp])
    def row(self, r, vals, spans=None, font=None, fill=None, fmts=None, fonts=None, fills=None, border=True, al=None, min_h=None):
        spans = spans or [1] * len(vals); c = 1; h = 1
        for i, v in enumerate(vals):
            sp = spans[i]
            x = put(self.ws, r, c, v, font=(fonts[i] if fonts and fonts[i] else font), fill=(fills[i] if fills and fills[i] else fill),
                    fmt=(fmts[i] if fmts else None), border=border, al=al)
            for k in range(1, sp): put(self.ws, r, c + k, None, fill=(fills[i] if fills and fills[i] else fill), border=border)
            if sp > 1: self.ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + sp - 1)
            if isinstance(v, str) and not v.startswith('='): h = max(h, lines(v, self.width(c, sp)))
            c += sp
        if h > 1 or min_h: self.ws.row_dimensions[r].height = max(min_h or 0, 15 * h + 3)
        return r + 1
    def sec(self, r, title):
        for c in range(1, self.n + 1): self.ws.cell(r, c).fill = SECF
        put(self.ws, r, 1, title, font=SEC, fill=SECF, border=False, al=Alignment(vertical="center"))
        self.ws.row_dimensions[r].height = 20
        return r + 1
    def text(self, r, t, fill=None, font=None, bold_prefix=None):
        self.ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=self.n)
        put(self.ws, r, 1, t, fill=fill, font=font, border=False)
        if fill:
            for c in range(2, self.n + 1): self.ws.cell(r, c).fill = fill
        self.ws.row_dimensions[r].height = max(18, 15 * lines(t, self.width(1, self.n)) + 4)
        return r + 1
    def title(self, r, t, link_back=False):
        self.ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=self.n)
        put(self.ws, r, 1, t, font=TIT, border=False, al=Alignment(vertical="center", wrap_text=True))
        self.ws.row_dimensions[r].height = 26
        return r + 1

def internal_link(cell, sheet, text=None):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=text or sheet)
    cell.font = LINK

def url_link(cell, url):
    cell.hyperlink = url; cell.font = LINK

# ------------------------------------------------------------------ data helpers
def largest_remainder(p):
    t = [x * 1000 for x in p]; f = [math.floor(x) for x in t]; need = 1000 - sum(f)
    for i in sorted(range(3), key=lambda i: -(t[i] - f[i]))[:need]: f[i] += 1
    return [x / 1000 for x in f]

def alias_team(d):
    """FotMob match name -> the name used inside the team's own fixture list."""
    d2 = dict(d)
    for s, k in (('h', 'home'), ('a', 'away')):
        common = set.intersection(*[{x['home'], x['away']} for x in d[s + '_last6']]); assert len(common) == 1
        d2[k] = {'name': list(common)[0]}
    return d2

def mark_penalties(D, folder='.'):
    """FotMob status.reason == penalties_short -> x['pen']=True on last6 rows (so a level score keeps its real result)."""
    for _mid, _d in D.items():
        for _s, _tm in (('h', 'home'), ('a', 'away')):
            tj = json.load(open(f"{folder}/team_{_d[_tm]['id']}.json"))
            pens = {(f['status']['utcTime'][:10], f['home']['name'], f['away']['name']) for f in tj['fixtures']['allFixtures']['fixtures']
                    if f['status'].get('finished') and (f['status'].get('reason') or {}).get('shortKey') == 'penalties_short'}
            for x in _d[_s + '_last6']:
                if (x['date'], x['home'], x['away']) in pens: x['pen'] = True

def kickoff_vn(utc_str):
    return datetime.datetime.strptime(utc_str[:16], '%Y-%m-%dT%H:%M') + datetime.timedelta(hours=7)

def price_texts(m, h, a):
    """-> (text for the pick's own price, text for other cheaper outcomes). Pure wording; flags use the same
    threshold as before (unrounded model - ask >= 0.05) and are only ever applied to NON-pick outcomes."""
    labs = [h + ' thắng', 'Hòa', a + ' thắng']; pk = m['pick']
    ask = m['asks'][pk]; mine = m['disp'][pk]
    diff = round(mine * 100 - ask * 100, 1)
    rel = 'bằng giá' if abs(diff) < 0.05 else (f"cao hơn giá {vn(abs(diff),1)} điểm %" if diff > 0 else f"thấp hơn giá {vn(abs(diff),1)} điểm %")
    own = f"{labs[pk]}: em {P(mine)} – giá HL {pr(ask)} → em {rel}"
    others = [f"{labs[i]}: em {P(m['disp'][i])} > giá {pr(m['asks'][i])}" for i in range(3) if i != pk and m['model'][i] - m['asks'][i] >= 0.05]
    return own, others

OTHER_DISCLAIMER = 'Không phải lựa chọn chính của em, không phải lời khuyên mua. '

# ------------------------------------------------------------------ Totalis fees + "No đội yếu hơn" (2026-12-15)
# Totalis (docs.totalis.trade/hyperliquid/limits-and-fees, Nov–Dec 2026): single builder fee max(0.1%, 0.6% x (1 - price)) of the filled
# value, rounded down to 0.001%; Hyperliquid charges nothing to open an outcome position and ~0.07% x 2 (deployerFeeScale 1, tier 0 –
# estimate, rate at settlement not published) when it settles. Combos: 1.5% of stake on entry, 1% of profit on a win.
HL_SETTLE_FEE = 0.0014
COMBO_ENTRY_FEE = 0.015; COMBO_PROFIT_FEE = 0.01
def totalis_single_rate(price):
    return math.floor(max(0.001, 0.006 * (1 - price)) * 1e5 + 1e-9) / 1e5
def single_breakeven(price):
    """probability needed to break even on a Totalis single bought at `price` and held to settlement (fees included)."""
    return price * (1 + totalis_single_rate(price)) / (1 - HL_SETTLE_FEE)
def combo_net_multiple(gross_multiple):
    """USDC received per 1 USDC staked if every leg wins, after the 1.5% entry fee and the 1% profit fee."""
    net = 1 - COMBO_ENTRY_FEE; pay = gross_multiple   # Totalis example: stake 10, payout 25 -> net stake 9.85, profit 15.15, receive 24.8485
    return pay - COMBO_PROFIT_FEE * max(0.0, pay - net)
def combo_gross_needed(net_multiple):
    """gross quoted multiple needed so that the net multiple after Totalis fees equals net_multiple."""
    net = 1 - COMBO_ENTRY_FEE
    return (net_multiple - COMBO_PROFIT_FEE * net) / (1 - COMBO_PROFIT_FEE)
def no_option(m, h, a, legs, caveat=None):
    """'No <weaker team>' = the weaker team (lower model win %) does not win. Uses display (rounded) % like the rest of the sheet."""
    weak = 0 if m['model'][0] < m['model'][2] else 2
    team = h if weak == 0 else a
    prob = round(1 - m['disp'][weak], 3); prob_unr = 1 - m['model'][weak]
    ask = legs[weak]['no_ask']; rate = totalis_single_rate(ask); be = single_breakeven(ask)
    diff = round(prob * 100 - be * 100, 1)
    if diff >= 3: verdict = f"đáng cân nhắc (em cao hơn giá cả phí {vn(diff,1)} điểm %)"
    elif diff >= 0: verdict = f"chỉ cao hơn giá cả phí {vn(diff,1)} điểm %, chưa tới 3 điểm – chưa đáng"
    else: verdict = f"theo ước tính của em là đắt hơn giá trị (thấp hơn giá cả phí {vn(-diff,1)} điểm %)"
    band = conf_of_gap(m['gap'])
    main = 'No' if (band != 'cao' or caveat) else 'Yes'
    why_main = ('mức cách biệt ' + BAND_LABEL[band].split(' ')[-1] if band != 'cao' else 'lựa chọn Yes kém chắc: ' + caveat) if main == 'No' else 'cách biệt lớn, không có lưu ý'
    txt = (f"No {team} ({team} không thắng = {[a, '', h][weak]} thắng hoặc hòa): em {P(prob)} – giá No {pr(ask)} "
           f"(cả phí Totalis {vn(rate*100,3).rstrip('0').rstrip(',')}% và phí Hyperliquid ~0,14% khi kết thúc ≈ {pr(be)}) → {verdict}.")
    main_txt = (f"Lựa chọn chính: No {team} ({why_main}). " if main == 'No' else f"Lựa chọn chính: Yes – {[h + ' thắng', 'Hòa', a + ' thắng'][m['pick']]} ({why_main}). ") + \
               f"No thắng thường xuyên hơn nhưng trả ít hơn: trả {pr(ask)} để nhận 1 USDC nếu {team} không thắng."
    return dict(weak=weak, team=team, prob=prob, prob_unr=prob_unr, ask=ask, rate=rate, be=be, diff=diff, verdict=verdict, main=main, text=txt, main_txt=main_txt)

def others_cell_text(others):
    return (OTHER_DISCLAIMER + '; '.join(others)) if others else 'Không có'

# ------------------------------------------------------------------ tracking (paper-log) helpers
def load_log(path):
    return list(csv.DictReader(open(path)))

def load_kickoffs(path):
    p = Path(path)
    if not p.exists(): return {}
    return {(r['date'], r['match']): r['kickoff_vn'] for r in csv.DictReader(open(p))}

def live_rates(log):
    out = {k: [0, 0] for k in CONF_KEYS}; allc = [0, 0]
    for x in log:
        if x['correct'] in ('0', '1'):
            c = x['correct'] == '1'; out[x['confidence']][1] += 1; out[x['confidence']][0] += c; allc[1] += 1; allc[0] += c
    out['_all'] = allc; return out

def write_tracking(wb, log, kick, date_label, name='Theo dõi'):
    ws = wb.create_sheet(name)
    W = [17, 30, 24, 9, 8, 9, 17, 11, 12, 22, 10, 14, 9, 9, 10]; g = Grid(ws, W)
    r = g.title(1, f'Theo dõi dự đoán bóng đá – cập nhật {date_label} (giờ Việt Nam, UTC+7)')
    r = g.text(r, 'Chỉ tính các trận đã đá xong. Phần "Tổng kết" bên dưới tự tính bằng công thức từ bảng chi tiết (không nhập tay). '
                  f'"Kiểm tra lại" = chạy mô hình trên {CFG["backtest_with_v2"]["n"]} trận cũ; "Đã theo dõi thật" = các trận em dự đoán trước khi đá. Số trận theo dõi thật còn ít nên chỉ để tham khảo.', fill=LF)
    r += 1
    totals_hdr = r
    r = g.row(r, ['Nhóm', 'Số trận đã có kết quả', 'Đúng', 'Tỷ lệ đúng (đã theo dõi thật)', f'Tỷ lệ đúng khi kiểm tra lại {CFG["backtest_with_v2"]["n"]} trận cũ'],
              spans=[2, 2, 1, 3, 3], font=B, fill=HF, al=CEN, min_h=34)
    first_tot = r
    groups = [('Tất cả', None)] + [(BAND_LABEL[k], k) for k in CONF_KEYS] + [(NO_LABEL, 'NO')] + [(NO_LABEL + ' – ' + BAND_LABEL[k], 'NO:' + k) for k in CONF_KEYS]   # 2026-12-15: No tallies
    # detail table position is known only after we count rows -> compute
    detail_hdr = first_tot + len(groups) + 1
    d1 = detail_hdr + 1; d2 = d1 + len(log) - 1
    K = f'$K${d1}:$K${d2}'; G = f'$G${d1}:$G${d2}'; O = f'$O${d1}:$O${d2}'
    for lab, key in groups:
        if key and key.startswith('NO'):
            if key == 'NO': n = f'=COUNTIF({O},"Đúng")+COUNTIF({O},"Sai")'; c = f'=COUNTIF({O},"Đúng")'
            else:
                bl = BAND_LABEL[key[3:]]
                n = f'=COUNTIFS({G},"{bl}",{O},"Đúng")+COUNTIFS({G},"{bl}",{O},"Sai")'; c = f'=COUNTIFS({G},"{bl}",{O},"Đúng")'
            r = g.row(r, [lab, n, c, f'=IF(C{r}=0,"",E{r}/C{r})', 'không áp dụng'], spans=[2, 2, 1, 3, 3], fmts=[None, '0', '0', '0.0%', None], al=Alignment(vertical="center", horizontal="left"))
            continue
        if key is None:
            n = f'=COUNTIF({K},"Đúng")+COUNTIF({K},"Sai")'; c = f'=COUNTIF({K},"Đúng")'
            btr = BT['_all']['rate']
        else:
            n = f'=COUNTIFS({G},A{r},{K},"Đúng")+COUNTIFS({G},A{r},{K},"Sai")'; c = f'=COUNTIFS({G},A{r},{K},"Đúng")'
            btr = BT[key]['rate']
        r = g.row(r, [lab, n, c, f'=IF(C{r}=0,"",E{r}/C{r})', btr], spans=[2, 2, 1, 3, 3], fmts=[None, '0', '0', '0.0%', '0.0%'], al=Alignment(vertical="center", horizontal="left"))
    TOT = {lab: first_tot + i for i, (lab, _) in enumerate(groups)}
    r += 1
    assert r == detail_hdr, (r, detail_hdr)
    hdr = ['Giờ đá (UTC+7)', 'Trận (nhà – khách)', 'Em chọn', 'Nhà %', 'Hòa %', 'Khách %', 'Mức cách biệt', 'Giá HL (cửa em chọn)', 'Tỷ số (nhà–khách)', 'Kết quả thực tế', 'Đúng / Sai', 'No đội yếu hơn', 'Em % (No)', 'Giá No', 'No: Đúng / Sai']
    r = g.row(r, hdr, font=B, fill=HF, al=CEN, min_h=34)
    missing = []
    def _ko(x):
        ko = kick.get((x['date'], x['match'])); return ko or (x['date'] + ' 99:99')
    for x in sorted(log, key=_ko):
        ko = kick.get((x['date'], x['match']))
        if ko: kov = datetime.datetime.strptime(ko, '%Y-%m-%d %H:%M')
        else: kov = f"ngày {x['date']} (chưa rõ giờ)"; missing.append((x['date'], x['match']))
        sc = x['score'] or 'chưa đá'; ok = {'1': 'Đúng', '0': 'Sai'}.get(x['correct'], '')
        ask = float(x['hl_ask']) if x['hl_ask'] else 'không có'
        nok = {'1': 'Đúng', '0': 'Sai'}.get(x.get('no_correct') or '', '')
        vals = [kov, x['match'], x['outcome'], float(x['model_home']), float(x['model_draw']), float(x['model_away']), BAND_LABEL[x['confidence']], ask, sc, x['result'] or '', ok,
                ('No ' + x['no_team']) if x.get('no_team') else '', float(x['no_model_prob']) if x.get('no_model_prob') else '', float(x['no_ask']) if x.get('no_ask') else 'chưa có dữ liệu', nok]
        fm = ['dd/mm/yyyy hh:mm', None, None, '0.0%', '0.0%', '0.0%', None, '0.000', None, None, None, None, '0.0%', '0.000', None]
        r0 = r
        r = g.row(r, vals, fmts=fm)
        for c in (4, 5, 6): ws.cell(r0, c).alignment = Alignment(horizontal="right", vertical="top")
        for c in (7, 8, 9): ws.cell(r0, c).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        if ok == 'Đúng': ws.cell(r0, 11).fill = OKF; ws.cell(r0, 11).font = OKFONT
        if ok == 'Sai': ws.cell(r0, 11).fill = BADF; ws.cell(r0, 11).font = BADFONT
        ws.cell(r0, 11).alignment = Alignment(horizontal="center", vertical="top")
        if nok == 'Đúng': ws.cell(r0, 15).fill = OKF; ws.cell(r0, 15).font = OKFONT
        if nok == 'Sai': ws.cell(r0, 15).fill = BADF; ws.cell(r0, 15).font = BADFONT
        ws.cell(r0, 15).alignment = Alignment(horizontal="center", vertical="top")
    ws.freeze_panes = None
    r += 1
    r = g.text(r, 'Đây chỉ là phân tích, không phải cam kết thắng. Tỷ số luôn ghi theo thứ tự nhà – khách (theo tên trận). Một số dòng ngày 04/12 là trận được xem riêng; các trận chưa đá được phân tích lại ở các bản tin sau nên % là số mới nhất. Cột "No đội yếu hơn" (từ 14/12, tính lại cho các trận cũ) = đội có % thắng thấp hơn KHÔNG thắng; giá No chỉ có từ 14/12.', fill=LF)
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4; ws.page_margins.top = ws.page_margins.bottom = 0.5
    return ws, TOT, missing

# ------------------------------------------------------------------ summary
SUM_W = [17, 16, 21, 14, 7, 7, 8, 14, 36, 34, 24, 32, 8, 40]
NO_LABEL = 'No đội yếu hơn'
NO_HDR = 'No đội yếu hơn (đội yếu hơn không thắng) – em % vs giá No, lựa chọn chính'

def write_summary(wb, ctx, TOT):
    ws = wb.active; ws.title = 'Tổng hợp'; g = Grid(ws, SUM_W)
    r = g.title(1, f"Bản tin bóng đá Hyperliquid – {ctx['date_label']} (giờ Việt Nam, UTC+7)")
    win = f" đến {ctx['window']}" if ctx.get('window') else ''
    r = g.text(r, f"Chỉ gồm trận đá từ giờ{win} (UTC+7) có giá mua đội nhà thắng hoặc đội khách thắng trên Hyperliquid từ 0,40 đến 0,60. "
                  f"Hôm nay có {ctx['n_qual']} trận đạt điều kiện; em chọn {len(ctx['order'])} trận, ưu tiên đội lớn.")
    r += 1
    r = g.sec(r, 'Cách đọc bảng này')
    legend = [
        'Mỗi hàng là một trận. Cột "Em chọn" là kết quả em thấy dễ xảy ra nhất. Bấm chữ xanh ở cột "Chi tiết" để mở trang phân tích đầy đủ của trận đó (mục A đến K).',
        '% (Nhà / Hòa / Khách) = ước tính của mô hình của em, tính từ số liệu bóng đá (xG, phong độ, sân nhà/khách, lực lượng, thể lực). Đã làm tròn, cộng lại đúng 100%. Chỉ dùng số liệu bóng đá.',
        'Giá HL (Hyperliquid) = số USDC phải trả để nhận 1 USDC nếu kết quả đó xảy ra (ví dụ 0,475 nghĩa là trả 0,475 USDC). Giá lấy lúc khoảng 10:00 giờ Việt Nam (UTC+7) và có thể đổi trước giờ đá.',
        'Mức cách biệt = em hơn kết quả đứng thứ hai bao nhiêu điểm % (tính trên số chưa làm tròn). Cách biệt càng lớn thì lựa chọn càng đáng tin; bảng dưới cho thấy tỷ lệ đúng thật của từng mức.',
    ]
    legend.append('"No đội yếu hơn" = đặt cửa No cho đội có % thắng thấp hơn, tức là đội đó KHÔNG thắng (đội kia thắng hoặc hòa). Cửa này đúng thường xuyên hơn nhưng trả ít hơn (ví dụ trả 0,72 để nhận 1). Em so % của em với giá No cộng phí Totalis; chỉ ghi "đáng cân nhắc" khi em cao hơn ít nhất 3 điểm %. Đặt trên Totalis (giá đơn lẻ trên Totalis = giá Hyperliquid).')
    for t in legend: r = g.text(r, '• ' + t)
    # band table
    hdr = ['Mức cách biệt', 'Điều kiện', f'Kiểm tra lại {CFG["backtest_with_v2"]["n"]} trận cũ: tỷ lệ đúng', f'Số trận đúng / tổng ({CFG["backtest_with_v2"]["n"]} trận cũ)', 'Đã theo dõi thật: đúng / số trận', 'Đã theo dõi thật: tỷ lệ đúng']
    r = g.row(r, hdr, spans=[2, 2, 2, 2, 1, 1], font=B, fill=HF, al=CEN, min_h=48)
    # last two header cells live in I and J (widths 36/34) – fine
    for k in CONF_KEYS:
        b = BT[k]; tr = TOT[BAND_LABEL[k]]
        r0 = r
        r = g.row(r, [BAND_LABEL[k], f'em hơn kết quả thứ hai {BAND_COND[k]}', b['rate'], f"{b['k']}/{b['n']}",
                      f"='Theo dõi'!E{tr}&\"/\"&'Theo dõi'!C{tr}", f"='Theo dõi'!F{tr}"],
                  spans=[2, 2, 2, 2, 1, 1], fmts=[None, None, '0.0%', None, None, '0.0%'], fonts=[B, None, None, None, None, None], al=Alignment(vertical="center", wrap_text=True))
        ws.cell(r0, 5).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r0, 9).alignment = Alignment(horizontal="center", vertical="center"); ws.cell(r0, 10).alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r0].height = 32
    lo = 1 - BT['cao']['rate']
    r = g.text(r, f"Nghĩa là kể cả mức \"Cách biệt lớn\" vẫn sai khoảng {vn(lo*100,0)}% số trận. Phân tích, không phải cam kết thắng. Đội hình chính thức chỉ có khoảng 1 tiếng trước giờ đá.", fill=LF)
    r += 1
    # main table
    hdr = ['Giờ đá (UTC+7)', 'Giải', 'Trận (nhà – khách)', 'Em chọn', 'Nhà %', 'Hòa %', 'Khách %', 'Mức cách biệt', 'Lý do (1 câu)', 'Vắng quan trọng',
           '% của em vs giá HL đúng cửa em chọn', 'Cửa khác đang rẻ hơn ước tính – không phải lựa chọn chính (nếu có)', 'Chi tiết', NO_HDR]
    ws.row_dimensions[r].height = 62
    r = g.row(r, hdr, font=B, fill=HF, al=CEN, min_h=62)
    first = r
    for rowd in ctx['rows']:
        m = rowd['m']; h, a = rowd['h'], rowd['a']
        own, others = price_texts(m, h, a)
        gs = gap_str(m['gap'])
        vals = [rowd['kick'], rowd['lg'], f"{h} – {a}", rowd['pickname'], *m['disp'], f"{BAND_LABEL[m['conf']]}\n({gs} điểm %)",
                rowd['why'], rowd['absent'], own, others_cell_text(others), 'Mở', rowd['no']['text'] + ' ' + rowd['no']['main_txt']]
        fm = ['dd/mm/yyyy\nhh:mm'.replace('\n', ' '), None, None, None, '0.0%', '0.0%', '0.0%', None, None, None, None, None, None, None]
        r0 = r
        r = g.row(r, vals, fmts=fm, min_h=rowd.get('min_h'))
        ws.cell(r0, 4).fill = PF; ws.cell(r0, 4).font = B
        for c in (5, 6, 7): ws.cell(r0, c).alignment = Alignment(horizontal="center", vertical="top")
        ws.cell(r0, 1).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        ws.cell(r0, 8).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        if others: ws.cell(r0, 12).font = GREY_I; ws.cell(r0, 12).fill = LF      # grey, never yellow, never a 'pick' colour
        else: ws.cell(r0, 12).font = GREY_I
        c = ws.cell(r0, 13); internal_link(c, rowd['code'], 'Mở'); c.alignment = Alignment(horizontal="center", vertical="top")
        # row height: from the longest wrapped text
        ws.cell(r0, 14).fill = PF if rowd['no']['main'] == 'No' else PatternFill()
        hh = max(lines(why := rowd['why'], g.width(9)), lines(rowd['absent'], g.width(10)), lines(own, g.width(11)), lines(others_cell_text(others), g.width(12)), lines(rowd['no']['text'] + ' ' + rowd['no']['main_txt'], g.width(14)), 2)
        ws.row_dimensions[r0].height = 15 * hh + 6
    r += 1
    r = g.text(r, 'Giá HL ở cột "% của em vs giá HL đúng cửa em chọn" là giá của chính kết quả em chọn. Cột "Cửa khác đang rẻ hơn ước tính" chỉ ghi khi % của em cao hơn giá mua ít nhất 5 điểm % cho một kết quả KHÁC lựa chọn chính; đó không phải lựa chọn của em và không phải lời khuyên mua.')
    if ctx.get('others_note'): r = g.text(r, ctx['others_note'], fill=LF)
    if ctx.get('combo_text'):   # 2026-12-15
        r0 = r; r = g.text(r, 'Combo ưu tiên trên Totalis: ' + ctx['combo_text'] + ' (chi tiết ở trang Combo)', fill=PF, font=B)
        internal_link(ws.cell(r0, 1), 'Combo', ws.cell(r0, 1).value); ws.cell(r0, 1).font = B
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3; ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.sheet_view.showGridLines = False
    return ws

# ------------------------------------------------------------------ one match sheet (sections A–K)
MW = [24, 18, 34, 14, 14, 26]       # 130 chars wide

def write_match_sheet(wb, x):
    """x: dict with everything for one match (see build_daily_v2.py). Sections A–K kept."""
    m = x['m']; d = x['d']; I = x['I']; h, a = x['h'], x['a']; lg = x['lgn']; ws = wb.create_sheet(I['code']); g = Grid(ws, MW)
    r = g.title(1, f"{h} – {a}")
    c = ws.cell(r, 1, '← Về trang Tổng hợp'); internal_link(c, 'Tổng hợp', '← Về trang Tổng hợp'); r += 2
    # A
    r = g.sec(r, 'A. Thông tin trận')
    r = g.row(r, ['Mục', 'Nội dung'], spans=[1, 5], font=B, fill=HF)
    for k, v in [['Giờ đá (UTC+7)', I['vn']], ['Giải', I['lg']], ['Sân và trọng tài', x['venue_txt']], ['HLV', f"{h}: {d['h_coach']} | {a}: {d['a_coach']}"]]:
        r = g.row(r, [k, v], spans=[1, 5], fills=[LF, None], fonts=[B, None])
    r0 = r; r = g.row(r, ['Trang trận (FotMob)', f"https://www.fotmob.com/match/{x['mid']}"], spans=[1, 5], fills=[LF, None], fonts=[B, None]); url_link(ws.cell(r0, 2), f"https://www.fotmob.com/match/{x['mid']}")
    r += 1
    # B
    r = g.sec(r, 'B. Dự đoán của em')
    gs = gap_str(m['gap']); lv = x['live'][m['conf']]
    live_txt = f"Đã theo dõi thật: đúng {lv[0]}/{lv[1]} trận" if lv[1] else 'Đã theo dõi thật: chưa có trận nào'
    r = g.row(r, ['Em chọn', f'{h} thắng', 'Hòa', f'{a} thắng', 'Mức cách biệt', 'Tỷ lệ đúng của mức này'], font=B, fill=HF, al=CEN)
    rp = r
    r = g.row(r, [x['pickname'], *m['disp'], f"{BAND_LABEL[m['conf']]}\n({gs} điểm %)",
                  f"Kiểm tra lại {CFG['backtest_with_v2']['n']} trận cũ: đúng {bt_text(m['conf'])}.\n{live_txt}."],
              fmts=[None, '0.0%', '0.0%', '0.0%', None, None], fills=[PF, None, None, None, None, None], fonts=[B, None, None, None, None, None], min_h=50)
    for cc in (2, 3, 4): ws.cell(rp, cc).alignment = Alignment(horizontal="center", vertical="top")
    ws.cell(rp, 5).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
    r = g.text(r, 'Lý do (từ số liệu bóng đá):', font=B)
    for w in x['why']: r = g.text(r, '• ' + w)
    r += 1
    # C
    if x.get('c_title'):   # 2026-12-08: cross-league ties name each team's domestic league
        r = g.sec(r, x['c_title'])
    else:
        r = g.sec(r, f"C. Bảng xếp hạng ({lg[0]}, {d['h_nteams']} đội)")
    ht, at = d['h_table'], d['a_table']; hv, av = d['h_venue'], d['a_venue']
    r = g.row(r, ['Chỉ số', h, a], spans=[2, 2, 2], font=B, fill=HF)
    for row in [['Hạng', f"{ht['pos']}/{d['h_nteams']}", f"{at['pos']}/{d['a_nteams']}"], ['Số trận', ht['pl'], at['pl']], ['Điểm', ht['pts'], at['pts']],
                ['Điểm/trận', round(m['ppgH'], 2), round(m['ppgA'], 2)], ['Thắng-Hòa-Thua', f"{ht['w']}-{ht['d']}-{ht['l']}", f"{at['w']}-{at['d']}-{at['l']}"],
                ['Bàn thắng-thua', ht['sc'], at['sc']],
                [f'Sân nhà (của {h}) / sân khách (của {a})', f"{hv['w']}T {hv['d']}H {hv['l']}B, bàn {hv['sc']} ({hv['pl']} trận)", f"{av['w']}T {av['d']}H {av['l']}B, bàn {av['sc']} ({av['pl']} trận)"]] + list(x.get('c_extra') or []):
        r = g.row(r, row, spans=[2, 2, 2], al=Alignment(wrap_text=True, vertical="top", horizontal="left"))
    r += 1
    # D
    r = g.sec(r, 'D. Phong độ gần nhất (mọi giải, 8 trận đã đá)')
    for s, nm in (('h', h), ('a', a)):
        r = g.text(r, nm, font=B)
        r = g.row(r, ['Ngày', 'Giải', 'Trận (nhà – khách)', 'Tỷ số (nhà–khách)', 'Sân của ' + nm, f'Kết quả của {nm}'], font=B, fill=HF, al=CEN, min_h=32)
        for row in x['form'][s]:
            r0 = r; r = g.row(r, row)
            res = row[5]; cl = ws.cell(r0, 6)
            if res.startswith('Thắng'): cl.fill = OKF; cl.font = OKFONT
            elif res.startswith('Thua'): cl.fill = BADF; cl.font = BADFONT
        r += 0
    if x.get('venue_labels'):
        vl_h, vl_a = x['venue_labels']
        r = g.text(r, f"Phong độ sân nhà của {h} ({vl_h}, 3 trận gần nhất): {x['venue_last_h']}. Phong độ sân khách của {a} ({vl_a}, 3 trận gần nhất): {x['venue_last_a']}.", fill=LF)
    else:
        r = g.text(r, f"Phong độ sân nhà của {h} ({lg[1]}, 3 trận gần nhất): {x['venue_last_h']}. Phong độ sân khách của {a}: {x['venue_last_a']}.", fill=LF)
    r = g.text(r, 'Cách ghi: tỷ số luôn theo thứ tự nhà – khách (đội nhà ghi trước). Cột "Kết quả" là kết quả của đội đang xét, tính lại từ tỷ số và đã đối chiếu ESPN. "(luân lưu)" = hòa sau 90/120 phút rồi phân thắng thua bằng đá luân lưu.', fill=LF)
    r += 1
    # E
    r = g.sec(r, x.get('e_title') or f"E. Chỉ số xG (bàn thắng kỳ vọng, chỉ tính trận {lg[1]})")
    hh, aa = m['h'], m['a']
    r = g.row(r, ['Chỉ số (mỗi trận)', h, a], spans=[2, 2, 2], font=B, fill=HF)
    _r2 = lambda v: round(v, 2) if v is not None else 'chưa có dữ liệu'   # 2026-12-09: leagues without xG on FotMob (Slovakia, Ukraine)
    for row in [['xG tạo ra – cả mùa', _r2(hh['sf']), _r2(aa['sf'])], ['xG để lọt – cả mùa', _r2(hh['sa']), _r2(aa['sa'])],
                ['xG tạo ra – 6 trận gần nhất', _r2(hh['lf']), _r2(aa['lf'])], ['xG để lọt – 6 trận gần nhất', _r2(hh['la']), _r2(aa['la'])],
                [x.get('e_att_label') or 'Sức tấn công (50% mùa + 50% 6 trận)', round(m['att']['attH'], 2), round(m['att']['attA'], 2)], [x.get('e_def_label') or 'Sức phòng ngự – xG để lọt (50/50)', round(m['att']['defH'], 2), round(m['att']['defA'], 2)]] + list(x.get('e_extra') or []):
        r = g.row(r, row, spans=[2, 2, 2], al=Alignment(wrap_text=True, vertical="top", horizontal="left"))
    r += 1
    r = g.row(r, ['Đội', 'Ngày', 'Trận (nhà – khách)', 'Tỷ số (nhà–khách)', 'xG tạo', 'xG để lọt'], font=B, fill=HF, al=CEN)
    for s, nm in (('h', h), ('a', a)):
        for y in d[s + '_l6lg']:
            fx = f"{nm} – {y['opp']}" if y['ha'] == 'H' else f"{y['opp']} – {nm}"
            r = g.row(r, [nm, y['date'], fx, y['score'].replace(' ', ''), y['xgf'] if y['xgf'] is not None else 'chưa có dữ liệu', y['xga'] if y['xga'] is not None else 'chưa có dữ liệu'], al=Alignment(wrap_text=True, vertical="top", horizontal="left"))
    r = g.text(r, 'xG tạo / xG để lọt là của đội ở cột "Đội" trong trận đó.', fill=LF)
    r += 1
    # F
    r = g.sec(r, 'F. Cách tính từng bước')
    for t in x['steps']: r = g.text(r, t)
    r += 1
    # G
    r = g.sec(r, 'G. Đối đầu 5 trận gần nhất (gồm cả cúp; chỉ tham khảo, không đưa vào công thức)')
    r = g.row(r, ['Ngày', 'Giải', 'Đội nhà', 'Tỷ số (nhà–khách)', 'Đội khách'], spans=[1, 1, 1, 1, 2], font=B, fill=HF, al=CEN)
    for row in x['h2h']: r = g.row(r, row, spans=[1, 1, 1, 1, 2])
    r += 1
    # H
    r = g.sec(r, 'H. Lực lượng')
    r = g.row(r, ['Đội', 'Vắng / chưa chắc (mức quan trọng)'], spans=[1, 5], font=B, fill=HF)
    for k, v in [[h, I['squad_h']], [a, I['squad_a']], ['Đội hình dự kiến', x['xi_txt']], ['Cầu thủ sắp bị treo giò nếu nhận thêm thẻ', I['cards']]]:
        r = g.row(r, [k, v], spans=[1, 5], fills=[LF, None], fonts=[B, None])
    r += 1
    # I
    r = g.sec(r, 'I. Thể lực & động lực')
    r = g.text(r, I['fit']); r = g.text(r, 'Động lực: ' + I['mot']); r += 1
    # J
    r = g.sec(r, f"J. Giá trên Hyperliquid (lấy lúc ~10:00 {x['date_short']}, giờ Việt Nam UTC+7)")
    r = g.text(r, 'Giá HL = số USDC phải trả để nhận 1 USDC nếu kết quả đó xảy ra. Giá có thể đổi trước giờ đá. Hyperliquid chỉ dùng để lấy giá và chốt kết quả.', fill=LF)
    r = g.row(r, ['Kết quả', '% của em', 'Giá mua rẻ nhất (ask) – giá HL', 'Giá bán cao nhất (bid)', 'Khối lượng chờ mua (5 mức)', 'Khối lượng chờ bán (5 mức)'], font=B, fill=HF, al=CEN, min_h=34)
    labs = [f'{h} thắng', 'Hòa', f'{a} thắng']
    for i, (lab, l) in enumerate(zip(labs, x['hl']['legs'])):
        ispick = (i == m['pick'])
        r0 = r
        r = g.row(r, [lab + (' – EM CHỌN (Yes)' if ispick else ''), m['disp'][i], l['ask'], l['bid'], round(l['bid_depth5']), round(l['ask_depth5'])],
                  fmts=[None, '0.0%', '0.000', '0.000', '#,##0', '#,##0'], fills=[PF if ispick else None] + [None] * 5, fonts=[B if ispick else None] + [None] * 5)
    own, others = price_texts(m, h, a)
    r = g.text(r, '% của em vs giá HL đúng cửa em chọn – ' + own, fill=PF)
    if others: r = g.text(r, 'Cửa khác đang rẻ hơn ước tính – không phải lựa chọn chính: ' + OTHER_DISCLAIMER + '; '.join(others) + ' (khi % của em cao hơn giá mua ít nhất 5 điểm %).', fill=LF, font=GREY_I)
    else: r = g.text(r, 'Cửa khác đang rẻ hơn ước tính – không phải lựa chọn chính: không có (không kết quả nào khác mà % của em cao hơn giá mua ít nhất 5 điểm %).', fill=LF, font=GREY_I)
    if x.get('no'):   # 2026-12-15
        nx = x['no']
        r = g.text(r, 'Cửa "No đội yếu hơn" trên Totalis – ' + nx['text'], fill=PF if nx['main'] == 'No' else None)
        r = g.text(r, nx['main_txt'] + ' Giá No lấy cùng lúc với bảng trên (giá mua rẻ nhất của cửa No).')
    r += 1
    # K
    r = g.sec(r, 'K. Nguồn')
    r = g.row(r, ['Đường dẫn (bấm để mở)', f'Ngày truy cập'], spans=[5, 1], font=B, fill=HF)
    for u in x['sources']:
        r0 = r; r = g.row(r, [u, x['access_date']], spans=[5, 1], al=Alignment(wrap_text=False, vertical="top"))
        url_link(ws.cell(r0, 1), u)
    r = g.row(r, ['Giá Hyperliquid: lấy lúc ~10:00 (UTC+7) từ dữ liệu công khai của Hyperliquid (không có đường dẫn).', x['access_date']], spans=[5, 1], al=Alignment(wrap_text=True, vertical="top"))
    r = g.text(r, x['src_common'], fill=LF)
    # print setup: portrait, 1 page wide, at most 2 pages tall
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 2; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3; ws.page_margins.top = ws.page_margins.bottom = 0.35
    ws.print_options.horizontalCentered = True
    return ws

# ------------------------------------------------------------------ finalize
def lo_recalc(path):
    """Round-trip through LibreOffice so every formula also carries a cached value."""
    path = str(Path(path).resolve()); tmp = tempfile.mkdtemp(prefix='lo_rc_'); prof = tempfile.mkdtemp(prefix='lo_prof_')
    try:
        subprocess.run(['soffice', f'-env:UserInstallation=file://{prof}', '--headless', '--calc', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', tmp, path],
                       check=True, capture_output=True, timeout=180)
        out = Path(tmp) / Path(path).name
        assert out.exists(), 'LibreOffice produced no file'
        shutil.move(str(out), path)
    finally:
        shutil.rmtree(tmp, ignore_errors=True); shutil.rmtree(prof, ignore_errors=True)

def to_pdf(path, outdir):
    prof = tempfile.mkdtemp(prefix='lo_prof_')
    try:
        subprocess.run(['soffice', f'-env:UserInstallation=file://{prof}', '--headless', '--convert-to', 'pdf', '--outdir', str(outdir), str(path)], check=True, capture_output=True, timeout=240)
    finally:
        shutil.rmtree(prof, ignore_errors=True)
    return Path(outdir) / (Path(path).stem + '.pdf')


# ------------------------------------------------------------------ Combo sheet (2026-12-15)
CW = [26, 22, 12, 12, 16, 18, 40]
def write_combo_sheet(wb, cx):
    """cx: dict(date_label, verdict_text, legs=[...candidate rows...], combos=[...], log_rows=[...], tally=(k, n), notes=[...])."""
    ws = wb.create_sheet('Combo'); g = Grid(ws, CW)
    r = g.title(1, f"Combo ưu tiên trên Totalis – {cx['date_label']} (giờ Việt Nam, UTC+7)")
    c = ws.cell(r, 1, '← Về trang Tổng hợp'); internal_link(c, 'Tổng hợp', '← Về trang Tổng hợp'); r += 2
    r = g.sec(r, 'Kết luận hôm nay')
    r = g.text(r, cx['verdict_text'], fill=PF, font=B)
    r += 1
    r = g.sec(r, 'Cách em chọn combo (Totalis Combo: 2–5 chân, trả đủ chỉ khi mọi chân đều đúng)')
    for t in cx['rules']: r = g.text(r, '• ' + t)
    r += 1
    r = g.sec(r, 'Các chân có thể dùng hôm nay (mỗi trận tối đa 1 chân)')
    r = g.row(r, ['Chân (cửa trên Totalis)', 'Trận (nhà – khách)', '% của em', 'Giá HL (ask)', 'Giờ đá (UTC+7)', 'Mở cho Combo? (trong 7 ngày)', 'Ghi chú / nguồn'], font=B, fill=HF, al=CEN, min_h=34)
    for L in cx['legs']:
        r = g.row(r, [L['leg'], L['match'], L['prob'], L['ask'], L['kick'], L['open'], L['note']], fmts=[None, None, '0.0%', '0.000', 'dd/mm/yyyy hh:mm', None, None])
    r += 1
    r = g.sec(r, 'Combo đề xuất')
    if cx['combos']:
        r = g.row(r, ['Chỉ số', 'Giá trị', '', '', '', '', 'Cách tính'], spans=[1, 5, 1], font=B, fill=HF)
        for k, v, how, fmt in cx['combos']:
            r = g.row(r, [k, v, how], spans=[1, 5, 1], fmts=[None, fmt, None])
    else:
        r = g.text(r, 'Không có combo nào được đề xuất hôm nay.')
    r += 1
    r = g.sec(r, 'Theo dõi combo đã đề xuất (combo-log.csv)')
    k, n = cx['tally']
    r = g.text(r, f"Đã có kết quả: đúng {k}/{n} combo" + (f" ({vn(100*k/n,1)}%)." if n else ' (chưa có combo nào được đề xuất trước đây).'), fill=LF)
    r = g.row(r, ['Ngày', 'Các chân', '% của em', 'Giá ước tính (tích giá)', 'Tối thiểu nên nhận (lần)', 'Kết quả', 'Đúng / Sai'], font=B, fill=HF, al=CEN, min_h=34)
    if not cx['log_rows']: r = g.row(r, ['chưa có', '', '', '', '', '', ''])
    for x in cx['log_rows']:
        ok = {'1': 'Đúng', '0': 'Sai'}.get(x['correct'], '')
        r0 = r; r = g.row(r, [x['date'], x['legs'], float(x['combo_model_prob']), float(x['fair_price']), float(x['breakeven_multiple']), x['result'] or 'chưa đá', ok], fmts=[None, None, '0.0%', '0.000', '0.00', None, None])
        if ok == 'Đúng': ws.cell(r0, 7).fill = OKF; ws.cell(r0, 7).font = OKFONT
        if ok == 'Sai': ws.cell(r0, 7).fill = BADF; ws.cell(r0, 7).font = BADFONT
    r += 1
    for t in cx['notes']: r = g.text(r, t, fill=LF)
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3; ws.page_margins.top = ws.page_margins.bottom = 0.4
    return ws
