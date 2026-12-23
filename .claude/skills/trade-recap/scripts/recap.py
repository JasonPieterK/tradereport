#!/usr/bin/env python3
"""trade-recap: turn one closed trade + real candles into a 9:16 replay video.

  recap.py list  HISTORY
  recap.py video --trade trade.json|HISTORY [--pick 1,2 [--combine]] --candles FILE --style terminal|night|ledger|all
                 [--tf M15] [--range trade|4h|day] [--scale close|normal|wide|fit] [--length 30] --out DIR

Needs: Python 3.9+, Pillow, ffmpeg. openpyxl only for .xlsx history.
"""
import argparse, array, bisect, csv, io, json, math, os, random, re, shutil, subprocess, sys, tempfile, urllib.request, wave
from datetime import datetime, timedelta
from html.parser import HTMLParser
from multiprocessing import Pool
from PIL import Image, ImageDraw, ImageFont

FPS, S = 60, 3                      # draw at 1620x2880, save at 1080x1920
W, H = 540, 960

def die(msg):
    sys.exit('trade-recap: ' + msg)

# ---------------------------------------------------------------- input
def num(x):
    if isinstance(x, (int, float)): return float(x)
    t = str(x).replace('\xa0', '').replace(' ', '').replace('−', '-')
    if ',' in t and '.' not in t and re.fullmatch(r'-?\d+,\d+', t): t = t.replace(',', '.')
    t = t.replace(',', '')
    return float(t) if t not in ('', '-') else None

def when(x):
    if isinstance(x, datetime): return x
    t = str(x).strip().replace('T', ' ').replace('/', '.').replace('-', '.').rstrip('Z')
    for f in ('%Y.%m.%d %H:%M:%S', '%Y.%m.%d %H:%M', '%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M', '%Y.%m.%d'):
        try: return datetime.strptime(t, f)
        except ValueError: pass
    die(f'cannot read time "{x}" (use YYYY-MM-DD HH:MM:SS)')

def read_text(p):
    b = open(p, 'rb').read()
    if b[:2] in (b'\xff\xfe', b'\xfe\xff'): return b.decode('utf-16')
    return b.decode('utf-8-sig', 'replace')

class Rows(HTMLParser):
    def __init__(s):
        super().__init__(); s.rows, s.row, s.cell, s.skip = [], None, None, False
    def handle_starttag(s, t, a):
        if t == 'tr': s.row = []
        elif t in ('td', 'th') and s.row is not None:
            s.cell, s.skip = [], 'hidden' in (dict(a).get('class') or '')
    def handle_endtag(s, t):
        if t in ('td', 'th') and s.cell is not None:
            if not s.skip: s.row.append(''.join(s.cell).strip())
            s.cell = None
        elif t == 'tr' and s.row is not None:
            s.rows.append(s.row); s.row = None
    def handle_data(s, d):
        if s.cell is not None: s.cell.append(d)

ALIAS = {'entry_time': ['time', 'opentime', 'entrytime', 'opened'], 'ticket': ['position', 'ticket', 'order', 'deal'],
         'symbol': ['symbol', 'item', 'instrument'], 'side': ['type', 'side', 'direction'],
         'lots': ['volume', 'lots', 'size', 'qty'], 'entry': ['price', 'openprice', 'entry', 'entryprice'],
         'sl': ['s/l', 'sl', 'stoploss'], 'tp': ['t/p', 'tp', 'takeprofit'],
         'exit_time': ['time2', 'closetime', 'exittime', 'closed'], 'exit': ['price2', 'closeprice', 'exit', 'exitprice'],
         'commission': ['commission'], 'swap': ['swap'], 'profit': ['profit', 'pnl', 'p/l']}

def from_table(rows):
    """Works for MT5 report 'Positions' tables, MT4 statements and plain CSV."""
    out, col = [], None
    for r in rows:
        keys, seen = [], {}
        for c in r:
            k = re.sub(r'[^a-z/]', '', str(c if c is not None else '').lower())
            seen[k] = seen.get(k, 0) + 1
            keys.append(k + (str(seen[k]) if seen[k] > 1 else ''))
        m = {f: next((keys.index(a) for a in al if a in keys), None) for f, al in ALIAS.items()}
        if all(m[f] is not None for f in ('symbol', 'side', 'entry', 'exit', 'entry_time', 'exit_time')):
            col = m; continue
        if not col: continue
        try:
            get = lambda f: r[col[f]] if col[f] is not None and col[f] < len(r) else None
            side = str(get('side')).strip().lower()
            if side not in ('buy', 'sell', 'long', 'short'): continue
            t = {'side': 'buy' if side in ('buy', 'long') else 'sell', 'symbol': str(get('symbol')).strip(),
                 'entry_time': when(get('entry_time')), 'exit_time': when(get('exit_time')),
                 'entry': num(get('entry')), 'exit': num(get('exit'))}
            for f in ('lots', 'sl', 'tp', 'commission', 'swap', 'profit'):
                v = get(f)
                if v not in (None, ''):
                    v = num(str(v).split('/')[0])
                    if v is not None: t[f] = v
            t['ticket'] = str(get('ticket') or '')
            if t['entry'] and t['exit'] and t['symbol']: out.append(t)
        except (SystemExit, ValueError, IndexError):
            continue
    return out

def load_trades(path):
    ext = path.lower().rsplit('.', 1)[-1]
    if ext == 'json':
        d = json.loads(read_text(path)); d = d if isinstance(d, list) else [d]
        for t in d:
            for f in ('symbol', 'side', 'entry_time', 'entry', 'exit_time', 'exit'):
                if f not in t: die(f'trade JSON lacks "{f}"')
            t['entry_time'], t['exit_time'] = when(t['entry_time']), when(t['exit_time'])
        return d
    if ext in ('xlsx', 'xlsm'):
        try: import openpyxl
        except ImportError: die('install openpyxl, or export the report as HTML')
        rows = [list(r) for ws in openpyxl.load_workbook(path, data_only=True) for r in ws.iter_rows(values_only=True)]
    elif ext in ('htm', 'html'):
        p = Rows(); p.feed(read_text(path)); rows = p.rows
    else:
        text = read_text(path)
        delim = max(',;\t', key=text.split('\n', 1)[0].count)
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return from_table(rows)

def load_candles(path):
    text = read_text(path)
    if text.lstrip().startswith('{'):            # connector result saved as JSON
        j = json.loads(text); text = j.get('result') or j
        if isinstance(text, dict):
            text = 'datetime;open;high;low;close\n' + '\n'.join(
                ';'.join(str(v[k]) for k in ('datetime', 'open', 'high', 'low', 'close')) for v in text['values'])
    lines = [l for l in text.replace('\\n', '\n').splitlines() if l.strip()]
    delim = max('\t;,', key=lines[0].count)
    head = [c.strip().strip('<>').lower() for c in lines[0].split(delim)]
    if not {'open', 'high', 'low', 'close'} <= set(head): die('candle file needs open/high/low/close headers')
    out = []
    for l in lines[1:]:
        c = dict(zip(head, l.split(delim)))
        t = c.get('datetime') or (c.get('date', '') + ' ' + c.get('time', '')).strip() or c.get('time')
        out.append((when(t), float(c['open']), float(c['high']), float(c['low']), float(c['close'])))
    out.sort()
    if len(out) < 10: die('need at least 10 candles')
    return out

def find(bars, t):
    lo, hi = 0, len(bars)
    while lo < hi:
        m = (lo + hi) // 2
        if bars[m][0] <= t: lo = m + 1
        else: hi = m
    return lo - 1

def align(bars, tr, shift):
    """Broker server time often differs from the candle feed. Find the hour offset where both fills fit."""
    step = min(b[0] - a[0] for a, b in zip(bars, bars[1:]))
    rng = sorted(b[2] - b[3] for b in bars)[len(bars) // 2] or 1e-9
    def miss(h):
        worst = 0
        for t, p in ((tr['entry_time'], tr['entry']), (tr['exit_time'], tr['exit'])):
            t2 = t + timedelta(hours=h); i = find(bars, t2)
            if i < 0 or t2 - bars[i][0] >= step * 2: return None
            worst = max(worst, bars[i][3] - p, p - bars[i][2], 0)
        return worst / rng
    if shift is not None:
        m = miss(shift)
        if m is None: die('candles do not cover the trade with that --shift')
        if m > 1.5: print(f'WARNING: fills sit {m:.1f} candle ranges outside the candles; check symbol and time zone')
        return shift
    tried = [(miss(x / 2), abs(x), x / 2) for x in range(-28, 29)]
    good = sorted((m, a, h) for m, a, h in tried if m is not None and m <= 1.0)
    if not good: die('entry/exit do not match these candles. Wrong symbol, or pass --shift HOURS (candle time minus trade time)')
    good.sort(key=lambda g: (round(g[0] * 4), g[2] % 1 != 0, g[1]))   # best fit, whole hours, smallest shift
    zero = [g for g in good if g[2] == 0]
    best = zero[0] if zero and zero[0][0] <= good[0][0] + .5 else good[0]
    if best[2]: print(f'note: using time shift {best[2]:+g} h between trade history and candles; confirm it')
    return best[2]

def resample(bars, minutes):
    """Group into clock-aligned candles of the given timeframe."""
    out, key = [], None
    for b in bars:
        t = b[0]; m = (t.hour * 60 + t.minute) // minutes * minutes
        k = t.replace(hour=0, minute=0, second=0) + timedelta(minutes=m)
        if k != key: out.append((k,) + b[1:]); key = k
        else:
            g = out[-1]; out[-1] = (k, g[1], max(g[2], b[2]), min(g[3], b[3]), b[4])
    return out

# ---------------------------------------------------------------- timeline
TPB = 6                              # ticks per candle
TFS = {'M1': 1, 'M5': 5, 'M15': 15, 'M30': 30, 'H1': 60, 'H4': 240}
LEAD = 10                            # candles before the first open in 'trades' mode
SCALES = {'close': 24, 'normal': 34, 'wide': 70, 'fit': 0}

def money_parts(tr, move):
    gross = tr.get('profit')
    if gross is None:
        sym = tr['symbol'].upper()
        size = 100 if ('XAU' in sym or 'GOLD' in sym) else 5000 if 'XAG' in sym else 100000 if re.match(r'^[A-Z]{6}', sym) else 1
        gross = move * tr.get('lots', 1) * size
        if size == 100000 and sym[3:6] != 'USD': gross /= tr['exit']
        print(f'note: no profit in trade data, estimated {gross:+.2f}; add "profit" for the exact figure')
    return gross, gross + (tr.get('commission') or 0) + (tr.get('swap') or 0)

def build(trades, bars, shift, tf=None, span='trade', scale=None, lead=None):
    """trades: one or more, same symbol, in time order. All share one chart and one price scale."""
    d = timedelta(hours=shift)
    src = int(min(b[0] - a[0] for a, b in zip(bars, bars[1:])).total_seconds() // 60) or 1
    t_in, t_out = trades[0]['entry_time'] + d, max(t['exit_time'] for t in trades) + d
    if tf:
        mins = TFS[tf]
        if mins < src: die(f'candle file is M{src}; it cannot make {tf}')
    else:
        want = (t_out - (t_in.replace(hour=0, minute=0, second=0) if span == 'day' else t_in)).total_seconds() / 60
        mins = next((m for m in TFS.values() if m >= src and want / m <= (110 if span == 'day' else 70)), max(src, 240))
        if span == 'trades': mins = next((m for m in TFS.values() if m >= src and want / m <= 90), mins)
    bars = resample(bars, mins) if mins > src else bars
    ie, ix = find(bars, t_in), find(bars, t_out)
    if span == 'day':
        start = find(bars, t_in.replace(hour=0, minute=0, second=0) - timedelta(seconds=1)) + 1
        if bars[start][0] - t_in.replace(hour=0, minute=0, second=0) > timedelta(minutes=2 * mins):
            print(f'WARNING: candles start at {bars[start][0]:%H:%M}, not the start of the day')
    elif span == 'trade':
        start = max(0, ie - 40)
    elif span == 'trades':                                  # a few candles of lead-in, then open to close
        start = max(0, ie - (lead or LEAD))
    else:
        hours = float(span.rstrip('h'))
        start = max(0, find(bars, t_in - timedelta(hours=hours)))
        if bars[start][0] - (t_in - timedelta(hours=hours)) > timedelta(minutes=2 * mins): print('WARNING: candles do not reach that far back')
    bars = bars[start:ix + 1]
    keys = [[(0.0, o), (1.0, c)] for _, o, h, l, c in bars]       # price keyframes inside each candle
    def pin(t, price, after):
        i = find(bars, t)
        j = max(1, min(TPB - 1, round((t - bars[i][0]).total_seconds() / 60 / mins * TPB)))
        pos = max(i * TPB + j, after)
        i, j = pos // TPB, pos % TPB
        f = j / TPB
        keys[i] = sorted([k for k in keys[i] if abs(k[0] - f) > 1e-6] + [(f, price)])
        return pos
    legs, last = [], 0
    for tr in trades:
        same = legs and abs(legs[-1]['exit'] - tr['entry']) < 1e-9 and find(bars, tr['entry_time'] + d) == legs[-1]['tx'] // TPB
        te = legs[-1]['tx'] if same else pin(tr['entry_time'] + d, tr['entry'], last)
        tx = pin(tr['exit_time'] + d, tr['exit'], te + 1)
        last = tx + 1
        sign = 1 if tr['side'].lower() in ('buy', 'long') else -1
        move = (tr['exit'] - tr['entry']) * sign
        gross, net = money_parts(tr, move)
        digits = max(len(f'{tr[f]:.5f}'.rstrip('0').split('.')[1]) for f in ('entry', 'exit', 'sl', 'tp') if tr.get(f))
        sl = tr.get('sl') or None; tp = tr.get('tp') or None
        risk = (tr['entry'] - sl) * sign if sl else None
        legs.append(dict(pnl_up=tr['exit'] >= tr['entry'], te=te, tx=tx, sign=sign, move=move,
                         per=gross / move if move else 0, gross=gross, net=net,
                         digits=max(2, digits) if tr['entry'] > 20 else max(3, digits), sl=sl, tp=tp,
                         risk=risk if risk and risk > 0 else None, entry=tr['entry'], exit=tr['exit'],
                         side='BUY' if sign > 0 else 'SELL', lots=tr.get('lots'),
                         t0=tr['entry_time'], t1=tr['exit_time']))
    cv = curve(keys)
    flat = [path(cv, x / TPB) for x in range(len(bars) * TPB)]
    return dict(legs[0], bars=bars, flat=flat, keys=keys, cv=cv, legs=legs, done=[], symbol=trades[0]['symbol'],
                sample=any(t.get('sample') for t in trades), shift=shift, tfmin=mins,
                slots=SCALES[scale or ('fit' if span in ('day', 'trades') else 'normal')], span=span)

def smooth(x): x = max(0.0, min(1.0, x)); return x * x * (3 - 2 * x)

def curve(keys):
    """Flatten per-candle keyframes into one monotone cubic: the price keeps moving, no stop at each candle."""
    pts = {}
    for i, k in enumerate(keys):
        for f, p in k:
            pts[i + f] = p                      # at a candle edge the next open wins
    xs = sorted(pts); ys = [pts[x] for x in xs]
    d = [(ys[n + 1] - ys[n]) / (xs[n + 1] - xs[n]) for n in range(len(xs) - 1)]
    m = [d[0]] + [0 if a * b <= 0 else 2 * a * b / (a + b) for a, b in zip(d, d[1:])] + [d[-1]]
    return xs, ys, m

def path(cv, x):
    xs, ys, m = cv
    x = max(xs[0], min(xs[-1], x))
    n = max(0, min(len(xs) - 2, bisect.bisect_right(xs, x) - 1))
    h = xs[n + 1] - xs[n]; t = (x - xs[n]) / h
    return ((1 + 2 * t) * (1 - t) ** 2 * ys[n] + t * (1 - t) ** 2 * h * m[n]
            + t * t * (3 - 2 * t) * ys[n + 1] + t * t * (t - 1) * h * m[n + 1])

def view(T, k, ndone):
    return dict(T, **T['legs'][k], done=T['legs'][:ndone])

def plan(T, length=None):
    """Segments (phase, seconds, from_tick, to_tick, leg, closed_before)."""
    legs = T['legs']; n = len(legs)
    first = max(0, T['te'] - 5 * TPB) if T['span'] == 'trades' else min(T['te'], 6 * TPB) if T['span'] != 'trade' else max(0, T['te'] - 14 * TPB)
    length = max(10.0, length or (22 if T['span'] == 'day' else 14 + 4 * (n - 1)))
    fixed = 0.7 + n * (1.0 + 1.0) + 4.0
    flex = max(4.0, length - fixed)
    moves = []
    pos = first
    for leg in legs:
        moves.append((leg['te'] - pos, leg['tx'] - leg['te'])); pos = leg['tx']
    # watching gets less screen time per candle than holding a position
    total = sum(a * .15 + b for a, b in moves) or 1
    segs = [('intro', 0.7, first, first, 0, 0)]
    pos = first
    for k, (leg, (a, b)) in enumerate(zip(legs, moves)):
        if a: segs.append(('pre', max(.6, flex * a * .15 / total), pos, leg['te'], k, k))
        segs.append(('entry', 1.0, leg['te'], leg['te'], k, k))
        segs.append(('hold', max(1.5, flex * b / total), leg['te'], leg['tx'], k, k))
        segs.append(('exit', 1.0, leg['tx'], leg['tx'], k, k))
        pos = leg['tx']
    segs.append(('result', 4.0, pos, pos, n - 1, n - 1))
    return segs

def frames(T, length=None):
    """Per-frame state. Camera (y range) is smoothed here so frames can render in parallel."""
    out = []
    for phase, sec, a, b, k, nd in plan(T, length):
        n = max(2, int(sec * FPS))
        for f in range(n):
            u = f / max(1, n - 1)
            pos = a + (b - a) * (smooth(u) * .5 + u * .5)
            out.append(dict(phase=phase, f=f, t=f / FPS, u=u, pos=pos, i=len(out), k=k, nd=nd, sec=sec))
    cam = None
    bars = T['bars']; keys = T['keys']; cv = T['cv']
    follow = 1 - (1 - .07) ** (30 / FPS)
    for s in out:
        leg = T['legs'][s['k']]
        bar = max(0, min(len(bars) - 1, int(s['pos'] / TPB)))
        f = max(0.0, min(1.0, s['pos'] / TPB - bar))
        price = path(cv, bar + f)
        if s['phase'] == 'entry': price = leg['entry']
        if s['phase'] in ('exit', 'result'): price = leg['exit']
        s['price'] = price; s['bar'] = bar
        _, o, h, l, c = bars[bar]
        g = smooth(f * 1.35)                                   # wicks grow as the candle forms
        hi_ = max([o, price, o + (h - o) * g] + [p for a, p in keys[bar] if a <= f])
        lo_ = min([o, price, o + (l - o) * g] + [p for a, p in keys[bar] if a <= f])
        s['live'] = (o, hi_, lo_, price)
        back_n = T['slots'] if T['slots'] else len(bars)
        vis = bars[max(0, bar - back_n):bar] + [(None,) + s['live']]
        lo, hi = min(b[3] for b in vis), max(b[2] for b in vis)
        span = hi - lo or 1
        for lv in (leg['sl'], leg['tp']):
            if lv and s['phase'] not in ('intro', 'pre') and lo - span * .8 < lv < hi + span * .8:
                lo, hi = min(lo, lv), max(hi, lv)
        if T['span'] == 'trades':                              # open on a readable scale
            typ = sorted(b[2] - b[3] for b in bars)[len(bars) // 2] * 6
            if hi - lo < typ: mid = (hi + lo) / 2; lo, hi = mid - typ / 2, mid + typ / 2
        pad = (hi - lo or 1) * .14
        want = (lo - pad, hi + pad)
        cam = want if cam is None else tuple(c_ + (w - c_) * follow for c_, w in zip(cam, want))
        s['cam'] = (min(cam[0], price), max(cam[1], price))
        if s['phase'] in ('intro', 'pre'): pnl = 0.0
        elif s['phase'] in ('exit', 'result'): pnl = leg['gross']
        else: pnl = (price - leg['entry']) * leg['sign'] * leg['per']
        s['pnl'] = pnl
        s['banked'] = sum(l['gross'] for l in T['legs'][:s['nd']])
    return out

# ---------------------------------------------------------------- drawing
FONTDIR = os.path.join(os.environ.get('XDG_CACHE_HOME', os.path.expanduser('~/.cache')), 'trade-recap-fonts')
FAMILIES = {'Inter': [600, 800], 'RobotoCondensed': [400, 700], 'RobotoMono': [500, 700], 'SpaceGrotesk': [500, 700],
            'IBMPlexMono': [500], 'InstrumentSerif': [400], 'Geist': [400, 600], 'GeistMono': [500]}
SPEC = {'RobotoCondensed': 'Roboto+Condensed', 'RobotoMono': 'Roboto+Mono', 'SpaceGrotesk': 'Space+Grotesk',
        'IBMPlexMono': 'IBM+Plex+Mono', 'InstrumentSerif': 'Instrument+Serif', 'GeistMono': 'Geist+Mono'}

def get_fonts():
    os.makedirs(FONTDIR, exist_ok=True)
    for fam, ws in FAMILIES.items():
        for w in ws:
            p = f'{FONTDIR}/{fam}-{w}.ttf'
            if os.path.exists(p): continue
            try:
                q = SPEC.get(fam, fam) + ('' if ws == [400] else f':wght@{w}')
                css = urllib.request.urlopen(f'https://fonts.googleapis.com/css2?family={q}', timeout=20).read().decode()
                data = urllib.request.urlopen(re.search(r'url\((https://[^)]+\.ttf)\)', css).group(1), timeout=30).read()
                open(p, 'wb').write(data)
            except Exception as e:
                print(f'note: font {fam} {w} unavailable ({type(e).__name__}); using a system font')

_fc = {}
def font(name, size):
    key = (name, int(size * S))
    if key not in _fc:
        p = f'{FONTDIR}/{name}.ttf'
        if not os.path.exists(p): p = 'DejaVuSans.ttf'
        _fc[key] = ImageFont.truetype(p, key[1])
    return _fc[key]

def rgb(c, a=255):
    if isinstance(c, tuple): return c
    return tuple(int(c[i:i + 2], 16) for i in (1, 3, 5)) + (a,)

class C:
    def __init__(s, bg):
        s.im = Image.new('RGB', (W * S, H * S), bg); s.d = ImageDraw.Draw(s.im, 'RGBA')
    def rect(s, x0, y0, x1, y1, fill=None, out=None, w=1, r=0):
        if x1 <= x0 or y1 <= y0: return
        s.d.rounded_rectangle([x0 * S, y0 * S, x1 * S, y1 * S], min(r, (x1 - x0) / 2, (y1 - y0) / 2) * S,
                              fill=fill, outline=out, width=int(w * S))
    def line(s, pts, fill, w=1):
        s.d.line([(x * S, y * S) for x, y in pts], fill=fill, width=max(1, int(w * S)), joint='curve')
    def dash(s, x0, y, x1, fill, w=1, on=5, off=4):
        x = x0
        while x < x1:
            s.line([(x, y), (min(x + on, x1), y)], fill, w); x += on + off
    def circle(s, x, y, r, fill=None, out=None, w=1):
        if r > 0: s.d.ellipse([(x - r) * S, (y - r) * S, (x + r) * S, (y + r) * S], fill=fill, outline=out, width=int(w * S))
    def poly(s, pts, fill): s.d.polygon([(x * S, y * S) for x, y in pts], fill=fill)
    def text(s, x, y, t, f, fill, a='ls'): s.d.text((x * S, y * S), t, font=f, fill=fill, anchor=a)
    def tw(s, t, f): return s.d.textlength(t, font=f) / S
    def fit(s, x, y, t, name, size, fill, maxw, a='ls'):
        f = font(name, size); w = s.tw(t, f)
        if w > maxw: f = font(name, size * maxw / w)
        s.text(x, y, t, f, fill, a)

PHOSPHOR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'Phosphor-Fill.ttf')
ICONS = {'clock': 0xe19a, 'timer': 0xe492, 'calendar': 0xe10a, 'replay': 0xe3d2, 'coins': 0xe78e, 'dollar': 0xe54c,
         'wallet': 0xe68a, 'candles': 0xe150, 'list': 0xe2f2, 'history': 0xe1a0, 'trend': 0xe4ae, 'trenddown': 0xe4ac,
         'up': 0xe092, 'down': 0xe042, 'close': 0xe4f8, 'check': 0xe184, 'flag': 0xe244, 'finish': 0xea38,
         'target': 0xe47c, 'shield': 0xe40a, 'eye': 0xe220, 'pulse': 0xe000, 'in': 0xe428, 'out': 0xe42a,
         'book': 0xe0e6, 'crosshair': 0xe1d6, 'function': 0xebe4, 'shapes': 0xec5e, 'gear': 0xe270, 'arrows': 0xe098, 'layers': 0xe466, 'peak': 0xe67e, 'fire': 0xe242, 'bolt': 0xe2de, 'hourglass': 0xe2b2, 'medal': 0xe320}
_ic = {}

def icon(c, name, cx, cy, size, col):
    """Phosphor Icons, fill weight (MIT)."""
    px = int(round(size * 1.18 * S))
    if px < 4: return
    if px not in _ic: _ic[px] = ImageFont.truetype(PHOSPHOR, px)
    c.d.text((cx * S, cy * S), chr(ICONS[name]), font=_ic[px], fill=col, anchor='mm')

def clamp(x): return max(0.0, min(1.0, x))
def ease(x): x = clamp(x); return 1 - (1 - x) ** 3
def back(x): x = clamp(x); return 1 + 2.70158 * (x - 1) ** 3 + 1.70158 * (x - 1) ** 2
def money(v, plus=True):
    sg = '+' if v > 0.004 and plus else '−' if v < -0.004 else ''
    return f'{sg}${abs(v):,.2f}'

def chart(c, T, s, box, up, dn, hollow=False, slots=34, body=.66, lead=4, axis=None):
    x0, y0, x1, y1 = box; lo, hi = s['cam']
    head = s['bar'] + (s['pos'] - s['bar'] * TPB) / TPB      # smooth scroll
    if not T['slots'] and s.get('zoom', True):               # fit: everything replayed stays on screen
        slots = max(26.0, head + lead + 1)
    elif s.get('zoom', True):
        slots = T['slots'] * slots / 34
    step = (x1 - x0) / slots
    first = max(0.0, head + lead - slots)
    X = lambda i: x0 + (i - first + .5) * step
    Y = lambda p: y1 - (p - lo) / (hi - lo) * (y1 - y0)
    for i in range(int(first), s['bar'] + 1):
        o, h, l, cl = s['live'] if i == s['bar'] else T['bars'][i][1:]
        x = X(i); w = step * body / 2
        if x - w < x0 - 2: continue
        col = up if cl >= o else dn
        cy = lambda p: max(y0 - 6, min(y1 + 6, Y(p)))
        c.line([(x, cy(h)), (x, cy(max(o, cl)))], col, 1.2); c.line([(x, cy(min(o, cl))), (x, cy(l))], col, 1.2)
        a, b = cy(max(o, cl)), cy(min(o, cl)); b = max(b, a + 1.5)
        if hollow and cl >= o and w > 1.6: c.rect(x - w, a, x + w, b, out=col, w=min(1.3, w * .5))
        else: c.rect(x - w, a, x + w, b, fill=col)
    if axis:                                                 # time under the candles, trade-time zone
        visible = (x1 - x0) / step
        every = next((m for m in (5, 10, 15, 30, 60, 120, 180, 240, 360, 720, 1440) if m >= T['tfmin'] * visible / 4.5), 2880)
        off = timedelta(hours=T['shift'])
        for i in range(int(first), s['bar'] + 1):
            t_ = T['bars'][i][0] - off
            if (t_.hour * 60 + t_.minute) % every >= T['tfmin']: continue
            x = X(i)
            if not x0 + 16 < x < x1 - 16: continue
            c.line([(x, y1 + 2), (x, y1 + 7)], axis, 1)
            c.text(x, y1 + 18, f'{t_:%H:%M}', font('RobotoMono-500', 10.5), axis, 'mm')
    for leg in T['done']:                                    # earlier trades of a combined replay
        ax, ay, ex, ey = X(leg['te'] // TPB), Y(leg['entry']), X(leg['tx'] // TPB), Y(leg['exit'])
        if ex < x0: continue
        ax = max(ax, x0)
        for i in range(0, 14, 2):
            u, v = i / 14, (i + 1) / 14
            c.line([(ax + (ex - ax) * u, ay + (ey - ay) * u), (ax + (ex - ax) * v, ay + (ey - ay) * v)], '#8E96A3', 1.4)
        for px, py in ((ax, ay), (ex, ey)): c.circle(px, py, 3.5, fill='#8E96A3')
        txt = money(leg['gross']); f = font('RobotoMono-700', 11); w = c.tw(txt, f) + 10
        mx = max(x0 + w / 2, min(x1 - w / 2, (ax + ex) / 2)); my = max(y0 + 10, min(ay, ey) - 16)
        c.rect(mx - w / 2, my - 9, mx + w / 2, my + 9, fill='#525A68', r=4); c.text(mx, my, txt, f, '#FFFFFF', 'mm')
    return X, Y

def confetti(c, t, cols, seed=3, y=650):
    """Two cannons from the lower corners. Fast launch, strong air drag, then paper tumbling down slowly."""
    if t < 0 or t > 3.4: return
    r = random.Random(seed)
    if t < .18:                                               # muzzle pop
        k = t / .18
        for x in (30, 510):
            c.circle(x, y + 130, 14 + 90 * ease(k), out=(255, 196, 40, int(230 * (1 - k))), w=6 * (1 - k) + 1)
    alpha = int(255 * clamp((3.4 - t) / .6))
    for side, x0 in ((1, 10), (-1, 530)):
        for n in range(95):
            ang = math.radians(r.uniform(38, 86)); v = r.uniform(500, 3000) * r.uniform(.55, 1)
            k = r.uniform(3.2, 5.2); g = r.uniform(620, 1050)
            vx, vy = side * math.cos(ang) * v * .55, -math.sin(ang) * v
            delay = r.uniform(0, .07); spin = r.uniform(5, 16); phase = r.uniform(0, 6.3); roll = r.uniform(-7, 7)
            wd, ht = r.choice(((11, 6), (9, 9), (15, 4), (7, 12))); col = r.choice(cols); sway = r.uniform(6, 26)
            u = t - delay
            if u <= 0: continue
            def at(u):
                e = (1 - math.exp(-k * u)) / k
                fl = max(0.0, u - .45)
                return (x0 + vx * e + math.sin(fl * spin * .5 + phase) * sway * clamp(fl * 2),
                        y + 130 + g / k * u + (vy - g / k) * e)
            px, py = at(u)
            if not (-20 < px < 560 and -20 < py < 980): continue
            qx, qy = at(max(0, u - .022))                     # motion streak while fast
            flip = math.cos(phase + spin * u)                 # paper turning over in 3D
            a = roll * u + phase
            dist = math.hypot(px - qx, py - qy)
            if dist > 9: a = math.atan2(py - qy, px - qx); wd_, ht_ = wd + min(16, dist * .5), ht * .6
            else: wd_, ht_ = wd, max(1.2, ht * abs(flip))
            ca, sa = math.cos(a), math.sin(a)
            base = rgb(col)
            shade = 1.0 if flip > 0 else .68
            fill = tuple(int(v_ * shade) for v_ in base[:3]) + (alpha,)
            c.poly([(px + ca * dx - sa * dy, py + sa * dx + ca * dy)
                    for dx, dy in ((-wd_ / 2, -ht_ / 2), (wd_ / 2, -ht_ / 2), (wd_ / 2, ht_ / 2), (-wd_ / 2, ht_ / 2))], fill)

def clock(T, s):
    if s['phase'] == 'entry': return T['t0']
    if s['phase'] in ('exit', 'result'): return T['t1']
    if s['phase'] == 'hold': return T['t0'] + (T['t1'] - T['t0']) * ((s['pos'] - T['te']) / max(1, T['tx'] - T['te']))
    b = T['bars'][s['bar']][0] - timedelta(hours=T['shift'])
    return b + timedelta(minutes=(s['pos'] / TPB - s['bar']) * T['tfmin'])

def held(T):
    m = int((T['t1'] - T['t0']).total_seconds() // 60)
    if m < 1: return f"{int((T['t1'] - T['t0']).total_seconds())}s"
    d, h, mm = m // 1440, m % 1440 // 60, m % 60
    return (f'{d}d {h}h' if d else f'{h}h {mm}m' if h else f'{mm} min')

def price_s(T, p): return f"{p:.{T['digits']}f}"
def tag(T): return 'REPLAY · SAMPLE' if T['sample'] else 'REPLAY'
def rmult(T, p): return None if not T['risk'] else (p - T['entry']) * T['sign'] / T['risk']
def lot_s(T): return f"{T['lots']:g} lot" if T['lots'] else ''

def totals(T):
    return sum(l['gross'] for l in T['legs']), sum(l['net'] for l in T['legs'])

def day_held(T):
    a, b = T['legs'][0]['t0'], T['legs'][-1]['t1']
    return held(dict(t0=a, t1=b))

def span_times(T):
    off = timedelta(hours=T['shift'])
    i0 = max(0, T['legs'][0]['te'] // TPB - 5) if T['span'] == 'trades' else 0  # first candle replayed
    a = min(T['bars'][i0][0] - off, T['legs'][0]['t0'])
    return a, T['legs'][-1]['t1']

def timeline(c, T, s, y, ink, muted, track, fill, up, dn, x0=28, x1=512, by_side=False):
    """Where we are in time: flag per entry/exit, a head that moves with the replay clock."""
    a, b = span_times(T); total = (b - a).total_seconds() or 1
    X = lambda t: x0 + (x1 - x0) * clamp((t - a).total_seconds() / total)
    now = clock(T, s)
    c.rect(x0, y - 3, x1, y + 3, fill=track, r=3)
    for leg in T['legs']:                                      # time spent in a trade
        if now > leg['t0']:
            good = leg['sign'] > 0 if by_side else leg['net'] >= 0
            c.rect(X(leg['t0']), y - 3, X(min(now, leg['t1'])), y + 3, fill=up if good else dn, r=2)
    for k, leg in enumerate(T['legs']):
        for n_, (t, name) in enumerate(((leg['t0'], 'in'), (leg['t1'], 'out'))):
            if n_ == 0 and k and abs((t - T['legs'][k - 1]['t1']).total_seconds()) < 90: continue
            hit = now >= t
            mark = (up if leg['sign'] > 0 else dn) if by_side else fill
            c.circle(X(t), y, 9 if hit else 7, fill=mark if hit else track)
            icon(c, name if not (n_ and k + 1 < len(T['legs'])) else 'bolt', X(t), y, 10, '#FFFFFF' if hit else muted)
    x = X(now)
    c.circle(x, y, 6, fill=ink); c.circle(x, y, 2.5, fill=fill)
    f = font('RobotoMono-700', 12)
    lab = f'{now:%H:%M}'; w = c.tw(lab, f) + 26
    bx = max(x0 + w / 2, min(x1 - w / 2, x))
    c.rect(bx - w / 2, y - 31, bx + w / 2, y - 13, fill=ink, r=9)
    icon(c, 'clock', bx - w / 2 + 11, y - 22, 11, fill)
    c.text(bx + 8, y - 22, lab, f, track if ink != track else '#FFFFFF', 'mm')
    small = font('RobotoMono-500', 11)
    c.text(x0, y + 22, f'{a:%H:%M}', small, muted, 'ls'); c.text(x1, y + 22, f'{b:%H:%M}', small, muted, 'rs')
    c.text((x0 + x1) / 2, y + 22, f'{a:%a %d %b} · {T["tz"]}', small, muted, 'ms')

def live_clock(c, T, s, x, y, col, accent, size=19, anchor='l'):
    now = clock(T, s); f = font('RobotoMono-700', size)
    txt = f'{now:%H:%M:%S}'; w = c.tw(txt, f); zf = font('RobotoMono-500', size * .6); zw = c.tw(T['tz'], zf)
    total = size + 8 + w + 6 + zw
    x = x - total / 2 if anchor == 'm' else x
    icon(c, 'clock', x + size / 2, y - size * .36, size, accent)
    c.text(x + size + 8, y, txt, f, col); c.text(x + size + 8 + w + 6, y, T['tz'], zf, accent)

def extremes(T):
    i0, i1 = T['te'] // TPB, T['tx'] // TPB
    inner = T['bars'][i0 + 1:i1]
    seg = [T['entry'], T['exit']] + [b[2] for b in inner] + [b[3] for b in inner]
    v = [(p - T['entry']) * T['sign'] * T['per'] for p in seg]
    return min(v + [0]), max(v + [0])

# ---- 1 Terminal: behaves like a phone MT5 chart being screen-recorded ----
MT = {'dark':  dict(BG='#000000', BAR='#111316', INK='#E8EAED', MU='#8A9099', GR='#2B3036', BL='#2F8BF0', RD='#EF4C4C', GN='#22B573', BID='#7F8892'),
      'light': dict(BG='#FFFFFF', BAR='#F5F6F8', INK='#101318', MU='#717985', GR='#D7DBE2', BL='#1668D8', RD='#D93A3F', GN='#168A53', BID='#3B424D')}
SLOTS, SHIFT = 44, 7                  # candles across, empty room right of the newest one

def mt5_ticks(T, ss, seed=21):
    """Replace the eased price with a quote feed: the price jumps tick to tick and holds in between.
    Ticks are simulated inside each real candle (same open, high, low, close and fills)."""
    r = random.Random(seed)
    bars, keys = T['bars'], T['keys']
    per_bar = {}
    for s in ss:
        per_bar.setdefault(s['bar'], 0)
        if s['phase'] in ('pre', 'hold'): per_bar[s['bar']] += 1
    ticks = []
    for i, (_, o, h, l, c) in enumerate(bars):
        way = dict(keys[i])
        for f, p in zip((.27, .68), (l, h) if c >= o else (h, l)):
            while any(abs(f - g) < .04 for g in way): f += .05
            way[f] = p
        xs = sorted(way)
        n = max(8, min(60, per_bar.get(i, 0) // 3))
        at = sorted(set(xs) | {min(.999, (k + r.uniform(.1, .9)) / n) for k in range(n)})
        seq = []
        for f in at:
            if f in way: p = way[f]
            else:
                a = max(x for x in xs if x <= f); b = min((x for x in xs if x >= f), default=a)
                p = way[a] + (way[b] - way[a]) * ((f - a) / (b - a or 1)) + r.gauss(0, (h - l) * .07)
                p = max(l, min(h, p))
            seq.append((f, p))
        ticks.append(seq)
    cam = None; last_bar = None
    for s in ss:
        leg = T['legs'][s['k']]; i = s['bar']
        f = max(0.0, min(1.0, s['pos'] / TPB - i))
        seen = [p for g, p in ticks[i] if g <= f + 1e-9] or [bars[i][1]]
        price = leg['entry'] if s['phase'] == 'entry' else leg['exit'] if s['phase'] in ('exit', 'result') else seen[-1]
        s['price'] = price
        s['live'] = (bars[i][1], max(seen + [price, bars[i][1]]), min(seen + [price, bars[i][1]]), price)
        # the price scale holds still and re-fits in one jump, like auto-scale
        vis = bars[max(0, i - (SLOTS - SHIFT) + 1):i]
        lo = min([b[3] for b in vis] + [s['live'][2]]); hi = max([b[2] for b in vis] + [s['live'][1]])
        span = (hi - lo) or 1
        for lv in [leg['entry'], leg['sl'], leg['tp']]:
            if lv and s['phase'] not in ('intro', 'pre') and lo - span * .5 < lv < hi + span * .5:
                lo, hi = min(lo, lv), max(hi, lv)
        span = (hi - lo) or 1
        out = cam is None or lo < cam[0] + span * .02 or hi > cam[1] - span * .02
        loose = cam is not None and i != last_bar and (cam[1] - cam[0]) > span * 1.6
        if out or loose: cam = (lo - span * .09, hi + span * .09)
        last_bar = i
        s['cam'] = cam
        if s['phase'] in ('intro', 'pre'): s['pnl'] = 0.0
        elif s['phase'] == 'hold': s['pnl'] = (price - leg['entry']) * leg['sign'] * leg['per']

def terminal(T, s):
    K = MT[T.get('theme', 'dark')]
    BG, BAR, INK, MU, GR, BL, RD, GN = (K[n] for n in ('BG', 'BAR', 'INK', 'MU', 'GR', 'BL', 'RD', 'GN'))
    R = lambda n: font('RobotoCondensed-400', n); B = lambda n: font('RobotoCondensed-700', n); N = lambda n: font('RobotoMono-500', n)
    c = C(BG); ph, t = s['phase'], s['t']; price, pnl = s['price'], s['pnl']; off = timedelta(hours=T['shift'])
    buy = T['side'] == 'BUY'; inpos = ph not in ('intro', 'pre')
    tfs = f"M{T['tfmin']}" if T['tfmin'] < 60 else f"H{T['tfmin'] // 60}"
    sym = T['symbol']
    num2 = lambda v: f"{'-' if v < -.004 else ''}{abs(v):,.2f}"
    def from_to(x, y, a, b):                  # drawn arrow: the mono font has no arrow glyph
        c.text(x, y, price_s(T, a), N(15), MU); x += c.tw(price_s(T, a), N(15)) + 8
        c.line([(x, y - 5), (x + 13, y - 5)], MU, 1.3); c.line([(x + 9, y - 9), (x + 13, y - 5), (x + 9, y - 1)], MU, 1.3)
        c.text(x + 21, y, price_s(T, b), N(15), MU)
    # toolbar
    c.rect(0, 0, 540, 58, fill=BAR)
    icon(c, 'crosshair', 30, 29, 22, INK); icon(c, 'function', 74, 29, 22, INK); icon(c, 'shapes', 118, 29, 21, INK)
    c.rect(146, 15, 190, 43, out=MU, w=1.2, r=5); c.text(168, 29, tfs, B(15), INK, 'mm')
    live_clock(c, T, s, 300, 35, INK, BL, 16, 'm')
    lw = c.tw(tag(T), B(13)); x0 = 526 - lw - 36
    c.rect(x0, 16, 526, 42, out=RD, w=1.4, r=13)
    icon(c, 'replay', x0 + 15, 29, 13, RD); c.text(x0 + 27, 30, tag(T), B(13), RD, 'lm')
    # one-click panel: the big last digits, as a terminal shows them
    spread = .12 if T['entry'] > 100 else .00012
    def quote(x0, x1, label, p, col, press):
        c.rect(x0 + 3 * press, 60 + 2 * press, x1 - 3 * press, 122 - 2 * press, fill=col)
        c.text(x0 + 12, 78, label, B(13), '#FFFFFF', 'ls')
        txt = price_s(T, p); head, big = txt[:-2], txt[-2:]
        wh, wb = c.tw(head, N(20)), c.tw(big, font('RobotoMono-700', 34))
        x = (x0 + x1) / 2 - (wh + wb) / 2
        c.text(x, 112, head, N(20), '#FFFFFF'); c.text(x + wh, 112, big, font('RobotoMono-700', 34), '#FFFFFF')
    tapt = t - .15
    press = lambda side: clamp(1 - abs(tapt - .12) * 9) if ph == 'entry' and T['side'] == side else 0
    quote(0, 212, 'SELL', price, RD, press('SELL')); quote(328, 540, 'BUY', price + spread, BL, press('BUY'))
    c.rect(212, 60, 328, 122, fill=BAR)
    c.text(270, 92, f"{T['lots'] or 0.01:.2f}", font('RobotoMono-700', 20), INK, 'mm'); c.text(270, 114, 'lot', R(12), MU, 'mm')
    # chart: fixed candle width, jumps one slot per new candle, empty shift on the right
    X0, X1, Y0, Y1 = 0, 468, 148, 680
    lo, hi = s['cam']; step = (X1 - X0) / SLOTS; bar = s['bar']
    first = bar - (SLOTS - SHIFT) + 1
    X = lambda i: X0 + (i - first + .5) * step
    Y = lambda p: Y1 - (p - lo) / (hi - lo) * (Y1 - Y0)
    for k in range(8):
        y = Y0 + (k + .5) * (Y1 - Y0) / 8; p = lo + (Y1 - y) / (Y1 - Y0) * (hi - lo)
        c.dash(0, y, X1, GR, 1, 2, 3); c.text(474, y, price_s(T, p), N(11), MU, 'lm')
    every = next((m for m in (15, 30, 60, 120, 240, 480, 1440) if m >= T['tfmin'] * 11), 2880)
    for i in range(max(0, first), bar + 1):
        tm = T['bars'][i][0] - off
        if (tm.hour * 60 + tm.minute) % every < T['tfmin'] and 30 < X(i) < X1 - 30:
            for y in range(Y0, Y1, 6): c.rect(X(i), y, X(i) + 1, y + 2, fill=GR)
            c.text(X(i), Y1 + 14, f'{tm:%d %b %H:%M}', N(10.5), MU, 'mm')
    c.line([(0, Y1), (540, Y1)], MU, 1); c.line([(X1, Y0 - 10), (X1, Y1)], MU, 1)
    for i in range(max(0, first), bar + 1):
        o, h, l, cl = s['live'] if i == bar else T['bars'][i][1:]
        col = BL if cl >= o else RD; x = X(i); w = step * .34
        clip = lambda p: max(Y0 - 12, min(Y1 - 1, Y(p)))
        c.line([(x, clip(h)), (x, clip(l))], col, 1.3)
        a, b = clip(max(o, cl)), clip(min(o, cl)); c.rect(x - w, a, x + w, max(b, a + 1.2), fill=col)
    c.text(10, 138, f'{sym}, {tfs}', B(15), INK)
    def tagbox(p, col):
        if Y0 - 8 < Y(p) < Y1:
            c.rect(X1, Y(p) - 9, 540, Y(p) + 9, fill=col); c.fit(504, Y(p), price_s(T, p), 'RobotoMono-700', 11.5, '#FFFFFF', 68, 'mm')
    def level(p, col, label):
        if not p or not Y0 < Y(p) < Y1: return
        c.dash(0, Y(p), X1, col, 1.1, 9, 3); c.text(6, Y(p) - 3, label, B(12), col); tagbox(p, col)
    def arrow(i, p, up, col):
        x, y = X(i), Y(p)
        if not (6 < x < X1 and Y0 < y < Y1): return
        d = 1 if up else -1
        c.poly([(x, y + 2 * d), (x - 7, y + 12 * d), (x - 2.6, y + 12 * d), (x - 2.6, y + 19 * d),
                (x + 2.6, y + 19 * d), (x + 2.6, y + 12 * d), (x + 7, y + 12 * d)], col)
    def deal(leg, closed):
        side_up = leg['sign'] > 0
        i0, i1 = leg['te'] // TPB, leg['tx'] // TPB
        if closed:
            ax, ay, ex, ey = X(i0), Y(leg['entry']), X(i1), Y(leg['exit'])
            if ex > 4:
                if ax < 0: ay += (ey - ay) * (0 - ax) / (ex - ax or 1); ax = 0
                if Y0 < ay < Y1 and Y0 < ey < Y1:
                    for k in range(0, 24, 2):
                        u, v = k / 24, (k + 1) / 24
                        c.line([(ax + (ex - ax) * u, ay + (ey - ay) * u), (ax + (ex - ax) * v, ay + (ey - ay) * v)], BL if side_up else RD, 1.4)
                arrow(i1, leg['exit'], not side_up, RD if side_up else BL)
        arrow(i0, leg['entry'], side_up, BL if side_up else RD)
    for leg in T['done']: deal(leg, True)
    if Y0 < Y(price) < Y1: c.line([(0, Y(price)), (X1, Y(price))], K['BID'], 1); tagbox(price, K['BID'])
    if inpos:
        here = T['legs'][s['k']]
        if ph in ('entry', 'hold'):
            level(T['entry'], BL if buy else RD, f"{T['side']} {T['lots'] or ''} at {price_s(T, T['entry'])}")
            level(T['sl'], RD, 'SL'); level(T['tp'], GN, 'TP')
        deal(here, ph in ('exit', 'result'))
    # time line, then the open position as the Trade tab lists it
    timeline(c, T, s, 748, INK, MU, GR, BL, BL, RD, by_side=True)
    c.rect(0, 782, 540, 892, fill=BAR)
    closing = ph == 'exit' and t > .45
    total = s['banked'] + (pnl if inpos else 0)
    if inpos and not closing:
        col = BL if pnl >= 0 else RD
        c.text(18, 818, f'{sym},', B(20), INK); w = c.tw(f'{sym},', B(20))
        c.text(26 + w, 818, f"{T['side'].lower()} {T['lots'] or ''}", B(20), BL if buy else RD)
        from_to(18, 846, T['entry'], price)
        c.text(522, 834, num2(pnl), font('RobotoMono-700', 30), col, 'rs')
    else:
        c.text(18, 834, 'No open positions', R(19), MU)
    c.line([(18, 858), (522, 858)], GR, 1)
    c.text(18, 880, 'Closed + open', R(14), MU); c.text(522, 880, num2(total), N(16), BL if total >= 0 else RD, 'rs')
    def tabs(active):
        c.rect(0, 894, 540, 960, fill=BAR); c.line([(0, 894), (540, 894)], GR, 1)
        for i, (lab, ic) in enumerate((('Quotes', 'arrows'), ('Chart', 'candles'), ('Trade', 'trend'), ('History', 'history'), ('Settings', 'gear'))):
            col = BL if i == active else MU; x = 54 + i * 108
            icon(c, ic, x, 917, 22, col); c.text(x, 944, lab, B(13) if i == active else R(13), col, 'mm')
    tabs(1)
    def tap(x, y, tt):
        if -.15 <= tt < .45:
            a = int(95 * (1 - clamp(tt / .45))) if tt > 0 else 95
            c.circle(x, y, 22, fill=(150, 158, 170, a))
    if ph == 'entry': tap(440 if buy else 100, 96, tapt)
    if ph == 'exit': tap(270, 830, t - .3)
    if ph in ('entry', 'exit'):
        start = .3 if ph == 'entry' else .5
        if t > start:
            k = ease((t - start) / .18); y = 66 - 8 * (1 - k)
            c.rect(10, y, 530, y + 50, fill='#2A2D32', r=6); icon(c, 'check', 34, y + 25, 22, GN)
            verb = f"{T['side'].lower()} {T['lots'] or ''} {sym} at {price_s(T, T['entry'])} done" if ph == 'entry' else f"close {sym} at {price_s(T, T['exit'])} done, profit {num2(T['gross'])}"
            c.fit(54, y + 25, verb, 'RobotoCondensed-400', 17, '#FFFFFF', 464, 'lm')
    # end: the app switches to History, the way the person would check it
    if ph == 'result' and t > .5:
        k = ease((t - .5) / .25); ox = 540 * (1 - k)
        c.rect(ox, 0, 540 + ox, 894, fill=BG); c.rect(ox, 0, 540 + ox, 58, fill=BAR)
        c.text(ox + 20, 36, 'History', B(22), INK)
        x0 = 526 - lw - 36
        c.rect(ox + x0, 16, ox + 526, 42, out=RD, w=1.4, r=13); icon(c, 'replay', ox + x0 + 15, 29, 13, RD); c.text(ox + x0 + 27, 30, tag(T), B(13), RD, 'lm')
        for i, lab in enumerate(('Positions', 'Orders', 'Deals')):
            x = ox + 90 + i * 180; c.text(x, 84, lab, B(15) if i == 0 else R(15), BL if i == 0 else MU, 'mm')
        c.line([(ox, 102), (ox + 540, 102)], GR, 1); c.rect(ox + 40, 100, ox + 140, 103, fill=BL)
        y = 140
        for leg in T['legs'][:8]:
            col = BL if leg['sign'] > 0 else RD
            c.text(ox + 20, y, sym, B(20), INK); c.text(ox + 28 + c.tw(sym, B(20)), y, f"{leg['side'].lower()} {leg['lots'] or ''}", B(20), col)
            from_to(ox + 20, y + 26, leg['entry'], leg['exit'])
            c.text(ox + 520, y, f"{leg['t1']:%Y.%m.%d %H:%M:%S}", N(13), MU, 'rs')
            c.text(ox + 520, y + 26, num2(leg['net']), font('RobotoMono-700', 19), BL if leg['net'] >= 0 else RD, 'rs')
            c.line([(ox + 20, y + 44), (ox + 520, y + 44)], GR, 1)
            y += 76
        gross, net = totals(T)
        c.text(ox + 20, y + 14, 'Profit', B(22), INK)
        c.text(ox + 520, y + 18, num2(net * ease((t - .75) / .7)), font('RobotoMono-700', 38), BL if net >= 0 else RD, 'rs')
        c.text(ox + 520, y + 46, f"times in {T['tz']}", R(13), MU, 'rs')
        if k >= 1: tabs(3)
    elif ph == 'result': tap(378, 920, t - .3)
    if ph == 'result' and totals(T)[1] >= 0:
        confetti(c, t - 1.4, ['#1668D8', '#17B26A', '#FFC021', '#FF4D5E', '#8B5CF6', '#00C2D7'], seed=9, y=760)
    return c.im

# ---- 2 Night Desk -------------------------------------------------------
def night(T, s):
    BG, CARD, INK, MU, AM, UP, DN = '#0B1020', '#121A2E', '#EEF1F8', '#8590AD', '#FFB020', '#37D6A0', '#FF6B6B'
    HB = lambda n: font('SpaceGrotesk-700', n); G = lambda n: font('SpaceGrotesk-500', n); N = lambda n: font('IBMPlexMono-500', n)
    c = C(BG); ph, t = s['phase'], s['t']; price, pnl = s['price'], s['pnl']; win = T['net'] >= 0
    col = AM if abs(pnl) < .005 else UP if pnl > 0 else DN
    icon(c, 'coins', 40, 44, 24, AM); c.text(60, 54, T['symbol'], HB(28), INK)
    lw = c.tw(tag(T), G(13))
    c.rect(512 - lw - 36, 30, 512, 58, fill=CARD, r=14)
    icon(c, 'replay', 512 - lw - 21, 44, 15 if int(s['i'] / (FPS / 2)) % 2 == 0 else 13, DN); c.text(512 - lw - 11, 44, tag(T), G(13), INK, 'lm')
    live_clock(c, T, s, 28, 86, INK, AM, 20)
    icon(c, 'calendar', 270, 79, 15, MU); c.text(283, 84, f'{clock(T, s):%d %b}', N(13), MU)
    if T['lots']: icon(c, 'candles', 350, 79, 15, MU); c.text(363, 84, lot_s(T), N(13), MU)
    if ph != 'result':
        inpos = ph not in ('intro', 'pre')
        lab = {'intro': 'Waiting', 'pre': 'Watching the setup', 'entry': 'Order filled', 'hold': 'Open P&L', 'exit': 'Closed'}[ph]
        icon(c, {'intro': 'clock', 'pre': 'eye', 'entry': 'check', 'hold': 'pulse', 'exit': 'flag'}[ph], 37, 122, 19, AM)
        c.text(54, 128, lab, G(17), MU)
        pop = 1
        r = rmult(T, price) if inpos else None
        if r is not None and ph == 'hold' and r >= 1: pop = 1 + .02 * math.sin(s['i'] * 15 / FPS)
        if ph == 'exit': pop = 1 + .25 * (1 - back(t / .5))
        c.fit(28, 210, money(pnl) if inpos else price_s(T, price), 'SpaceGrotesk-700', 80 * pop, col if inpos else INK, 490)
        if len(T['legs']) > 1:
            tot = s['banked'] + (pnl if inpos else 0)
            c.text(512, 244, f'total {money(tot)}', N(16), UP if tot >= 0 else DN, 'rs')
        if inpos:
            c.text(30, 244, (f'{r:+.1f}R   ·   ' if r is not None else '') + f"{(price - T['entry']) * T['sign']:+.{T['digits']}f}", N(16), INK)
        box = (10, 290, 450, 768)
        lo, hi = s['cam']; Yv = lambda p: box[3] - (p - lo) / (hi - lo) * (box[3] - box[1])
        def band(a, b, fill):
            a, b = sorted((max(box[1] - 10, min(box[3] + 10, Yv(a))), max(box[1] - 10, min(box[3] + 10, Yv(b)))))
            c.rect(0, a, 540, b, fill=fill)
        if inpos:
            glow = int(14 * math.sin(s['i'] * 6 / FPS))
            if T['tp']: band(T['tp'], T['entry'], (55, 214, 160, 24 + max(0, glow if pnl > 0 else 0)))
            if T['sl']: band(T['entry'], T['sl'], (255, 107, 107, 26 + max(0, glow if pnl < 0 else 0)))
        X, Y = chart(c, T, s, box, UP, DN, body=.62, axis=MU)
        if inpos:
            g = ease(t / .5) if ph == 'entry' else 1
            for p, lb, lc in ((T['tp'], 'Target', UP), (T['entry'], 'Entry', AM), (T['sl'], 'Stop', DN)):
                if not p or not box[1] - 8 < Y(p) < box[3] + 8: continue
                c.dash(0, Y(p), 540 * g, lc, 1.2, 3, 4)
                c.text(526, Y(p) - 7, lb, G(13), lc, 'rs'); c.text(526, Y(p) + 17, price_s(T, p), N(12), lc, 'rs')
                icon(c, {'Target': 'target', 'Entry': 'in', 'Stop': 'shield'}[lb], 516 - c.tw(lb, G(13)), Y(p) - 12, 13, lc)
            ax, ay = X(T['te'] // TPB), Y(T['entry'])
            if ax > box[0]:
                if ph == 'entry':
                    for k in range(3):
                        u = (t * 1.6 - k * .25)
                        if 0 < u < 1: c.circle(ax, ay, 8 + 60 * u, out=(255, 176, 32, int(200 * (1 - u))), w=2.5)
                c.circle(ax, ay, 16, fill=(255, 176, 32, 60)); c.circle(ax, ay, 7 * (back(t / .3) if ph == 'entry' else 1), fill=AM, out=BG, w=2)
        cx, cy = X(s['bar']), Y(price)
        c.line([(cx, cy), (540, cy)], (238, 241, 248, 140), 1)
        c.circle(cx, cy, 4 + 2 * math.sin(s['i'] * 12 / FPS), fill=INK)
        c.rect(454, cy - 13, 536, cy + 13, fill=INK, r=6); c.fit(495, cy, price_s(T, price), 'IBMPlexMono-500', 13, BG, 76, 'mm')
        if inpos: c.rect(20, 800, 520, 874, fill=CARD, r=16)
        if not inpos: pass
        elif T['risk']:
            top = max(3.0, math.ceil(max(rmult(T, T['exit']), rmult(T, T['tp']) if T['tp'] else 0)))
            icon(c, 'target', 48, 823, 16, MU); c.text(62, 828, 'Risk to reward', G(14), MU)
            if T['tp']: c.text(500, 828, f"target {rmult(T, T['tp']):.1f}R", N(13), MU, 'rs')
            c.rect(40, 842, 500, 854, fill='#232D47', r=6)
            zero = 40 + 460 / (top + 1); unit = 460 / (top + 1)
            v = max(-1, min(top, r or 0))
            c.rect(min(zero, zero + v * unit), 842, max(zero, zero + v * unit), 854, fill=UP if v > 0 else DN, r=2)
            c.rect(zero - 1.5, 836, zero + 1.5, 860, fill=AM)
        else:
            icon(c, 'in', 48, 837, 18, AM); c.text(64, 843, 'Entry', G(15), MU); c.text(500, 843, price_s(T, T['entry']), N(18), INK, 'rs')
        timeline(c, T, s, 916, INK, MU, '#232D47', AM, UP, DN)
        if ph == 'hold' and T['risk']:        # milestone pops, once each
            seg = [rmult(T, p) for p in T['flat'][T['te']:int(s['pos']) + 1]]
            for m in (1, 2, 3, 5):
                hit = next((i for i, v in enumerate(seg) if v >= m), None)
                if hit is None: continue
                age = (len(seg) - 1 - hit) / max(1, T['tx'] - T['te']) * s['sec']
                if age < .9:
                    k = back(age / .3); y = 276 - 14 * clamp(age)
                    c.rect(420 - 46 * k, y - 22 * k, 420 + 46 * k, y + 22 * k, fill=UP, r=22)
                    if k > .5: c.text(420, y, f'+{m}R', HB(22), BG, 'mm')
    elif len(T['legs']) > 1:
        gross, net = totals(T); win = net >= 0
        icon(c, 'flag', 39, 153, 22, AM); c.text(58, 160, f"{len(T['legs'])} trades closed", G(20), MU)
        c.fit(28, 262, money(net * ease(t / 1.3)), 'SpaceGrotesk-700', 96, UP if win else DN, 484)
        c.text(32, 318, f'Held {day_held(T)}', HB(28), INK)
        c.rect(20, 352, 520, 690, fill=CARD, r=20)
        span = T['bars'][max(0, T['legs'][0]['te'] // TPB - 4):]
        base = len(T['bars']) - len(span)
        end = dict(s, zoom=False, cam=(min(b[3] for b in span), max(b[2] for b in span)))
        chart(c, dict(T, done=T['legs']), end, (36, 376, 504, 668), UP, DN, slots=max(12, s['bar'] - base + 2), lead=1)
        for i, leg in enumerate(T['legs'][:4]):
            q = back((t - .9 - i * .18) / .4)
            if q <= 0: continue
            y = 712 + i * 84 + 40 * (1 - q)
            c.rect(20, y, 520, y + 72, fill=CARD, r=14)
            icon(c, 'up' if leg['pnl_up'] else 'down', 46, y + 36, 26, AM)
            c.text(72, y + 30, f"{leg['t0']:%H:%M} to {leg['t1']:%H:%M}", G(17), INK)
            c.text(72, y + 56, f"{price_s(T, leg['entry'])} → {price_s(T, leg['exit'])}", N(14), MU)
            c.text(500, y + 46, money(leg['net']), N(24), UP if leg['net'] >= 0 else DN, 'rs')
        c.text(270, 932, 'sample data · not advice' if T['sample'] else 'past trades · not advice', N(12), MU, 'ms')
    else:
        k = ease(t / .5)
        icon(c, 'flag', 39, 153, 22, AM); c.text(58, 160, 'Trade closed', G(20), MU)
        v = T['net'] * ease(t / 1.3)
        c.fit(28, 262, money(v), 'SpaceGrotesk-700', 96, UP if win else DN, 484)
        r = rmult(T, T['exit'])
        c.text(32, 318, (f'{r:+.1f}R in ' if r is not None else 'Held ') + held(T), HB(28), INK)
        c.rect(20, 352, 520, 690, fill=CARD, r=20)
        end = dict(s, zoom=False, cam=(min(min(b[3] for b in T['bars'][max(0, T['te'] // TPB - 6):]), T['exit']),
                           max(max(b[2] for b in T['bars'][max(0, T['te'] // TPB - 6):]), T['exit'])))
        n = s['bar'] - max(0, T['te'] // TPB - 6) + 2
        X, Y = chart(c, T, end, (36, 376, 504, 668), UP, DN, slots=max(12, n), lead=1)
        ax, ay, ex, ey = X(T['te'] // TPB), Y(T['entry']), X(T['tx'] // TPB), Y(T['exit'])
        g = ease((t - .5) / .8)
        c.line([(ax, ay), (ax + (ex - ax) * g, ay + (ey - ay) * g)], AM, 2.5)
        c.circle(ax, ay, 7, fill=AM, out=BG, w=2)
        if g >= 1: c.circle(ex, ey, 7, fill=AM, out=BG, w=2)
        worst, best = extremes(T)
        cells = [('Entry', price_s(T, T['entry'])), ('Exit', price_s(T, T['exit'])), ('Worst dip', money(worst)), ('Best point', money(best))]
        for i, (a, b) in enumerate(cells):
            q = back((t - .9 - i * .15) / .4)
            if q <= 0: continue
            x = 20 + (i % 2) * 255; y = 708 + (i // 2) * 96 + 40 * (1 - q)
            c.rect(x, y, x + 245, y + 84, fill=CARD, r=14); icon(c, ('in', 'out', 'shield', 'peak')[i], x + 26, y + 25, 17, AM)
            c.text(x + 42, y + 30, a, G(15), MU); c.text(x + 18, y + 64, b, N(25), INK)
        c.text(270, 932, 'sample data · not advice' if T['sample'] else 'past trade · not advice', N(12), MU, 'ms')
    if ph == 'intro' and t < .7:
        a = int(255 * (1 - clamp((t - .45) / .25)))
        c.rect(0, 96, 540, 960, fill=(11, 16, 32, a))
        icon(c, 'trend', 270, 380, 34 + 30 * back(t / .4), rgb(AM, a))
        c.text(270, 480, T['symbol'], HB(56), rgb(INK, a), 'mm')
    party = [UP, AM, '#FF4D8D', '#4CC9F0', '#B388FF', INK]
    if ph == 'exit':
        if t < .25: c.rect(0, 0, 540, 960, fill=(255, 255, 255, int(150 * (1 - t / .25))))
        if win: confetti(c, t - .08, party, y=690)
        if t < .4:
            d = int(9 * S * (1 - t / .4)); im = Image.new('RGB', c.im.size, BG)
            im.paste(c.im, (int(d * math.sin(t * 90)), int(d * math.cos(t * 70)))); return im
    if ph == 'result' and totals(T)[1] >= 0: confetti(c, t - 1.2, party, seed=11, y=760)
    return c.im

# ---- 3 Ledger -----------------------------------------------------------
def ledger(T, s):
    PA, INK, MU, RULE, CO, RD = '#F3EFE6', '#17150F', '#6F695C', '#CFC8B8', '#2B43D6', '#C2452D'
    Se = lambda n: font('InstrumentSerif-400', n); G = lambda n: font('Geist-400', n); Gb = lambda n: font('Geist-600', n); N = lambda n: font('GeistMono-500', n)
    c = C(PA); ph, t = s['phase'], s['t']; price, pnl = s['price'], s['pnl']; win = T['net'] >= 0; buy = T['side'] == 'BUY'
    icon(c, 'book', 40, 43, 19, INK); c.text(56, 48, 'Trade journal', Gb(15), INK)
    c.text(508, 48, tag(T), Gb(14), RD, 'rs'); c.circle(508 - c.tw(tag(T), Gb(14)) - 12, 43, 5 if int(s['i'] / (FPS / 2)) % 2 == 0 else 3, fill=RD)
    c.line([(32, 64), (508, 64)], INK, 2)
    c.text(32, 88, ' · '.join(v for v in (T['symbol'], f"{T['side'].title()} {T['lots'] or ''}".strip(), f"M{T['tfmin']}") if v), N(13), MU)
    live_clock(c, T, s, 368, 91, INK, CO, 14)
    if ph != 'result':
        name = {'XAUUSD': 'gold', 'GOLD': 'gold', 'XAGUSD': 'silver', 'BTCUSD': 'bitcoin'}.get(re.sub(r'[^A-Z]', '', T['symbol'].upper())[:6], T['symbol'])
        verb = 'bought' if buy else 'sold'
        head = {'intro': ['The setup.'], 'pre': ['I watch.', 'I wait.'], 'entry': [f'I {verb}', f'{name}.'],
                'hold': ['Now it', 'works.'] if pnl > 0 else ['Now I', 'sit still.'],
                'exit': ['I take', 'the money.'] if win else ['I cut it.', 'That is that.']}[ph]
        typed = int((t if ph != 'intro' else s['t']) * 30) if ph != 'hold' else 99
        for i, line in enumerate(head):
            part = line[:max(0, typed - (i * len(head[0])))]
            if part: c.fit(30, 168 + i * 66, part, 'InstrumentSerif-400', 72, INK, 480)
        box = (24, 326, 440, 650)
        lo, hi = s['cam']
        for k in range(5):
            p = lo + (hi - lo) * (k + .5) / 5; y = box[3] - (p - lo) / (hi - lo) * (box[3] - box[1])
            c.line([(32, y), (508, y)], RULE, 1); c.text(508, y - 6, price_s(T, p), N(11), MU, 'rs')
        X, Y = chart(c, T, s, box, INK, RD, hollow=True, body=.64, axis=MU)
        timeline(c, T, s, 712, INK, MU, '#DED7C8', CO, CO, RD, 32, 508)
        inpos = ph not in ('intro', 'pre')
        def note(x, y, tx, ty, label, g):
            if g <= 0: return
            tx = max(90, min(450, tx)); ty = max(315, min(660, ty))
            mx, my = (x + tx) / 2 + 18, (y + ty) / 2
            pts = [((1 - u) ** 2 * x + 2 * (1 - u) * u * mx + u * u * tx, (1 - u) ** 2 * y + 2 * (1 - u) * u * my + u * u * ty)
                   for u in (i / 20 * clamp(g) for i in range(21))]
            c.line(pts, CO, 1.8); c.circle(x, y, 6 + 3 * (1 - clamp(g)), out=CO, w=2.5)
            if g >= 1:
                w = c.tw(label, Gb(15)) + 22; c.rect(tx - w / 2, ty - 15, tx + w / 2, ty + 15, fill=CO, r=3); c.text(tx, ty, label, Gb(15), PA, 'mm')
        if inpos:
            ax, ay = X(T['te'] // TPB), Y(T['entry'])
            if ph != 'entry':
                c.dash(32, Y(T['entry']), 508, CO, 1.4, 6, 5)
                if ax > box[0]: c.circle(ax, ay, 6, fill=CO)
            if ph == 'entry': note(ax, ay, ax - 60, ay - 90, f"in at {price_s(T, T['entry'])}", (t - .25) / .5)
            elif ph == 'hold': note(X(s['bar']), Y(price), X(s['bar']) - 100, Y(price) + (-60 if pnl >= 0 else 60), f'now {price_s(T, price)}', 1)
            else: note(X(s['bar']), Y(price), X(s['bar']) - 110, Y(price) - 46, f"out at {price_s(T, T['exit'])}", t / .5)
        c.line([(32, 760), (508, 760)], INK, 2)
        icon(c, 'pulse' if ph == 'hold' else 'check' if ph == 'exit' else 'wallet', 41, 786, 18, CO)
        c.text(58, 792, 'Running result' if ph == 'hold' else 'Result' if ph == 'exit' else 'Position', G(16), MU)
        c.fit(30, 884, money(pnl) if inpos else 'flat', 'InstrumentSerif-400', 96, CO if pnl >= 0 else RD, 480)
        r = rmult(T, price)
        sub = (f"Stop {price_s(T, T['sl'])}" + (f" · risking {money(abs(T['risk'] * T['per']), False)}" if T['risk'] else '') if T['sl'] and ph in ('entry', 'pre', 'intro')
               else (f'{r:+.1f}R · ' if inpos and r is not None else '') + (f'{held(T)}' if ph == 'exit' else ''))
        if len(T['legs']) > 1: sub = sub.strip(' ·') + f"   total {money(s['banked'] + (pnl if inpos else 0))}"
        c.text(32, 926, sub.strip(' ·'), N(15), INK)
    elif len(T['legs']) > 1:
        gross, net = totals(T); win = net >= 0
        c.text(30, 190, 'Paid.' if win else 'Lesson.', Se(96), INK)
        c.fit(30, 344, money(net * ease(t / 1.2)), 'InstrumentSerif-400', 138, CO if win else RD, 478)
        c.line([(32, 378), (32 + 476 * ease(t / .8), 378)], INK, 2)
        for i, leg in enumerate(T['legs'][:5]):
            k = ease((t - .5 - i * .18) / .35)
            if k <= 0: continue
            y = 420 + i * 52
            icon(c, 'up' if leg['sign'] > 0 else 'down', 41 - 30 * (1 - k), y - 6, 18, CO)
            c.text(58 - 30 * (1 - k), y, f"{'Bought' if leg['sign'] > 0 else 'Sold'} {leg['t0']:%H:%M}, out {leg['t1']:%H:%M}", G(19), MU)
            c.text(508, y, money(leg['net']), N(19), INK, 'rs')
            c.text(58 - 30 * (1 - k), y + 20, f"{price_s(T, leg['entry'])} → {price_s(T, leg['exit'])}", N(13), MU)
            c.line([(32, y + 30), (32 + 476 * k, y + 30)], RULE, 1)
        span = T['bars'][max(0, T['legs'][0]['te'] // TPB - 4):]
        base = len(T['bars']) - len(span)
        end = dict(s, zoom=False, cam=(min(b[3] for b in span), max(b[2] for b in span)))
        chart(c, dict(T, done=T['legs']), end, (32, 620, 500, 850), INK, RD, hollow=True, slots=max(12, s['bar'] - base + 2), lead=1)
        c.line([(32, 884), (508, 884)], INK, 2)
        c.fit(32, 920, T.get('note') or f"{len(T['legs'])} trades in {day_held(T)}.", 'InstrumentSerif-400', 27, INK, 476)
        c.text(32, 944, 'sample data · not advice' if T['sample'] else 'past trades · not advice', N(11), MU)
    else:
        r = rmult(T, T['exit'])
        c.text(30, 190, 'Paid.' if win else 'Lesson.', Se(96), INK)
        v = T['net'] * ease(t / 1.2)
        c.fit(30, 344, money(v), 'InstrumentSerif-400', 138, CO if win else RD, 478)
        c.line([(32, 378), (32 + 476 * ease(t / .8), 378)], INK, 2)
        rows = [('Entry', price_s(T, T['entry'])), ('Exit', price_s(T, T['exit'])), ('Move', f"{T['move']:+.{T['digits']}f}")]
        if r is not None: rows += [('Risk taken', money(abs(T['risk'] * T['per']), False)), ('Multiple', f'{r:+.1f}R')]
        rows += [('Held', held(T))]
        for i, (a, b) in enumerate(rows):
            k = ease((t - .5 - i * .14) / .35)
            if k <= 0: continue
            y = 418 + i * 44
            icon(c, {'Entry': 'in', 'Exit': 'out', 'Move': 'trend', 'Risk taken': 'shield', 'Multiple': 'target', 'Held': 'clock'}[a], 41 - 30 * (1 - k), y - 6, 18, CO)
            c.text(58 - 30 * (1 - k), y, a, G(19), MU); c.text(508, y, b, N(19), INK, 'rs'); c.line([(32, y + 16), (32 + 476 * k, y + 16)], RULE, 1)
        first = max(0, T['te'] // TPB - 6)
        end = dict(s, zoom=False, cam=(min(b[3] for b in T['bars'][first:]), max(b[2] for b in T['bars'][first:])))
        X, Y = chart(c, T, end, (32, 700, 500, 850), INK, RD, hollow=True, slots=max(12, s['bar'] - first + 2), lead=1)
        ax, ay, ex, ey = X(T['te'] // TPB), Y(T['entry']), X(T['tx'] // TPB), Y(T['exit'])
        g = ease((t - 1) / .8)
        c.line([(ax, ay), (ax + (ex - ax) * g, ay + (ey - ay) * g)], CO, 2.5); c.circle(ax, ay, 6, fill=CO)
        if g >= 1: c.circle(ex, ey, 6, fill=CO)
        c.line([(32, 884), (508, 884)], INK, 2)
        c.fit(32, 920, T.get('note') or f"Best it showed: {money(extremes(T)[1])}.", 'InstrumentSerif-400', 27, INK, 476)
        c.text(32, 944, 'sample data · not advice' if T['sample'] else 'past trade · not advice', N(11), MU)
    if ph == 'result':
        win = totals(T)[1] >= 0
        if t > 1.6:                                   # rubber stamp
            k = 1 + 1.4 * (1 - ease((t - 1.6) / .22))
            st = Image.new('RGBA', (230 * S, 100 * S)); d = ImageDraw.Draw(st)
            ink = rgb(RD if not win else CO, int(215 * clamp((t - 1.6) / .15)))
            d.rounded_rectangle([4 * S, 4 * S, 226 * S, 96 * S], 12 * S, outline=ink, width=5 * S)
            d.text((115 * S, 50 * S), 'CLOSED +' if win else 'CLOSED −', font=font('Geist-600', 34), fill=ink, anchor='mm')
            st = st.rotate(11, expand=True, resample=Image.BICUBIC)
            st = st.resize((int(st.width * k * .8), int(st.height * k * .8)))
            c.im.paste(st, (int(400 * S - st.width / 2), int(160 * S - st.height / 2)), st)
    return c.im

STYLES = {'terminal': terminal, 'night': night, 'ledger': ledger}

# ---------------------------------------------------------------- sound
RATE = 44100
def sound(path, style, T, ss):
    total = len(ss) / FPS
    buf = array.array('f', bytes(4 * int(total * RATE)))
    rnd = random.Random(5)
    def add(at, sec, fn, vol):
        i0 = int(at * RATE)
        for n in range(int(sec * RATE)):
            if i0 + n >= len(buf): break
            x = n / RATE
            buf[i0 + n] += vol * fn(x) * min(1, n / 80)
    def tone(f, decay): return lambda x: math.sin(2 * math.pi * f * x) * math.exp(-x * decay)
    def click(x): return rnd.uniform(-1, 1) * math.exp(-x * 220)
    starts = [(s['phase'], s['i'] / FPS, s['k']) for s in ss if s['f'] == 0]
    last = None; lastt = -1
    tick_f = {'terminal': 1900, 'night': 880, 'ledger': 420}[style]
    for s in ss:
        if s['bar'] != last and s['phase'] in ('pre', 'hold') and s['i'] / FPS - lastt > .07:
            last = s['bar']; lastt = s['i'] / FPS
            add(lastt, .05, tone(tick_f, 90), .12)
    def pop(at):                                   # cannon thump + paper crackle
        add(at, .22, lambda x: math.sin(2 * math.pi * (190 - 420 * x) * x) * math.exp(-x * 22), .75)
        add(at, .05, click, .8)
        for i in range(34): add(at + .05 + rnd.random() ** 2 * .7, .02, click, .16)
    total_win = totals(T)[1] >= 0
    for phase, at0, k in starts:
        leg = T['legs'][k]
        if phase in ('entry', 'exit'):
            at = at0 + (.5 if style == 'terminal' and phase == 'entry' else .1)
            add(at, .05, click, .5); add(at + .02, .25, tone(620 if phase == 'entry' else 520, 18), .3)
        if phase == 'exit':
            at = at0 + (.7 if style == 'terminal' else .1)
            if leg['net'] >= 0:
                if style != 'ledger': pop(at)
                for i, f in enumerate((1046, 1318, 1568, 2093)): add(at + i * .07, .9, tone(f, 5), .14)
            else:
                for i, f in enumerate((330, 247)): add(at + i * .18, .7, tone(f, 5), .25)
        if phase == 'result':
            for i in range(14): add(at0 + .2 + i * .08, .04, tone(1200 + i * 60, 120), .08)
            if style == 'ledger': add(at0 + 1.8, .3, lambda x: (tone(90, 14)(x) + .5 * click(x)), .7)
            elif total_win: pop(at0 + (1.4 if style == 'terminal' else 1.2))
    pcm = array.array('h', (int(max(-1, min(1, v)) * 32000) for v in buf))
    with wave.open(path, 'wb') as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(RATE); w.writeframes(pcm.tobytes())

# ---------------------------------------------------------------- render
_G = {}
def _init(T, style, d): _G.update(T=T, fn=STYLES[style], d=d)
def _one(s):
    _G['fn'](view(_G['T'], s['k'], s['nd']), s).reduce(1).resize((1080, 1920), Image.BOX).save(f"{_G['d']}/{s['i']:05d}.jpg", quality=93, subsampling=0)

def render(T, style, out, length=None):
    ss = frames(T, length)
    for s in ss: s['n'] = len(ss) - 1
    if style == 'terminal': mt5_ticks(T, ss)
    os.makedirs(out, exist_ok=True)
    extra = (f"_{len(T['legs'])}trades" if len(T['legs']) > 1 else '') + (f"_{T['span']}" if T['span'] in ('day', 'trades') else '')
    name = re.sub(r'[^A-Za-z0-9]', '', T['symbol']) + f"_{T['t0']:%Y%m%d_%H%M}{extra}_{style}"
    path = os.path.join(out, name + '.mp4')
    with tempfile.TemporaryDirectory() as d:
        with Pool(initializer=_init, initargs=(T, style, d)) as pool:
            pool.map(_one, ss, chunksize=4)
        sound(f'{d}/a.wav', style, T, ss)
        subprocess.run(['ffmpeg', '-y', '-v', 'error', '-framerate', str(FPS), '-i', f'{d}/%05d.jpg', '-i', f'{d}/a.wav',
                        '-c:v', 'libx264', '-preset', 'medium', '-crf', '19', '-pix_fmt', 'yuv420p', '-c:a', 'aac', '-b:a', '128k',
                        '-shortest', '-movflags', '+faststart', path], check=True)
    print(path)
    return path

def main():
    a = argparse.ArgumentParser(description='Make a 9:16 trade replay video.')
    a.add_argument('cmd', choices=['list', 'video'])
    a.add_argument('history', nargs='?')
    a.add_argument('--trade', help='history report or trade JSON')
    a.add_argument('--pick', help='trade number(s) from "list", e.g. 2 or 1,2')
    a.add_argument('--combine', action='store_true', help='all picked trades in one continuous video, one price scale')
    a.add_argument('--tf', choices=list(TFS), type=str.upper, help='chart timeframe (default: chosen to fit)')
    a.add_argument('--range', default='trade', dest='span', help='trade, trades (first open to last close), 4h ..., or day')
    a.add_argument('--theme', default='dark', choices=['dark', 'light'], help='terminal style colours')
    a.add_argument('--tz', default='WIB', help='label for the time zone of the trade times, e.g. WIB, UTC+2')
    a.add_argument('--scale', choices=list(SCALES), help='candles on screen: close, normal, wide, fit (all)')
    a.add_argument('--length', type=float, help='video length in seconds')
    a.add_argument('--candles', help='MT5 bars export, CSV, or Twelve Data result')
    a.add_argument('--style', default='terminal', choices=[*STYLES, 'all'])
    a.add_argument('--shift', type=float, help='hours to add to trade times to match candle times')
    a.add_argument('--note', help='one-line takeaway for the Ledger result card')
    a.add_argument('--out', default='recaps')
    o = a.parse_args()
    src = o.trade or o.history
    if not src: die('give a history file or --trade')
    trades = load_trades(src)
    if not trades: die('no closed trades found. Export MT5 History as a report (HTML/XLSX), or write a trade JSON')
    if o.cmd == 'list':
        for i, t in enumerate(trades, 1):
            print(f"{i:>3}  {t['entry_time']:%Y-%m-%d %H:%M}  {t['symbol']:<10} {t['side']:<4} {t.get('lots', '')!s:<5} "
                  f"{t['entry']} -> {t['exit']}  profit {t.get('profit', '?')}")
        return
    if not re.fullmatch(r'trade|trades|day|\d+(\.\d+)?h', o.span): die('--range is trade, trades, day, or hours like 4h')
    if o.pick: picks = [int(x) - 1 for x in o.pick.split(',')]
    elif len(trades) == 1 or o.combine: picks = list(range(len(trades)))
    else: die(f'{len(trades)} trades; choose with --pick N (or --pick 1,2 --combine)')
    if any(not 0 <= n < len(trades) for n in picks): die('--pick out of range')
    chosen = sorted((trades[n] for n in picks), key=lambda t: t['entry_time'])
    if not o.candles: die('give --candles (see SKILL.md for where to get them)')
    if not shutil.which('ffmpeg'): die('ffmpeg is not installed')
    bars = load_candles(o.candles)
    groups = [chosen] if o.combine else [[t] for t in chosen]
    if o.combine:
        if len({t['symbol'] for t in chosen}) > 1: die('combined video needs one symbol')
        if any(b['entry_time'] < a['exit_time'] - timedelta(seconds=2) for a, b in zip(chosen, chosen[1:])):
            die('combined video needs trades that do not overlap')
    get_fonts()
    for g in groups:
        shifts = [align(bars, t, o.shift) for t in g]
        if len(set(shifts)) > 1: die(f'trades fit different time shifts {shifts}; pass --shift')
        for st in (STYLES if o.style == 'all' else [o.style]):
            # a terminal chart is never empty, so it loads more history than the other styles
            T = build(g, bars, shifts[0], o.tf, o.span, o.scale, lead=40 if st == 'terminal' else None)
            T['note'] = o.note or g[0].get('note'); T['tz'] = o.tz; T['theme'] = o.theme
            render(T, st, o.out, o.length)

if __name__ == '__main__':
    main()
