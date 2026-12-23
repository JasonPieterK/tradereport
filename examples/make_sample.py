"""Write made-up demo candles and a matching trade. Not market data."""
import json, math, random
from datetime import datetime, timedelta

r = random.Random(11)
t0, price, bars = datetime(2026, 1, 15, 9, 0), 2400.0, []
for i in range(120):
    drift = -0.05 if i < 60 else 0.22 if i < 95 else 0.0
    o = price
    c = o + drift + r.gauss(0, 0.45) + 0.15 * math.sin(i / 5)
    bars.append((t0 + timedelta(minutes=i), o, max(o, c) + r.random() * 0.3, min(o, c) - r.random() * 0.3, c))
    price = c

with open('candles.csv', 'w') as f:
    f.write('datetime,open,high,low,close\n')
    f.writelines(f'{t:%Y-%m-%d %H:%M:%S},{o:.2f},{h:.2f},{l:.2f},{c:.2f}\n' for t, o, h, l, c in bars)

(tin, *_, ein), (tout, *_, eout) = bars[60], bars[92]
entry, exit_ = round(ein, 2), round(eout, 2)
with open('trade.json', 'w') as f:
    json.dump({'symbol': 'XAUUSD', 'side': 'buy', 'lots': 0.1,
               'entry_time': f'{tin + timedelta(seconds=59):%Y-%m-%d %H:%M:%S}', 'entry': entry,
               'exit_time': f'{tout + timedelta(seconds=59):%Y-%m-%d %H:%M:%S}', 'exit': exit_,
               'sl': round(entry - 3, 2), 'tp': round(exit_ + 0.5, 2),
               'profit': round((exit_ - entry) * 0.1 * 100, 2), 'sample': True}, f, indent=2)
