"""Проверка свода на вероятные ошибки диспетчеров: сравнивает число машин по ячейке «цех × тип техники» с обычным значением за прошлые дни.
Результат кладётся в data['chk'] и показывается на сайте во вкладке «Для ЦИТС» -> «Проверка»."""
import os, json, statistics

HIST = 14       # сколько прошлых дней берём для «обычного» значения (медиана)
MINH = 5        # меньше стольких дней истории - не проверяем

def _cells(data):
    out = {}; names = {}
    for t in data.get('types', []):
        names[t['p']] = t['name']
        for dep, v in (t.get('dp') or {}).items():
            out[(t['p'], dep)] = (v[0] or 0) + (v[1] or 0)
    return out, names

def compute(data, arc):
    date = data['date']
    days = sorted((d for d in os.listdir(arc) if len(d) == 10 and d < date and os.path.exists(os.path.join(arc, d, 'data.json'))), reverse=True)[:HIST] if os.path.isdir(arc) else []
    hist = []
    for d in days:
        try: hist.append(_cells(json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8')))[0])
        except Exception: pass
    if len(hist) < MINH: return {'v': 1, 'days': len(hist), 'items': []}
    now, names = _cells(data)
    keys = set(now) | {k for h in hist for k in h}
    med = {k: statistics.median([h.get(k, 0) for h in hist]) for k in keys}
    prev = {k: hist[0].get(k, 0) for k in keys}
    drops, jumps = [], []
    for k in keys:
        n, m = now.get(k, 0), med[k]
        if m >= 2 and n <= m * 0.5 and m - n >= 2: drops.append((k, n, m))
        elif n - m >= 3 and n >= m * 1.6: jumps.append((k, n, m))
    items = []
    for p in sorted({k[0] for k, _, _ in drops}):
        dr = [x for x in drops if x[0][0] == p]; ju = [x for x in jumps if x[0][0] == p]
        gain = sum(n - m for _, n, m in ju); loss = sum(m - n for _, n, m in dr)
        move = gain >= 0.6 * loss and gain > 0
        to = [k[1] for k, _, _ in sorted(ju, key=lambda x: x[1] - x[2], reverse=True)[:3]]
        for k, n, m in dr:
            items.append({'k': 'move' if move else 'drop', 'p': p, 't': names.get(p, p), 'dep': k[1], 'now': n, 'med': round(m), 'prev': prev[k], 'to': to if move else []})
    for k, n, m in jumps:
        if any(i['p'] == k[0] and i['k'] == 'move' for i in items): continue
        items.append({'k': 'jump', 'p': k[0], 't': names.get(k[0], k[0]), 'dep': k[1], 'now': n, 'med': round(m), 'prev': prev[k], 'to': []})
    for d in data.get('nd') or []:
        items.append({'k': 'newdept', 'dep': d, 'now': sum(v['d'] + v['n'] for v in data.get('veh', []) if v['dep'] == d)})
    tf = [h for h in (json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8')).get('totals', {}).get('fact') for d in days) if h]
    if len(tf) >= MINH:
        mf = statistics.median(tf); nf = data.get('totals', {}).get('fact', 0)
        if abs(nf - mf) >= 25: items.append({'k': 'total', 'now': nf, 'med': round(mf)})
    order = {'total': 0, 'newdept': 1, 'drop': 2, 'jump': 3, 'move': 4}
    items.sort(key=lambda i: (order[i['k']], -(i.get('med', 0) - i.get('now', 0))))
    return {'v': 1, 'days': len(hist), 'items': items}
