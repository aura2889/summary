"""Проверка свода на вероятные ошибки диспетчеров: сравнивает число машин по ячейке «цех × тип техники» с обычным значением за прошлые дни.
Результат кладётся в data['chk'] и показывается на сайте во вкладке «Для ЦИТС» -> «Проверка»."""
import os, json, statistics

HIST = 14       # сколько прошлых дней берём для «обычного» значения (медиана)
SKIP = ('13', '13.1')   # пикапы не проверяем: расхождений по ним всегда много
MINH = 5        # меньше стольких дней истории - не проверяем

def _cells(data):
    """факт по ячейке (префикс, цех): всего и ночь - из списка машин veh (dp в types - это ПЛАН, не факт)"""
    out = {}; names = {}; night = {}
    for t in data.get('types', []): names[t['p']] = t['name']
    for v in data.get('veh', []):
        if v['p'] in SKIP: continue
        k = (v['p'], v['dep']); out[k] = out.get(k, 0) + (v.get('d') or 0) + (v.get('n') or 0); night[k] = night.get(k, 0) + (v.get('n') or 0)
    return out, names, night

def compute(data, arc):
    date = data['date']
    days = sorted((d for d in os.listdir(arc) if len(d) == 10 and d < date and os.path.exists(os.path.join(arc, d, 'data.json'))), reverse=True)[:HIST] if os.path.isdir(arc) else []
    hist = []; hnight = []
    for d in days:
        try:
            c_ = _cells(json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8'))); hist.append(c_[0]); hnight.append(c_[2])
        except Exception: pass
    if len(hist) < MINH: return {'v': 1, 'days': len(hist), 'items': []}
    now, names, nnow = _cells(data)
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
    # ночь не в тему: обычно в ячейке ночи нет (редко бывает), а сегодня есть - часто забытая/лишняя «н» или «д/н» у диспетчера;
    # и наоборот: обычно ночь стабильно есть, а сегодня её нет
    for k in keys:
        nn = nnow.get(k, 0); hn = [h.get(k, 0) for h in hnight]; hm = statistics.median(hn); rare = sum(1 for x in hn if x > 0)
        veh = sorted(v['num'] for v in data.get('veh', []) if v['p'] == k[0] and v['dep'] == k[1] and v.get('n'))
        if nn >= 1 and hm == 0 and rare <= 2:
            items.append({'k': 'night', 'p': k[0], 't': names.get(k[0], k[0]), 'dep': k[1], 'now': nn, 'med': 0, 'prev': hnight[0].get(k, 0), 'veh': veh[:6]})
        elif hm >= 2 and nn == 0:
            items.append({'k': 'nogo', 'p': k[0], 't': names.get(k[0], k[0]), 'dep': k[1], 'now': 0, 'med': round(hm), 'prev': hnight[0].get(k, 0)})
    # сдвиг на 1 в ночи: ячейка стабильна (ночь одинакова все дни истории), а сегодня стало на 1+ больше/меньше
    for k in keys:
        nn = nnow.get(k, 0); hn = [h.get(k, 0) for h in hnight]; hm = statistics.median(hn)
        if hm >= 1 and abs(nn - hm) >= 1 and sum(1 for x in hn if x == hm) >= 0.8 * len(hn) and not any(i['p'] == k[0] and i['dep'] == k[1] for i in items):
            items.append({'k': 'shift', 'p': k[0], 't': names.get(k[0], k[0]), 'dep': k[1], 'now': nn, 'med': round(hm), 'prev': hnight[0].get(k, 0), 'veh': sorted(v['num'] for v in data.get('veh', []) if v['p'] == k[0] and v['dep'] == k[1] and v.get('n'))[:8]})
    tf = [h for h in (json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8')).get('totals', {}).get('fact') for d in days) if h]
    if len(tf) >= MINH:
        mf = statistics.median(tf); nf = data.get('totals', {}).get('fact', 0)
        if abs(nf - mf) >= 25: items.append({'k': 'total', 'now': nf, 'med': round(mf)})
    order = {'total': 0, 'drop': 1, 'night': 2, 'nogo': 3, 'jump': 4, 'move': 5, 'shift': 6}
    items.sort(key=lambda i: (order[i['k']], -(i.get('med', 0) - i.get('now', 0))))
    return {'v': 1, 'days': len(hist), 'items': items}
