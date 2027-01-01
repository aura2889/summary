"""history.json - короткая история по дням для «Нового вида» (графики и тепловая карта), чтобы не качать архив целиком.
Формат: {'dates':[...по возрастанию], 'tot':[[план,факт,день,ночь],...], 'types':{префикс:{'n':название,'v':[[план,факт,день,ночь],...]}}, 'deps':{цех:{'v':[[план,факт,ночь],...]}}}"""
import os, json
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def compute(limit=90):
    arc = os.path.join(ROOT, 'archive')
    ds = sorted(d for d in os.listdir(arc) if os.path.exists(os.path.join(arc, d, 'data.json')))[-limit:]
    tot, types, deps = [], {}, {}
    for i, d in enumerate(ds):
        x = json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8'))
        t = x.get('totals', {}); tot.append([t.get('plan', 0), t.get('fact', 0), t.get('day', 0), t.get('night', 0)])
        for ty in x.get('types', []):
            e = types.setdefault(ty['p'], {'n': ty['name'], 'v': [None] * len(ds)}); e['n'] = ty['name']
            e['v'][i] = [ty.get('plan', 0), ty.get('fact', 0), ty.get('day', 0), ty.get('night', 0)]
        pl, fc, nt = {}, {}, {}
        for ty in x.get('types', []):
            for k, v in (ty.get('dp') or {}).items(): pl[k] = pl.get(k, 0) + v[0] + v[1]
        for v in x.get('veh', []):
            n = (v.get('d') or 0) + (v.get('n') or 0); fc[v['dep']] = fc.get(v['dep'], 0) + n; nt[v['dep']] = nt.get(v['dep'], 0) + (v.get('n') or 0)
        for k in set(pl) | set(fc):
            deps.setdefault(k, {'v': [None] * len(ds)})['v'][i] = [pl.get(k, 0), fc.get(k, 0), nt.get(k, 0)]
    return {'dates': ds, 'tot': tot, 'types': types, 'deps': deps}
if __name__ == '__main__':
    h = compute(); p = os.path.join(ROOT, 'history.json'); json.dump(h, open(p, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('history.json', len(h['dates']), os.path.getsize(p) // 1024, 'KB')
