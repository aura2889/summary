"""history.json - короткая история ФАКТА по дням для подвкладки «История» (Для ЦИТС): по префиксу - всего/день/ночь, и по каждому цеху.
Формат: {'dates':[по возрастанию], 'types':{префикс:{'n':название,'v':[[факт,день,ночь]|null,...],'d':{цех:[[факт,ночь]|null,...]}}}}. Плана нет."""
import os, json
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def compute(limit=35):
    arc = os.path.join(ROOT, 'archive')
    ds = sorted(d for d in os.listdir(arc) if os.path.exists(os.path.join(arc, d, 'data.json')))[-limit:]
    types = {}; N = len(ds)
    for i, d in enumerate(ds):
        x = json.load(open(os.path.join(arc, d, 'data.json'), encoding='utf-8'))
        names = {t['p']: t['name'] for t in x.get('types', [])}
        cell = {}
        for v in x.get('veh', []):
            c = cell.setdefault((v['p'], v['dep']), [0, 0]); c[0] += (v.get('d') or 0) + (v.get('n') or 0); c[1] += (v.get('n') or 0)
        for p in set(names) | {k[0] for k in cell}:
            e = types.setdefault(p, {'n': names.get(p, p), 'v': [None] * N, 'd': {}})
            if p in names: e['n'] = names[p]
            ce = {k[1]: v for k, v in cell.items() if k[0] == p}
            e['v'][i] = [sum(v[0] for v in ce.values()), sum(v[0] - v[1] for v in ce.values()), sum(v[1] for v in ce.values())]
            for dep, v in ce.items(): e['d'].setdefault(dep, [None] * N)[i] = v
    return {'dates': ds, 'types': types}
if __name__ == '__main__':
    h = compute(); p = os.path.join(ROOT, 'history.json'); json.dump(h, open(p, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('history.json', len(h['dates']), os.path.getsize(p) // 1024, 'KB')
