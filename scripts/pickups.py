"""Анализ пикапов (префиксы 13 - с водителем, 13.1 - самовождение): где можно сократить.
Вход: data.json (машины сегодня), drivers.json (fleet: владелец, год, одометр, пробег за месяц), archive/ (постоянство выхода).
Выход: pickups.json (без телефонов и фамилий). Запуск: python3 scripts/pickups.py  (вызывается из build.py)"""
import os, json, math, collections, statistics as st
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NORM = 4200        # км/мес на один пикап с водителем: «нормальная» загрузка (75-й процентиль по парку)
IDLE = 500         # км/мес и меньше = машина почти стоит
LOW13, LOW131 = 2500, 1500
def J(p, d=None):
    try: return json.load(open(os.path.join(ROOT, p), encoding='utf-8'))
    except Exception: return d

def cuts(rows, norm, share=4):
    """сколько машин 13 сокращается при заданной норме км/мес на машину (не больше 1/share цеха; стоящие - всегда)"""
    deps = collections.defaultdict(list)
    for r in rows:
        if r['p'] == '13' and r['km'] is not None: deps[r['dep']].append(r)
    t = 0
    for dep, a in deps.items():
        n = len(a); need = max(1, math.ceil(sum(x['km'] for x in a) / norm)); idle = sum(1 for x in a if x['cls'] == 'стоит')
        t += min(max(idle, min(n - need, n // share) if n > 1 else 0), n - 1 if n > 1 else 0)
    return t

def compute(data=None):
    data = data or J('data.json'); dr = J('drivers.json', {}); F = dr.get('fleet', {}); M = dr.get('map', {})
    arc = os.path.join(ROOT, 'archive')
    days = sorted(d for d in os.listdir(arc) if os.path.exists(os.path.join(arc, d, 'data.json')))[-60:] if os.path.isdir(arc) else []
    seen = collections.Counter()
    for d in days:
        try:
            for v in J('archive/%s/data.json' % d)['veh']:
                if v['p'] in ('13', '13.1') and (v.get('d') or v.get('n')): seen[v['num']] += 1
        except Exception: pass
    rows = []
    for v in data['veh']:
        if v['p'] not in ('13', '13.1'): continue
        f = F.get(v['num'], {})
        rows.append({'num': v['num'], 'p': v['p'], 'dep': v['dep'], 'o': f.get('o') or '?', 'y': f.get('y'), 'odo': f.get('km'), 'km': f.get('ok'), 'trips': f.get('on'),
                     'drv': len(M.get(v['num'], [])), 'night': 1 if v.get('n') else 0, 'both': 1 if v.get('n') and v.get('d') else 0,
                     'seen': seen.get(v['num'], 0), 'days': len(days)})
    for r in rows:
        r['km'] = r['km'] if isinstance(r['km'], (int, float)) else None
        lim = LOW13 if r['p'] == '13' else LOW131
        r['cls'] = 'нет данных' if r['km'] is None else 'стоит' if r['km'] <= IDLE else 'мало' if r['km'] < lim else 'норма'
    # сводка по цехам и префиксам; сокращение 13 - по пробегу цеха (излишек против нормы), не больше четверти цеха, минимум 1 машина остаётся
    deps = collections.defaultdict(lambda: {'13': [], '13.1': []})
    for r in rows: deps[r['dep']][r['p']].append(r)
    cut = []; dsum = []
    for dep, g in deps.items():
        a = [x for x in g['13'] if x['km'] is not None]; n = len(g['13'])
        tot = sum(x['km'] for x in a); need = max(1, math.ceil(tot / NORM)) if a else n
        idle = [x for x in a if x['cls'] == 'стоит']
        k = max(len(idle), min(n - need, n // 4) if n > 1 else 0); k = min(k, max(0, n - 1)) if n else 0
        # кого убирать: сначала стоящие, потом с наименьшим пробегом; свои (не аренда) раньше, год старше раньше
        order = sorted(a, key=lambda x: (x['km'] > IDLE, x['km'] + (0 if x['o'] in ('Мобил', 'MetaCortex') else -300), x['y'] or 0))
        pick = order[:k]
        for x in pick: cut.append({**x, 'why': 'стоит (≤%d км/мес)' % IDLE if x['cls'] == 'стоит' else 'малый пробег цеха: %d машин при нагрузке %d км/мес на машину' % (n, round(tot / n) if n else 0)})
        b = g['13.1']; bk = [x for x in b if x['km'] is not None]
        dsum.append({'dep': dep, 'n13': n, 'n131': len(b), 'km13': round(tot / len(a)) if a else None, 'km131': round(sum(x['km'] for x in bk) / len(bk)) if bk else None,
                     'cut13': len(pick), 'low131': sum(1 for x in bk if x['cls'] in ('стоит', 'мало'))})
    dsum.sort(key=lambda x: -(x['n13'] + x['n131']))
    # 13.1 самовождение: водителя нет - по умолчанию не сокращаем, показываем только почти стоящие и малоезженые
    watch = sorted([x for x in rows if x['p'] == '13.1' and x['cls'] in ('стоит', 'мало')], key=lambda x: x['km'])
    # вариант «только стоящие» и «все малоезженые»
    idle13 = [x for x in rows if x['p'] == '13' and x['cls'] == 'стоит']; low13 = [x for x in rows if x['p'] == '13' and x['cls'] in ('стоит', 'мало')]
    def q(p):
        a = sorted(x['km'] for x in rows if x['p'] == p and x['km'] is not None)
        return {'n': len(a), 'p10': a[len(a) // 10], 'med': a[len(a) // 2], 'p75': a[len(a) * 3 // 4], 'max': a[-1]} if a else {}
    sens = [{'norm': n, 'cut': cuts(rows, n)} for n in (3800, 4200, 4800, 5400)]
    old = sorted([x for x in rows if x['o'] != 'Мобил' and ((x['y'] and x['y'] <= 2015) or (x['odo'] and x['odo'] >= 450000))], key=lambda x: (x['y'] or 9999))
    own = collections.Counter((x['p'], x['o']) for x in rows)
    return {'date': data['date'], 'period': '2026-10', 'norm': NORM, 'idle': IDLE, 'low13': LOW13, 'low131': LOW131,
            'rows': rows, 'deps': dsum, 'cut': cut, 'watch131': watch, 'q13': q('13'), 'q131': q('13.1'),
            'own': {'%s|%s' % k: v for k, v in own.items()},
            'sens': sens, 'old': old, 'var': {'idle': len(idle13), 'low': len(low13), 'rec': len(cut)}, 'avail': len(days)}

if __name__ == '__main__':
    r = compute(); json.dump(r, open(os.path.join(ROOT, 'pickups.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('pickups.json', r['var'], r['q13'], r['q131'])
