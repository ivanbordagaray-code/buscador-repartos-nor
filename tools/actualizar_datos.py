#!/usr/bin/env python3
"""Actualiza los datos del Buscador de Repartos NOR desde el Excel de repartos del sistema.

Uso:
    python3 tools/actualizar_datos.py "repartos 1-1 al 11-12.xlsx"

El Excel es el export con columnas: Fecha, Fecha De Reparto, Fletero, Empresa, Cliente, Zona,
Direccion, Localidad, Nro De Remito, Nro Reparto, Kilos. Tiene que arrancar a principio de año
(enero): todo lo que hay en el buscador desde el 1/1 de ese año se reemplaza por lo del Excel, y lo
anterior (historial de años previos) se conserva.

Escribe datos.js (los datos que carga index.html). La página no se toca.

Las rutas típicas (patrones) también salen del Excel: se juntan los repartos de cada chofer que
llevan los mismos clientes o van a las mismas localidades. El Excel no trae el orden de las paradas,
así que el orden de cada ruta típica es aproximado: por localidad, en el lugar que solían ocupar en
las hojas de ruta en PDF. Esas hojas (con su orden real) se guardan aparte en DATA.hojas_ruta y las
sigue usando "Optimizar ruta" para comparar contra el orden original.
"""
import json
import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

REPO = Path(__file__).resolve().parent.parent
DATOS = REPO / 'datos.js'
INDEX = REPO / 'index.html'

MESES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic']
NO_CHOFER = {'DEPOSITO', 'COMPAS', 'INSUMOS', 'DEVOLUCIONES'}
SUFIJOS = {'SRL', 'S', 'R', 'L', 'SA', 'SAS', 'A', 'SH', 'SC', 'LTDA', 'SOCIEDAD', 'ANONIMA'}
HIST_MAX = 40          # visitas que se guardan por cliente para el historial
VENTANA_DIAS = 112     # "Armar el día": últimas 16 semanas
VIDA_MEDIA = 42        # los repartos de hace 6 semanas pesan la mitad
PARECIDO = 0.35        # rutas típicas: qué tan parecido tiene que ser un reparto para sumarse a una ruta
MIN_REPARTOS = 2       # rutas típicas: se guardan las que se repitieron al menos estas veces


def sin_acentos(s):
    return unicodedata.normalize('NFD', s).encode('ascii', 'ignore').decode()


def ad_norm(s):
    s = sin_acentos(str(s).lower())
    return re.sub(r'[^a-z0-9]+', ' ', s).strip()


def clave_cliente(nombre):
    t = re.sub(r'[^A-Z0-9]+', ' ', sin_acentos(str(nombre).upper())).split()
    while len(t) > 1 and t[-1] in SUFIJOS:
        t.pop()
    return ' '.join(t)


def norm_chofer(f):
    s = re.sub(r'\s+', ' ', str(f).strip())
    s = re.sub(r'\s*,\s*NOR( LOGISTICA)?$', '', s, flags=re.I).strip()
    return s.upper()


def norm_zona(z):
    if z is None or (isinstance(z, float) and math.isnan(z)):
        return 'Sin zona'
    s = re.sub(r'\s+', ' ', str(z).strip())
    if not s or s == '#N/D':
        return 'Sin zona'
    if s.upper() in {'SUR', 'NORTE', 'OESTE', 'CABA'}:
        return s.upper()
    return s


PEQ = {'de', 'del', 'la', 'las', 'los', 'el', 'y'}


# Localidades escritas de varias formas en el sistema: se unifican para contar bien las zonas.
ALIAS_LOC = [(r'\bGRAL\.?\s*', 'GENERAL '), (r'\bING\.?\s+', 'INGENIERO '), (r'\bINGENERIO\b', 'INGENIERO'),
             (r'\bPTE\.?\s*', 'PRESIDENTE '), (r'\bCNEL\.?\s*', 'CORONEL '), (r'\bSTA\.?\s*', 'SANTA '),
             (r'\bTORCUARTO\b', 'TORCUATO'), (r'\bSOURDEAX\b', 'SOURDEAUX'), (r'\bCAPITAL FEDERAL\b', 'CABA'),
             (r'\bC\.?A\.?B\.?A\.?$', 'CABA')]


def norm_loc(s):
    t = str(s).upper().replace('Ñ', '#')
    t = re.sub(r'\s+', ' ', sin_acentos(t).strip())
    for a, b in ALIAS_LOC:
        t = re.sub(a, b, t)
    return re.sub(r'\s+', ' ', t).strip().replace('#', 'Ñ')


def titulo(s):
    s = re.sub(r'\s+', ' ', str(s).strip())
    if s.upper() == 'CABA':
        return 'CABA'
    out = []
    for i, w in enumerate(s.split(' ')):
        lw = w.lower()
        out.append(lw if (i and lw in PEQ) else w[:1].upper() + w[1:].lower())
    return ' '.join(out)


def fmt_fecha(d):
    return d.strftime('%d/%m/%y')


def parse_fecha(s):
    return datetime.strptime(s, '%d/%m/%y')


def loc_grupo(s):
    """Localidad unificada para agrupar repartos (CABA y José C. Paz se escriben de muchas formas)."""
    t = norm_loc(s) if s else ''
    if not t or t in ('#N/D', 'N/D'):
        return ''
    if re.search(r'AUTON|CAPITAL FED|^CABA|^BUENOS AIRES$|^BS\.? ?AS\.?$|^CIUDAD DE BUENOS AIRES', t):
        return 'CABA'
    if t.startswith('JOSE C'):
        return 'JOSE C. PAZ'
    return t.replace('GREGORIO DE LA FERRERE', 'GREGORIO DE LAFERRERE').replace(' SUCURSAL', '')


def hojas_desde_patrones(DATA):
    """Primera vez: las hojas de ruta en PDF (con el orden real de las paradas) pasan a DATA.hojas_ruta."""
    if 'hojas_ruta' in DATA:
        return
    hojas, vistos = [], set()
    for p in DATA.get('patrones', []):
        for r in p.get('full_routes', []):
            k = (p['trans'], r['fecha'], str(r['nro']))
            if k in vistos:
                continue
            vistos.add(k)
            hojas.append({'chofer': p['trans'], 'zona': p.get('zona', ''), 'fecha': r['fecha'], 'nro': str(r['nro']),
                          'paradas': r['paradas']})
    hojas.sort(key=lambda h: parse_fecha(h['fecha']), reverse=True)
    DATA['hojas_ruta'] = hojas


def posiciones_hojas(hojas):
    """Lugar típico (0 = primera parada, 1 = última) de cada cliente y de cada localidad en las hojas de ruta."""
    pc, pl = defaultdict(list), defaultdict(list)
    for h in hojas:
        ps = h['paradas']
        if len(ps) < 3:
            continue
        for k, st in enumerate(ps):
            r = k / (len(ps) - 1)
            pc[clave_cliente(st['cliente'])].append(r)
            d = st.get('direccion', '')
            if ',' in d:
                lg = loc_grupo(d.rsplit(',', 1)[1])
                if lg:
                    pl[lg].append(r)
    med = lambda v: sum(v) / len(v)
    return {k: med(v) for k, v in pc.items()}, {k: med(v) for k, v in pl.items()}


def armar_patrones(par, DATA):
    """Rutas típicas por chofer a partir de los repartos del Excel."""
    hojas_desde_patrones(DATA)
    pos_cli, pos_loc = posiciones_hojas(DATA['hojas_ruta'])
    v = par[~par['chofer'].isin(NO_CHOFER) & (par['nro'] != '')].copy()
    v['lg'] = v['loc'].map(loc_grupo)
    v['dl'] = [', '.join(q for q in (d, l) if q) for d, l in zip(v['dir'], v['loc'])]
    reps = []
    for (ch, nro), g in v.groupby(['chofer', 'nro']):
        reps.append({'ch': ch, 'nro': nro, 'f': g['fecha'].min(), 'cl': list(dict.fromkeys(g['cliente'])),
                     'loc': Counter(g.drop_duplicates('cliente')['lg']), 'dl': dict(zip(g['cliente'], g['dl'])),
                     'lgc': dict(zip(g['cliente'], g['lg']))})
    reps.sort(key=lambda r: r['f'], reverse=True)
    grupos = defaultdict(list)
    for r in reps:
        cl, mejor, ms = set(r['cl']), None, 0
        tl = sum(r['loc'].values())
        for c in grupos[r['ch']]:
            ct = sum(c['loc'].values())
            s1 = len(cl & c['cl']) / len(cl)
            s2 = sum(n for l, n in r['loc'].items() if c['loc'][l] >= 0.08 * ct) / tl
            s = 0.6 * s1 + 0.4 * s2
            if s > ms:
                ms, mejor = s, c
        if mejor and ms >= PARECIDO:
            mejor['r'].append(r)
            mejor['cl'] |= cl
            mejor['loc'].update(r['loc'])
        else:
            grupos[r['ch']].append({'r': [r], 'cl': set(cl), 'loc': Counter(r['loc'])})

    patrones = []
    for ch, gs in grupos.items():
        for g in gs:
            rs = sorted(g['r'], key=lambda r: r['f'])
            if len(rs) < MIN_REPARTOS:
                continue
            veces, dls, lgs = Counter(), defaultdict(list), {}
            for r in rs:
                for c in r['cl']:
                    veces[c] += 1
                    dls[c].append(r['dl'][c])
                    lgs[c] = r['lgc'][c] or lgs.get(c, '')
            tot = sum(g['loc'].values())
            nombres = [titulo(l) for l, n in g['loc'].most_common() if l and n >= 0.1 * tot][:3]
            zona = ' · '.join(nombres) or 'Sin localidad'
            # orden aproximado: localidades y clientes en el lugar que solían ocupar en las hojas de ruta
            por_loc = defaultdict(list)
            for c in veces:
                por_loc[lgs[c]].append(c)
            def clave_loc(l):
                cs = [pos_cli[clave_cliente(c)] for c in por_loc[l] if clave_cliente(c) in pos_cli]
                if cs:
                    return sum(cs) / len(cs)
                return pos_loc.get(l, 2.0)
            orden = []
            for l in sorted(por_loc, key=lambda l: (clave_loc(l), -sum(veces[c] for c in por_loc[l]))):
                kl = clave_loc(l)
                orden += sorted(por_loc[l], key=lambda c: (pos_cli.get(clave_cliente(c), kl), -veces[c], c))
            idx = {c: i for i, c in enumerate(orden)}
            cl = [[c, Counter(dls[c][-20:]).most_common(1)[0][0], veces[c]] for c in orden]
            minimo = max(2, math.ceil(0.15 * len(rs))) if len(rs) >= 4 else 1
            if sum(1 for c in cl if c[2] >= minimo) < 3:
                minimo = sorted((c[2] for c in cl), reverse=True)[min(2, len(cl) - 1)]
            patrones.append({'trans': ch, 'zona': zona, 'n': len(rs), 'min': minimo, 'cl': cl,
                             'fr': [[fmt_fecha(r['f']), r['nro'], sorted(idx[c] for c in r['cl'])] for r in rs]})
    patrones.sort(key=lambda p: (p['trans'], -p['n']))
    DATA['patrones'] = patrones

    choferes = []
    for ch, g in v.groupby('chofer'):
        lc = Counter(g['lg'])
        choferes.append({'nombre': ch, 'zonas': [titulo(l) for l, _ in lc.most_common() if l][:4],
                         'total_repartos': int(g['nro'].nunique()), 'dias_activos': int(g['fecha'].nunique())})
    DATA['choferes'] = sorted(choferes, key=lambda c: -c['total_repartos'])

    # direcciones y clientes del año, para marcar clientes nuevos en "Optimizar ruta"
    dirs = sorted({d for d in par['dir'] if d})
    DATA['dirs_anio'] = dirs
    DATA['clientes_anio'] = sorted({clave_cliente(c) for c in par['cliente']})


def leer_datos_actuales():
    """Devuelve (DATA, PLAN_DIA) desde datos.js, o desde index.html si todavía están adentro."""
    if DATOS.exists():
        t = DATOS.read_text(encoding='utf8')
        a = t.index('window.DATA = ') + len('window.DATA = ')
        b = t.index(';\nwindow.PLAN_DIA = ')
        c = b + len(';\nwindow.PLAN_DIA = ')
        d = t.rindex(';')
        return json.loads(t[a:b]), json.loads(t[c:d])
    s = INDEX.read_text(encoding='utf8')
    out = []
    for nombre in ('DATA', 'PLAN_DIA'):
        i = s.index('const ' + nombre)
        st = s.index('{', i)
        en = s.index(';\n', i)
        out.append(json.loads(s[st:en]))
    return out


def preparar_base(DATA, corte):
    """Primera vez: arma cliente_anual con lo que había antes del corte (años previos)."""
    S = DATA['stats']
    if 'cliente_anual' in S:
        return
    anual = {}
    hist = S.get('historial_clientes', {})
    for cli, tot in S.get('cliente_totales', {}).items():
        nuevos = [h for h in hist.get(cli, []) if parse_fecha(h['fecha']) >= corte]
        kg = tot['kilos'] - sum(h['kilos'] for h in nuevos)
        vis = tot['visitas'] - len(nuevos)
        if vis > 0:
            anual[cli] = {'previo': [round(max(kg, 0), 2), vis, tot.get('direccion', '')]}
    S['cliente_anual'] = anual


def main(xlsx):
    DATA, PLAN = leer_datos_actuales()
    S = DATA['stats']

    x = pd.read_excel(xlsx)
    x = x[x['Fecha De Reparto'].notna() & x['Cliente'].notna()].copy()
    x['fecha'] = pd.to_datetime(x['Fecha De Reparto']).dt.normalize()
    inicio, fin = x['fecha'].min(), x['fecha'].max()
    if inicio.month != 1 or inicio.day > 15:
        sys.exit(f'El Excel arranca el {inicio:%d/%m/%Y}: tiene que empezar en enero para no perder datos.')
    corte = datetime(inicio.year, 1, 1)
    anio = str(inicio.year)

    x['chofer'] = x['Fletero'].fillna('SIN FLETERO').map(norm_chofer)
    x['zona'] = x['Zona'].map(norm_zona)
    x['cli_raw'] = x['Cliente'].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)
    x['dir'] = x['Direccion'].fillna('').astype(str).str.strip()
    x['loc'] = x['Localidad'].fillna('').astype(str).str.strip()
    x['kg'] = pd.to_numeric(x['Kilos'], errors='coerce').fillna(0.0)
    x['nro'] = x['Nro Reparto'].map(lambda v: '' if pd.isna(v) else str(int(v)))

    preparar_base(DATA, corte)

    # --- nombres: se unen variantes (S.R.L./SRL, S.A.S, etc.) y se respeta el nombre que ya había ---
    existentes = defaultdict(list)
    for cli in set(S.get('historial_clientes', {})) | set(S.get('cliente_totales', {})) | set(S['cliente_anual']):
        vis = S.get('cliente_totales', {}).get(cli, {}).get('visitas', 0)
        existentes[clave_cliente(cli)].append((vis, cli))
    x['clave'] = x['cli_raw'].map(clave_cliente)
    canon = {}
    for clave, grupo in x.groupby('clave'):
        if clave in existentes:
            canon[clave] = max(existentes[clave])[1]
        else:
            canon[clave] = grupo['cli_raw'].value_counts().index[0]
    x['cliente'] = x['clave'].map(canon)

    # --- paradas: una por cliente, fecha y número de reparto ---
    x = x.sort_values('Fecha De Reparto')
    par = (x.groupby(['cliente', 'fecha', 'nro', 'chofer'], sort=False)
             .agg(kg=('kg', 'sum'), zona=('zona', 'first'), dir=('dir', 'last'), loc=('loc', 'last'))
             .reset_index())

    # historial: se reemplaza todo desde el corte
    hist = {c: [h for h in v if parse_fecha(h['fecha']) < corte] for c, v in S.get('historial_clientes', {}).items()}
    for r in par.sort_values('fecha').itertuples():
        hist.setdefault(r.cliente, []).append({'fecha': fmt_fecha(r.fecha), 'chofer': r.chofer, 'zona': r.zona,
                                               'kilos': round(r.kg, 2), 'nro_rto': r.nro})
    for c in list(hist):
        hist[c].sort(key=lambda h: parse_fecha(h['fecha']))
        hist[c] = hist[c][-HIST_MAX:]
        if not hist[c]:
            del hist[c]
    S['historial_clientes'] = hist

    # totales por cliente y por año
    anual = S['cliente_anual']
    for c in anual:
        for k in [k for k in anual[c] if k != 'previo' and k >= anio]:
            del anual[c][k]
    for c, g in par.groupby('cliente'):
        dirs = [', '.join(p for p in (d, l) if p) for d, l in zip(g['dir'], g['loc'])]
        recientes = dirs[-20:]
        direccion = Counter(recientes).most_common(1)[0][0] if recientes else ''
        anual.setdefault(c, {})[anio] = [round(g['kg'].sum(), 2), len(g), direccion]
    tot = {}
    for c, years in anual.items():
        if not years:
            continue
        kg = sum(v[0] for v in years.values())
        vis = sum(v[1] for v in years.values())
        ultimo = sorted(years.items(), key=lambda kv: '0' if kv[0] == 'previo' else kv[0])[-1][1]
        tot[c] = {'direccion': ultimo[2], 'kilos': round(kg, 2), 'visitas': vis}
    S['cliente_totales'] = tot

    # calendario y kilos por mes: se conservan los años previos
    cal = {k: v for k, v in S.get('calendario', {}).items() if parse_fecha(k) < corte}
    for f, g in par.groupby('fecha'):
        cal[fmt_fecha(f)] = {'repartos': len(g), 'kilos': round(g['kg'].sum(), 1),
                             'choferes': sorted(set(g['chofer']))}
    S['calendario'] = cal
    meses = [m for m in S.get('kilos_por_mes', []) if m['mkey'] < f'{corte:%Y%m}']
    for mk, g in par.groupby(par['fecha'].dt.strftime('%Y%m')):
        meses.append({'mes': f"{MESES[int(mk[4:]) - 1]} {mk[:4]}", 'mkey': mk, 'kilos': round(g['kg'].sum(), 1)})
    S['kilos_por_mes'] = sorted(meses, key=lambda m: m['mkey'])

    # tableros del período del Excel
    S['periodo'] = f'del {inicio:%d/%m/%Y} al {fin:%d/%m/%Y}'
    kz = par.groupby('zona')['kg'].sum().sort_values(ascending=False)
    S['kilos_por_zona'] = [{'zona': z, 'kilos': round(k, 1)} for z, k in kz.items() if k > 0]
    kc = par.groupby('chofer')['kg'].sum().sort_values(ascending=False)
    S['kilos_por_chofer'] = [{'chofer': c, 'kilos': round(k, 1)} for c, k in kc.items() if k > 0]
    comp = []
    for c, g in par.groupby('chofer'):
        zc = g['zona'].value_counts()
        comp.append({'chofer': c, 'kilos': round(g['kg'].sum(), 1), 'repartos': g['nro'].nunique(),
                     'dias': g['fecha'].nunique(), 'zonas': [z for z, n in zc.items() if n >= max(3, 0.03 * len(g))]})
    S['comparador_choferes'] = sorted(comp, key=lambda r: -r['kilos'])
    tc = par.groupby('cliente').agg(kilos=('kg', 'sum'), visitas=('kg', 'size')).sort_values('kilos', ascending=False).head(150)
    S['top_clientes'] = [{'cliente': c, 'direccion': tot[c]['direccion'], 'kilos': round(r.kilos, 1), 'visitas': int(r.visitas)}
                         for c, r in tc.iterrows()]

    DATA['hasta'] = f'{fin:%d/%m/%Y}'
    armar_patrones(par, DATA)
    PLAN = armar_plan(par, PLAN, fin)

    DATOS.write_text('// Datos del Buscador de Repartos NOR. Se generan con tools/actualizar_datos.py; no editar a mano.\n'
                     'window.DATA = ' + json.dumps(DATA, ensure_ascii=False, separators=(',', ':')) + ';\n'
                     'window.PLAN_DIA = ' + json.dumps(PLAN, ensure_ascii=False, separators=(',', ':')) + ';\n',
                     encoding='utf8')
    print(f'Listo: {len(par)} paradas del {inicio:%d/%m/%Y} al {fin:%d/%m/%Y}, {len(tot)} clientes, '
          f'{len(DATA["patrones"])} rutas típicas. '
          f'datos.js = {DATOS.stat().st_size / 1e6:.1f} MB')


def armar_plan(par, PLAN, fin):
    desde = fin - timedelta(days=VENTANA_DIAS - 1)
    v = par[par['fecha'] >= desde].copy()
    drivers = PLAN['drivers']
    idx = {ad_norm(d): i for i, d in enumerate(drivers)}
    v['d'] = v['chofer'].map(lambda c: idx.get(ad_norm(c)))
    v = v[v['d'].notna()]
    v['d'] = v['d'].astype(int)
    v['k'] = v['fecha'].dt.dayofweek
    v = v[v['k'] <= 5]
    v['locd'] = v['loc'].map(lambda s: titulo(norm_loc(s)) if s else 'Sin localidad')
    v['clid'] = v['cliente'].map(titulo)

    plan = []
    cli_best = {}
    for k in range(6):
        fila = []
        for d in range(len(drivers)):
            viejo = PLAN['plan'][k][d] if k < len(PLAN['plan']) and d < len(PLAN['plan'][k]) else {}
            orden_loc = {ad_norm(l[0]): i for i, l in enumerate(viejo.get('locs', []))}
            pos_cli = {ad_norm(h[0]): h[4] for h in viejo.get('hab', [])}
            g = v[(v['k'] == k) & (v['d'] == d)]
            hojas = []
            for (nro, f), h in g.groupby(['nro', 'fecha']):
                w = 0.5 ** ((fin - f).days / VIDA_MEDIA)
                hojas.append({'f': f, 'w': w, 'n': len(h), 'kg': h['kg'].sum(),
                              'loc': h.groupby('locd')['kg'].agg(['sum', 'size']),
                              'cli': dict(zip(h['clid'], h['locd']))})
            W = sum(h['w'] for h in hojas)
            e = {'c': drivers[d], 'p': viejo.get('p', ''), 'nh': len(hojas), 'prom': 0, 'locs': [], 'all': [],
                 'kg': [0, 0], 'hab': [], 'rec': []}
            if hojas:
                e['prom'] = round(sum(h['w'] * h['n'] for h in hojas) / W, 1)
                kgs = sorted((h['kg'], h['w']) for h in hojas)
                acc, med = 0, kgs[-1][0]
                for kg, w in kgs:
                    acc += w
                    if acc >= W / 2:
                        med = kg
                        break
                solo = sorted(h['kg'] for h in hojas)
                mx = solo[min(len(solo) - 1, int(math.ceil(0.9 * len(solo))) - 1)]
                e['kg'] = [round(med), round(max(mx, med))]
                lp, lk = defaultdict(float), defaultdict(float)
                for h in hojas:
                    for loc, r in h['loc'].iterrows():
                        lp[loc] += h['w']
                        lk[loc] += h['w'] * r['sum']
                allv = sorted(([l, round(lp[l] / W, 2), round(lk[l] / lp[l])] for l in lp), key=lambda r: -r[1])
                e['all'] = allv
                fuertes = [r for r in allv if r[1] >= 0.3][:8]
                fuertes.sort(key=lambda r: (orden_loc.get(ad_norm(r[0]), 100), -r[1]))
                e['locs'] = [[r[0], r[1]] for r in fuertes]
                cp, cn, cl = defaultdict(float), Counter(), {}
                for h in hojas:
                    for c, loc in h['cli'].items():
                        cp[c] += h['w']
                        cn[c] += 1
                        cl[c] = loc
                hab = [[c, cl[c], cn[c], round(cp[c] / W, 2), pos_cli.get(ad_norm(c), 99.0)]
                       for c in cp if cn[c] >= 3 and cp[c] / W >= 0.3]
                hab.sort(key=lambda r: (r[4], -r[3]))
                e['hab'] = hab[:15]
                for c in cp:
                    p = round(cp[c] / W, 2)
                    mejor = cli_best.get(c)
                    if mejor is None or (cn[c] >= 2, p) > (mejor[3] >= 2, mejor[4]):
                        cli_best[c] = [c, d, k, cn[c], p]
                rec = sorted(hojas, key=lambda h: h['f'], reverse=True)[:4]
                e['rec'] = [[f"{h['f']:%d/%m}", ', '.join(h['loc'].sort_values('size', ascending=False).index[:2]), h['n']]
                            for h in rec]
            fila.append(e)
        plan.append(fila)
    return {'dias': PLAN['dias'], 'plan': plan, 'cli': sorted(cli_best.values(), key=lambda r: r[0]),
            'drivers': drivers, 'hasta': f'{fin:%d/%m/%Y}', 'desde': f'{desde:%d/%m/%Y}'}


if __name__ == '__main__':
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
