"""Descarga datos oficiales para el Monitor Inversión Argentina y los guarda en data/.
Corre en GitHub Actions (tiene acceso directo a internet). No necesita claves.

Salidas:
  data/ied_cubo.json   IED por país x sector x subsector (BCRA), solo si el Excel cambió
  data/ied_meta.json   hash y último trimestre del Excel del BCRA
  data/series.json     series mensuales: IPC, tipo de cambio, reservas, inflación BCRA, riesgo país
  data/busqueda.json   candidatos de datos.gob.ar para EMAE y comercio exterior (para revisar IDs)
  data/estado.json     resultado de cada fuente (ok / error) y fecha de corrida
  data/indec/          API del INDEC (beta): catálogo de servicios, muestras y series (requiere el secreto INDEC_API_TOKEN)
"""
import json, os, sys, hashlib, subprocess, datetime, urllib.request, urllib.parse, ssl, traceback

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
os.makedirs(DATA, exist_ok=True)
UA = {'User-Agent': 'Mozilla/5.0 (monitor-inversion-argentina; GitHub Actions)'}
estado = {'corrida': datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%MZ'), 'fuentes': {}}


def get(url, binary=False, timeout=90, insecure=False):
    ctx = ssl._create_unverified_context() if insecure else None
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
        b = r.read()
    return b if binary else b.decode('utf-8', 'replace')


def load(name, default=None):
    p = os.path.join(DATA, name)
    return json.load(open(p, encoding='utf-8')) if os.path.exists(p) else default


def save(name, obj):
    json.dump(obj, open(os.path.join(DATA, name), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))


def fuente(nombre):
    def deco(fn):
        try:
            info = fn() or {}
            estado['fuentes'][nombre] = {'ok': True, **info}
        except Exception as e:
            estado['fuentes'][nombre] = {'ok': False, 'error': f'{type(e).__name__}: {e}'[:400]}
            traceback.print_exc()
        return fn
    return deco


# ---------- IED (BCRA, Anexo del Informe de IED)
IED_URLS = ['https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/informes/anexo-informe-inversion-extranjera-directa.xlsx']

@fuente('ied_bcra')
def _ied():
    last_err = None
    for u in IED_URLS:
        for insecure in (False, True):
            try:
                b = get(u, binary=True, timeout=180, insecure=insecure); break
            except Exception as e:
                last_err = e; b = None
        if b: break
    if not b:
        raise last_err
    h = hashlib.sha256(b).hexdigest()
    meta = load('ied_meta.json', {})
    if meta.get('sha256') == h and os.path.exists(os.path.join(DATA, 'ied_cubo.json')):
        return {'cambio': False, 'ultimo_trimestre': meta.get('ultimo_trimestre')}
    tmp = os.path.join(DATA, '_bcra_ied.xlsx')
    open(tmp, 'wb').write(b)
    import openpyxl
    wb = openpyxl.load_workbook(tmp, read_only=True)
    faltan = [s for s in ('Tabla de datos I', 'Tabla de datos II', 'Tabla de datos IV', 'Tabla de datos V') if s not in wb.sheetnames]
    if faltan:
        os.remove(tmp)
        raise RuntimeError(f'El Excel del BCRA cambió de estructura: faltan hojas {faltan}. Hojas: {wb.sheetnames}')
    here = os.path.dirname(os.path.abspath(__file__))
    subprocess.run([sys.executable, os.path.join(here, 'make_ied.py'), tmp], check=True, cwd=here)
    os.replace(os.path.join(here, 'ied_cubo.json'), os.path.join(DATA, 'ied_cubo.json'))
    os.remove(tmp)
    cu = load('ied_cubo.json')
    ult = cu['trimestres'][-1]
    save('ied_meta.json', {'sha256': h, 'ultimo_trimestre': ult, 'descargado': estado['corrida'], 'url': u})
    return {'cambio': True, 'ultimo_trimestre': ult}


series = load('series.json', {}) or {}

# ---------- BCRA API v4.0 (reservas, tipo de cambio, inflación)
BCRA = {'reservas': 1, 'tc_mayorista': 5, 'ipc_mensual_bcra': 27, 'ipc_interanual_bcra': 28}

@fuente('bcra_api')
def _bcra():
    out = {}
    hoy = datetime.date.today().isoformat()
    for k, v in BCRA.items():
        u = f'https://api.bcra.gob.ar/estadisticas/v4.0/monetarias/{v}?desde=2017-01-01&hasta={hoy}&limit=3000'
        try:
            j = json.loads(get(u))
        except Exception:
            j = json.loads(get(u, insecure=True))
        res = j.get('results') or j.get('resultados') or []
        if isinstance(res, list) and res and 'detalle' in res[0]:
            res = res[0]['detalle']
        pts = sorted((r['fecha'][:10], float(r['valor'])) for r in res)
        series[k] = {'fuente': f'BCRA API v4.0, variable {v}', 'datos': pts}
        out[k] = pts[-1] if pts else None
    # agregados mensuales para el monitor
    def by_month(pts, how):
        m = {}
        for d, val in pts:
            m.setdefault(d[:7], []).append((d, val))
        return {k: (round(sum(x[1] for x in v) / len(v), 4) if how == 'avg' else sorted(v)[-1][1]) for k, v in sorted(m.items())}
    series['tc_prom_mensual'] = by_month(series['tc_mayorista']['datos'], 'avg')
    series['reservas_fin_mes'] = by_month(series['reservas']['datos'], 'last')
    return {'ultimos': out}


# ---------- Tipo de cambio real y paridad (base enero 2016)
# Insumos: TC mayorista e inflación mensual de 2016 (BCRA API; el resto ya está en series.json),
# IPC de EE.UU. (BLS, CPI-U sin desestacionalizar; FRED como alternativa) e ITCRM del BCRA (Excel diario).
ITCRM_URLS = ['https://www.bcra.gob.ar/Pdfs/PublicacionesEstadisticas/ITCRMSerie.xlsx',
              'https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/ITCRMSerie.xlsx']

@fuente('tcr')
def _tcr():
    import io, datetime as dt
    out, info, errs = {}, {}, []
    def bcra(v, d0, d1):
        u = f'https://api.bcra.gob.ar/estadisticas/v4.0/monetarias/{v}?desde={d0}&hasta={d1}&limit=3000'
        try: j = json.loads(get(u))
        except Exception: j = json.loads(get(u, insecure=True))
        res = j.get('results') or j.get('resultados') or []
        if isinstance(res, list) and res and 'detalle' in res[0]: res = res[0]['detalle']
        return sorted((r['fecha'][:10], float(r['valor'])) for r in res)
    try:
        m = {}
        for d, v in bcra(5, '2015-12-01', '2016-12-31'): m.setdefault(d[:7], []).append(v)
        out['tc_2016'] = {k: round(sum(v) / len(v), 4) for k, v in sorted(m.items())}
        out['ipc_mm_2016'] = {d[:7]: v for d, v in bcra(27, '2015-12-01', '2016-12-31')}
        info['bcra_2016'] = len(out['tc_2016'])
    except Exception as e: errs.append(f'bcra 2016: {e}')
    # IPC de EE.UU. (CPI-U, todos los ítems, sin desestacionalizar)
    cpi = {}
    try:
        y1 = datetime.date.today().year
        for a, b in ((2015, 2024), (2025, y1)):
            body = json.dumps({'seriesid': ['CUUR0000SA0'], 'startyear': str(a), 'endyear': str(b)}).encode()
            req = urllib.request.Request('https://api.bls.gov/publicAPI/v1/timeseries/data/', data=body,
                                         headers={**UA, 'Content-Type': 'application/json'})
            with urllib.request.urlopen(req, timeout=90) as r: j = json.loads(r.read().decode())
            for x in j['Results']['series'][0]['data']:
                if x['period'].startswith('M') and x['period'] != 'M13':
                    try: cpi[f"{x['year']}-{x['period'][1:]}"] = float(x['value'])
                    except ValueError: pass  # mes sin publicar (p. ej. octubre de 2025, por el cierre del gobierno de EE.UU.)
        info['cpi_fuente'] = 'BLS'
    except Exception as e:
        errs.append(f'bls: {e}')
    def huecos():
        ks = sorted(cpi); out = []
        if not ks: return ['todo']
        y, m = int(ks[0][:4]), int(ks[0][5:])
        while f'{y}-{m:02d}' < ks[-1]:
            if f'{y}-{m:02d}' not in cpi: out.append(f'{y}-{m:02d}')
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        return out
    if len(cpi) < 100 or huecos():
        try:
            for line in get('https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCNS').splitlines()[1:]:
                d, v = line.split(',')
                if d >= '2015-12' and v not in ('.', '') and d[:7] not in cpi: cpi[d[:7]] = float(v)
            info['cpi_fuente'] = info.get('cpi_fuente', '') + '+FRED'
        except Exception as e: errs.append(f'fred: {e}')
    # meses que EE.UU. no publicó: promedio geométrico de los meses vecinos (queda anotado)
    hu = [h for h in huecos() if h != 'todo']
    for h in hu:
        ks = sorted(cpi); a = max(k for k in ks if k < h); b = min(k for k in ks if k > h)
        cpi[h] = round((cpi[a] * cpi[b]) ** 0.5, 3)
    if hu: info['cpi_interpolados'] = hu; out['cpi_usa_interpolados'] = hu
    if cpi: out['cpi_usa'] = dict(sorted(cpi.items())); info['cpi_ultimo'] = max(cpi)
    # ITCRM y bilateral con EE.UU. (BCRA, diario, base 17-12-15=100) -> promedio mensual
    try:
        import openpyxl
        b = None
        for u in ITCRM_URLS:
            for insecure in (False, True):
                try: b = get(u, binary=True, timeout=180, insecure=insecure); break
                except Exception as e: last = e
            if b: break
        if not b: raise last
        wb = openpyxl.load_workbook(io.BytesIO(b), read_only=True, data_only=True)
        info['itcrm_hojas'] = wb.sheetnames
        best = None
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            for i, r in enumerate(rows[:40]):
                t = [str(c or '').strip().lower() for c in r]
                ci = next((k for k, c in enumerate(t) if 'itcrm' in c or 'multilateral' in c), None)
                cu = next((k for k, c in enumerate(t) if 'estados unidos' in c), None)
                if ci is None or cu is None: continue
                mm, mu = {}, {}
                for r2 in rows[i + 1:]:
                    f = r2[0]
                    if isinstance(f, (dt.datetime, dt.date)): k = f.strftime('%Y-%m')
                    else:
                        try: k = dt.datetime.strptime(str(f).strip()[:10], '%d/%m/%Y').strftime('%Y-%m')
                        except Exception: continue
                    try: mm.setdefault(k, []).append(float(r2[ci])); mu.setdefault(k, []).append(float(r2[cu]))
                    except Exception: pass
                if len(mm) > 100 and (best is None or len(mm) > len(best[0])): best = (mm, mu, ws.title, r[ci], r[cu])
                break
        if not best: raise RuntimeError('no se encontró la tabla del ITCRM')
        av = lambda d: {k: round(sum(v) / len(v), 4) for k, v in sorted(d.items()) if k >= '2015-12' and v}
        out['itcrm'], out['itcr_usa'] = av(best[0]), av(best[1])
        info['itcrm_hoja'], info['itcrm_ultimo'] = best[2], max(out['itcrm'])
    except Exception as e: errs.append(f'itcrm: {type(e).__name__}: {e}')
    # dólar blue (venta, promedio mensual) desde ArgentinaDatos
    try:
        j = json.loads(get('https://api.argentinadatos.com/v1/cotizaciones/dolares/blue', timeout=120))
        m = {}
        for r in j:
            if r.get('venta') and str(r.get('fecha', '')) >= '2015-12': m.setdefault(r['fecha'][:7], []).append(float(r['venta']))
        if len(m) < 100: raise RuntimeError(f'pocos meses: {len(m)}')
        out['blue'] = {k: round(sum(v) / len(v), 2) for k, v in sorted(m.items())}
        info['blue_ultimo'] = max(out['blue'])
    except Exception as e: errs.append(f'blue: {type(e).__name__}: {e}')
    if not out: raise RuntimeError('; '.join(errs))
    out['fuente'] = 'BCRA (TC mayorista A3500, inflación 2016 e ITCRM), BLS (IPC de EE.UU.) y ArgentinaDatos (dólar blue)'
    series['tcr'] = out
    info['errores'] = errs
    return info


# ---------- datos.gob.ar (IPC INDEC)
SERIES_API = 'https://apis.datos.gob.ar/series/api/series/'

@fuente('ipc_indec')
def _ipc():
    q = urllib.parse.urlencode({'ids': '148.3_INIVELNAL_DICI_M_26:percent_change,148.3_INIVELNAL_DICI_M_26:percent_change_a_year_ago', 'start_date': '2016-12-01', 'format': 'json', 'limit': 1000})
    j = json.loads(get(SERIES_API + '?' + q))
    series['ipc'] = {'fuente': 'INDEC vía datos.gob.ar (148.3_INIVELNAL_DICI_M_26)', 'datos': j['data']}
    return {'ultimo': j['data'][-1]}


@fuente('busqueda_ids')
def _buscar():
    out = {}
    for q in ['estimador mensual actividad economica desestacionalizado', 'estimador mensual actividad economica original',
              'intercambio comercial exportaciones total mensual', 'intercambio comercial importaciones total mensual',
              'tipo de cambio real multilateral', 'producto interno bruto precios corrientes trimestral']:
        u = 'https://apis.datos.gob.ar/series/api/search/?' + urllib.parse.urlencode({'q': q, 'limit': 8})
        j = json.loads(get(u))
        out[q] = [{'id': r['field']['id'], 'titulo': r['field'].get('description') or r['field'].get('title'),
                   'frecuencia': r['field'].get('frequency'), 'hasta': r['field'].get('time_index_end')} for r in j.get('data', [])]
    save('busqueda.json', out)
    return {'consultas': len(out)}


# ---------- Riesgo país (ArgentinaDatos, serie histórica diaria del EMBI)
@fuente('riesgo_pais')
def _rp():
    j = json.loads(get('https://api.argentinadatos.com/v1/finanzas/indices/riesgo-pais'))
    pts = sorted((r['fecha'][:10], float(r['valor'])) for r in j if r.get('valor') is not None)
    series['riesgo_pais'] = {'fuente': 'J.P. Morgan EMBI vía ArgentinaDatos', 'ultimo': pts[-1],
                             'fin_mes': {m: v for m, v in {d[:7]: val for d, val in pts}.items()},
                             # serie diaria desde 2010: el monitor la usa para completar días que le falten
                             'diario': [[d, int(round(val))] for d, val in pts if d >= '2010-01-01']}
    return {'ultimo': pts[-1]}


# ---------- FMI World Economic Outlook (DataMapper API) para la pestaña Mundo
FMI_IND = {'pbi_usd': 'NGDPD', 'crec': 'NGDP_RPCH', 'pbi_pc': 'NGDPDPC', 'pbi_pc_ppa': 'PPPPC', 'infl': 'PCPIPCH',
           'desempleo': 'LUR', 'deuda': 'GGXWDG_NGDP', 'fiscal': 'GGXCNL_NGDP', 'cc': 'BCA_NGDPD', 'pob': 'LP'}
FMI_ANIO = '2026'

@fuente('fmi_weo')
def _fmi():
    base = 'https://www.imf.org/external/datamapper/api/v1/'
    def j(path):
        try:
            return json.loads(get(base + path, timeout=120))
        except Exception:
            return json.loads(get(base + path, timeout=120, insecure=True))
    paises = {}
    for k, ind in FMI_IND.items():
        vals = j(f'{ind}?periods={FMI_ANIO}').get('values', {}).get(ind, {})
        for iso, per in vals.items():
            v = per.get(FMI_ANIO)
            if v is not None and len(iso) == 3:
                paises.setdefault(iso, {})[k] = round(float(v), 3)
    cs = j('countries').get('countries', {})
    nombres = {iso: (c or {}).get('label') for iso, c in cs.items()}
    if len(paises) < 150:
        raise RuntimeError(f'Pocos países en la respuesta del FMI: {len(paises)}')
    # Serie completa de Argentina (todos los años, observados y proyectados): PBI nominal en miles de millones de USD
    # y crecimiento real. El monitor toma de acá el PBI nominal (https://www.imf.org/external/datamapper/profile/ARG).
    arg_serie = {}
    for k, ind in (('nom', 'NGDPD'), ('crec', 'NGDP_RPCH')):
        try:
            per = j(f'{ind}/ARG').get('values', {}).get(ind, {}).get('ARG', {})
            arg_serie[k] = {str(y): round(float(v), 3) for y, v in per.items() if v is not None}
        except Exception as e:
            print('FMI serie ARG', ind, 'falló:', e)
    if len(arg_serie.get('nom', {})) < 20:
        arg_serie = None  # respuesta incompleta: el monitor sigue con el cálculo anterior
    save('fmi_mundo.json', {'anio': int(FMI_ANIO), 'fuente': 'FMI, World Economic Outlook (DataMapper)', 'descargado': estado['corrida'],
                            'indicadores': FMI_IND, 'nombres_en': nombres, 'paises': paises, 'arg_serie': arg_serie})
    return {'paises': len(paises), 'arg': paises.get('ARG'), 'arg_serie_anios': len((arg_serie or {}).get('nom', {}))}


# ---------- DEBUG temporal: portal del RIGI
@fuente('rigi_debug')
def _rigi_debug():
    import re
    out = {}
    for u in ('https://www.argentina.gob.ar/economia/rigi',):
        try: h = get(u, timeout=90)
        except Exception:
            h = get(u, timeout=90, insecure=True)
        out['len'] = len(h)
        out['urls'] = sorted(set(re.findall(r'(?:https?:)?//?[\w\-./%?=&]*(?:json|api|rigi|csv|xlsx|data)[\w\-./%?=&]*', h)))[:200]
        out['scripts'] = re.findall(r'<script[^>]*src="([^"]+)"', h)[:80]
        i = h.find('mdConf'); out['frag_conf'] = h[max(0, i-200):i+4000] if i >= 0 else ''
        out['sheets'] = sorted(set(re.findall(r'[\w\-./:%?=&]*(?:spreadsheets|googleapis|gviz|sheets|docs\.google)[\w\-./%?=&]*', h)))[:50]
        out['frag_aprob'] = ''
        out['jsonld'] = [m[:4000] for m in re.findall(r'(\{[^<]{200,}\})', h)][:6]
        out['data_attrs'] = re.findall(r'data-[\w-]+="[^"]{0,300}"', h)[:150]
    _d = os.path.join(DATA, 'indec'); os.makedirs(_d, exist_ok=True)
    json.dump(out, open(os.path.join(_d, 'rigi_debug.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
    return {'len': out['len']}


# ---------- INDEC: Balanza de pagos (cuadros trimestrales cin_<trimestre romano>_<año>.xls).
# La sección IED del monitor toma de acá el trimestre que el BCRA todavía no publicó (flujo y stock totales de IED).
ROM = {1: 'I', 2: 'II', 3: 'III', 4: 'IV'}

def _bp_candidatos():
    hoy = datetime.date.today(); y, q = hoy.year, (hoy.month - 1) // 3 + 1
    out = []
    for _ in range(6):
        out.append((y, q)); q -= 1
        if q == 0: y, q = y - 1, 4
    return out

@fuente('indec_bp')
def _indec_bp():
    """Flujo y stock totales de IED (pasivos de inversión directa de toda la economía) por trimestre.
    Flujo: cuadro 6 (emisión neta de pasivos; participaciones de capital; instrumentos de deuda).
    Stock: cuadro 19 (posición de inversión internacional, códigos SDMX de pasivos de inversión directa)."""
    import pandas as pd, io, re
    ok = None
    for y, q in _bp_candidatos():
        url = f'https://www.indec.gob.ar/ftp/cuadros/economia/cin_{ROM[q]}_{y}.xls'
        try:
            b = get(url, binary=True, timeout=120)
        except Exception:
            try: b = get(url, binary=True, timeout=120, insecure=True)
            except Exception: continue
        if b[:4] == bytes.fromhex('d0cf11e0') or b[:2] == b'PK':
            ok = (url, b); break
    if not ok:
        raise RuntimeError('no se encontró el cuadro de balanza de pagos del INDEC')
    url, b = ok
    xl = pd.ExcelFile(io.BytesIO(b))
    def tabla(hoja):
        f = xl.parse(hoja, header=None).values.tolist()
        hdr = max(range(min(12, len(f))), key=lambda i: sum(1 for v in f[i] if re.match(r'^\d{4}T[1-4]', str(v))))
        cols = {c: str(v)[:4] + 'Q' + str(v)[5] for c, v in enumerate(f[hdr]) if re.match(r'^\d{4}T[1-4]', str(v))}
        return f, cols
    num = lambda v: (None if v is None or (isinstance(v, float) and v != v) or str(v).strip() in ('', '.', '...', '///', '-', 's') else round(float(v), 1))
    f6, c6 = tabla('Cuadro 6')
    lab = [str(r[0]).strip() if r[0] is not None else '' for r in f6]
    i0 = lab.index('Emisión neta de pasivos')
    ip = next(i for i in range(i0 + 1, len(f6)) if lab[i].startswith('3.1.1'))
    idd = next(i for i in range(i0 + 1, len(f6)) if lab[i].startswith('3.1.2'))
    f19, c19 = tabla('Cuadro 19')
    cod = {str(r[0]).strip(): r for r in f19 if r[0] is not None}
    S = {'pos': 'Q.N.AR.W1.S1.S1.LE.L.FA.D.F._Z.USD._T._X.N', 'cap': 'Q.N.AR.W1.S1.S1.LE.L.FA.D.F5._Z.USD._T._X.N',
         'deu': 'Q.N.AR.W1.S1.S1.LE.L.FA.D.FL._Z.USD._T._X.N'}
    tri = {}
    for c, qq in c6.items():
        tri.setdefault(qq, {})
        tri[qq].update({'tot': num(f6[i0][c]), 'part': num(f6[ip][c]), 'deuf': num(f6[idd][c])})
    for c, qq in c19.items():
        for k, code in S.items():
            if code in cod:
                tri.setdefault(qq, {})[k] = num(cod[code][c])
    tri = {qq: v for qq, v in sorted(tri.items()) if v.get('tot') is not None and qq >= '2017Q1'}
    if len(tri) < 20:
        raise RuntimeError(f'pocos trimestres leídos del INDEC: {len(tri)}')
    ult = max(tri)
    save('indec_bp.json', {'fuente': 'INDEC, Balanza de pagos, posición de inversión internacional y deuda externa (cuadros 6 y 19)',
                           'url': url, 'descargado': estado['corrida'], 'ultimo_trimestre': ult, 'trimestres': tri})
    _dbg = os.path.join(DATA, 'indec', 'bp_debug.json')
    if os.path.exists(_dbg): os.remove(_dbg)
    return {'url': url, 'ultimo_trimestre': ult, 'ultimo': tri[ult]}


# ---------- API del INDEC (beta, https://api.indec.gob.ar). Necesita el secreto INDEC_API_TOKEN.
# El token solo se usa en el encabezado de la consulta: nunca se imprime ni se guarda.
INDEC_BASE = 'https://api.indec.gob.ar/v1/'

def indec_get(path, params=None, timeout=90):
    tok = os.environ.get('INDEC_API_TOKEN', '').strip()
    if not tok:
        raise RuntimeError('Falta el secreto INDEC_API_TOKEN')
    url = INDEC_BASE + path + ('?' + '&'.join(params) if params else '')
    req = urllib.request.Request(url, headers={**UA, 'Authorization': 'Bearer ' + tok, 'Accept': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode('utf-8', 'replace'))
    except urllib.error.HTTPError as e:  # sin encabezados en el mensaje
        raise RuntimeError(f'{path}: HTTP {e.code}') from None

INDEC_DIR = os.path.join(DATA, 'indec')

def indec_all(path, order, filtros=(), select=None, page=1000, maxpag=400):
    """Descarga paginada (PostgREST) con reintentos ante 429/5xx."""
    import time
    filas = []
    for i in range(maxpag):
        ps = [f'order={order}', f'limit={page}', f'offset={i * page}', *filtros] + ([f'select={select}'] if select else [])
        for intento in range(5):
            try:
                pag = indec_get(path, ps, timeout=120); break
            except RuntimeError as e:
                if any(f'HTTP {c}' in str(e) for c in (429, 500, 502, 503, 504)) and intento < 4:
                    time.sleep(5 * (intento + 1)); continue
                raise
        filas += pag
        if len(pag) < page:
            return filas
    raise RuntimeError(f'{path}: demasiadas páginas')

def _ym(per):
    per = str(per)
    return per[:4] + '-' + per[4:6]

def _indec_ipc():
    rows = indec_all('ipc_nacional', 'periodo.asc,region.asc,clasificador.asc,codigo.asc,tipo_de_indicador.asc',
                     ['anio=gte.2016', 'tipo_de_indicador=in.(v_m,v_ia,v_acum)', 'nivel=not.in.(Grupo,Clase,Subclase,Bienes,Servicios)'],
                     'periodo,region,nivel,codigo,descripcion,tipo_de_indicador,valor')
    combos = sorted({(r.get('region'), r.get('nivel'), r.get('codigo')) for r in rows if not str(r.get('codigo') or '').isdigit()})
    gen = [r for r in rows if 'nac' in str(r.get('region', '')).lower() and 'general' in (str(r.get('nivel', '')) + ' ' + str(r.get('descripcion', ''))).lower()]
    by = {}
    for r in gen:
        if r.get('valor') is None: continue
        by.setdefault(_ym(r['periodo']), {})[r['tipo_de_indicador']] = r['valor']
    serie = [[m, v.get('v_m'), v.get('v_ia'), v.get('v_acum')] for m, v in sorted(by.items())]
    if not serie:
        raise RuntimeError(f'sin nivel general nacional; combinaciones: {combos[:20]}')
    return {'columnas': ['mes', 'v_m', 'v_ia', 'v_acum'], 'serie': serie, 'ultimo': serie[-1][0]}

def _indec_emae():
    rows = indec_all('estimador-mensual-de-actividad-economica-nivel-general', 'periodo.asc,tipo_de_indicador_descripcion.asc',
                     ['anio=gte.2015'], 'periodo,tipo_de_indicador_descripcion,valor')
    K = {'Índice serie original': 'ind', 'Var % interanual serie original': 'ia', 'Índice serie desestacionalizada': 'ind_d',
         'Var % mensual serie desestacionalizada': 'mm_d', 'Índice serie tendencia-ciclo': 'ind_t', 'Var % mensual serie tendencia-ciclo': 'mm_t'}
    by = {}
    for r in rows:
        k = K.get(r.get('tipo_de_indicador_descripcion'))
        if k and r.get('valor') is not None:
            by.setdefault(_ym(r['periodo']), {})[k] = round(r['valor'], 4)
    serie = [[m, v.get('ia'), v.get('mm_d'), v.get('ind'), v.get('ind_d')] for m, v in sorted(by.items())]
    tipos = sorted({r.get('tipo_de_indicador_descripcion') for r in rows})
    return {'columnas': ['mes', 'ia', 'mm_desest', 'indice', 'indice_desest'], 'serie': serie, 'ultimo': serie[-1][0], 'tipos': tipos}

def _indec_pobreza():
    rows = indec_all('pobreza_eph', 'periodo.asc,area_geografica_nom.asc', [])
    serie = []
    for r in rows:
        if str(r.get('area_geografica_nom')) != 'T_31_A': continue
        per = str(r['periodo'])  # '20252S'
        serie.append([per[:4] + 'S' + per[4], r.get('tasa_pobreza_personas'), r.get('tasa_indigencia_personas'),
                      r.get('tasa_pobreza_hogares'), r.get('tasa_indigencia_hogares')])
    serie.sort()
    return {'columnas': ['periodo', 'pobreza_personas', 'indigencia_personas', 'pobreza_hogares', 'indigencia_hogares'], 'serie': serie, 'ultimo': serie[-1][0]}

def _indec_comercio():
    desde = str(datetime.date.today().year - 2)
    ex = indec_all('comercio_exterior_exportacion_bienes', 'Periodo.asc,rubro_cod.asc,subrubro_cod.asc,pais_cod.asc',
                   [f'Anio=gte.{desde}'], 'Periodo,pais_cod,valor_FOB')
    im = indec_all('comercio_exterior_importacion_bienes', 'Periodo.asc,uso_economico_cod.asc,gce_cod.asc,pais_cod.asc',
                   [f'Anio=gte.{desde}'], 'Periodo,pais_cod,valor_CIF')
    mes, pais = {}, {}
    for r in ex:
        m = _ym(r['Periodo']); v = r.get('valor_FOB') or 0
        mes.setdefault(m, [0, 0])[0] += v
        pais.setdefault(m[:4], {}).setdefault(r.get('pais_cod'), [0, 0])[0] += v
    for r in im:
        m = _ym(r['Periodo']); v = r.get('valor_CIF') or 0
        mes.setdefault(m, [0, 0])[1] += v
        pais.setdefault(m[:4], {}).setdefault(r.get('pais_cod'), [0, 0])[1] += v
    M = lambda x: round(x / 1e6, 1)
    serie = [[m, M(a), M(b)] for m, (a, b) in sorted(mes.items())]
    porpais = {y: {p: [M(a), M(b)] for p, (a, b) in d.items()} for y, d in pais.items()}
    return {'unidad': 'millones de USD (expo FOB, impo CIF)', 'columnas': ['mes', 'expo', 'impo'], 'serie': serie,
            'por_pais_anual': porpais, 'ultimo': serie[-1][0], 'filas': [len(ex), len(im)]}


@fuente('indec_api')
def _indec():
    if not os.environ.get('INDEC_API_TOKEN', '').strip():
        return {'omitido': 'sin token'}
    os.makedirs(INDEC_DIR, exist_ok=True)
    cat = indec_get('')
    servicios = {}
    if isinstance(cat, dict) and isinstance(cat.get('paths'), dict):  # descripción OpenAPI (PostgREST)
        defs = cat.get('definitions') or (cat.get('components') or {}).get('schemas') or {}
        for path in cat['paths']:
            n = path.strip('/')
            if not n or n.startswith('rpc/'):
                continue
            d = defs.get(n) or {}
            servicios[n] = {'descripcion': (d.get('description') or '')[:300], 'columnas': list((d.get('properties') or {}).keys())}
    json.dump({'consulta': estado['corrida'], 'servicios': servicios, 'crudo': None if servicios else str(cat)[:4000]},
              open(os.path.join(INDEC_DIR, 'catalogo.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    # series que usa el monitor
    out = {'consulta': estado['corrida'], 'fuente': 'INDEC, API de datos (api.indec.gob.ar)', 'avisos': []}
    def paso(nombre, fn):
        try:
            out[nombre] = fn()
        except Exception as e:
            out['avisos'].append(f'{nombre}: {type(e).__name__}: {e}'[:300])
    paso('ipc', _indec_ipc)
    paso('emae', _indec_emae)
    paso('pobreza', _indec_pobreza)
    paso('comercio', _indec_comercio)
    json.dump(out, open(os.path.join(INDEC_DIR, 'series.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    vieja = os.path.join(INDEC_DIR, 'muestras.json')
    if os.path.exists(vieja):
        os.remove(vieja)
    ult = {k: (out[k].get('ultimo') if isinstance(out.get(k), dict) else None) for k in ('ipc', 'emae', 'pobreza', 'comercio')}
    return {'servicios': len(servicios), 'ultimos': ult, 'avisos': out['avisos']}


save('series.json', series)
save('estado.json', estado)
print(json.dumps(estado, ensure_ascii=False, indent=1))
