"""
Sincronizador Sperant -> Dashboard comercial GO HOUSE
=====================================================

Consulta la API REST v3 de Sperant (solo lectura) y genera  datos/leads.json  con las mismas
columnas que el Excel de leads, para que el dashboard se actualice solo.

Lo que la API NO entrega y cómo se resuelve:
  * F. Primera Interacción Manual -> la API solo da la ÚLTIMA interacción manual. El programa
    anota la primera vez que la ve aparecer (exacta para leads nuevos). Para los leads antiguos
    se usa la del Excel "semilla" (carpeta excel_entrada).
  * Canal / Medio / Proyecto de ORIGEN -> la API parece entregar el ACTUAL. El programa guarda
    el valor con el que vio el lead por primera vez; para los antiguos, el del Excel semilla.
  * Razón de desistimiento -> no existe en la API; se toma del último Excel dejado en excel_entrada.
  * Historial de segmentos -> se guarda cada cambio de segmento/asesor en la tabla "historial".

Uso:
  python sperant_sync.py                 sincroniza (incremental o completa según corresponda)
  python sperant_sync.py --completa      fuerza recorrido completo de todos los clientes
  python sperant_sync.py --probar        prueba la conexión y muestra la estructura de un registro
  python sperant_sync.py --solo-exportar regenera leads.json sin llamar a la API

Solo usa la librería estándar de Python (openpyxl es necesario únicamente para leer Excel).
"""
import argparse, configparser, datetime as dt, json, logging, logging.handlers, os, re, shutil
import sqlite3, sys, time, unicodedata, urllib.error, urllib.parse, urllib.request
from pathlib import Path

BASE = Path(__file__).resolve().parent
DB_PATH = BASE / 'datos' / 'sperant.db'
SALIDA = BASE / 'datos' / 'leads.json'
BUZON = BASE / 'excel_entrada'
LOCK = BASE / 'datos' / 'sync.lock'
log = logging.getLogger('sync')

COLUMNAS = ['Usuario Asignado', 'Canal Origen', 'Medio Origen', 'Proyecto Origen', 'Canal Actual', 'Medio Actual',
            'Proyecto Actual', 'Segmento Actual', 'F. Asignación', 'F. Primera Interacción Manual',
            'Razón de desistimiento', 'Nombres', 'Apellidos', 'Celular']


# ---------------------------------------------------------------- utilidades
def norm(s):
    return unicodedata.normalize('NFD', str(s or '')).encode('ascii', 'ignore').decode().lower().strip()

def limpio(v):
    s = str(v).strip() if v is not None else ''
    return '' if s in ('-', 'None') else s

def clave_tel(v):
    d = re.sub(r'\D', '', str(v or ''))
    return d[-9:] if len(d) >= 7 else ''

def a_iso(v, ms=False):
    """Epoch (s o ms), texto ISO o datetime -> 'YYYY-MM-DDTHH:MM:SS' en hora local (ms=True conserva milisegundos)."""
    if v in (None, '', '-'):
        return None
    try:
        if isinstance(v, dt.datetime):
            d = v
        elif isinstance(v, (int, float)) or (isinstance(v, str) and re.fullmatch(r'\d{9,13}(\.\d+)?', v.strip())):
            n = float(v)
            d = dt.datetime.fromtimestamp(n / 1000 if n > 1e11 else n)
        else:
            d = dt.datetime.fromisoformat(str(v).strip().replace('Z', '+00:00'))
            if d.tzinfo:
                d = d.astimezone().replace(tzinfo=None)
        return d.isoformat(timespec='milliseconds') if ms and d.microsecond else d.replace(microsecond=0).isoformat()
    except (ValueError, OSError, OverflowError):
        log.warning('Fecha no reconocida: %r', v)
        return None


# ---------------------------------------------------------------- configuración
def cargar_config():
    ruta = BASE / 'config.ini'
    if not ruta.exists():
        sys.exit('Falta config.ini. Copia config.ejemplo.ini como config.ini y pega el token.')
    cfg = configparser.ConfigParser(inline_comment_prefixes=(';', '#'))
    cfg.read(ruta, encoding='utf-8')
    return cfg


# ---------------------------------------------------------------- cliente API
class Api:
    def __init__(self, cfg):
        s = cfg['sperant']
        self.base = s.get('url_base').rstrip('/')
        token = s.get('token', '').strip()
        if not token or 'PEGAR' in token.upper():
            sys.exit('config.ini: falta el token de Sperant.')
        self.auth = s.get('formato_autorizacion', '{token}').replace('{token}', token)
        self.pausa = 1 / max(1.0, s.getfloat('peticiones_por_segundo', 8))
        self.ultima = 0.0
        self.llamadas = 0

    def get(self, ruta, **params):
        url = ruta if ruta.startswith('http') else self.base + ruta
        if params:
            url += ('&' if '?' in url else '?') + urllib.parse.urlencode(params)
        for intento in range(6):
            espera = self.pausa - (time.monotonic() - self.ultima)
            if espera > 0:
                time.sleep(espera)
            self.ultima = time.monotonic()
            self.llamadas += 1
            req = urllib.request.Request(url, headers={'Authorization': self.auth, 'Accept': 'application/json',
                                                       'User-Agent': 'dashboard-sync/1.0'})
            try:
                with urllib.request.urlopen(req, timeout=40) as r:
                    return json.loads(r.read().decode('utf-8'))
            except urllib.error.HTTPError as e:
                if e.code in (401, 403):
                    sys.exit(f'Sperant rechazó el token (HTTP {e.code}). Revisa config.ini.')
                if e.code == 404:
                    return {}
                if e.code not in (429, 500, 502, 503, 504):
                    raise
                log.warning('HTTP %s en %s, reintento %s', e.code, ruta, intento + 1)
            except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
                log.warning('Error de red (%s), reintento %s', e, intento + 1)
            time.sleep(min(60, 2 ** intento))
        raise RuntimeError(f'No se pudo consultar {url}')

    def paginas(self, ruta):
        """Recorre todas las páginas de un listado (20 elementos por página)."""
        pagina = 1
        while True:
            j = self.get(ruta, page=pagina)
            data = j.get('data') or []
            yield pagina, data
            if not data or not (j.get('links') or {}).get('next'):
                return
            ultima = re.search(r'page=(\d+)', (j.get('links') or {}).get('last') or '')
            if ultima and pagina >= int(ultima.group(1)):
                return
            pagina += 1


# ---------------------------------------------------------------- base de datos local
ESQUEMA = """
CREATE TABLE IF NOT EXISTS clientes(id TEXT PRIMARY KEY, nombres TEXT, apellidos TEXT, celular TEXT, email TEXT,
    visto TEXT, actualizado TEXT);
CREATE TABLE IF NOT EXISTS cp(cliente_id TEXT, proyecto_id TEXT, proyecto TEXT, canal TEXT, medio TEXT, segmento TEXT,
    usuario TEXT, f_asig TEXT, f_ult_manual TEXT, f_ult_inter TEXT,
    canal_inicial TEXT, medio_inicial TEXT, f_primera_manual TEXT, fpm_fuente TEXT, visto TEXT, actualizado TEXT,
    PRIMARY KEY(cliente_id, proyecto_id));
CREATE TABLE IF NOT EXISTS historial(cliente_id TEXT, proyecto_id TEXT, segmento TEXT, usuario TEXT, desde TEXT);
CREATE INDEX IF NOT EXISTS ix_hist ON historial(cliente_id, proyecto_id);
CREATE TABLE IF NOT EXISTS excel(clave TEXT PRIMARY KEY, tel TEXT, email TEXT, nombre TEXT, proyecto TEXT, f_asig TEXT, usuario TEXT,
    proyecto_origen TEXT, canal_origen TEXT, medio_origen TEXT, f_primera_manual TEXT, razon TEXT, archivo TEXT, cargado TEXT);
CREATE TABLE IF NOT EXISTS estado(clave TEXT PRIMARY KEY, valor TEXT);
"""

def abrir_db():
    DB_PATH.parent.mkdir(exist_ok=True)
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    db.executescript(ESQUEMA)
    return db

def estado(db, k, v=None):
    if v is None:
        r = db.execute('SELECT valor FROM estado WHERE clave=?', (k,)).fetchone()
        return r[0] if r else None
    db.execute('INSERT OR REPLACE INTO estado VALUES(?,?)', (k, v))

def ahora():
    return dt.datetime.now().replace(microsecond=0).isoformat()


# ---------------------------------------------------------------- sincronización
def guardar_proyecto(db, cid, p, hay_base):
    a = p.get('attributes') or {}
    pid = str(a.get('id') or p.get('id'))
    nuevo = dict(proyecto=limpio(a.get('name')), canal=limpio(a.get('input_channel_name')),
                 medio=limpio(a.get('source_name')), segmento=limpio(a.get('segment_name')),
                 usuario=limpio(a.get('seller_username')), f_asig=a_iso(a.get('seller_assigned_at')),
                 f_ult_manual=a_iso(a.get('last_manual_interaction_at')), f_ult_inter=a_iso(a.get('last_interaction_at')))
    ant = db.execute('SELECT * FROM cp WHERE cliente_id=? AND proyecto_id=?', (cid, pid)).fetchone()
    t = ahora()
    if ant is None:
        # Primera vez que se ve: su canal/medio es el de origen. Si ya trae interacción manual y es la
        # primera sincronización, esa fecha es la ÚLTIMA (aproximada); si no, es prácticamente la primera.
        fpm, fuente = nuevo['f_ult_manual'], None
        if fpm:
            fuente = 'observada' if hay_base else 'aproximada'
        db.execute('INSERT INTO cp VALUES(:c,:p,:proyecto,:canal,:medio,:segmento,:usuario,:f_asig,:f_ult_manual,'
                   ':f_ult_inter,:canal,:medio,:fpm,:fuente,:t,:t)', dict(nuevo, c=cid, p=pid, fpm=fpm, fuente=fuente, t=t))
    else:
        fpm, fuente = ant['f_primera_manual'], ant['fpm_fuente']
        if not fpm and nuevo['f_ult_manual']:
            fpm, fuente = nuevo['f_ult_manual'], 'observada'
        db.execute('UPDATE cp SET proyecto=:proyecto, canal=:canal, medio=:medio, segmento=:segmento, usuario=:usuario,'
                   ' f_asig=:f_asig, f_ult_manual=:f_ult_manual, f_ult_inter=:f_ult_inter, f_primera_manual=:fpm,'
                   ' fpm_fuente=:fuente, actualizado=:t WHERE cliente_id=:c AND proyecto_id=:p',
                   dict(nuevo, c=cid, p=pid, fpm=fpm, fuente=fuente, t=t))
    if ant is None or ant['segmento'] != nuevo['segmento'] or ant['usuario'] != nuevo['usuario']:
        db.execute('INSERT INTO historial VALUES(?,?,?,?,?)', (cid, pid, nuevo['segmento'], nuevo['usuario'], t))
    return nuevo['f_ult_inter'] or nuevo['f_asig']


def sincronizar(api, db, cfg, completa):
    sc = cfg['sincronizacion']
    hay_base = estado(db, 'ultima_completa') is not None
    previa = estado(db, 'ultima_sync')
    corte = None
    if not completa and previa:
        corte = (dt.datetime.fromisoformat(previa) - dt.timedelta(hours=sc.getfloat('margen_incremental_horas', 3))).isoformat()
    inicio, n_cli, viejos = ahora(), 0, 0
    log.info('Sincronización %s (corte: %s)', 'COMPLETA' if completa else 'incremental', corte or '-')
    for pagina, clientes in api.paginas('/v3/clients'):
        for c in clientes:
            a = c.get('attributes') or {}
            cid = str(a.get('id') or c.get('id'))
            t = ahora()
            db.execute('INSERT INTO clientes VALUES(?,?,?,?,?,?,?) ON CONFLICT(id) DO UPDATE SET nombres=excluded.nombres,'
                       ' apellidos=excluded.apellidos, celular=excluded.celular, email=excluded.email,'
                       ' actualizado=excluded.actualizado',
                       (cid, limpio(a.get('fname')), limpio(a.get('lname')), limpio(a.get('phone')),
                        limpio(a.get('email')).lower(), t, t))
            mas_reciente = ''
            for _, proyectos in api.paginas(f'/v3/clients/{cid}/projects'):
                for p in proyectos:
                    mas_reciente = max(mas_reciente, guardar_proyecto(db, cid, p, hay_base) or '')
            n_cli += 1
            # Los clientes vienen ordenados por última interacción: al pasar el corte ya no hay cambios recientes
            viejos = viejos + 1 if corte and mas_reciente and mas_reciente < corte else 0
        db.commit()
        log.info('  página %s · %s clientes · %s llamadas', pagina, n_cli, api.llamadas)
        if corte and viejos >= 40:
            break
    estado(db, 'ultima_sync', inicio)
    if completa:
        estado(db, 'ultima_completa', inicio)
    db.commit()
    log.info('Listo: %s clientes revisados, %s llamadas a la API', n_cli, api.llamadas)


# ---------------------------------------------------------------- Excel semilla (opcional)
def importar_excel(db, ruta):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    filas = list(wb.worksheets[0].iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(filas[:15]) if any(norm(c) == 'usuario asignado' for c in r)), None)
    if hi is None:
        log.warning('%s no parece un export de leads de Sperant; se ignora', ruta.name)
        return 0
    H = [norm(h) for h in filas[hi]]
    col = lambda *n: next((H.index(x) for x in n if x in H), None)
    i = dict(tel=col('celular'), tel2=col('telefono principal'), email=col('email'), nom=col('nombres'),
             ape=col('apellidos'), us=col('usuario asignado'), pa=col('proyecto actual'), fa=col('f. asignacion'), po=col('proyecto origen'),
             co=col('canal origen'), mo=col('medio origen'), fpm=col('f. primera interaccion manual'),
             raz=col('razon de desistimiento'))
    g = lambda r, k: r[i[k]] if i[k] is not None and i[k] < len(r) else None
    t, n = ahora(), 0
    for r in filas[hi + 1:]:
        if not any(c not in (None, '') for c in r):
            continue
        tel = clave_tel(g(r, 'tel')) or clave_tel(g(r, 'tel2'))
        email = limpio(g(r, 'email')).lower()
        nombre = norm(f"{limpio(g(r, 'nom'))} {limpio(g(r, 'ape'))}")
        # Una misma persona puede tener varias filas (otro proyecto u otra asignación)
        proyecto, fasig, usuario = norm(limpio(g(r, 'pa')) or limpio(g(r, 'po'))), a_iso(g(r, 'fa'), ms=True) or '', norm(limpio(g(r, 'us')))
        persona = f't:{tel}' if tel else f'e:{email}' if email else f'n:{nombre}' if nombre.strip() else f'f:{usuario}|{fasig}'
        db.execute('INSERT OR REPLACE INTO excel VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                   (f'{persona}|{proyecto}|{fasig[:16]}', tel, email, nombre, proyecto, fasig, usuario, limpio(g(r, 'po')),
                    limpio(g(r, 'co')), limpio(g(r, 'mo')), a_iso(g(r, 'fpm'), ms=True), limpio(g(r, 'raz')), ruta.name, t))
        n += 1
    db.commit()
    log.info('Excel %s: %s leads cargados como referencia', ruta.name, n)
    return n

def revisar_buzon(db):
    BUZON.mkdir(exist_ok=True)
    hechos = BUZON / 'procesados'
    for ruta in sorted(BUZON.glob('*.xls*'), key=lambda p: p.stat().st_mtime):
        if ruta.name.startswith('~$'):
            continue
        try:
            importar_excel(db, ruta)
            hechos.mkdir(exist_ok=True)
            shutil.move(str(ruta), hechos / f'{dt.datetime.now():%Y%m%d_%H%M%S}_{ruta.name}')
        except Exception:
            log.exception('No se pudo leer %s', ruta.name)


# ---------------------------------------------------------------- exportación a leads.json
def exportar(db, cfg):
    dias = cfg['sincronizacion'].getint('dias_historial', 120)
    desde = (dt.datetime.now() - dt.timedelta(days=dias)).isoformat() if dias > 0 else ''
    # Índice del Excel de referencia, de lo más preciso (persona + proyecto + fecha de asignación) a lo más general
    # El identificador principal de cada fila (celular > email > nombre) tiene prioridad sobre los secundarios,
    # para que dos personas homónimas no se pisen.
    principal, secundario = {}, {}
    for e in db.execute('SELECT * FROM excel ORDER BY cargado'):
        personas = [x for x in (f"t:{e['tel']}" if e['tel'] else None, f"e:{e['email']}" if e['email'] else None,
                                f"n:{e['nombre']}" if e['nombre'].strip() else None) if x]
        for n, persona in enumerate(personas):
            destino = principal if n == 0 else secundario
            for k in (f"{persona}|{e['proyecto']}|{e['f_asig'][:16]}", f"{persona}|{e['proyecto']}", persona):
                destino[k] = e
        # Último recurso (leads sin celular, email ni nombre): asesor + proyecto + fecha exacta de asignación
        principal[f"f:{e['usuario']}|{e['proyecto']}|{e['f_asig'][:19]}"] = e
    ref = {**secundario, **principal}

    def buscar_ref(c, p):
        personas = [x for x in (f"t:{clave_tel(c['celular'])}" if clave_tel(c['celular']) else None,
                                f"e:{c['email']}" if c['email'] else None,
                                f"n:{norm(c['nombres'] + ' ' + c['apellidos'])}" if (c['nombres'] or c['apellidos']) else None) if x]
        proy, fa = norm(p['proyecto']), (p['f_asig'] or '')[:16]
        for nivel in (lambda x: f'{x}|{proy}|{fa}', lambda x: f'{x}|{proy}', lambda x: x):
            for x in personas:
                if nivel(x) in ref:
                    return ref[nivel(x)]
        return ref.get(f"f:{norm(p['usuario'])}|{proy}|{p['f_asig'] or ''}")
    cps = {}
    for p in db.execute('SELECT * FROM cp'):
        cps.setdefault(p['cliente_id'], []).append(p)
    filas, aprox, sin_ref = [], 0, 0
    for c in db.execute('SELECT * FROM clientes'):
        ps = cps.get(c['id'])
        if not ps:
            continue
        actual = max(ps, key=lambda p: (p['f_ult_inter'] or p['f_asig'] or ''))
        origen = min(ps, key=lambda p: (p['f_asig'] or '9999'))
        if desde and (actual['f_asig'] or '') < desde:
            continue
        ex = buscar_ref(c, actual)
        observadas = [p['f_primera_manual'] for p in ps if p['f_primera_manual']]
        fpm = (ex and ex['f_primera_manual']) or (min(observadas) if observadas else None)
        if not (ex and ex['f_primera_manual']) and any(p['fpm_fuente'] == 'aproximada' for p in ps):
            aprox += 1
        if not ex:
            sin_ref += 1
        # La API da segundos; el Excel, milisegundos. Si es la misma asignación, se usa la fecha precisa del Excel
        fasig = ex['f_asig'] if ex and ex['f_asig'][:19] == (actual['f_asig'] or '') else actual['f_asig']
        seg = actual['segmento']
        razon = ex['razon'] if ex and 'desestim' in norm(seg) else ''
        filas.append([actual['usuario'],
                      (ex and ex['canal_origen']) or origen['canal_inicial'],
                      (ex and ex['medio_origen']) or origen['medio_inicial'],
                      (ex and ex['proyecto_origen']) or origen['proyecto'],
                      actual['canal'], actual['medio'], actual['proyecto'], seg,
                      fasig, fpm, razon, c['nombres'], c['apellidos'], c['celular']])
    avisos = []
    if aprox:
        avisos.append(f'{aprox} leads antiguos usan la última interacción manual como aproximación de la primera '
                      '(deja un Excel exportado de Sperant en la carpeta excel_entrada para corregirlo).')
    if not db.execute('SELECT 1 FROM excel LIMIT 1').fetchone():
        avisos.append('Sin Excel de referencia: canal/medio de origen y razón de desistimiento salen de la API.')
    out = dict(generado=ahora(), fuente='Sperant API v3', ultima_sync=estado(db, 'ultima_sync'),
               ultima_completa=estado(db, 'ultima_completa'), dias_historial=dias,
               avisos=avisos, headers=COLUMNAS, rows=filas)
    tmp = SALIDA.with_suffix('.tmp')
    tmp.write_text(json.dumps(out, ensure_ascii=False), encoding='utf-8')
    os.replace(tmp, SALIDA)
    log.info('leads.json generado: %s leads (%s sin Excel de referencia)', len(filas), sin_ref)


# ---------------------------------------------------------------- prueba de conexión
def probar(api):
    j = api.get('/v3/clients', page=1)
    data = j.get('data') or []
    print(f'Conexión OK con {api.base}. Clientes en la página 1: {len(data)}')
    print('Paginación:', json.dumps({k: j.get(k) for k in ('links', 'meta')}, ensure_ascii=False))
    if data:
        cid = (data[0].get('attributes') or {}).get('id') or data[0].get('id')
        pj = api.get(f'/v3/clients/{cid}/projects')
        attrs = ((pj.get('data') or [{}])[0]).get('attributes') or {}
        print('Campos de proyecto disponibles:', ', '.join(sorted(attrs)))
        for k in ('input_channel_name', 'source_name', 'segment_name', 'seller_assigned_at',
                  'last_manual_interaction_at', 'last_interaction_at'):
            print(f'  {k}: {attrs.get(k)!r}')


# ---------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description='Sincroniza leads de Sperant para el dashboard GO HOUSE')
    ap.add_argument('--completa', action='store_true', help='recorre todos los clientes')
    ap.add_argument('--probar', action='store_true', help='prueba la conexión y sale')
    ap.add_argument('--solo-exportar', action='store_true', help='regenera leads.json sin consultar la API')
    args = ap.parse_args()

    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding='utf-8')
        except Exception:
            pass
    (BASE / 'logs').mkdir(exist_ok=True)
    fh = logging.handlers.RotatingFileHandler(BASE / 'logs' / 'sync.log', maxBytes=2_000_000, backupCount=5, encoding='utf-8')
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s',
                        handlers=[fh, logging.StreamHandler()])
    cfg = cargar_config()

    if args.probar:
        return probar(Api(cfg))

    DB_PATH.parent.mkdir(exist_ok=True)
    try:  # evita dos sincronizaciones a la vez (un candado de más de 3 h se considera abandonado)
        if LOCK.exists() and time.time() - LOCK.stat().st_mtime < 3 * 3600:
            log.info('Otra sincronización está en curso; se omite esta ejecución.')
            return
        LOCK.write_text(str(os.getpid()))
        db = abrir_db()
        revisar_buzon(db)
        if not args.solo_exportar:
            ult = estado(db, 'ultima_completa')
            horas = cfg['sincronizacion'].getfloat('horas_sincronizacion_completa', 24)
            completa = args.completa or not ult or dt.datetime.now() - dt.datetime.fromisoformat(ult) > dt.timedelta(hours=horas)
            sincronizar(Api(cfg), db, cfg, completa)
        exportar(db, cfg)
    except SystemExit:
        raise
    except Exception:
        log.exception('La sincronización falló')
        sys.exit(1)
    finally:
        LOCK.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
