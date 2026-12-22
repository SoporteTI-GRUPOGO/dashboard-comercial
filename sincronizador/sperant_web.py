"""
Robot de exportación Sperant -> Dashboard comercial GO HOUSE
============================================================

Hace solo, en un navegador sin ventana, los mismos pasos del manual:
  Leads > Leads > Limpiar todo > F. Creación (rango) > Incluir leads desestimados >
  Aplicar filtros > Exportar > Excel Estándar
y convierte el Excel descargado en  datos/leads.json, que el dashboard lee cada 5 minutos.

No necesita el token de la API. Usa la sesión de Sperant guardada en esta PC:

  python sperant_web.py --iniciar-sesion   abre una ventana para entrar a Sperant UNA vez
                                           (la persona escribe su usuario y contraseña)
  python sperant_web.py                    exporta y actualiza el dashboard (lo corre la tarea programada)
  python sperant_web.py --ver              igual, pero mostrando el navegador (para revisar)
  python sperant_web.py --convertir X.xlsx solo convierte un Excel ya descargado

Modo nube (GitHub Actions):
  python sperant_web.py --nube --salida RUTA/leads.enc.json
  Toma la configuración de variables de entorno (los "secretos" del repositorio):
    SPERANT_USUARIO, SPERANT_CONTRASENA   usuario de Sperant dedicado al reporte
    DASHBOARD_CLAVE                       clave con la que el equipo abre el dashboard
    SPERANT_URL, SPERANT_DESDE (dd/mm/aaaa, por defecto 01/11/2025) (opcionales)
  Entra a Sperant cada vez, publica SIN nombres ni celulares y CIFRADO (AES-256-GCM, clave derivada
  con PBKDF2-SHA256). No escribe en el registro nada de los leads, solo totales.

Requiere:  pip install playwright openpyxl   (usa el Microsoft Edge instalado en Windows)
           + cryptography en modo nube
"""
import argparse, base64, configparser, datetime as dt, gzip, hashlib, json, logging, logging.handlers, os, sys, time
from pathlib import Path

import sperant_sync as base
from sperant_sync import BASE, SALIDA, COLUMNAS, norm, limpio, a_iso

PERFIL = BASE / 'datos' / 'perfil_navegador'
DESCARGA = BASE / 'datos' / 'ultimo_export.xlsx'
ESTADO = BASE / 'datos' / 'robot_estado.json'
COOKIES = BASE / 'datos' / 'sesion_sperant.json'
LOCK = BASE / 'datos' / 'robot.lock'
log = logging.getLogger('robot')


NUBE = False  # se activa con --nube
PRIVADAS = {'Nombres', 'Apellidos', 'Celular'}  # no se publican en la nube


class SesionVencida(Exception):
    pass


# ---------------------------------------------------------------- configuración
def opciones(cfg):
    s = cfg['sperant_web'] if cfg.has_section('sperant_web') else {}
    return dict(url=s.get('url', 'https://gohouse.sperant.com').rstrip('/'),
                usuario=s.get('usuario', '').strip(), clave=s.get('contrasena', '').strip(),
                desde=s.get('desde', '01/11/2025').strip(), meses=int(s.get('meses_atras', 0) or 0), navegador=s.get('navegador', 'msedge').strip() or 'msedge',
                espera=int(s.get('minutos_espera_export', 15)))


def opciones_nube():
    e = os.environ.get
    op = dict(url=(e('SPERANT_URL') or 'https://gohouse.sperant.com').rstrip('/'),
              usuario=(e('SPERANT_USUARIO') or '').strip(), clave=e('SPERANT_CONTRASENA') or '',
              desde=(e('SPERANT_DESDE') or '01/11/2025').strip(), meses=int(e('SPERANT_MESES') or 0), navegador=(e('SPERANT_NAVEGADOR') or '').strip(),
              espera=int(e('SPERANT_ESPERA_MIN') or 15), clave_dashboard=e('DASHBOARD_CLAVE') or '')
    if len(op['clave_dashboard']) < 12:
        raise SystemExit('Falta el secreto DASHBOARD_CLAVE (mínimo 12 caracteres)')
    if not (op['usuario'] and op['clave']) and not COOKIES.exists():
        raise SystemExit('Faltan los secretos SPERANT_USUARIO y SPERANT_CONTRASENA')
    return op


def rango(desde, meses=0):
    """Rango de F. Creación en el formato del calendario de Sperant (dd/mm/aaaa), siempre hasta hoy.
    Con una fecha fija en "desde" empieza ahí; si se deja vacía, empieza el día 1 de hace N meses."""
    hoy = dt.date.today()
    if desde:
        inicio = dt.datetime.strptime(desde, '%d/%m/%Y').date()
    else:
        m = hoy.year * 12 + hoy.month - 1 - (meses or 12)
        inicio = dt.date(m // 12, m % 12 + 1, 1)
    return inicio.strftime('%d/%m/%Y'), hoy.strftime('%d/%m/%Y')


# ---------------------------------------------------------------- navegador
def abrir(pw, op, visible):
    if NUBE:  # navegador limpio en cada ejecución, sin perfil guardado
        kw = dict(channel=op['navegador']) if op['navegador'] else {}
        nav = pw.chromium.launch(headless=not visible, **kw)
        return nav.new_context(accept_downloads=True, viewport={'width': 1500, 'height': 900}, locale='es-PE',
                               timezone_id='America/Lima')
    PERFIL.mkdir(parents=True, exist_ok=True)
    kw = dict(user_data_dir=str(PERFIL), headless=not visible, accept_downloads=True,
              viewport={'width': 1500, 'height': 900}, locale='es-PE')
    try:
        return pw.chromium.launch_persistent_context(channel=op['navegador'], **kw)
    except Exception:
        log.info('No se pudo usar "%s"; se intenta con el Chromium de Playwright', op['navegador'])
        return pw.chromium.launch_persistent_context(**kw)


def en_login(page):
    return '/users/login' in page.url or page.locator('#session_password').count() > 0


def entrar(page, op):
    """Si la sesión guardada venció, entra con el usuario de config.ini (si lo hay)."""
    if not en_login(page):
        return
    if not (op['usuario'] and op['clave']):
        raise SesionVencida('La sesión de Sperant venció. Ejecuta en esta PC:  python sperant_web.py --iniciar-sesion')
    log.info('Sesión vencida: entrando con el usuario de config.ini')
    page.fill('#session_login', op['usuario'])
    page.fill('#session_password', op['clave'])
    page.click('input[type=submit], button[type=submit]')
    page.wait_for_load_state('networkidle', timeout=60_000)
    if en_login(page):
        raise SesionVencida('Sperant rechazó el usuario o la contraseña de config.ini')


def guardar_cookies(ctx):
    if NUBE:
        return
    """La cookie de sesión de Sperant no tiene vencimiento y el navegador la borra al cerrarse:
    se guarda aparte para reponerla en la siguiente ejecución."""
    COOKIES.write_text(json.dumps(ctx.cookies(), ensure_ascii=False), encoding='utf-8')


def reponer_cookies(ctx):
    if COOKIES.exists():
        try:
            ctx.add_cookies(json.loads(COOKIES.read_text(encoding='utf-8')))
        except Exception:
            log.warning('No se pudieron reponer las cookies guardadas')


def iniciar_sesion(op):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        ctx = abrir(pw, op, visible=True)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(f"{op['url']}/users/login")
        print('Escribe tu usuario y contraseña de Sperant en la ventana que se abrió (tienes 5 minutos)...', flush=True)
        limite, ultima = time.time() + 300, None
        while time.time() < limite:
            try:
                page.wait_for_timeout(2000)
                urls = [p.url for p in ctx.pages]
                if urls != ultima:
                    log.info('Ventana de inicio de sesión: %s', ', '.join(u.split('?')[0] for u in urls))
                    ultima = urls
                if any(op['url'] in u and '/users/' not in u and '/sessions' not in u for u in urls):
                    page.wait_for_timeout(3000)
                    guardar_cookies(ctx)
                    print('Sesión guardada en esta PC. La ventana se cierra sola.', flush=True)
                    log.info('Sesión iniciada y guardada')
                    ctx.close()
                    return 0
            except Exception as e:
                log.info('Esperando el inicio de sesión (%s)', type(e).__name__)
                if not ctx.pages:
                    break
                page = ctx.pages[-1]
        try:
            ctx.close()
        except Exception:
            pass
        print('No se completó el inicio de sesión.', flush=True)
        return 1


# JS que corre dentro de la página de Sperant (Vue 2 + Element UI)
JS_FECHA = """([desde, hasta]) => {
  const lab = [...document.querySelectorAll('label')].find(l => l.textContent.trim() === 'F. Creación');
  const vm = lab && lab.parentElement.querySelector('.el-date-editor').__vue__;
  if (!vm) return false;
  vm.$emit('input', [desde, hasta]); vm.$emit('change', [desde, hasta]);
  return true;
}"""
JS_DESESTIMADOS = """() => {
  const l = [...document.querySelectorAll('label.el-checkbox')].find(x => x.textContent.includes('Incluir leads desestimados'));
  if (!l) return null;
  if (!l.querySelector('input').checked) l.click();
  return l.querySelector('input').checked;
}"""
JS_TOTAL = "() => (document.body.innerText.match(/de\\s+([\\d.,]+)\\s+registros/) || [])[1] || null"


def boton(page, texto):
    return page.locator('button', has_text=texto).first


def clic(loc):
    """Pulsa el elemento desde la página: los avisos flotantes de Sperant no lo bloquean."""
    loc.wait_for(state='attached', timeout=30_000)
    loc.evaluate('e => e.click()')


def exportar_excel(page, op, desde, hasta):
    page.goto(f"{op['url']}/leads", wait_until='domcontentloaded')
    page.wait_for_load_state('networkidle', timeout=90_000)
    entrar(page, op)
    if '/leads' not in page.url:
        page.goto(f"{op['url']}/leads")
        page.wait_for_load_state('networkidle', timeout=90_000)
    boton(page, 'Aplicar filtros').wait_for(timeout=60_000)
    # Los avisos de notificaciones se superponen al panel de filtros
    page.add_style_tag(content='#notifications-aside{display:none!important}')

    # 1-2. Limpiar todo
    clic(boton(page, 'Limpiar todo'))
    page.wait_for_timeout(1000)
    # 3. F. Creación (el calendario es de solo lectura: se fija el valor en el componente)
    if not page.evaluate(JS_FECHA, [desde, hasta]):
        raise RuntimeError('No se encontró el filtro F. Creación (¿cambió la pantalla de Sperant?)')
    # 4. Incluir leads desestimados
    if page.evaluate(JS_DESESTIMADOS) is not True:
        raise RuntimeError('No se pudo marcar "Incluir leads desestimados"')
    # 5. Aplicar filtros y esperar el listado con el rango
    with page.expect_response(lambda r: '/tables/leads.json' in r.url and 'created_at' in r.url
                              and 'include_dismissed=true' in r.url, timeout=120_000) as resp:
        clic(boton(page, 'Aplicar filtros'))
    consulta = resp.value.url.split('?', 1)[1]
    page.wait_for_timeout(1500)
    total = page.evaluate(JS_TOTAL)
    log.info('Filtro aplicado %s - %s (con desestimados): %s registros', desde, hasta, total)

    # Estado del export antes de pedirlo, para reconocer el archivo nuevo
    info_url = f"{op['url']}/tables/leads/standard_export.json?{consulta}"
    def info():
        r = page.request.get(info_url, headers={'Accept': 'application/json'})
        return (r.json() or {}).get('exportable') or {} if r.ok else {}
    antes = info().get('updated_at')

    descargas = []
    page.context.on('page', lambda p: p.on('download', descargas.append))
    page.on('download', descargas.append)

    # 6. Exportar > Excel Estándar
    boton(page, 'Exportar').click()
    item = page.locator('.el-dropdown-menu__item', has_text='Excel Estándar').first
    try:
        item.wait_for(state='visible', timeout=10_000)
    except Exception:
        clic(boton(page, 'Exportar'))
    clic(item)
    log.info('Exportación solicitada; esperando a que Sperant genere el archivo...')

    limite = time.time() + op['espera'] * 60
    while time.time() < limite:
        page.wait_for_timeout(3000)
        if descargas:
            tmp = DESCARGA.with_suffix('.part')
            descargas[0].save_as(str(tmp))
            os.replace(tmp, DESCARGA)
            return DESCARGA, total
        e = info()
        if e.get('path') and not e.get('generating') and e.get('updated_at') and e.get('updated_at') != antes:
            r = page.request.get(e['path'], timeout=180_000)
            if r.ok and r.body()[:2] == b'PK':
                tmp = DESCARGA.with_suffix('.part')
                tmp.write_bytes(r.body())
                os.replace(tmp, DESCARGA)
                return DESCARGA, total
    raise RuntimeError(f"Sperant no entregó el Excel en {op['espera']} minutos")


# ---------------------------------------------------------------- Excel -> leads.json
def cifrar(datos, clave):
    """gzip + AES-256-GCM. La llave sale de la clave con PBKDF2-SHA256; el dashboard la descifra con WebCrypto."""
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    sal, iv, it = os.urandom(16), os.urandom(12), 600_000
    llave = hashlib.pbkdf2_hmac('sha256', clave.encode('utf-8'), sal, it, 32)
    plano = gzip.compress(json.dumps(datos, ensure_ascii=False, default=str).encode('utf-8'), mtime=0)
    b64 = lambda b: base64.b64encode(b).decode('ascii')
    return dict(v=1, cifrado='AES-256-GCM', kdf='PBKDF2-SHA256', iter=it, sal=b64(sal), iv=b64(iv),
                generado=datos['generado'], datos=b64(AESGCM(llave).encrypt(iv, plano, None)))


def convertir(ruta, extra=None, salida=None, clave=None):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    filas = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    hi = next((i for i, r in enumerate(filas[:15]) if any(norm(c) == 'usuario asignado' for c in r)), None)
    if hi is None:
        raise RuntimeError(f'{Path(ruta).name} no parece un export de leads de Sperant')
    H = [norm(h) for h in filas[hi]]
    columnas = [c for c in COLUMNAS + ['F. Creación'] if not (clave and c in PRIVADAS)]
    idx = {c: (H.index(norm(c)) if norm(c) in H else None) for c in columnas}
    tel2 = H.index('telefono principal') if 'telefono principal' in H else None
    fechas = {'F. Asignación', 'F. Primera Interacción Manual', 'F. Creación'}
    filas_out = []
    for r in filas[hi + 1:]:
        if not any(c not in (None, '') for c in r):
            continue
        g = lambda i: r[i] if i is not None and i < len(r) else None
        fila = []
        for c in columnas:
            v = g(idx[c])
            if c == 'Celular' and not limpio(v):
                v = g(tel2)
            fila.append(a_iso(v, ms=True) if c in fechas and isinstance(v, dt.datetime) else limpio(v) if c not in fechas else v)
        filas_out.append(fila)
    ahora = dt.datetime.now().isoformat(timespec='seconds')
    out = dict(generado=ahora, fuente='Sperant · export automático (Excel Estándar)', ultima_sync=ahora,
               avisos=[], headers=columnas, rows=filas_out, **(extra or {}))
    destino = Path(salida or SALIDA)
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_suffix('.tmp')
    texto = json.dumps(cifrar(out, clave) if clave else out, ensure_ascii=False, default=str)
    tmp.write_text(texto, encoding='utf-8')
    os.replace(tmp, destino)
    log.info('%s generado: %s leads%s', destino.name, len(filas_out), ' (cifrado, sin nombres ni celulares)' if clave else '')
    return len(filas_out)


def guardar_estado(**kw):
    ESTADO.parent.mkdir(exist_ok=True)
    previo = json.loads(ESTADO.read_text(encoding='utf-8')) if ESTADO.exists() else {}
    previo.update(kw, revisado=dt.datetime.now().isoformat(timespec='seconds'))
    ESTADO.write_text(json.dumps(previo, ensure_ascii=False, indent=1), encoding='utf-8')


# ---------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description='Exporta los leads de Sperant y actualiza el dashboard')
    ap.add_argument('--iniciar-sesion', action='store_true', help='abre una ventana para entrar a Sperant y guardar la sesión')
    ap.add_argument('--ver', action='store_true', help='muestra el navegador mientras trabaja')
    ap.add_argument('--convertir', metavar='EXCEL', help='solo convierte un Excel ya descargado')
    ap.add_argument('--nube', action='store_true', help='modo GitHub Actions: secretos por variables de entorno, salida cifrada')
    ap.add_argument('--salida', metavar='JSON', help='dónde escribir el resultado (modo nube: leads.enc.json)')
    args = ap.parse_args()
    global NUBE
    NUBE = args.nube

    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding='utf-8')
        except Exception:
            pass
    manejadores = [logging.StreamHandler()]
    if not NUBE:
        (BASE / 'logs').mkdir(exist_ok=True)
        manejadores.append(logging.handlers.RotatingFileHandler(BASE / 'logs' / 'robot.log', maxBytes=2_000_000,
                                                                backupCount=5, encoding='utf-8'))
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=manejadores)
    base.log = log
    op = opciones_nube() if NUBE else opciones(base.cargar_config())
    clave = op.get('clave_dashboard') if NUBE else None
    salida = args.salida or (BASE / 'datos' / 'leads.enc.json' if NUBE else None)

    if args.convertir:
        return 0 if convertir(args.convertir, salida=salida, clave=clave) is not None else 1
    if args.iniciar_sesion:
        return iniciar_sesion(op)

    LOCK.parent.mkdir(exist_ok=True)
    if LOCK.exists() and time.time() - LOCK.stat().st_mtime < 3600:
        log.info('Otra exportación está en curso; se omite esta ejecución.')
        return 0
    LOCK.write_text(str(os.getpid()))
    from playwright.sync_api import sync_playwright
    desde, hasta = rango(op['desde'], op['meses'])
    try:
        with sync_playwright() as pw:
            ctx = abrir(pw, op, visible=args.ver)
            try:
                reponer_cookies(ctx)
                page = ctx.pages[0] if ctx.pages else ctx.new_page()
                ruta, total = exportar_excel(page, op, desde, hasta)
                guardar_cookies(ctx)
            finally:
                ctx.close()
        n = convertir(ruta, dict(rango_creacion=[desde, hasta], registros_sperant=total), salida=salida, clave=clave)
        guardar_estado(ok=True, ultimo_ok=dt.datetime.now().isoformat(timespec='seconds'), leads=n, error=None)
        return 0
    except SesionVencida as e:
        log.error(str(e))
        guardar_estado(ok=False, error=str(e))
        return 2
    except Exception as e:
        if NUBE:  # el registro de GitHub es público: sin detalle de la página, que podría mostrar datos de clientes
            log.error('La exportación falló: %s', (str(e).splitlines() or [type(e).__name__])[0][:200])
        else:
            log.exception('La exportación falló')
        guardar_estado(ok=False, error=str(e).splitlines()[0] if str(e) else type(e).__name__)
        return 1
    finally:
        LOCK.unlink(missing_ok=True)


if __name__ == '__main__':
    sys.exit(main())
