"""Prueba del modo conectado con un SharePoint/Outlook SIMULADO (no toca Microsoft 365 real)."""
import json
import os
import re
import sys
import urllib.parse
from playwright.sync_api import sync_playwright

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = os.path.join(BASE, 'test', 'datos')
RAIZ = 'Certificados 2026'
PLANT = os.environ.get('PLANTILLAS', os.path.join(BASE, 'test', 'plantillas'))
fs = {}  # ruta -> bytes
for f in os.listdir(D):
    if f.endswith('.json'):
        continue
    sub = '02_BASE_DONANTES' if f.startswith('Base') else '01_REPORTES/' + ('Niubiz' if 'reporteCargos' in f else 'AFRUS' if 'Transactions' in f else 'MC_Izipay')
    fs[f'{RAIZ}/{sub}/{f}'] = open(os.path.join(D, f), 'rb').read()
fs[f'{RAIZ}/05_HERRAMIENTA/plantilla_personas.pdf'] = open(os.path.join(PLANT, 'plantilla_personas.pdf'), 'rb').read()
fs[f'{RAIZ}/05_HERRAMIENTA/LEEME.txt'] = b'x'
filas = []      # registro Excel
emitidos = [[''] * 36]  # tabla Emitidos (la plantilla trae una fila vacía)


def excel_oficial(ultimo):
    """Libro ficticio con la hoja REPORTE: números ,1 a ,400; usados hasta `ultimo`."""
    import io
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'REPORTE'
    ws.append(['N°', 'Tipo de donación', 'Número de certificado', 'Inmobiliaria', 'Señor(es)/Razón Social', 'DNI/RUC'])
    for n in range(1, 401):
        ws.append([n, 'Donación PERSONAS' if n <= ultimo else '', f'002-000021,{n}', '', f'Persona {n}' if n <= ultimo else '', f'{40000000 + n}' if n <= ultimo else ''])
    b = io.BytesIO(); wb.save(b); return b.getvalue()


fs['OFICIAL'] = excel_oficial(290)


def cartera_xlsx(dnis):
    import io
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(['DNI', 'NOMBRE', 'MONTO_PRELIMINAR'])
    for d in dnis:
        ws.append([d, 'Persona ficticia', 999])
    b = io.BytesIO(); wb.save(b); return b.getvalue()


fs[f'{RAIZ}/07_CARTERAS_OPERATIVAS/01_VIGENTE/CARTERA_FICTICIA_V2.xlsx'] = cartera_xlsx(['11111111', '44444444'])
fs[f'{RAIZ}/07_CARTERAS_OPERATIVAS/02_HISTORICO/LOTE_FICTICIO_v1.csv'] = 'DNI;NOMBRE\r\n44444444;X\r\n66666666;Y\r\n'.encode('utf-8')
correos = []    # sendMail
fallar = set()  # direcciones que fallan una vez
carpetas = set()
fallos = []


def check(c, m):
    print(('OK   ' if c else 'FALLA') + ' ' + m)
    if not c:
        fallos.append(m)


def hijos(ruta):
    pref = ruta.rstrip('/') + '/'
    vistos, out = set(), []
    for k in fs:
        if k.startswith(pref):
            resto = k[len(pref):]
            nombre = resto.split('/')[0]
            if nombre in vistos:
                continue
            vistos.add(nombre)
            if '/' in resto:
                out.append({'id': 'F:' + pref + nombre, 'name': nombre, 'folder': {}})
            else:
                out.append({'id': 'I:' + k, 'name': nombre, 'file': {}, 'size': len(fs[k]),
                            '@microsoft.graph.downloadUrl': 'https://fake.download/' + urllib.parse.quote(k)})
    return out


def manejar(route):
    req = route.request
    u = urllib.parse.urlparse(req.url)
    if u.netloc == 'fake.download':
        return route.fulfill(status=200, body=fs[urllib.parse.unquote(u.path[1:])], headers={'Access-Control-Allow-Origin': '*'})
    ruta = urllib.parse.unquote(u.path)
    j = lambda st, obj=None: route.fulfill(status=st, content_type='application/json', body=json.dumps(obj) if obj is not None else '',
                                           headers={'Access-Control-Allow-Origin': '*'})
    if ruta.endswith('/me'):
        return j(200, {'displayName': 'Operadora de Prueba', 'mail': 'operadora@creamas.org'})
    if ruta == '/v1.0/sites/SITE/drives':
        return j(200, {'value': [{'id': 'OTRA', 'name': 'Documentos', 'webUrl': 'https://x/sites/X/Shared%20Documents'}, {'id': 'DRV', 'name': 'inbox', 'webUrl': 'https://x/sites/X/inbox'}]})
    if ruta.startswith('/v1.0/sites/creamas.sharepoint.com:'):
        return j(200, {'id': 'SITE'})
    m = re.match(r'/v1\.0/drives/DRV/root(?::/(.+?):)?/children$', ruta)
    if m and req.method == 'POST':
        cuerpo = json.loads(req.post_data)
        p = ((m.group(1) + '/') if m.group(1) else '') + cuerpo['name']
        if p in carpetas or any(k.startswith(p + '/') for k in fs):
            return j(409, {'error': {'code': 'nameAlreadyExists', 'message': 'ya existe'}})
        carpetas.add(p)
        return j(201, {'id': 'F:' + p, 'name': cuerpo['name'], 'folder': {}})
    if m:
        h = hijos(m.group(1))
        return j(200, {'value': h}) if h else j(404, {'error': {'code': 'itemNotFound', 'message': 'no existe'}})
    m = re.match(r'/v1\.0/drives/DRV/root:/(.+?):/content$', ruta)
    if m and req.method == 'PUT':
        p = m.group(1)
        if p in fs and 'conflictBehavior=fail' in u.query:
            return j(409, {'error': {'code': 'nameAlreadyExists', 'message': 'ya existe'}})
        fs[p] = req.post_data_buffer
        return j(201, {'id': 'I:' + p, 'name': p.split('/')[-1]})
    m = re.match(r'/v1\.0/drives/DRV/root:/(.+)$', ruta)
    if m and req.method == 'GET':
        p = m.group(1)
        if p in carpetas or any(k.startswith(p + '/') for k in fs):
            return j(200, {'id': 'F:' + p, 'name': p.split('/')[-1], 'folder': {}, 'webUrl': 'https://creamas.sharepoint.com/sites/X/' + p})
        return j(200, {'id': 'I:' + p, 'name': p.split('/')[-1]}) if p in fs else j(404, {'error': {'code': 'itemNotFound', 'message': 'no existe'}})
    if ruta == '/v1.0/drives/OFI/items/XLSM':
        return j(200, {'id': 'XLSM', 'name': 'SIST. ADMINIS. ficticio.xlsm', 'webUrl': 'https://x/oficial', '@microsoft.graph.downloadUrl': 'https://fake.download/OFICIAL'})
    if '/workbook/tables/Emitidos/rows' in ruta:
        if req.method == 'GET':
            q = urllib.parse.parse_qs(u.query); top = int(q.get('$top', ['999'])[0]); salto = int(q.get('$skip', ['0'])[0])
            return j(200, {'value': [{'index': i, 'values': [v]} for i, v in enumerate(emitidos)][salto:salto + top]})
        if req.method == 'POST':
            emitidos.extend(json.loads(req.post_data)['values'])
            return j(201, {'index': len(emitidos) - 1})
        mi = re.search(r'itemAt\(index=(\d+)\)', ruta)
        if req.method == 'PATCH' and mi:
            emitidos[int(mi.group(1))] = json.loads(req.post_data)['values'][0]
            return j(200, {})
    if '/workbook/tables/Envios/rows' in ruta:
        if req.method == 'GET':
            return j(200, {'value': [{'index': i, 'values': [v]} for i, v in enumerate(filas)]})
        if req.method == 'POST':
            filas.append(json.loads(req.post_data)['values'][0])
            return j(201, {'index': len(filas) - 1})
        mi = re.search(r'itemAt\(index=(\d+)\)', ruta)
        if req.method == 'PATCH' and mi:
            filas[int(mi.group(1))] = json.loads(req.post_data)['values'][0]
            return j(200, {})
    if ruta.endswith('/sendMail'):
        msg = json.loads(req.post_data)['message']
        para = msg['toRecipients'][0]['emailAddress']['address']
        if para in fallar:
            fallar.discard(para)
            return j(503 if False else 500, {'error': {'code': 'ErrorX', 'message': 'fallo simulado'}})
        correos.append({'para': para, 'asunto': msg['subject'], 'adjunto': msg['attachments'][0]['name'], 'bytes': len(msg['attachments'][0]['contentBytes'])})
        return j(202)
    return j(404, {'error': {'code': 'x', 'message': 'ruta no simulada ' + ruta}})


with sync_playwright() as p:
    nav = p.chromium.launch()
    ctx = nav.new_context()
    ctx.add_init_script("""sessionStorage.setItem('cd_token', JSON.stringify({acceso:'FAKE', renovar:'R', vence: Date.now()+3600e3}));
      localStorage.setItem('cd_m365', JSON.stringify({clientId:'cli', tenantId:'ten', pausaMs: 2000, excelOficial: 'OFI|XLSM'}));""")
    ctx.route('https://graph.microsoft.com/**', manejar)
    ctx.route('https://fake.download/**', manejar)
    pg = ctx.new_page()
    errores = []
    pg.on('pageerror', lambda e: errores.append(str(e)))
    pg.on('dialog', lambda d: d.accept())
    pg.goto('file://' + os.path.join(BASE, 'index.html'))
    pg.wait_for_selector('#btn-salir')
    pg.wait_for_function("!M.leyendo && M.leido", timeout=90000)
    check(pg.is_visible('#mod-panel') and not pg.is_visible('#paso1'), 'al entrar se ve el panel de control, no el asistente')
    kpi = lambda t: pg.evaluate(f"[...document.querySelectorAll('.kpi')].find(k => k.querySelector('.t').textContent === {t!r}).querySelector('.v').textContent")
    check(kpi('Donantes identificados') == '7' and kpi('Pendientes de emisión') == '7' and kpi('Certificados emitidos') == '0', f"KPI iniciales: 7 identificados, 7 pendientes, 0 emitidos ({kpi('Donantes identificados')}, {kpi('Pendientes de emisión')}, {kpi('Certificados emitidos')})")
    check(kpi('Solicitudes pendientes') == 'Sin información disponible', 'sin formularios: "Sin información disponible", no cero')
    check(len(pg.evaluate('Pn.carteras')) == 2 and pg.evaluate('Pn.carteras.map(c => c.nuevos)') == [2, 1], f"carteras: vigente primero, sin duplicar ({pg.evaluate('Pn.carteras.map(c => [c.nombre, c.nuevos])')})")
    check(pg.locator('.alerta').count() > 0, f"panel con alertas ({pg.locator('.alerta').count()})")
    pg.select_option('#f-plat', 'AFRUS')
    check(kpi('Donantes identificados') == pg.evaluate("String(S.donantes.filter(d => d.pagos.some(p => p.plataforma === 'AFRUS')).length)"), 'filtro de plataforma recalcula los indicadores')
    pg.select_option('#f-plat', '')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_panel.png'), full_page=True)
    pg.click('.kpi:has-text("Pendientes de emisión")')
    check(pg.is_visible('#mod-donantes') and pg.input_value('#d-estado') == 'LISTO', 'pulsar un KPI abre la lista filtrada')
    pg.click('[data-ficha="11111111"]'); pg.wait_for_selector('#ficha', state='visible')
    check('Aportes válidos por ejercicio' in pg.inner_text('#ficha') and 'CARTERA_FICTICIA_V2' in pg.inner_text('#ficha'), 'ficha del donante con aportes y segmentos')
    pg.click('#cerrar-ficha')
    pg.click('[data-mod="fuentes"]')
    check('Operadora de Prueba' in pg.inner_text('#sesion'), 'sesión mostrada')
    # Preparar carpeta: crea la estructura, sube la plantilla cargada y es repetible sin duplicar
    pg.evaluate("S.plantillas.empresas = new Uint8Array([37,80,68,70])")
    pg.evaluate("prepararCarpeta()"); pg.wait_for_function("document.querySelector('#enlace-carpeta').textContent.includes('Carpeta')", timeout=30000)
    existe = lambda r: r in carpetas or any(k.startswith(r + '/') for k in fs)
    check(all(existe(f'{RAIZ}/' + r) for r in ['01_REPORTES/Niubiz', '01_REPORTES/Manuales', '01_REPORTES/Exclusiones', '03_CONTROL', '04_LOTES', '06_MANUAL']), f'estructura creada ({len(carpetas)} carpetas nuevas)')
    check(f'{RAIZ}/05_HERRAMIENTA/plantilla_empresas.pdf' in fs, 'plantilla subida a 05_HERRAMIENTA')
    n = len(carpetas); pg.evaluate("prepararCarpeta()"); pg.wait_for_timeout(1500)
    check(len(carpetas) == n, 'repetir no crea duplicados')
    del fs[f'{RAIZ}/05_HERRAMIENTA/plantilla_empresas.pdf']; pg.evaluate("S.plantillas.empresas = null")
    viejo = f'{RAIZ}/04_LOTES/lote_202611231200_9001-9001'
    fs[viejo + '/manifiesto_envio.csv'] = ('\ufeffnumero_certificado;tipo;documento;nombre;correo;periodo_desde;periodo_hasta;cantidad_pagos;monto_total;moneda;archivo;fecha_emision;plataformas\r\n'
                                          '002-000021,9001;PERSONA;55555555;Ficticio;x@ficticio.pe;2026-01-01;2026-12-31;1;10.00;PEN;a.pdf;2026-11-23;Niubiz').encode('utf-8')
    fs[viejo + '/certificados/a.pdf'] = b'%PDF-1.4 ficticio'
    pg.click('[data-mod="fuentes"]'); pg.click('#btn-sp')
    pg.wait_for_function("document.querySelectorAll('#tabla-archivos tbody tr').length >= 5 && !M.leyendo", timeout=60000)
    pg.wait_for_function("M.lotes.length === 1", timeout=30000)
    check(pg.input_value('#p-numero') == '9002', f"riesgo reproducido: un lote ficticio ,9001 haría proponer el ,9002 ({pg.input_value('#p-numero')})")
    check(pg.evaluate('!!S.plantillas.personas'), 'plantilla leída desde SharePoint')
    pg.click('[data-mod="envios"]')
    pg.click('.marcar-prueba')
    pg.wait_for_timeout(2500); pg.wait_for_selector('#btn-salir')
    pg.wait_for_function("document.querySelectorAll('#tabla-archivos tbody tr').length >= 5 && !M.leyendo && M.lotes.length === 1", timeout=60000)
    check(f'{viejo}/PRUEBA.txt' in fs and not any(k.startswith(viejo) and k.endswith('.csv') and fs[k] is None for k in fs), 'marcar como prueba sube PRUEBA.txt y no borra nada')
    check(pg.evaluate('M.lotes[0].prueba') and pg.input_value('#p-numero') == '291', f"tras marcarlo como prueba: no cuenta para la numeración ({pg.input_value('#p-numero')})")
    pg.click('[data-mod="fuentes"]'); pg.click('#btn-revisar')
    check(pg.evaluate('S.donantes.filter(d => d.sel).length') == 0, 'nadie seleccionado por defecto')
    check(pg.evaluate("S.donantes.find(d => d.doc === '55555555').estado") == 'LISTO', 'el donante del lote de prueba no queda bloqueado')
    i = pg.evaluate("S.donantes.findIndex(d => d.doc === '77777777')")
    pg.select_option('#filtro', 'TODOS')
    pg.select_option(f'select.ed-correo-sel[data-i="{i}"]', 'gustavo7@ficticio.pe')
    pg.click('#sel-campana')
    check(pg.evaluate('seleccionados().length') == 7, f"campaña anual: 7 elegibles ({pg.evaluate('seleccionados().length')})")
    for k in range(3):
        pg.click('#btn-muestra'); pg.wait_for_function("!document.querySelector('#modal').hidden"); pg.click('#cerrar-modal')
    pg.click('#btn-a-paso3')
    check(pg.input_value('#p-numero') == '291' and pg.is_visible('#num-auto') and not pg.is_visible('#num-manual'), f"número leído del Excel oficial: {pg.input_value('#p-numero')}")
    check(pg.is_checked('#confirmo-num') and '290' in pg.inner_text('#num-auto'), 'número verificado automáticamente (último usado ,290)')
    check(pg.evaluate("(S.previos.get('40000005') || []).length") == 1, 'certificados previos del Excel oficial quedan como aviso')
    pg.fill('#p-numero', '280'); pg.dispatch_event('#p-numero', 'input')
    check(not pg.is_checked('#confirmo-num') and 'ya está usado' in pg.inner_text('#num-auto'), 'un número ya usado en el Excel oficial se rechaza')
    pg.fill('#p-numero', '291'); pg.dispatch_event('#p-numero', 'input')
    pg.check('#confirmo')
    # Mientras tanto alguien emite el ,291 en el Excel oficial: la app debe detenerse y proponer el ,292
    fs['OFICIAL'] = excel_oficial(291)
    pg.click('#btn-generar-sp')
    pg.wait_for_function("document.querySelector('#p-numero').value === '292'", timeout=30000)
    check(pg.evaluate('M.lotes.filter(l => !l.prueba).length') == 0, 'no se crea nada si el número cambió en el Excel oficial; propone el ,292')
    pg.check('#confirmo')
    pg.click('#btn-generar-sp')
    pg.wait_for_function('M.lotes.length === 2', timeout=120000)
    pg.wait_for_selector('#post-crear', state='visible')
    check('292' in pg.inner_text('#post-crear') and pg.is_visible('#post-anotado') and pg.is_visible('#btn-a-paso4'), 'tras crear: anotados en Emitidos y botón para ir a enviar')
    reales = [e for e in emitidos if e[1]]
    check(len(reales) == 7 and len(emitidos) == 7 and reales[0][1] == '002-000021,292' and len(reales[0]) == 36 and isinstance(reales[0][8], (int, float)), f'Emitidos: 7 filas (formato REPORTE, sin fila vacía), desde ,292 ({len(emitidos)})')
    with pg.expect_download() as dl:
        pg.click('#btn-descargar-filas')
    check(dl.value.suggested_filename.startswith('filas para el Excel'), 'descarga de filas para el Excel')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_paso3.png'), full_page=True)
    pg.click('#btn-a-paso4')
    lote = [k for k in fs if '/04_LOTES/' in k and '9001' not in k]
    check(sum(1 for k in lote if k.endswith('.pdf')) == 7 and any(k.endswith('manifiesto_envio.csv') for k in lote), f'lote guardado en SharePoint ({len(lote)} archivos)')
    nl = pg.evaluate("M.lotes.findIndex(l => !l.prueba)")
    LOTE = f'M.lotes[{nl}]'
    # Recuperación 1: lote incompleto (se borra un PDF como si la subida se hubiera cortado)
    pdf_borrado = sorted(k for k in lote if k.endswith('.pdf'))[2]
    original = fs.pop(pdf_borrado)
    pg.evaluate('leerLotes().then(pintarLotes)'); pg.wait_for_selector('.completar-lote')
    check(pg.is_disabled('.lote:has(.completar-lote) .enviar-prueba'), 'lote incompleto: no se puede enviar')
    pg.click('.completar-lote')
    pg.wait_for_function("!document.querySelector('.completar-lote')", timeout=60000)
    check(pdf_borrado in fs and len(fs[pdf_borrado]) > 100000, 'completar lote: se regenera el PDF faltante con el mismo nombre y número')
    # Recuperación 2: un certificado que no quedó anotado en Emitidos
    quitado = emitidos.pop(3)
    pg.evaluate('leerEmitidos().then(pintarLotes)'); pg.wait_for_selector('.anotar-lote')
    pg.click('.anotar-lote')
    pg.wait_for_function("!document.querySelector('.anotar-lote')", timeout=30000)
    nums = [e[1] for e in emitidos]
    check(quitado[1] in nums and len(nums) == len(set(nums)) == 7, 'anotar en Emitidos: se agrega solo el que faltaba, sin duplicar')
    check(f'{RAIZ}/03_CONTROL/Registro certificados 2026.xlsx' in fs, 'registro Excel creado en 03_CONTROL')
    # 1) modo prueba
    pg.evaluate('M.cfg.pausaMs = 5')
    check(pg.is_disabled('.lote:not(:has(.etq-prueba)) .enviar-lote'), 'envío real bloqueado hasta hacer la prueba')
    check(pg.locator('.lote:has(.etq-prueba) .enviar-lote').count() == 0, 'un lote de prueba no tiene envío a donantes')
    pg.click('.lote:not(:has(.etq-prueba)) .enviar-prueba')
    pg.wait_for_function("document.querySelector('#envio-texto').textContent.startsWith('Terminado')", timeout=60000)
    check(len(correos) == 3 and all(c['para'] == 'operadora@creamas.org' and c['asunto'].startswith('[PRUEBA]') for c in correos), f'prueba: 3 correos solo a la operadora ({len(correos)})')
    check(not pg.is_disabled('.lote:not(:has(.etq-prueba)) .enviar-lote'), 'tras la prueba se habilita el envío real')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_paso4.png'), full_page=True)
    check(pg.evaluate(f'pendientesDe({LOTE}).pend.length') == 6 and pg.evaluate(f'pendientesDe({LOTE}).sinCorreo.length') == 1, 'tras la prueba: 6 pendientes reales y 1 sin correo (no se envía)')
    # 2) envío real con un fallo simulado
    correos.clear(); fallar.add('diego4@ficticio.pe')
    pg.evaluate("document.querySelector('#envio-texto').textContent=''")
    pg.click('.lote:not(:has(.etq-prueba)) .enviar-lote')
    pg.wait_for_function("document.querySelector('#envio-texto').textContent.startsWith('Terminado')", timeout=60000)
    check(len(correos) == 5, f'envío real: 5 enviados, 1 falló ({len(correos)})')
    check(all(c['adjunto'].endswith('.pdf') and c['bytes'] > 100000 for c in correos), 'cada correo lleva su PDF adjunto')
    check(pg.evaluate(f'pendientesDe({LOTE}).pend.length') == 1, 'queda 1 pendiente (el que falló)')
    # 3) reanudar: solo se envía el pendiente
    pg.evaluate("document.querySelector('#envio-texto').textContent=''")
    pg.click('.lote:not(:has(.etq-prueba)) .enviar-lote')
    pg.wait_for_function("document.querySelector('#envio-texto').textContent.startsWith('Terminado')", timeout=60000)
    para = [c['para'] for c in correos]
    check(len(correos) == 6 and len(set(para)) == 6 and 'diego4@ficticio.pe' in para, 'reanudar envía solo el que faltaba; 6 donantes, sin duplicados')
    estados = [f[8] for f in filas if f[2]]
    check(estados.count('ENVIADO') == 6 and estados.count('PRUEBA_ENVIADA') == 3, f'registro: 6 ENVIADO y 3 PRUEBA ({estados.count("ENVIADO")}, {estados.count("PRUEBA_ENVIADA")})')
    check(pg.evaluate(f'pendientesDe({LOTE}).pend.length') == 0 and 'Enviados: 6' in pg.inner_text('#lista-lotes'), 'lote completo')
    # 3b) reenviar a un donante con correo corregido
    correos.clear()
    pg.fill('#buscar-reenvio', '7777777')
    pg.wait_for_selector('.btn-reenviar')
    pg.fill('.correo-reenvio', 'nuevo7@ficticio.pe'); pg.click('.btn-reenviar')
    pg.wait_for_function("!M.enviando && document.querySelector('#resultados-reenvio').innerText.includes('Reenviado')", timeout=30000)
    check(len(correos) == 1 and correos[0]['para'] == 'nuevo7@ficticio.pe', 'reenvío a un donante con correo corregido')
    check([f[8] for f in filas if f[2]].count('REENVIADO') == 1 and pg.evaluate(f'pendientesDe({LOTE}).pend.length') == 0, 'reenvío anotado en el registro; nada queda pendiente')
    # 4) nueva sesión: los mismos donantes quedan bloqueados y el número sigue
    pg.reload(); pg.wait_for_selector('#btn-salir')
    pg.wait_for_function("document.querySelectorAll('#tabla-archivos tbody tr').length >= 5", timeout=60000)
    pg.wait_for_function("!M.leyendo && M.leido", timeout=90000)
    kpi = lambda t: pg.evaluate(f"[...document.querySelectorAll('.kpi')].find(k => k.querySelector('.t').textContent === {t!r}).querySelector('.v').textContent")
    check(pg.is_visible('#mod-panel') and kpi('Certificados emitidos') == '7' and kpi('Certificados enviados') == '6' and kpi('Emitidos sin correo') == '1' and kpi('Avance de emisión') == '100%' and kpi('Pendientes de emisión') == '0',
          f"KPI finales: 7 emitidos, 6 enviados, 1 sin correo, 100% ({kpi('Certificados emitidos')}, {kpi('Certificados enviados')}, {kpi('Emitidos sin correo')}, {kpi('Avance de emisión')})")
    check(pg.evaluate("Number(document.querySelector('#mod-panel').innerText.includes('Prueba'))") == 1, 'actividad reciente muestra también el lote de prueba, rotulado')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_panel_final.png'), full_page=True)
    pg.click('.kpi:has-text("Emitidos sin correo")')
    check(pg.is_visible('#mod-historico') and pg.locator('#mod-historico tbody tr').count() == 1 and '33333333' in pg.inner_text('#mod-historico tbody'), 'histórico filtrado: el certificado sin correo')
    pg.select_option('#h-estado', ''); pg.select_option('#h-anio', '')
    check(pg.locator('#mod-historico tbody tr').count() == 8, f"histórico completo: 7 oficiales + 1 de prueba ({pg.locator('#mod-historico tbody tr').count()})")
    with pg.expect_download() as dl:
        pg.click('#mod-historico [data-pdf] >> nth=0')
    check(dl.value.suggested_filename.endswith('.pdf'), 'descarga del PDF original desde el histórico')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_historico.png'), full_page=True)
    pg.click('[data-mod="carteras"]')
    check('Seleccionar sus' in pg.inner_text('#mod-carteras'), 'módulo de carteras con sus personas y acción de selección')
    pg.click('[data-mod="ayuda"]'); check('Preguntas frecuentes' in pg.inner_text('#mod-ayuda'), 'módulo de ayuda')
    pg.set_viewport_size({'width': 390, 'height': 844}); pg.click('[data-mod="panel"]')
    ancho = pg.evaluate('document.documentElement.scrollWidth')
    check(ancho <= 400, f'celular (390 px): sin desborde horizontal de la página ({ancho})')
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'm365_movil.png'), full_page=False)
    pg.set_viewport_size({'width': 1366, 'height': 768})
    pg.click('[data-mod="fuentes"]'); pg.click('#btn-revisar')
    check(pg.evaluate("S.donantes.filter(d => d.estado === 'LISTO').length") == 0, 'nueva sesión: nadie queda para reemitir en 2026')
    check(pg.input_value('#p-numero') == '299', f"nueva sesión: siguiente número 299 ({pg.input_value('#p-numero')})")
    pg.screenshot(path=os.path.join(BASE, 'test', 'salida', 'pantalla_m365.png'), full_page=True)
    check(not errores, f'sin errores JS {errores}')
    nav.close()
print('\nRESULTADO:', 'TODO OK' if not fallos else f'{len(fallos)} FALLAS')
sys.exit(1 if fallos else 0)
