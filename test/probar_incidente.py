"""Reproduce el incidente del 28/12/2026 (N.º 794-827 reutilizados) con SharePoint/Outlook SIMULADOS y comprueba que
no vuelva a ocurrir. No toca Microsoft 365 real y usa solo datos ficticios.

Situación de partida (igual a producción, con datos inventados):
- lote_202612151422_793-940 (148 certificados) enviado: 148 filas ENVIADO en el registro y 148 filas en Emitidos.
- reserva 04_LOTES/_reservas/793.txt con cantidad 148.
- el Excel oficial todavía va por el ,792 (Contabilidad no copió el lote 793-940 a REPORTE).
- el navegador tenía guardado el número 794 (ajuste local).

Uso: python3 build.py && PLANTILLAS=<carpeta con plantilla_personas.pdf> python3 test/probar_incidente.py
"""
import io
import json
import os
import re
import sys
import urllib.parse

import openpyxl
from playwright.sync_api import sync_playwright

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = os.path.join(BASE, 'test', 'datos')
PLANT = os.environ.get('PLANTILLAS', os.path.join(BASE, 'test', 'plantillas'))
RAIZ = 'Certificados 2026'
SERIE = '002-000021,'
L793 = 'lote_202612151422_793-940'
fs, modif, carpetas = {}, {}, set()
for f in os.listdir(D):
    if f.endswith('.json'):
        continue
    sub = '02_BASE_DONANTES' if f.startswith('Base') else '01_REPORTES/' + ('Niubiz' if 'reporteCargos' in f else 'AFRUS' if 'Transactions' in f else 'MC_Izipay')
    fs[f'{RAIZ}/{sub}/{f}'] = open(os.path.join(D, f), 'rb').read()
fs[f'{RAIZ}/05_HERRAMIENTA/plantilla_personas.pdf'] = open(os.path.join(PLANT, 'plantilla_personas.pdf'), 'rb').read()

CAB = 'numero_certificado;tipo;documento;nombre;correo;periodo_desde;periodo_hasta;cantidad_pagos;monto_total;moneda;archivo;fecha_emision;plataformas'


def manifiesto(filas):
    return ('\ufeff' + CAB + '\r\n' + '\r\n'.join(';'.join(str(x) for x in f) for f in filas)).encode('utf-8')


# Lote 793-940: 148 donantes ficticios (documentos 7000xxxx), ya enviados.
f793 = [[f'{SERIE}{n}', 'PERSONA', f'{70000000 + n}', f'Donante histórico {n}', f'h{n}@ficticio.pe', '2026-01-01', '2026-12-31', 1, '10.00', 'PEN',
         f'CERTIFICADO DE DONACIÓN - {SERIE}{n} - {70000000 + n}.pdf', '2026-12-15', 'Niubiz'] for n in range(793, 941)]
fs[f'{RAIZ}/04_LOTES/{L793}/manifiesto_envio.csv'] = manifiesto(f793)
for f in f793:
    fs[f'{RAIZ}/04_LOTES/{L793}/certificados/{f[10]}'] = b'%PDF-1.4 historico'
fs[f'{RAIZ}/04_LOTES/_reservas/793.txt'] = f'numero_inicial: {SERIE}793\ncantidad: 148\nreservado_por: operadora@creamas.org\nfecha: 2026-12-15T14:22:35.780Z\n'.encode()
REG_COLS = ['fecha_registro', 'lote', 'numero_certificado', 'documento', 'nombre', 'correo', 'monto_total', 'archivo', 'estado', 'fecha_envio', 'detalle']
filas = [['2026-12-15T15:00:00Z', L793, f[0], f[2], f[3], f[4], f[8], f[10], 'ENVIADO', '2026-12-15T15:00:00Z', ''] for f in f793]
emitidos = [['Donación PERSONAS', f[0]] + [''] * 32 + [L793, '2026-12-15'] for f in f793]


def excel_oficial(ultimo):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'REPORTE'
    ws.append(['N°', 'Tipo de donación', 'Número de certificado', 'Inmobiliaria', 'Señor(es)/Razón Social', 'DNI/RUC'])
    for n in range(1, 1201):
        ws.append([n, 'Donación PERSONAS' if n <= ultimo else '', f'{SERIE}{n}', '', f'Persona {n}' if n <= ultimo else '', f'{40000000 + n}' if n <= ultimo else ''])
    b = io.BytesIO(); wb.save(b); return b.getvalue()


fs['OFICIAL'] = excel_oficial(792)
oficial_ok = [True]
correos, buscados = [], []
fallos = []


def check(c, m):
    print(('OK   ' if c else 'FALLA') + ' ' + m)
    if not c:
        fallos.append(m)


def hijos(ruta):
    pref = ruta.rstrip('/') + '/'
    vistos, out = set(), []
    for k in list(fs):
        if k.startswith(pref):
            resto = k[len(pref):]; nombre = resto.split('/')[0]
            if nombre in vistos:
                continue
            vistos.add(nombre)
            if '/' in resto:
                out.append({'id': 'F:' + pref + nombre, 'name': nombre, 'folder': {}})
            else:
                out.append({'id': 'I:' + k, 'name': nombre, 'file': {}, 'size': len(fs[k]), 'cTag': str(hash(fs[k])), 'lastModifiedDateTime': modif.get(k, ''),
                            '@microsoft.graph.downloadUrl': 'https://fake.download/' + urllib.parse.quote(k)})
    return out


def tabla(lista, req, u):
    j = None
    q = urllib.parse.parse_qs(u.query)
    if req.method == 'GET':
        # como Graph: una respuesta nunca trae más de 100 filas, aunque se pidan más (hay que paginar)
        top = min(100, int(q.get('$top', ['99999'])[0])); salto = int(q.get('$skip', ['0'])[0])
        return 200, {'value': [{'index': i, 'values': [v]} for i, v in enumerate(lista)][salto:salto + top]}
    if req.method == 'POST':
        lista.extend(json.loads(req.post_data)['values']); return 201, {'index': len(lista) - 1}
    mi = re.search(r'itemAt\(index=(\d+)\)', urllib.parse.unquote(u.path))
    if req.method == 'PATCH' and mi:
        lista[int(mi.group(1))] = json.loads(req.post_data)['values'][0]; return 200, {}
    return 404, j


def manejar(route):
    req = route.request
    u = urllib.parse.urlparse(req.url)
    hdr = {'Access-Control-Allow-Origin': '*'}
    if u.netloc == 'fake.download':
        return route.fulfill(status=200, body=fs[urllib.parse.unquote(u.path[1:])], headers=hdr)
    ruta = urllib.parse.unquote(u.path)
    j = lambda st, obj=None: route.fulfill(status=st, content_type='application/json', body=json.dumps(obj) if obj is not None else '', headers=hdr)
    if ruta.endswith('/me'):
        return j(200, {'displayName': 'Operadora de Prueba', 'mail': 'operadora@creamas.org'})
    if ruta == '/v1.0/sites/SITE/drives':
        return j(200, {'value': [{'id': 'DRV', 'name': 'inbox', 'webUrl': 'https://x/sites/X/inbox'}]})
    if ruta.startswith('/v1.0/sites/creamas.sharepoint.com:'):
        return j(200, {'id': 'SITE'})
    m = re.match(r'/v1\.0/drives/DRV/root(?::/(.+?):)?/children$', ruta)
    if m and req.method == 'POST':
        p = ((m.group(1) + '/') if m.group(1) else '') + json.loads(req.post_data)['name']; carpetas.add(p)
        return j(201, {'id': 'F:' + p, 'folder': {}})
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
        if any(k.startswith(p + '/') for k in fs):
            return j(200, {'id': 'F:' + p, 'name': p.split('/')[-1], 'folder': {}, 'webUrl': 'https://x/' + p})
        return j(200, {'id': 'I:' + p, 'name': p.split('/')[-1], 'lastModifiedDateTime': modif.get(p, ''), '@microsoft.graph.downloadUrl': 'https://fake.download/' + urllib.parse.quote(p)}) if p in fs else j(404, {'error': {'code': 'itemNotFound', 'message': 'no existe'}})
    if ruta == '/v1.0/drives/OFI/items/CARP/children':
        # carpeta del Excel oficial: una versión vieja, la nueva (más reciente) y otro archivo que no es el libro
        return j(200, {'value': [
            {'id': 'VIEJO', 'name': 'SIST. ADMINIS. - CERTIFICADOS DE DONACIÓN - V1.4.xlsm', 'file': {}, 'lastModifiedDateTime': '2026-11-01T00:00:00Z', '@microsoft.graph.downloadUrl': 'https://fake.download/NADA'},
            {'id': 'XLSM2', 'name': 'SIST. ADMINIS. - CERTIFICADOS DE DONACIÓN - V1.5 -21.12.26.xlsm', 'file': {}, 'lastModifiedDateTime': '2026-12-21T00:00:00Z', 'parentReference': {'driveId': 'OFI'}, '@microsoft.graph.downloadUrl': 'https://fake.download/OFICIAL'},
            {'id': 'OTRO', 'name': 'otra cosa.xlsx', 'file': {}, 'lastModifiedDateTime': '2026-12-30T00:00:00Z'},
            {'id': 'DIR', 'name': '01.- CD - PERSONAS - SOLES', 'folder': {}}]})
    if ruta == '/v1.0/drives/OFI/items/XLSM':
        if not oficial_ok[0]:
            return j(404, {'error': {'code': 'itemNotFound', 'message': 'no existe'}})
        return j(200, {'id': 'XLSM', 'name': 'oficial ficticio.xlsm', 'webUrl': 'https://x/oficial', '@microsoft.graph.downloadUrl': 'https://fake.download/OFICIAL'})
    for nombre, lista in (('Emitidos', emitidos), ('Envios', filas), ('Correcciones', [])):
        if f'/workbook/tables/{nombre}/rows' in ruta:
            st, obj = tabla(lista, req, u); return j(st, obj)
    if ruta.endswith('/sendMail'):
        msg = json.loads(req.post_data)['message']
        prop = (msg.get('singleValueExtendedProperties') or [{}])[0].get('value', '')
        correos.append({'para': msg['toRecipients'][0]['emailAddress']['address'], 'asunto': msg['subject'], 'prop': prop, 'acuse': msg.get('isDeliveryReceiptRequested', False)})
        return j(202)
    if '/mailFolders/SentItems/messages' in ruta:
        filtro = urllib.parse.parse_qs(u.query).get('$filter', [''])[0]; buscados.append(filtro)
        v = re.search(r"ep/value eq '(.+)'\)", filtro); v = v.group(1).replace("''", "'") if v else ''
        res = [{'id': f'M{k}', 'internetMessageId': f'<msg{k}@ficticio>', 'sentDateTime': '2026-12-29T10:00:00Z', 'subject': c['asunto'], 'toRecipients': [{'emailAddress': {'address': c['para']}}]}
               for k, c in enumerate(correos) if c['prop'] == v and c['para'] not in sin_copia]
        return j(200, {'value': res})
    if '/mailFolders/Inbox/messages' in ruta:
        return j(200, {'value': [{'id': f'A{k}', 'internetMessageId': f'<acuse{k}@ficticio>', 'receivedDateTime': '2026-12-29T10:05:00Z', 'subject': 'Entregado: ' + c['asunto']}
                                 for k, c in enumerate(correos) if c['para'] in con_acuse]})
    return j(404, {'error': {'code': 'x', 'message': 'ruta no simulada ' + ruta}})


sin_copia, con_acuse = set(), set()
foto = lambda pref: {k: bytes(v) for k, v in fs.items() if k.startswith(pref)}

with sync_playwright() as p:
    nav = p.chromium.launch()
    ctx = nav.new_context()
    ctx.add_init_script("""sessionStorage.setItem('cd_token', JSON.stringify({acceso:'FAKE', renovar:'R', vence: Date.now()+3600e3}));
      if (!localStorage.getItem('cd_m365')) localStorage.setItem('cd_m365', JSON.stringify({clientId:'cli', tenantId:'ten', pausaMs: 2000, excelOficial: 'OFI|XLSM'}));
      if (!localStorage.getItem('cd_ajustes')) localStorage.setItem('cd_ajustes', JSON.stringify({'p-numero': '794'}));""")
    ctx.route('https://graph.microsoft.com/**', manejar)
    ctx.route('https://fake.download/**', manejar)
    pg = ctx.new_page()
    errores = []
    pg.on('pageerror', lambda e: errores.append(str(e)))
    pg.on('dialog', lambda d: d.accept('Prueba automatizada del incidente') if d.type == 'prompt' else d.accept())
    pg.goto('file://' + os.path.join(BASE, 'index.html'))
    pg.wait_for_function("!M.leyendo && M.leido", timeout=90000)
    num = lambda v: pg.evaluate("v => { const e = document.querySelector('#p-numero'); e.value = v; e.dispatchEvent(new Event('input')); }", str(v))
    txt = lambda sel: pg.evaluate('s => document.querySelector(s).textContent', sel)
    leer = lambda: (pg.evaluate("actualizarDesdeSharePoint()"), pg.wait_for_function("!M.leyendo && M.leido", timeout=90000))

    # 1) Numeración: el 794 guardado en el navegador y el Excel oficial atrasado (,792) ya no pueden reiniciar la serie
    check(pg.evaluate('S.oficial.max') == 792, 'situación reproducida: el Excel oficial todavía va por el ,792')
    check(pg.evaluate('ultimoUsado().max') == 940, f"último número usado considerando lotes, Emitidos, registro y reservas: ,940 ({pg.evaluate('ultimoUsado()')})")
    check(pg.input_value('#p-numero') == '941', f"número propuesto 941, aunque el navegador tenía guardado el 794 ({pg.input_value('#p-numero')})")
    doc0 = pg.evaluate("S.donantes.find(d => d.estado === 'LISTO').doc")
    pg.evaluate(f"S.donantes.forEach(d => d.sel = d.doc === '{doc0}'); S.muestrasVistas.add('{doc0}')")
    num('794')
    check(pg.evaluate("!document.querySelector('#num-bloqueo').hidden") and '940' in txt('#num-bloqueo') and 'lote' in txt('#num-bloqueo'),
          'paso 3: el N.º 794 se rechaza aunque el Excel oficial diga que está libre (ya lo usa el lote 793-940)')
    pg.evaluate("document.querySelector('#confirmo-num').checked = true; document.querySelector('#confirmo').checked = true; actualizarPaso3()")
    check(pg.is_disabled('#btn-generar-sp') and not pg.is_checked('#confirmo-num'), 'paso 3: no se puede pulsar Crear con el N.º 794')
    antes = foto(f'{RAIZ}/04_LOTES')
    r = pg.evaluate("document.querySelector('#p-numero').value = '794'; generarEnSharePoint().then(() => 'creado').catch(e => e.message)")
    check(r != 'creado' and 'no es correlativo' in r and foto(f'{RAIZ}/04_LOTES') == antes, f'control final: aunque se salte la pantalla, con el N.º 794 no se crea ni reserva nada ({r[:90]})')
    check(f'{RAIZ}/04_LOTES/_reservas/794.txt' not in fs, 'no queda reserva 794.txt')
    for n in ('793', '800', '940'):
        num(n)
        check(pg.is_disabled('#btn-generar-sp'), f'N.º {n} (dentro del lote 793-940) también se rechaza')
    # Excel oficial ilegible (modo manual) + 794: tampoco
    oficial_ok[0] = False; leer()
    check('error' in pg.evaluate('S.oficial') and pg.input_value('#p-numero') == '941', f"Excel oficial ilegible: la app igual propone 941, no el número guardado ({pg.input_value('#p-numero')})")
    num('794')
    pg.evaluate("document.querySelector('#confirmo-num').checked = true; actualizarPaso3()")
    check(pg.is_disabled('#btn-generar-sp'), 'modo manual (sin Excel oficial): marcar «revisé el Excel» no habilita un número ya usado')
    # El libro configurado ya no existe (se guardó una versión nueva con otro id): se usa el más reciente de su carpeta
    pg.evaluate("M.cfg.excelOficialCarpeta = 'OFI|CARP'"); leer()
    check(pg.evaluate('S.oficial.max') == 792 and 'error' not in pg.evaluate('S.oficial'),
          f"Excel oficial reemplazado por una versión nueva: se encuentra en su carpeta y se lee ({pg.evaluate('S.oficial')})")
    pg.evaluate("M.cfg.excelOficialCarpeta = ''")
    oficial_ok[0] = True; leer()
    # Documento con ceros adelante: Excel lo devuelve como número y el envío debe seguir reconociéndose
    r = pg.evaluate('''() => {
      const lote = { nombre: 'lote_X' }, f = { numero_certificado: '002-000021,1046', documento: '002270767', correo: 'a@b.pe' };
      const ant = M.registro;
      M.registro = { porClave: indexarRegistro([{ lote: 'lote_X', numero_certificado: '002-000021,1046', documento: 2270767, correo: 'a@b.pe', estado: 'ACEPTADO_MS' }]) };
      const e = envioDe(lote, f).estado; M.registro = ant;
      return [e, claveEnvio('L', 'N', 2270767) === claveEnvio('L', 'N', '002270767'), claveEnvio('L', 'N', '07900352') === claveEnvio('L', 'N', 7900352), claveEnvio('L', 'N', '46851055') !== claveEnvio('L', 'N', '46851056')];
    }''')
    check(r == ['aceptado', True, True, True], f'documento con ceros adelante (guardado como número en Excel): el envío se reconoce y no se repite ({r})')
    # Otro ejercicio (2024): la serie es única, el número sigue siendo el 941
    pg.evaluate("document.querySelector('#p-desde').value = '2024-01-01'; document.querySelector('#p-hasta').value = '2024-12-31'; consolidar(); actualizarPaso3()")
    check(pg.evaluate('ultimoUsado().siguiente') == 941 and pg.input_value('#p-numero') == '941', 'ejercicio 2024: la numeración no se reinicia por cambiar de ejercicio (sigue en 941)')
    num('827')
    check(pg.is_disabled('#btn-generar-sp'), 'ejercicio 2024 con el N.º 827: rechazado')
    pg.evaluate("document.querySelector('#p-desde').value = '2026-01-01'; document.querySelector('#p-hasta').value = '2026-12-31'; consolidar(); actualizarPaso3()")
    # Lectura incompleta: si no se pudo leer el registro, no se emite
    r = pg.evaluate("(() => { const g = M.registro; M.registro = null; const p = problemasRango(941, 1); M.registro = g; return p.join(' '); })()")
    check('registro de envíos' in r, 'si una fuente obligatoria (registro) no se leyó, no se crea ningún certificado oficial')

    # 2) Reproducir los lotes del 28/12: números 794-795 con OTROS donantes y sin ningún envío propio
    don = pg.evaluate("S.donantes.filter(d => d.estado === 'LISTO' && d.correo).slice(0, 2).map(d => [d.doc, d.nombre, d.correo, d.total.toFixed(2), d.pagos.length])")
    LDUP = 'lote_202612281434_794-795'
    fdup = [[f'{SERIE}{794 + k}', 'PERSONA', d[0], d[1], d[2], '2026-01-01', '2026-12-31', d[4], d[3], 'PEN', f'CERTIFICADO DE DONACIÓN - {SERIE}{794 + k} - {d[0]}.pdf', '2026-12-28', 'Niubiz'] for k, d in enumerate(don)]
    fs[f'{RAIZ}/04_LOTES/{LDUP}/manifiesto_envio.csv'] = manifiesto(fdup)
    fs[f'{RAIZ}/04_LOTES/{LDUP}/sustento_pagos.csv'] = ('\ufeffnumero_certificado;documento;plataforma;id_pago;fecha_pago;monto;estado_original;archivo_origen\r\n' +
                                                       '\r\n'.join(f'{f[0]};{f[2]};Niubiz;PAGO-{f[2]};2026-06-01;{f[8]};AUTORIZADO;reporte.csv' for f in fdup)).encode('utf-8')
    for f in fdup:
        fs[f'{RAIZ}/04_LOTES/{LDUP}/certificados/{f[10]}'] = b'%PDF-1.4 duplicado'
    emitidos.extend([['Donación PERSONAS', f[0]] + [''] * 32 + [LDUP, '2026-12-28'] for f in fdup])
    leer()
    pdup = pg.evaluate(f"(() => {{ const p = pendientesDe(M.lotes.find(l => l.nombre === '{LDUP}')); return [p.enviados.length, p.pend.length]; }})()")
    check(pdup == [0, 2], f'los certificados 794-795 nuevos NO heredan el ENVIADO del lote 793-940 (0 enviados, 2 sin enviar) ({pdup})')
    old = pg.evaluate(f"(() => {{ const l = M.lotes.find(l => l.nombre === '{L793}'); return pendientesDe(l).enviados.length; }})()")
    check(old == 148, f'el lote histórico 793-940 sigue con sus 148 envíos ({old})')
    pg.click('[data-mod="envios"]')
    check('Números repetidos con el lote' in txt('#lista-lotes') and pg.locator('.marcar-incidente').count() == 1, 'Envíos: se avisa del lote con números repetidos y solo el posterior se puede marcar')
    # Destinatario: una fila del mismo lote/número/documento pero a otro correo no cuenta como enviada
    filas.append(['2026-12-28T15:00:00Z', LDUP, fdup[0][0], fdup[0][2], fdup[0][3], 'otra.persona@ficticio.pe', fdup[0][8], fdup[0][10], 'ENVIADO', '2026-12-28T15:00:00Z', ''])
    pg.evaluate('abrirRegistro()'); pg.wait_for_timeout(500)
    rv = pg.evaluate(f"(() => {{ const l = M.lotes.find(l => l.nombre === '{LDUP}'); return [envioDe(l, l.filas[0]).estado, pendientesDe(l).revisar.length]; }})()")
    check(rv == ['revisar', 1], f'una fila del registro con otro destinatario queda «revisar», no «enviado» ({rv})')
    filas.pop(); pg.evaluate('abrirRegistro()'); pg.wait_for_timeout(500)

    # 3) Regularización: marcar (sin borrar nada) y reemitir con números nuevos conservando datos y sustento
    hist = foto(f'{RAIZ}/04_LOTES/{L793}'); dup = foto(f'{RAIZ}/04_LOTES/{LDUP}'); emi_antes = [list(x) for x in emitidos]; reg_antes = [list(x) for x in filas]
    pg.click(f'.marcar-incidente[data-l="{LDUP}"]')
    pg.wait_for_function(f"(M.lotes.find(l => l.nombre === '{LDUP}') || {{}}).incidente", timeout=30000)
    marca = fs.get(f'{RAIZ}/04_LOTES/{LDUP}/INCIDENTE_NUMERACION.txt', b'').decode('utf-8')
    check(L793 in marca and fdup[0][2] in marca, 'marca del incidente en la carpeta del lote, con cada número y el lote que ya lo usaba')
    check(all(fs.get(k) == v for k, v in dup.items()) and all(fs.get(k) == v for k, v in hist.items()), 'marcar no cambia ni borra ningún archivo (PDF, manifiesto, sustento, lote histórico)')
    n_antes = len(correos)
    r = pg.evaluate(f"enviarLote('{LDUP}', false).then(() => 'fin')"); pg.wait_for_timeout(300)
    check(len(correos) == n_antes, 'un lote marcado no se puede enviar')
    check(pg.evaluate(f"certificados().some(c => c.l.nombre === '{LDUP}')") is False, 'el panel ya no cuenta los certificados duplicados como válidos')
    pg.click(f'.reemitir-lote[data-l="{LDUP}"]')
    pg.wait_for_function(f"M.lotes.some(l => l.reemplazaA === '{LDUP}')", timeout=90000)
    nuevo = pg.evaluate(f"M.lotes.find(l => l.reemplazaA === '{LDUP}').nombre")
    check(nuevo.endswith('_941-942'), f'reemisión con números nuevos correlativos 941-942 ({nuevo})')
    man = fs[f'{RAIZ}/04_LOTES/{nuevo}/manifiesto_envio.csv'].decode('utf-8-sig').splitlines()
    cab = man[0].split(';'); fil = [dict(zip(cab, x.split(';'))) for x in man[1:]]
    check([(x['documento'], x['monto_total'], x['nombre'], x['correo'], x['periodo_desde'], x['fecha_emision']) for x in fil] == [(f[2], f[8], f[3], f[4], f[5], f[11]) for f in fdup],
          'reemisión: mismos donantes, montos, nombres, correos, período y fecha de emisión')
    check([x['reemplaza_a'] for x in fil] == [f[0] for f in fdup] and all(x['lote_original'] == LDUP for x in fil), 'reemisión: cada certificado indica el número duplicado que reemplaza')
    sus = fs[f'{RAIZ}/04_LOTES/{nuevo}/sustento_pagos.csv'].decode('utf-8-sig').splitlines()[1:]
    sus_v = fs[f'{RAIZ}/04_LOTES/{LDUP}/sustento_pagos.csv'].decode('utf-8-sig').splitlines()[1:]
    check([s.split(';')[1:] for s in sus] == [s.split(';')[1:] for s in sus_v] and [s.split(';')[0] for s in sus] == [f'{SERIE}941', f'{SERIE}942'], 'reemisión: el sustento es el mismo (mismos pagos), con el número nuevo')
    check(all(k.endswith('.pdf') for k in fs if k.startswith(f'{RAIZ}/04_LOTES/{nuevo}/certificados/')) and len([k for k in fs if k.startswith(f'{RAIZ}/04_LOTES/{nuevo}/certificados/')]) == 2, 'reemisión: 2 PDF nuevos')
    check(all(fs.get(k) == v for k, v in dup.items()) and all(fs.get(k) == v for k, v in hist.items()), 'reemisión: el lote duplicado y el histórico quedan intactos')
    check(emitidos[:len(emi_antes)] == emi_antes and [e[1] for e in emitidos[len(emi_antes):]] == [f'{SERIE}941', f'{SERIE}942'], 'Emitidos: no se cambia ninguna fila; se agregan las 2 reemitidas')
    check(filas == reg_antes, 'registro de envíos: no se cambia nada al reemitir')
    check(any(k.startswith(f'{RAIZ}/03_CONTROL/incidentes/reemision_') for k in fs), 'equivalencias número anterior → nuevo guardadas en 03_CONTROL/incidentes')
    check(len(correos) == n_antes, 'la regularización no envía ningún correo')
    pg.wait_for_function("document.querySelector('#lista-lotes').textContent.includes('Ya se volvieron a emitir')", timeout=30000)  # espera el repintado
    check(pg.locator('.reemitir-lote').count() == 0 and 'Ya se volvieron a emitir' in txt('#lista-lotes'), 'no se puede reemitir dos veces el mismo lote')
    check(pg.evaluate('ultimoUsado().siguiente') == 943, 'tras reemitir, el siguiente número es el 943')

    # 4) Reservas: protegen el RANGO completo, no solo el número inicial
    fs[f'{RAIZ}/04_LOTES/_reservas/943.txt'] = f'numero_inicial: {SERIE}943\ncantidad: 10\nreservado_por: otra@creamas.org\nfecha: 2099-01-01T00:00:00Z\n'.encode()
    leer()
    pg.evaluate(f"S.donantes.forEach(d => d.sel = d.doc === '{doc0}'); S.muestrasVistas.add('{doc0}')")
    antes = foto(f'{RAIZ}/04_LOTES')
    r = pg.evaluate("document.querySelector('#p-numero').value = '950'; generarEnSharePoint().then(() => 'creado').catch(e => e.message)")
    check(r != 'creado' and foto(f'{RAIZ}/04_LOTES') == antes, f'una reserva vigente 943-952 bloquea el N.º 950 aunque 950.txt no exista ({r[:80]})')

    r = pg.evaluate("reservarNumero(950, 2).then(() => 'reservado').catch(e => e.message)")
    check('se cruzan' in r and f'{RAIZ}/04_LOTES/_reservas/950.txt' not in fs, f'reservar 950-951 directamente: rechazado porque se cruza con la reserva 943-952 ({r[:70]})')
    # 5) Estados: aceptado por Microsoft → enviado (Elementos enviados) → entrega confirmada (acuse)
    pg.evaluate("M.cfg.acuseEntrega = true")
    lote_n = pg.evaluate(f"M.lotes.find(l => l.reemplazaA === '{LDUP}').nombre")
    pg.evaluate(f"M.probados.add('{lote_n}')")
    pg.evaluate(f"enviarLote('{lote_n}', false)")
    pg.wait_for_function("!M.enviando && document.querySelector('#envio-texto').textContent.startsWith('Terminado')", timeout=60000)
    mios = [c for c in correos[n_antes:]]
    check(len(mios) == 2 and all(c['prop'].startswith(lote_n + '|' + SERIE) for c in mios) and all(c['acuse'] for c in mios), 'cada correo lleva su identidad (lote|número|documento) y pide acuse de entrega')
    est = [f[8] for f in filas if f[1] == lote_n]
    check(est.count('ACEPTADO_MS') == 2 and 'ENVIADO' not in est, f'tras el envío: ACEPTADO_MS (aceptado por Microsoft), todavía no «enviado» ({est})')
    sin_copia.add(mios[1]['para']); con_acuse.add(mios[0]['para'])
    t = pg.evaluate(f"verificarEnvios('{lote_n}')")
    e = pg.evaluate(f"(() => {{ const l = M.lotes.find(l => l.nombre === '{lote_n}'); return l.filas.map(f => envioDe(l, f).estado); }})()")
    check(t == {'enviados': 1, 'entregados': 1, 'sinEvidencia': 1} and e == ['entregado', 'aceptado'], f'verificar: con copia y acuse → entrega confirmada; sin copia en Elementos enviados → sigue «aceptado» ({t}, {e})')
    check(all('ep/id eq' in b for b in buscados), 'la búsqueda en Elementos enviados usa la identidad del certificado, no solo el número')
    filas_hist = [f for f in filas if f[1] == L793]
    check(all(f[8] == 'ENVIADO' for f in filas_hist) and len(filas_hist) == 148, 'filas históricas del registro sin cambios')
    check(pg.evaluate(f"envioDe(M.lotes.find(l => l.nombre === '{L793}'), M.lotes.find(l => l.nombre === '{L793}').filas[0]).estado") == 'aceptado',
          'filas ENVIADO anteriores al cambio se leen como «aceptado por Microsoft» (no había evidencia de envío)')
    check(not errores, f'sin errores JS {errores}')
    nav.close()

print('\nRESULTADO:', 'TODO OK' if not fallos else f'{len(fallos)} FALLAS')
sys.exit(1 if fallos else 0)
