"""Prueba de punta a punta de la app con datos ficticios, en Chrome sin interfaz."""
import csv
import io
import json
import os
import sys
import zipfile
from playwright.sync_api import sync_playwright

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATOS = os.path.join(BASE, 'test', 'datos')
SALIDA = os.path.join(BASE, 'test', 'salida')
os.makedirs(SALIDA, exist_ok=True)
esperado = json.load(open(os.path.join(DATOS, 'esperado.json')))
PLANT = os.environ.get('PLANTILLAS', os.path.join(BASE, 'test', 'plantillas'))  # carpeta local con las plantillas PDF (no se suben)
archivos = [os.path.join(DATOS, f) for f in sorted(os.listdir(DATOS)) if not f.endswith('.json')]
archivos += [os.path.join(PLANT, 'plantilla_personas.pdf'), os.path.join(PLANT, 'plantilla_empresas.pdf')]
fallos = []


def check(cond, msg):
    print(('OK   ' if cond else 'FALLA') + ' ' + msg)
    if not cond:
        fallos.append(msg)


with sync_playwright() as p:
    nav = p.chromium.launch()
    pag = nav.new_page(accept_downloads=True)
    errores = []
    pag.on('pageerror', lambda e: errores.append(str(e)))
    pag.set_viewport_size({'width': 1280, 'height': 900})
    pag.goto('file://' + os.path.join(BASE, 'index.html'))
    check(pag.is_visible('#bienvenida') and not pag.is_visible('#config-ti'), 'sin sesión: pantalla de bienvenida, sin configuración TI')
    pag.goto('file://' + os.path.join(BASE, 'index.html') + '#ti'); pag.reload()
    check(pag.is_visible('#config-ti'), 'con #ti se ve la configuración')
    pag.click('#btn-modo-local')
    check(pag.is_visible('#paso1') and not pag.is_visible('#paso2'), 'modo local: se ve solo el paso 1')
    pag.set_input_files('#input-archivos', archivos)
    pag.wait_for_function("document.querySelectorAll('#tabla-archivos tbody tr').length >= 5", timeout=60000)
    tipos = pag.eval_on_selector_all('#tabla-archivos tbody tr', 'rs => rs.map(r => [r.cells[0].innerText, r.cells[1].innerText, r.cells[3].innerText])')
    for t in tipos:
        print('   archivo:', t)
    check(all(t[1] != 'No reconocido' for t in tipos), 'todos los archivos reconocidos')
    print('  ', pag.inner_text('#resumen-archivos'))
    check('Niubiz' in pag.inner_text('#cobertura'), 'tabla de cobertura por mes')
    print('   estado:', pag.inner_text('#estado-general').replace('\n', ' | '))
    pag.screenshot(path=os.path.join(SALIDA, 'paso1.png'), full_page=True)
    pag.on('dialog', lambda d: d.accept())
    pag.click('#btn-revisar')
    check(pag.is_visible('#paso2') and not pag.is_visible('#paso1'), 'paso 2 visible, paso 1 oculto')
    check(pag.input_value('#filtro') == 'LISTO', 'paso 2 abre en "Elegibles"')
    check(pag.evaluate('S.donantes.filter(d => d.sel).length') == 0, 'nadie queda seleccionado por defecto')
    check(pag.is_disabled('#btn-a-paso3'), 'no se puede seguir sin seleccionar a nadie')
    pag.screenshot(path=os.path.join(SALIDA, 'paso2.png'), full_page=True)
    pag.select_option('#filtro', 'TODOS')
    don = pag.evaluate("S.donantes.map(d => ({doc:d.doc, total:d.total, estado:d.estado, lineas:d.lineas.map(l=>[l.cantidad,l.valor]), obs:d.obs, obsEnvio:d.obsEnvio}))")
    pordoc = {d['doc']: d for d in don}
    for doc, e in esperado.items():
        if doc == 'sin_doc':
            continue
        d = pordoc.get(doc)
        check(d is not None, f'{doc} existe')
        if not d:
            continue
        check(abs(d['total'] - e['total']) < 0.001, f"{doc} total {d['total']} = {e['total']}")
        check(d['estado'] == e['estado'], f"{doc} estado {d['estado']} = {e['estado']} {d['obs']}")
        if 'lineas' in e:
            check(d['lineas'] == e['lineas'], f"{doc} líneas {d['lineas']}")
    check(set(pordoc) == {k for k in esperado if k != 'sin_doc'}, f'sin donantes de más: {sorted(pordoc)}')
    check(pag.evaluate('S.sinDoc.length') == esperado['sin_doc'], 'pagos sin DNI = 1')
    check(pag.evaluate('S.duplicados') > 0, f"duplicados descartados: {pag.evaluate('S.duplicados')}")
    check('Sin correo' in pordoc['33333333']['obsEnvio'], 'sin correo: elegible para emitir, avisado que no se podrá enviar')
    check('2 correos' in pordoc['77777777']['obsEnvio'], 'dos correos: elegible para emitir, debe elegir uno para enviar')
    # Multianual: un certificado de 2025 NO bloquea 2026; uno de 2026 sí.
    bloq = pag.evaluate("""() => { S.emitidos.set('55555555|2025', '002-000021,100'); consolidar();
        const a = S.donantes.find(d => d.doc === '55555555').estado;
        S.emitidos.set('55555555|2026', '002-000021,101'); consolidar();
        const b = S.donantes.find(d => d.doc === '55555555').estado;
        S.emitidos.delete('55555555|2025'); S.emitidos.delete('55555555|2026'); consolidar(); pintarRevision(); return [a, b]; }""")
    check(bloq == ['LISTO', 'EMITIDO'], f'certificado de 2025 no bloquea 2026; el de 2026 sí ({bloq})')

    def generar_zip(nombre_png):
        with pag.expect_download(timeout=120000) as dl:
            pag.click('#btn-generar')
        r = os.path.join(SALIDA, dl.value.suggested_filename)
        dl.value.save_as(r)
        pag.wait_for_timeout(300)
        pag.screenshot(path=os.path.join(SALIDA, nombre_png), full_page=True)
        return r

    def seleccionar(doc):
        pag.fill('#buscar', doc); pag.dispatch_event('#buscar', 'input')
        pag.check(f"input.ed-sel[data-i=\"{pag.evaluate(f'S.donantes.findIndex(d => d.doc === {doc!r})')}\"]")
        pag.fill('#buscar', ''); pag.dispatch_event('#buscar', 'input')

    # 1) EMISIÓN INDIVIDUAL: un solo donante, basta un ejemplo
    seleccionar('11111111')
    check(pag.evaluate('seleccionados().length') == 1, 'emisión individual: 1 seleccionado')
    pag.click('#btn-muestra'); pag.wait_for_function("!document.querySelector('#modal').hidden"); pag.click('#cerrar-modal')
    check(not pag.is_disabled('#btn-a-paso3'), 'con 1 seleccionado basta 1 ejemplo')
    pag.click('#btn-a-paso3')
    check(pag.is_visible('#paso3') and '1 certificado' in pag.inner_text('#resumen-crear'), 'paso 3 muestra 1 certificado')
    check('Ejercicio' in pag.inner_text('#resumen-sel') and 'Último pago incluido' in pag.inner_text('#resumen-sel'), 'resumen previo: ejercicio y fecha de corte')
    check(pag.is_disabled('#btn-generar'), 'botón bloqueado sin número ni confirmación')
    pag.fill('#p-numero', '291'); pag.dispatch_event('#p-numero', 'change')
    pag.check('#confirmo')
    check(pag.is_disabled('#btn-generar'), 'sigue bloqueado sin confirmar el número en el Excel')
    pag.check('#confirmo-num')
    pag.screenshot(path=os.path.join(SALIDA, 'paso3.png'), full_page=True)
    zip1 = generar_zip('individual.png')
    z = zipfile.ZipFile(zip1); man = list(csv.DictReader(io.StringIO(z.read('manifiesto_envio.csv').decode('utf-8-sig')), delimiter=';'))
    check([m['numero_certificado'] for m in man] == ['002-000021,291'] and man[0]['documento'] == '11111111', 'individual: un PDF con el N.º 291')
    check(pag.evaluate("S.donantes.find(d => d.doc === '11111111').estado") == 'EMITIDO', 'el donante emitido queda bloqueado para 2026')

    # 2) LOTE DE PRUEBA: no usa numeración ni bloquea
    pag.click('.pbtn[data-p="2"]')
    seleccionar('44444444')
    pag.click('#btn-muestra'); pag.wait_for_function("!document.querySelector('#modal').hidden"); pag.click('#cerrar-modal')
    pag.click('#btn-a-paso3')
    pag.evaluate("document.querySelector('#p-prueba').closest('details').open = true")
    pag.check('#p-prueba'); pag.check('#confirmo')
    check(not pag.is_visible('#caja-numero') and 'PRUEBA' in pag.inner_text('#btn-generar'), 'lote de prueba: sin número oficial')
    zip2 = generar_zip('prueba.png')
    z = zipfile.ZipFile(zip2); man = list(csv.DictReader(io.StringIO(z.read('manifiesto_envio.csv').decode('utf-8-sig')), delimiter=';'))
    check('_PRUEBA_' in zip2 and 'PRUEBA.txt' in z.namelist() and man[0]['numero_certificado'] == 'PRUEBA-1', 'lote de prueba: PRUEBA-1, marca PRUEBA.txt')
    check(pag.evaluate("S.donantes.find(d => d.doc === '44444444').estado") == 'LISTO' and pag.input_value('#p-numero') == '292', 'la prueba no bloquea al donante ni avanza la numeración')
    pag.evaluate("document.querySelector('#p-prueba').checked = false")

    # 3) CAMPAÑA ANUAL: todos los elegibles, con confirmación
    pag.click('.pbtn[data-p="2"]')
    pag.click('#sel-campana')
    nsel = pag.evaluate('seleccionados().length')
    check(nsel == 6, f'campaña anual: 6 elegibles seleccionados ({nsel})')
    for k in range(3):
        pag.click('#btn-muestra'); pag.wait_for_function("!document.querySelector('#modal').hidden"); pag.click('#cerrar-modal')
    pag.click('#btn-a-paso3')
    check('1 observado' in pag.inner_text('#resumen-sel') or 'observado(s)' in pag.inner_text('#resumen-sel'), 'resumen muestra los que quedan fuera')
    check('Sin correo' in pag.inner_text('#resumen-sel'), 'resumen avisa de los seleccionados sin correo')
    pag.check('#confirmo'); pag.check('#confirmo-num')
    ruta = generar_zip('pantalla.png')
    check(pag.is_disabled('#btn-generar'), 'tras generar no se puede volver a generar el mismo lote')
    check(pag.evaluate("seleccionados().length") == 0, 'tras crear, nadie queda seleccionado')
    check(not errores, f'sin errores de JavaScript {errores}')
    nav.close()

z = zipfile.ZipFile(ruta)
nombres = z.namelist()
pdfs = [n for n in nombres if n.endswith('.pdf')]
check(len(pdfs) == 6, f'{len(pdfs)} PDF generados (esperado 6)')
man = list(csv.DictReader(io.StringIO(z.read('manifiesto_envio.csv').decode('utf-8-sig')), delimiter=';'))
for m in man:
    print('   manifiesto:', m['numero_certificado'], m['documento'], m['correo'], m['monto_total'], m['archivo'])
check([m['numero_certificado'] for m in man] == [f'002-000021,{n}' for n in range(292, 298)], 'numeración correlativa 292-297 (sigue a la individual)')
check(all(abs(float(m['monto_total']) - esperado[m['documento']]['total']) < 0.001 for m in man), 'montos del manifiesto = esperados')
check(any(m['documento'] == '33333333' and m['correo'] == '' for m in man), 'la persona sin correo sí recibe certificado (para descargar)')
sus = list(csv.DictReader(io.StringIO(z.read('sustento_pagos.csv').decode('utf-8-sig')), delimiter=';'))
check(len(sus) == len({s['id_pago'] for s in sus}), 'ningún pago en dos certificados')
rep = z.read('filas_para_REPORTE.txt').decode('utf-8-sig').split('\r\n')
check(all(len(r.split('\t')) == 34 for r in rep), 'filas para REPORTE con 34 columnas (B a AI)')
for n in pdfs:
    open(os.path.join(SALIDA, os.path.basename(n)), 'wb').write(z.read(n))
print('\nRESULTADO:', 'TODO OK' if not fallos else f'{len(fallos)} FALLAS')
sys.exit(1 if fallos else 0)
