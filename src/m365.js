/* Conexión con Microsoft 365: inicio de sesión (OAuth 2.0 + PKCE), SharePoint y envío de correos.
   Todo se ejecuta en el navegador con la cuenta de quien inicia sesión; no hay servidor ni claves. */
'use strict';

const CFG_DEFECTO = {
  clientId: '', tenantId: '',
  host: 'creamas.sharepoint.com', sitio: '/sites/Recaudacion2026DataLake', biblioteca: 'inbox', carpeta: 'Certificados 2026',
  buzon: 'amigos@creamas.org', pausaMs: 2500,
  acuseEntrega: false, // pedir acuse de entrega (llega a la Bandeja de entrada del buzón) para confirmar la entrega
  // Excel oficial (solo lectura): "driveId|itemId" del libro SIST. ADMINIS. - CERTIFICADOS DE DONACIÓN (V1.5, 21/12/2026).
  excelOficial: 'b!95ZcP-DRmE6LImxkSHfAqEMmwfFGlStMvT-SXYQZ4O1ZcVXILiuVSoMu-50MDoQ7|01GKN26PCGFDUQBULB3ZC24NX4JXMWNJXO',
  // Carpeta del libro: si el archivo se reemplaza por una versión nueva (otro id), se usa el SIST. ADMINIS. más reciente.
  excelOficialCarpeta: 'b!95ZcP-DRmE6LImxkSHfAqEMmwfFGlStMvT-SXYQZ4O1ZcVXILiuVSoMu-50MDoQ7|01GKN26PFNILLHRUJDANAKTQDBHSTDZTCN',
};
const RUTAS = {
  reportes: '01_REPORTES', base: '02_BASE_DONANTES', control: '03_CONTROL', lotes: '04_LOTES', herramienta: '05_HERRAMIENTA',
  registro: '03_CONTROL/Registro certificados 2026.xlsx', emitidos: '03_CONTROL/Emitidos certificados 2026.xlsx',
};
const REG_COLS = ['fecha_registro', 'lote', 'numero_certificado', 'documento', 'nombre', 'correo', 'monto_total', 'archivo', 'estado', 'fecha_envio', 'detalle'];
const REGISTRO_PLANTILLA_B64 = '/*__REGISTRO_B64__*/';
const EMITIDOS_PLANTILLA_B64 = '/*__EMITIDOS_B64__*/';
const GRAPH = 'https://graph.microsoft.com/v1.0';

const M = { cfg: { ...CFG_DEFECTO }, token: null, yo: null, siteId: null, driveBase: null, lotes: [], registro: null, enviando: false };

// Ids de versiones retiradas del Excel oficial: si quedaron guardados en el navegador, se ignoran.
const EXCEL_OFICIAL_RETIRADOS = ['b!95ZcP-DRmE6LImxkSHfAqEMmwfFGlStMvT-SXYQZ4O1ZcVXILiuVSoMu-50MDoQ7|01GKN26PC5FOMKMI4USJAI7RTM4II7ENJY'];
function cargarCfg() {
  try {
    const g = JSON.parse(localStorage.getItem('cd_m365') || '{}');
    if (EXCEL_OFICIAL_RETIRADOS.includes(g.excelOficial)) delete g.excelOficial;
    Object.assign(M.cfg, g);
  } catch (e) { /* sin almacenamiento */ }
  if (window.CD_CFG) for (const [k, v] of Object.entries(window.CD_CFG)) if (v && !M.cfg[k]) M.cfg[k] = v;
}
function guardarCfg() { try { localStorage.setItem('cd_m365', JSON.stringify(M.cfg)); } catch (e) { /* nada */ } }
const urlRetorno = () => location.origin + location.pathname.replace(/index\.html$/, '');

/* ------------------------------------------------------------ inicio de sesión (PKCE) */
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
function aleatorio(n = 48) { const a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }
const ALCANCE = 'openid profile offline_access https://graph.microsoft.com/.default';

async function iniciarSesion() {
  if (!M.cfg.clientId || !M.cfg.tenantId) { aviso('Falta configurar el Id. de aplicación y el Id. de directorio (Configuración TI).', 'error'); return; }
  const verificador = aleatorio(48);
  const reto = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verificador)));
  const estado = aleatorio(16);
  sessionStorage.setItem('cd_pkce', JSON.stringify({ verificador, estado }));
  const q = new URLSearchParams({
    client_id: M.cfg.clientId, response_type: 'code', redirect_uri: urlRetorno(), response_mode: 'query',
    scope: ALCANCE, code_challenge: reto, code_challenge_method: 'S256', state: estado, prompt: 'select_account',
  });
  location.assign(`https://login.microsoftonline.com/${M.cfg.tenantId}/oauth2/v2.0/authorize?${q}`);
}

async function pedirToken(cuerpo) {
  const r = await fetch(`https://login.microsoftonline.com/${M.cfg.tenantId}/oauth2/v2.0/token`, {
    method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: M.cfg.clientId, scope: ALCANCE, ...cuerpo }),
  });
  const j = await r.json();
  if (!r.ok) throw new Error(j.error_description || j.error || 'No se pudo iniciar sesión');
  M.token = { acceso: j.access_token, renovar: j.refresh_token, vence: Date.now() + (j.expires_in - 300) * 1000 };
  sessionStorage.setItem('cd_token', JSON.stringify(M.token));
}

async function completarInicio() {
  const q = new URLSearchParams(location.search);
  if (q.get('error')) { aviso('Inicio de sesión cancelado: ' + (q.get('error_description') || q.get('error')), 'error'); history.replaceState(null, '', urlRetorno()); return; }
  if (q.get('code')) {
    const pk = JSON.parse(sessionStorage.getItem('cd_pkce') || '{}');
    history.replaceState(null, '', urlRetorno());
    if (!pk.estado || pk.estado !== q.get('state')) { aviso('Respuesta de inicio de sesión no válida. Intenta de nuevo.', 'error'); return; }
    await pedirToken({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: urlRetorno(), code_verifier: pk.verificador });
    sessionStorage.removeItem('cd_pkce');
  } else {
    try { M.token = JSON.parse(sessionStorage.getItem('cd_token') || 'null'); } catch (e) { M.token = null; }
  }
}

async function tokenVigente() {
  if (!M.token) throw new Error('No has iniciado sesión.');
  if (Date.now() > M.token.vence) await pedirToken({ grant_type: 'refresh_token', refresh_token: M.token.renovar });
  return M.token.acceso;
}

function cerrarSesion() { sessionStorage.removeItem('cd_token'); M.token = null; M.yo = null; pintarSesion(); }

/* ------------------------------------------------------------ Graph */
async function graph(metodo, ruta, cuerpo, tipo = 'application/json', intento = 0) {
  const h = { Authorization: 'Bearer ' + await tokenVigente() };
  if (cuerpo !== undefined) h['Content-Type'] = tipo;
  const r = await fetch(ruta.startsWith('http') ? ruta : GRAPH + ruta, {
    method: metodo, headers: h, body: cuerpo === undefined ? undefined : (tipo === 'application/json' ? JSON.stringify(cuerpo) : cuerpo),
  });
  if ((r.status === 429 || r.status === 503 || r.status === 504) && intento < 5) {
    const espera = (parseInt(r.headers.get('Retry-After') || '5', 10) || 5) * 1000;
    await new Promise((ok) => setTimeout(ok, espera));
    return graph(metodo, ruta, cuerpo, tipo, intento + 1);
  }
  if (r.status === 204 || r.status === 202) return null;
  const txt = await r.text();
  let j = null; try { j = txt ? JSON.parse(txt) : null; } catch (e) { j = { texto: txt }; }
  if (!r.ok) { const e = new Error((j && j.error && j.error.message) || `Error ${r.status}`); e.status = r.status; e.code = j && j.error && j.error.code; throw e; }
  return j;
}
const enc = (ruta) => ruta.split('/').map(encodeURIComponent).join('/');
const rutaDrive = (rel) => `${M.driveBase}/root:/${enc(M.cfg.carpeta + (rel ? '/' + rel : ''))}`;

async function sitio() {
  if (M.siteId && M.driveBase) return M.siteId;
  const s = await graph('GET', `/sites/${M.cfg.host}:${M.cfg.sitio}`);
  M.siteId = s.id;
  let drive;
  if (M.cfg.biblioteca) {
    const lista = (await graph('GET', `/sites/${M.siteId}/drives?$select=id,name,webUrl`)).value || [];
    const b = M.cfg.biblioteca.toLowerCase();
    drive = lista.find((d) => (d.name || '').toLowerCase() === b || decodeURIComponent(d.webUrl || '').toLowerCase().endsWith('/' + b));
    if (!drive) throw new Error(`No existe la biblioteca "${M.cfg.biblioteca}" en el sitio. Bibliotecas disponibles: ${lista.map((d) => d.name).join(', ')}`);
  } else drive = await graph('GET', `/sites/${M.siteId}/drive`);
  M.driveBase = `/drives/${drive.id}`;
  return M.siteId;
}

async function listar(rel) {
  const out = [];
  let url = `${rutaDrive(rel)}:/children?$top=999`;
  try {
    while (url) {
      const j = await graph('GET', url);
      for (const it of j.value) out.push({ ...it, rel: (rel ? rel + '/' : '') + it.name });
      url = j['@odata.nextLink'] || null;
    }
  } catch (e) { if (e.status === 404) return []; throw e; }
  return out;
}
async function listarTodo(rel) {
  const res = [];
  for (const it of await listar(rel)) {
    if (it.folder) res.push(...await listarTodo(it.rel)); else res.push(it);
  }
  return res;
}
async function descargar(it) {
  const url = it['@microsoft.graph.downloadUrl'];
  const r = url ? await fetch(url) : await fetch(GRAPH + `${M.driveBase}/items/${it.id}/content`, { headers: { Authorization: 'Bearer ' + await tokenVigente() } });
  if (!r.ok) throw new Error(`No se pudo descargar ${it.name}`);
  return new Uint8Array(await r.arrayBuffer());
}
async function subir(rel, bytes, sobrescribir = false) {
  return graph('PUT', `${rutaDrive(rel)}:/content?@microsoft.graph.conflictBehavior=${sobrescribir ? 'replace' : 'fail'}`, bytes, 'application/octet-stream');
}
const comoArchivo = (nombre, bytes) => ({ name: nombre, arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) });

/* ------------------------------------------------------------ registro (Excel en 03_CONTROL) */
/* Lee TODAS las filas de una tabla de Excel por partes. Graph no devuelve una tabla grande completa en una sola
   respuesta (el 31/12/2026 el Registro, con 937 filas, llegó cortado y los envíos del último lote parecían pendientes).
   Se avanza por la cantidad realmente recibida y se para solo con una página vacía, por si el servidor corta antes. */
async function leerFilasTabla(base) {
  const filas = [];
  for (let salto = 0; ;) {
    const v = (await graph('GET', `${base}/rows?$top=500&$skip=${salto}`)).value || [];
    if (!v.length) break;
    filas.push(...v); salto += v.length;
  }
  return filas;
}
async function abrirRegistro() {
  let item;
  try { item = await graph('GET', rutaDrive(RUTAS.registro)); }
  catch (e) {
    if (e.status !== 404) throw e;
    item = await subir(RUTAS.registro, deb64(REGISTRO_PLANTILLA_B64));
    aviso('Se creó el archivo "Registro certificados 2026.xlsx" en 03_CONTROL.', 'ok');
  }
  const base = `${M.driveBase}/items/${item.id}/workbook/tables/Envios`;
  const filas = await leerFilasTabla(base);
  const porNumero = new Map();
  const todas = [];
  const pruebaLotes = new Set();
  for (const f of filas) {
    const v = f.values[0];
    const reg = Object.fromEntries(REG_COLS.map((c, i) => [c, v[i]]));
    if (!reg.numero_certificado) continue;
    todas.push(reg);
    if (reg.estado === 'PRUEBA_ENVIADA') pruebaLotes.add(reg.lote);
    const previo = porNumero.get(reg.numero_certificado);
    // Prevalece el estado más avanzado (ver RANGO_ESTADO en numeracion.js)
    if (!previo || (RANGO_ESTADO[estadoEfectivo(reg)] || 0) >= (RANGO_ESTADO[estadoEfectivo(previo)] || 0)) porNumero.set(reg.numero_certificado, { ...reg, index: f.index });
  }
  // porNumero se conserva solo como consulta; el estado de un certificado se lee SIEMPRE por lote + número + documento.
  M.registro = { base, porNumero, porClave: indexarRegistro(todas), pruebaLotes, todas };
  return M.registro;
}
async function registrar(valores) {
  const j = await graph('POST', `${M.registro.base}/rows`, { values: [REG_COLS.map((c) => valores[c] == null ? '' : String(valores[c]))] });
  return j.index;
}
async function actualizarFila(index, valores) {
  await graph('PATCH', `${M.registro.base}/rows/itemAt(index=${index})`, { values: [REG_COLS.map((c) => valores[c] == null ? '' : String(valores[c]))] });
}

/* ------------------------------------------------------------ Excel oficial (solo lectura) */
/* Si el libro configurado ya no existe (se guardó una versión nueva), usa el «SIST. ADMINIS. … CERTIFICADOS DE DONACIÓN»
   modificado más recientemente en su carpeta. Devuelve null si no hay acceso o no hay ninguno. */
async function buscarExcelOficial() {
  const [drive, carpeta] = (M.cfg.excelOficialCarpeta || '').split('|');
  if (!drive || !carpeta) return null;
  try {
    const j = await graph('GET', `/drives/${drive}/items/${carpeta}/children?$top=999`);
    const c = (j.value || []).filter((it) => it.file && /^SIST\.?\s*ADMINIS.*CERTIFICADOS DE DONACI/i.test(sinTildes(it.name).toUpperCase()) && /\.xls[mx]$/i.test(it.name))
      .sort((a, b) => String(b.lastModifiedDateTime || '').localeCompare(String(a.lastModifiedDateTime || '')));
    return c[0] || null;
  } catch (e) { return null; }
}
async function leerExcelOficial() {
  const [drive, item] = (M.cfg.excelOficial || '').split('|');
  if (!drive || !item) return null;
  let meta;
  try { meta = await graph('GET', `/drives/${drive}/items/${item}`); }
  catch (e) {
    if (e.status !== 404 && e.status !== 403) throw e;
    meta = await buscarExcelOficial();
    if (!meta) throw new Error('no se encontró el Excel oficial de certificados o tu cuenta no tiene acceso (pide que lo compartan contigo o que TI actualice la configuración)');
  }
  const r = await fetch(meta['@microsoft.graph.downloadUrl'] || GRAPH + `/drives/${meta.parentReference && meta.parentReference.driveId || drive}/items/${meta.id}/content`,
    meta['@microsoft.graph.downloadUrl'] ? {} : { headers: { Authorization: 'Bearer ' + await tokenVigente() } });
  if (!r.ok) throw new Error('no se pudo descargar el Excel oficial');
  const hojas = await leerXLSX(await r.arrayBuffer());
  const h = hojas.find((x) => sinTildes(x.nombre) === 'reporte');
  if (!h) throw new Error('el Excel oficial no tiene la hoja REPORTE');
  const fc = h.filas.findIndex((f) => f.some((c) => sinTildes(c) === 'numero de certificado'));
  if (fc < 0) throw new Error('no se encontró la columna "Número de certificado" en REPORTE');
  const cab = h.filas[fc].map(sinTildes);
  const cNum = cab.indexOf('numero de certificado');
  const cNom = cab.findIndex((c) => c.startsWith('senor(es)') || c.includes('razon social'));
  const cDoc = cab.findIndex((c) => c.startsWith('dni'));
  const cFecha = cab.lastIndexOf('fecha');
  let max = 0, usados = 0;
  for (let k = fc + 1; k < h.filas.length; k++) {
    const f = h.filas[k]; const num = limpiar(f[cNum]);
    if (!num.startsWith(SERIE) || !limpiar(f[cNom])) continue;
    usados++;
    const n = parseInt(num.slice(SERIE.length), 10); if (n > max) max = n;
    const doc = cDoc >= 0 ? normDoc(f[cDoc]) : '';
    if (doc) agregarPrevio(doc, num, cFecha >= 0 ? anioDe(f[cFecha]) : 0);
  }
  return { max, siguiente: max + 1, usados, nombre: meta.name, webUrl: meta.webUrl, leido: new Date() };
}

/* ------------------------------------------------------------ Emitidos: cada certificado creado queda en un Excel (formato REPORTE) */
async function anotarEmitidos(L) {
  let item;
  try { item = await graph('GET', rutaDrive(RUTAS.emitidos)); }
  catch (e) { if (e.status !== 404) throw e; item = await subir(RUTAS.emitidos, deb64(EMITIDOS_PLANTILLA_B64)); }
  const base = `${M.driveBase}/items/${item.id}/workbook/tables/Emitidos`;
  const marca = new Date().toISOString();
  const numericas = new Set(); for (let j = 0; j < 8; j++) { numericas.add(7 + j * 3); numericas.add(8 + j * 3); } numericas.add(31);
  const filas = L.reporte.map((f) => [...f.map((v, i) => (numericas.has(i) && v !== '' && v != null ? Number(v) : v)), L.nombreLote, marca]);
  let desde = 0;
  const actuales = (await graph('GET', `${base}/rows?$top=2`)).value || [];
  if (actuales.length === 1 && actuales[0].values[0].every((v) => v === '' || v == null)) {
    await graph('PATCH', `${base}/rows/itemAt(index=0)`, { values: [filas[0]] }); desde = 1;
  }
  for (let k = desde; k < filas.length; k += 100) await graph('POST', `${base}/rows`, { values: filas.slice(k, k + 100) });
  return item;
}

/* ------------------------------------------------------------ recuperación de lotes */
// Números ya anotados en Emitidos (para detectar lotes que quedaron sin anotar).
async function leerEmitidos() {
  let item;
  try { item = await graph('GET', rutaDrive(RUTAS.emitidos)); } catch (e) { if (e.status === 404) { M.emitidosNums = new Set(); return; } throw e; }
  const base = `${M.driveBase}/items/${item.id}/workbook/tables/Emitidos`;
  const nums = new Set();
  for (const r of await leerFilasTabla(base)) { const n = limpiar(r.values[0][1]); if (n) nums.add(n); }
  M.emitidosNums = nums;
}
const sinAnotar = (l) => (!l.prueba && M.emitidosNums ? l.filas.filter((f) => !M.emitidosNums.has(f.numero_certificado)) : []);

// Lote incompleto (se cortó la subida): genera SOLO los PDF que faltan, con los MISMOS números, si los montos no cambiaron.
async function completarLote(nombre) {
  const lote = M.lotes.find((l) => l.nombre === nombre);
  if (!S.donantes.length) consolidar();
  const problemas = []; let hechos = 0;
  for (const f of lote.faltan) {
    const d = S.donantes.find((x) => x.doc === normDoc(f.documento));
    if (!d) { problemas.push(`${f.numero_certificado}: no se encontraron sus pagos en los reportes cargados`); continue; }
    if (Math.abs(d.total - Number(f.monto_total)) > 0.005) { problemas.push(`${f.numero_certificado}: el monto cambió (${f.monto_total} → ${d.total.toFixed(2)}); revisar con Contabilidad`); continue; }
    const P = params(); P.emision = fecha(f.fecha_emision) || P.emision;
    const bytes = await pdfCertificado(d, f.numero_certificado, P, await plantillaDe(d.tipo), lote.prueba);
    try { await subir(`${lote.rel}/certificados/${f.archivo}`, bytes); hechos++; } catch (e) { if (e.status !== 409) throw e; hechos++; }
  }
  await leerLotes(); pintarLotes();
  if (problemas.length) aviso(`Se completaron ${hechos}. No se pudieron completar ${problemas.length}: ${problemas.join(' · ')}`, 'warn');
  else aviso(`Lote completo: se generaron los ${hechos} PDF que faltaban, con sus mismos números.`, 'ok');
}

// Lote que no quedó anotado en Emitidos: se anota desde su propio archivo filas_para_REPORTE.txt (sin duplicar).
async function anotarPendientes(nombre) {
  const lote = M.lotes.find((l) => l.nombre === nombre);
  if (!lote.reporteItem) throw new Error('el lote no tiene el archivo filas_para_REPORTE.txt');
  const texto = await decodificar(await descargar(lote.reporteItem));
  const faltan = new Set(sinAnotar(lote).map((f) => f.numero_certificado));
  const reporte = texto.split(/\r?\n/).filter(Boolean).map((l) => l.split('\t')).filter((r) => faltan.has(r[1]));
  if (!reporte.length) { aviso('No había nada pendiente de anotar.', 'info'); return; }
  await anotarEmitidos({ reporte, nombreLote: lote.nombre });
  reporte.forEach((r) => M.emitidosNums.add(r[1]));
  pintarLotes();
  aviso(`Se anotaron ${reporte.length} certificado(s) en Emitidos.`, 'ok');
}

// Marca un lote existente como PRUEBA (sube PRUEBA.txt; no borra nada). Para lotes creados con datos ficticios.
async function marcarPrueba(nombre) {
  const lote = M.lotes.find((l) => l.nombre === nombre);
  const r = rangoLote(lote);
  if (!confirm(`¿Marcar el lote N.º ${r.desde} al ${r.hasta} como PRUEBA?\n\nHazlo SOLO si se creó con datos ficticios. Esos números dejarán de contar para la numeración y esas personas dejarán de estar bloqueadas. No se borra ningún archivo.`)) return;
  await subir(`${lote.rel}/PRUEBA.txt`, new TextEncoder().encode(`Marcado como lote de prueba el ${new Date().toLocaleString('es-PE')} por ${(M.yo && (M.yo.mail || M.yo.displayName)) || ''}.\r\n`));
  aviso('Lote marcado como prueba. Volviendo a leer la carpeta…', 'ok');
  setTimeout(() => location.reload(), 1200);
}

/* ------------------------------------------------------------ preparar la carpeta (estructura fija) */
const ESTRUCTURA = ['01_REPORTES', '01_REPORTES/Niubiz', '01_REPORTES/AFRUS', '01_REPORTES/MC_Izipay', '01_REPORTES/Manuales', '01_REPORTES/Exclusiones',
  '02_BASE_DONANTES', '03_CONTROL', '04_LOTES', '05_HERRAMIENTA', '06_MANUAL',
  '07_CARTERAS_OPERATIVAS', '07_CARTERAS_OPERATIVAS/01_VIGENTE', '07_CARTERAS_OPERATIVAS/02_HISTORICO', '08_SOLICITUDES_CERTIFICADOS'];

async function crearCarpeta(rel) {
  const partes = (M.cfg.carpeta + (rel ? '/' + rel : '')).split('/');
  const nombre = partes.pop();
  const padre = partes.length ? `${M.driveBase}/root:/${enc(partes.join('/'))}:/children` : `${M.driveBase}/root/children`;
  try { await graph('POST', padre, { name: nombre, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); return true; }
  catch (e) { if (e.status === 409) return false; throw e; }
}

async function prepararCarpeta() {
  await sitio();
  let creadas = 0;
  if (await crearCarpeta('')) creadas++;
  for (const r of ESTRUCTURA) if (await crearCarpeta(r)) creadas++;
  let subidas = 0;
  for (const t of ['personas', 'empresas']) {
    if (!S.plantillas[t]) continue;
    try { await subir(`${RUTAS.herramienta}/plantilla_${t}.pdf`, S.plantillas[t]); subidas++; }
    catch (e) { if (e.status !== 409) throw e; }
  }
  const raiz = await graph('GET', rutaDrive(''));
  aviso(`Carpeta lista: ${creadas} carpetas nuevas${subidas ? `, ${subidas} plantilla(s) subidas` : ''}.`, 'ok');
  $('#enlace-carpeta').innerHTML = `Carpeta: <a href="${esc(raiz.webUrl)}" target="_blank" rel="noopener">${esc(M.cfg.carpeta)}</a>`;
  return raiz.webUrl;
}

/* ------------------------------------------------------------ actualizar desde SharePoint */
async function actualizarDesdeSharePoint() {
  if (M.leyendo) return;
  M.leyendo = true;
  $('#cargando').textContent = '⏳ Leyendo la carpeta… Los reportes de Niubiz son grandes: puede tardar uno o dos minutos.';
  $('#cargando').hidden = false;
  $('#estado-general').innerHTML = '';
  try {
    await sitio();
    // Las carteras se leen primero y por separado: un problema con un reporte no debe impedir su importación.
    if (typeof leerCarteras === 'function') { try { await leerCarteras(); } catch (e) { Pn.importacion = { estado: 'error', mensaje: 'No se pudieron leer las carteras: ' + e.message, archivos: [] }; } }
    const grupos = [RUTAS.reportes, RUTAS.base, RUTAS.control, RUTAS.herramienta];
    const items = [];
    for (const g of grupos) {
      for (const it of await listarTodo(g)) {
        if (/^~\$/.test(it.name) || /^(Registro|Emitidos) certificados \d{4}\.xlsx$/i.test(it.name) || /^Correcciones_Manuales\.xlsx$/i.test(it.name)) continue;
        if (g === RUTAS.herramienta && !/^plantilla_(personas|empresas)\.pdf$/i.test(it.name)) continue;
        if (!/\.(csv|xlsx|xlsm|pdf)$/i.test(it.name)) continue;
        items.push(it);
      }
    }
    // Firma de cada archivo: si alguno se reemplazó (mismo nombre y ruta), apareció o se quitó, se relee TODO desde cero.
    const firma = (it) => [it.id, it.cTag || it.eTag || '', it.size || 0, it.lastModifiedDateTime || ''].join('|');
    const nuevas = new Map(items.map((it) => [it.rel, firma(it)]));
    const antes = M.firmas || new Map();
    const cambios = { actualizados: [], nuevos: [], quitados: [...antes.keys()].filter((r) => !nuevas.has(r)) };
    for (const [r, f] of nuevas) { if (!antes.has(r)) cambios.nuevos.push(r); else if (antes.get(r) !== f) cambios.actualizados.push(r); }
    const hayCambios = !M.firmas || cambios.nuevos.length || cambios.actualizados.length || cambios.quitados.length;
    if (hayCambios) {
      reiniciarDatos();
      M.bytes = M.bytes || new Map();
      // Orden: del archivo más antiguo al más reciente, para que una transacción repetida quede con su último estado.
      items.sort((a, b) => String(a.lastModifiedDateTime || '').localeCompare(String(b.lastModifiedDateTime || '')) || a.rel.localeCompare(b.rel));
      let n = 0;
      for (const it of items) {
        $('#cargando').textContent = `⏳ Leyendo ${it.rel} (${n + 1} de ${items.length})…`;
        try {
          const cache = M.bytes.get(it.rel);
          const bytes = cache && cache.firma === firma(it) ? cache.bytes : await descargar(it);
          M.bytes.set(it.rel, { firma: firma(it), bytes });
          if (/\.pdf$/i.test(it.name)) { await cargarPlantilla(comoArchivo(it.name, bytes), /empresa/i.test(it.name) ? 'empresas' : 'personas'); continue; }
          const arch = comoArchivo(it.name, bytes); arch.orden = Date.parse(it.lastModifiedDateTime || '') || n;
          const info = await cargarArchivo(arch);
          info.ruta = it.rel; info.modificado = it.lastModifiedDateTime || '';
          if (M.firmas && cambios.actualizados.includes(it.rel)) info.mensaje = ('Se reemplazó desde la última lectura: se volvió a leer. ' + (info.mensaje || '')).trim();
        } catch (e) {
          // Un archivo con problemas no detiene la lectura de los demás: queda listado con su error.
          S.archivos.push({ nombre: it.name, ruta: it.rel, tipo: 'DESCONOCIDO', tipoTexto: 'Error al leer', filas: 0, exitosos: 0, mensaje: e.message });
        }
        n++;
      }
      for (const r of [...M.bytes.keys()]) if (!nuevas.has(r)) M.bytes.delete(r);
      for (const f of S.locales) { try { await cargarArchivo(f); } catch (e) { /* ya se avisó al cargarlo */ } }
      if (M.firmas && (cambios.actualizados.length || cambios.quitados.length)) {
        aviso(`Se releyeron las fuentes: ${cambios.actualizados.length} archivo(s) reemplazado(s), ${cambios.nuevos.length} nuevo(s), ${cambios.quitados.length} quitado(s). Los datos de los archivos quitados ya no se usan.`, 'info');
      }
      M.firmas = nuevas;
    }
    M.cambiosFuentes = cambios;
    if (typeof leerCorrecciones === 'function') { try { await leerCorrecciones(); } catch (e) { S.correccionesError = e.message; } }
    await leerLotes();
    await abrirRegistro();
    try { await leerEmitidos(); } catch (e) { M.emitidosNums = null; }
    try { await leerReservas(); } catch (e) { NUM.reservasLeidas = false; NUM.error = e.message; }
    try { S.oficial = await leerExcelOficial(); } catch (e) { S.oficial = { error: e.message }; }
    if (typeof leerSegmentos === 'function') { await leerSegmentos(); await leerCierre(ejercicioActual()); }
    if (typeof Pn !== 'undefined') Pn.actualizado = new Date();
    M.leido = true;
  } catch (e) {
    aviso('No se pudo leer la carpeta de SharePoint: ' + e.message + ' Revisa tu conexión y pulsa "Leer la carpeta otra vez".', 'error');
  }
  M.leyendo = false;
  $('#cargando').hidden = true;
  // El número propuesto sale de TODAS las fuentes (lotes, Emitidos, registro, reservas, Excel oficial), sin importar el
  // ejercicio. Un valor guardado en el navegador o escrito antes nunca puede quedar por debajo del último usado.
  const propuesto = ultimoUsado({ sinReservas: true }).siguiente;
  const actual = siguienteNumero();
  if (propuesto > 1 && (!actual || actual < propuesto || (S.oficial && S.oficial.siguiente))) $('#p-numero').value = String(propuesto);
  pintarArchivos(); actualizarPaso3(); pintarLotes();
}

/* Lotes anteriores: cada carpeta de 04_LOTES con su manifiesto. Bloquean reemisión y permiten reanudar envíos. */
async function leerLotes() {
  M.lotes = [];
  for (const c of await listar(RUTAS.lotes)) {
    if (!c.folder) continue;
    const hijos = await listar(c.rel);
    const man = hijos.find((h) => h.name === 'manifiesto_envio.csv');
    if (!man) continue;
    const texto = await decodificar(await descargar(man));
    const filas = [];
    let cab = null;
    recorrerCSV(texto, (r) => { if (!cab) { cab = r.map(sinTildes); return; } if (r.some((x) => limpiar(x))) filas.push(Object.fromEntries(cab.map((k, i) => [k, limpiar(r[i])]))); });
    for (const f of filas) f.correo_manifiesto = f.correo || ''; // destinatario original, antes de completarlo con datos actuales
    // Lote con números que ya usaba otro lote (incidente de numeración): se conserva, pero no se envía.
    const incidente = hijos.some((h) => h.name === MARCA_INCIDENTE);
    const reemplazaA = (filas[0] && filas[0].lote_original) || '';
    // Un lote de prueba (marca PRUEBA.txt o nombre lote_PRUEBA_) nunca cuenta para la numeración ni bloquea donantes.
    const prueba = /_PRUEBA_/i.test(c.name) || hijos.some((h) => h.name === 'PRUEBA.txt');
    const ejercicio = filas.length ? anioDe(filas[0].periodo_desde) : 0;
    if (!prueba) for (const f of filas) {
      S.emitidos.set(claveEm(normDoc(f.documento), anioDe(f.periodo_desde)), f.numero_certificado);
      if (f.numero_certificado.startsWith(SERIE)) { const k = parseInt(f.numero_certificado.slice(SERIE.length), 10); if (k > S.maxEmitido) S.maxEmitido = k; }
    }
    const pdfs = new Map((await listar(c.rel + '/certificados')).map((h) => [h.name, h]));
    const faltan = filas.filter((f) => !pdfs.has(f.archivo));
    // Envíos que Microsoft aceptó pero que no se pudieron anotar en el registro (ver confirmarRegistro).
    const confirmados = new Set(hijos.some((h) => h.name === 'confirmaciones' && h.folder) ? (await listar(c.rel + '/confirmaciones')).map((h) => h.name.replace(/\.txt$/, '')) : []);
    M.lotes.push({ nombre: c.name, rel: c.rel, filas, pdfs, prueba, ejercicio, faltan, confirmados, incidente, reemplazaA, reporteItem: hijos.find((h) => h.name === 'filas_para_REPORTE.txt') || null, sustentoItem: hijos.find((h) => h.name === 'sustento_pagos.csv') || null });
  }
}

/* ------------------------------------------------------------ reserva de numeración */
/* Antes de crear un lote oficial se crea 04_LOTES/_reservas/<número>.txt en modo "fallar si existe":
   SharePoint garantiza que solo una persona lo logra. Una reserva de más de 2 horas sin lote se considera abandonada. */
async function reservarNumero(n, cantidad) {
  const rel = `${RUTAS.lotes}/_reservas/${n}.txt`;
  const yo = M.yo ? (M.yo.mail || M.yo.userPrincipalName) : '';
  const texto = new TextEncoder().encode(`numero_inicial: ${SERIE}${n}\nnumero_final: ${SERIE}${n + cantidad - 1}\ncantidad: ${cantidad}\nreservado_por: ${yo}\nfecha: ${new Date().toISOString()}\n`);
  // Una reserva protege TODO el rango, no solo el número inicial.
  await leerReservas();
  const solapa = (lista) => lista.filter((r) => r.desde !== n && reservaVigente(r) && r.desde <= n + cantidad - 1 && r.hasta >= n);
  const antes = solapa(NUM.reservas);
  if (antes.length) { const e = new Error(`Los números ${SERIE}${n} al ${n + cantidad - 1} se cruzan con la reserva ${antes[0].desde}–${antes[0].hasta} de ${antes[0].por || 'otra persona'}. No se creó nada. Pulsa "Leer la carpeta otra vez".`); e.cambioNumero = true; throw e; }
  const despues = async () => {
    await leerReservas();
    const cruce = solapa(NUM.reservas); // si dos personas se cruzan, ambas se detienen: nunca hay duplicados
    if (cruce.length) {
      await subir(`${RUTAS.lotes}/_reservas/${n}.liberada.txt`, new TextEncoder().encode(`liberada_por: ${yo}\nfecha: ${new Date().toISOString()}\nmotivo: se cruzó con la reserva ${cruce[0].desde}-${cruce[0].hasta}\n`), true);
      const e = new Error(`Otra persona reservó al mismo tiempo números que se cruzan (${cruce[0].desde}–${cruce[0].hasta}). No se creó nada. Pulsa "Leer la carpeta otra vez".`); e.cambioNumero = true; throw e;
    }
  };
  try { await subir(rel, texto, false); await despues(); return; }
  catch (e) {
    if (e.status !== 409) throw e;
    const it = await graph('GET', rutaDrive(rel)).catch(() => null);
    const edad = it && it.lastModifiedDateTime ? Date.now() - Date.parse(it.lastModifiedDateTime) : 0;
    const usado = M.lotes.some((l) => !l.prueba && l.filas.some((f) => f.numero_certificado === SERIE + n));
    if (!usado && edad > 2 * 3600e3) { await subir(rel, texto, true); await despues(); return; }
    const err = new Error(`Otra persona reservó el N.º ${SERIE}${n} ${edad ? `hace ${Math.max(1, Math.round(edad / 60000))} min` : 'hace poco'} y está creando certificados con ese número. No se creó nada. Espera unos minutos, pulsa "Leer la carpeta otra vez" y vuelve a intentarlo.`);
    err.cambioNumero = true; throw err;
  }
}

/* ------------------------------------------------------------ generar y guardar en SharePoint */
async function generarEnSharePoint() {
  await sitio();
  const esPrueba = $('#p-prueba').checked;
  if (!esPrueba && S.oficial && !S.oficial.error) {
    const o = await leerExcelOficial();
    S.oficial = o;
    if (siguienteNumero() < o.siguiente) {
      $('#p-numero').value = String(Math.max(o.siguiente, S.maxEmitido + 1));
      actualizarPaso3();
      const e = new Error(`Mientras tanto se emitió el N.º ${SERIE}${o.max} en el Excel oficial. Actualicé el número a ${$('#p-numero').value}: revísalo y vuelve a pulsar Crear. No se creó nada.`); e.cambioNumero = true; throw e;
    }
  }
  if (!esPrueba) {
    // Control definitivo: se releen lotes, registro, Emitidos y reservas y se valida el rango completo.
    await actualizarNumeracion();
    const prob = problemasRango(siguienteNumero(), seleccionados().length);
    if (prob.length) {
      // Solo se corrige solo si el número ya está usado; ante una reserva vigente de otra persona se espera (sin huecos).
      const u = ultimoUsado({ sinReservas: true });
      if (siguienteNumero() <= u.max) { $('#p-numero').value = String(u.siguiente); actualizarPaso3(); }
      const e = new Error(prob.join(' ') + ' No se creó nada.'); e.cambioNumero = true; throw e;
    }
    await reservarNumero(siguienteNumero(), seleccionados().length);
  }
  const L = await prepararLote();
  const rel = `${RUTAS.lotes}/${L.nombreLote}`;
  $('#progreso-texto').textContent = 'Guardando en SharePoint…';
  // Primero los archivos de control: si algo falla después, el lote ya bloquea la reemisión.
  for (const [nom, txt] of Object.entries(L.control)) await subir(`${rel}/${nom}`, new TextEncoder().encode(txt));
  for (let k = 0; k < L.pdfs.length; k++) {
    await subir(`${rel}/certificados/${L.pdfs[k].archivo}`, L.pdfs[k].bytes);
    $('#barra').value = Math.round(((k + 1) / L.pdfs.length) * 100);
    $('#progreso-texto').textContent = `Guardando PDF ${k + 1} de ${L.pdfs.length} en SharePoint…`;
  }
  cerrarLote(L);
  let anotado = true;
  if (!L.prueba) {
    try { await anotarEmitidos(L); L.listos.forEach((d, k) => M.emitidosNums && M.emitidosNums.add(SERIE + (L.n + k))); }
    catch (e) { anotado = false; aviso('Los certificados se crearon, pero no se pudieron anotar en "Emitidos": ' + e.message + ' Puedes anotarlos después desde el paso 4 ("Anotar en Emitidos").', 'warn'); }
  }
  $('#post-anotado').hidden = !anotado || L.prueba; $('#post-manual').hidden = anotado || L.prueba; $('#post-prueba').hidden = !L.prueba;
  await leerLotes();
  if (!M.registro) await abrirRegistro();
  pintarLotes();
  $('#progreso').hidden = true;
  M.ultimoLote = L;
  $('#post-crear-titulo').textContent = L.prueba ? `Listo: ${L.listos.length} certificado(s) de PRUEBA creados (sin valor oficial)` : `Listo: ${L.listos.length.toLocaleString('es-PE')} certificado(s) creado(s) (N.º ${L.n} al ${L.n + L.listos.length - 1})`;
  $('#post-crear-num').textContent = SERIE + L.n;
  $('#post-crear').hidden = false;
}

/* ------------------------------------------------------------ envío */
/* Estado de envío de cada certificado del lote. La fila del registro debe coincidir en lote, número y documento
   (envioDe); una fila de otro lote con el mismo número no cuenta. Un lote marcado por numeración duplicada no envía. */
function pendientesDe(lote) {
  const pend = [], inciertos = [], enviados = [], sinCorreo = [], revisar = [], bloqueados = [];
  for (const f of lote.filas) {
    const e = envioDe(lote, f);
    if (!ENVIADO_ALGUNO.has(e.estado)) completarCorreo(f);
    if (ENVIADO_ALGUNO.has(e.estado)) enviados.push(f);
    else if (e.estado === 'revisar') revisar.push(f);
    else if (e.estado === 'duda') inciertos.push(f);
    else if (lote.incidente) bloqueados.push(f);
    else if (!correoValido(f.correo)) sinCorreo.push(f);
    else pend.push(f);
  }
  return { pend, inciertos, enviados, sinCorreo, revisar, bloqueados };
}

/* Si Microsoft aceptó el correo pero el registro falla, se reintenta y, si sigue fallando, se deja una confirmación
   en la carpeta del lote (otra vía de escritura). Así el correo nunca se vuelve a enviar y luego se regulariza el registro. */
const archivoConfirmacion = (num) => String(num).replace(/[^\w.-]+/g, '_');
const espera = (ms) => new Promise((ok) => setTimeout(ok, ms));
async function confirmarRegistro(lote, valores, idx) {
  let ultimo;
  for (let k = 0; k < 3; k++) {
    try { if (idx === null || idx === undefined) await registrar(valores); else await actualizarFila(idx, valores); return true; }
    catch (e) { ultimo = e; await espera(600 * (k + 1)); }
  }
  try {
    await subir(`${lote.rel}/confirmaciones/${archivoConfirmacion(valores.numero_certificado)}.txt`,
      new TextEncoder().encode(Object.entries(valores).map(([k, v]) => `${k}: ${v == null ? '' : v}`).join('\n') + `\nerror_registro: ${ultimo && ultimo.message}\n`), true);
    (lote.confirmados = lote.confirmados || new Set()).add(archivoConfirmacion(valores.numero_certificado));
  } catch (e2) {
    try { const l = JSON.parse(localStorage.getItem('cd_envios_sin_registrar') || '[]'); l.push(valores); localStorage.setItem('cd_envios_sin_registrar', JSON.stringify(l)); } catch (e3) { /* nada */ }
  }
  return false;
}
/* Pasa al registro los envíos confirmados que no quedaron anotados. No envía ningún correo. */
function sinRegistrar(l) {
  return l.filas.filter((f) => l.confirmados && l.confirmados.has(archivoConfirmacion(f.numero_certificado)) && !esAceptado(envioDe(l, f).r));
}
async function regularizarRegistro(nombreLote) {
  const lote = M.lotes.find((l) => l.nombre === nombreLote);
  await abrirRegistro();
  let n = 0;
  for (const f of sinRegistrar(lote)) {
    await registrar({ fecha_registro: new Date().toISOString(), lote: lote.nombre, numero_certificado: f.numero_certificado, documento: f.documento, nombre: f.nombre, correo: f.correo, monto_total: f.monto_total, archivo: f.archivo, estado: 'ACEPTADO_MS', fecha_envio: '', detalle: 'Regularizado: Microsoft aceptó el envío, pero el registro había fallado (ver carpeta confirmaciones)' });
    n++;
  }
  await abrirRegistro();
  aviso(`Registro regularizado: ${n} envío(s) anotados. No se envió ningún correo.`, 'ok');
  pintarLotes();
}

// Diseño del correo (corporativo y sobrio, identidad Crea+ 2026). Marcadores: {saludo}, {año}, {número}.
// Solo cambia el contenido visual: asunto, destinatarios, adjuntos y registros se arman en enviarLote/reenviar.
const PLANTILLA_CORREO = `<!DOCTYPE html>
<html lang="es" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<meta name="x-apple-disable-message-reformatting">
<meta name="format-detection" content="telephone=no, date=no, address=no, email=no">
<title>Tu certificado de donación {año} | Amigos Crea+</title>
<!--[if !mso]><!--><link href="https://fonts.googleapis.com/css2?family=Oswald:wght@500;600&amp;display=swap" rel="stylesheet"><!--<![endif]-->
<!--[if mso]>
<noscript><xml><o:OfficeDocumentSettings><o:PixelsPerInch>96</o:PixelsPerInch></o:OfficeDocumentSettings></xml></noscript>
<style>table,td,div,p,a,span,h1,h2{font-family:Arial,Helvetica,sans-serif !important;}</style>
<![endif]-->
<style>
  body{margin:0;padding:0;width:100% !important;-webkit-text-size-adjust:100%;-ms-text-size-adjust:100%;}
  table{border-collapse:separate;mso-table-lspace:0pt;mso-table-rspace:0pt;}
  img{border:0;outline:none;text-decoration:none;-ms-interpolation-mode:bicubic;display:block;}
  a{color:#0C00C0;}
  @media only screen and (max-width:620px){
    .outer{padding:0 !important;}
    .shell{width:100% !important;border-radius:0 !important;border-left:0 !important;border-right:0 !important;}
    .top{border-radius:0 !important;}
    .bottom{border-radius:0 !important;}
    .px{padding-left:22px !important;padding-right:22px !important;}
    .hero-title{font-size:30px !important;line-height:35px !important;}
    .logo{width:140px !important;}
  }
</style>
</head>
<body style="margin:0;padding:0;background-color:#F4F2FB;">

<div style="display:none;font-size:1px;line-height:1px;max-height:0;max-width:0;opacity:0;overflow:hidden;mso-hide:all;color:#F4F2FB;">
Te compartimos tu certificado de donación {año}. Gracias por ser parte de nuestra historia.&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;
</div>

<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#F4F2FB" style="background-color:#F4F2FB;">
<tr>
<td class="outer" align="center" style="padding:28px 12px;">

<!--[if mso]><table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0"><tr><td><![endif]-->
<table role="presentation" class="shell" width="600" cellpadding="0" cellspacing="0" border="0" bgcolor="#FFFFFF" style="width:600px;max-width:600px;background-color:#FFFFFF;border:1px solid #E5DFF3;border-radius:16px;">

  <!-- Encabezado: logo y título en blanco sobre azul -->
  <tr>
    <td class="px top" bgcolor="#0C00C0" style="background-color:#0C00C0;border-radius:16px 16px 0 0;padding:30px 40px 34px 40px;">
      <img class="logo" src="https://res.cloudinary.com/deealylu6/image/upload/v1778781693/Dise%C3%B1o_sin_t%C3%ADtulo_1_qmj6o7.png" width="150" alt="Crea+" style="display:block;width:150px;height:auto;border:0;margin:0 0 24px 0;">
      <h1 class="hero-title" style="margin:0;font-family:Oswald,'Arial Narrow',Arial,Helvetica,sans-serif;text-transform:uppercase;letter-spacing:0.3px;font-size:36px;line-height:41px;font-weight:600;color:#FFFFFF;">Gracias por todo lo que hicimos posible juntos.</h1>
    </td>
  </tr>

  <!-- Líneas institucionales -->
  <tr>
    <td style="padding:0;">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td width="34%" height="6" bgcolor="#A8DE73" style="background-color:#A8DE73;font-size:0;line-height:0;">&nbsp;</td>
          <td width="33%" height="6" bgcolor="#FFE667" style="background-color:#FFE667;font-size:0;line-height:0;">&nbsp;</td>
          <td width="33%" height="6" bgcolor="#FF98DD" style="background-color:#FF98DD;font-size:0;line-height:0;">&nbsp;</td>
        </tr>
      </table>
    </td>
  </tr>

  <!-- Cuerpo -->
  <tr>
    <td class="px" style="padding:32px 40px 8px 40px;font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:26px;color:#25213D;">
      <p style="margin:0 0 14px 0;">{saludo}</p>
      <p style="margin:0 0 24px 0;">Gracias por ser parte de nuestra historia. Con tu donación, nos ayudaste a crear oportunidades, despertar talentos y acompañar a quienes más lo necesitan.</p>

      <!-- Recuadro del certificado -->
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td bgcolor="#F4F3FF" style="background-color:#F4F3FF;border:1px solid #C9C3F2;border-radius:14px;padding:20px 22px;">
            <h2 style="margin:0 0 6px 0;font-family:Arial,Helvetica,sans-serif;font-size:19px;line-height:25px;font-weight:bold;color:#0C00C0;">Tu certificado de donación {año}</h2>
            <p style="margin:0 0 10px 0;font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:23px;color:#25213D;">Te compartimos tu certificado de donación en el documento adjunto.</p>
            <p style="margin:0;font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:20px;font-weight:bold;color:#25213D;">PDF adjunto · <span style="white-space:nowrap;">N.º {número}</span></p>
          </td>
        </tr>
      </table>

      <p style="margin:24px 0 24px 0;">Lo que construimos juntos va mucho más allá de un certificado. Gracias por tu confianza y por creer en nosotros.</p>
      <p style="margin:0 0 22px 0;">Con gratitud y cariño,<br><strong style="color:#0C00C0;">Equipo de Amigos Crea+</strong></p>
      <p style="margin:0 0 28px 0;padding-top:16px;border-top:1px solid #ECE9F6;font-size:14px;line-height:21px;color:#5B5B6B;">Si tienes alguna consulta sobre tu certificado, puedes responder directamente a este correo.</p>
    </td>
  </tr>

  <!-- Banner final -->
  <tr>
    <td class="px bottom" bgcolor="#0C00C0" style="background-color:#0C00C0;border-radius:0 0 16px 16px;padding:24px 40px 26px 40px;">
      <img src="https://res.cloudinary.com/deealylu6/image/upload/v1778781693/Dise%C3%B1o_sin_t%C3%ADtulo_1_qmj6o7.png" width="100" alt="Crea+" style="display:block;width:100px;height:auto;border:0;margin:0 0 10px 0;">
      <p style="margin:0;font-family:Arial,Helvetica,sans-serif;font-size:12px;line-height:19px;color:#D9D6FF;">Crea+ · Lima, Perú. Recibes este correo porque formas parte de la comunidad de Amigos Crea+.</p>
    </td>
  </tr>

</table>
<!--[if mso]></td></tr></table><![endif]-->

</td>
</tr>
</table>

</body>
</html>`;

const anioCorreo = (f) => (f.periodo_desde || '').slice(0, 4) || String(ejercicioActual());

function asuntoCorreo(f, prueba) {
  return `${prueba ? '[PRUEBA] ' : ''}Tu certificado de donación ${anioCorreo(f)} | DNI ${limpiar(f.documento)} | Gracias por ser parte de Crea+`;
}

// "Hola, María:" con el primer nombre en tipo título (nunca en mayúsculas). Empresas (RUC) o sin nombre: "Hola:".
function saludoCorreo(f) {
  let nom = limpiar(f.nombre);
  if (nom.includes(',')) nom = limpiar(nom.split(',').slice(1).join(' ')); // "APELLIDOS, NOMBRES"
  const palabras = nom.split(' ').filter((w) => w && !/^(sr|sra|srta|dr|dra)\.?$/i.test(w));
  if (!palabras.length || normDoc(f.documento).length === 11 || /^sin\b/i.test(nom)) return 'Hola:';
  const primer = palabras[0].replace(/[^\p{L}'-]/gu, '').toLocaleLowerCase('es-PE')
    .replace(/(^|[-'])(\p{L})/gu, (m, sep, c) => sep + c.toLocaleUpperCase('es-PE'));
  return primer ? `Hola, ${esc(primer)}:` : 'Hola:';
}

function cuerpoCorreo(f) {
  const datos = { '{saludo}': saludoCorreo(f), '{año}': esc(anioCorreo(f)), '{número}': esc(f.numero_certificado) };
  return PLANTILLA_CORREO.replace(/\{saludo\}|\{año\}|\{número\}/g, (m) => datos[m]);
}

const PRUEBA_MAX = 3;
async function enviarLote(nombreLote, prueba) {
  if (M.enviando) return;
  const lote = M.lotes.find((l) => l.nombre === nombreLote);
  if (!prueba && lote.prueba) { aviso('Este es un lote de PRUEBA: no se puede enviar a donantes.', 'error'); return; }
  if (lote.faltan.length) { aviso('Este lote está incompleto: primero pulsa "Completar lote".', 'error'); return; }
  if (lote.incidente && !prueba) { aviso('Este lote tiene números de certificado que ya usaba otro lote: no se envía. Usa "Volver a emitir con números nuevos".', 'error'); return; }
  await abrirRegistro();
  let { pend, inciertos } = pendientesDe(lote);
  if (!pend.length) { aviso('Ya se enviaron todos los certificados de este grupo.', 'info'); return; }
  const destinoPrueba = M.yo && (M.yo.mail || M.yo.userPrincipalName);
  if (prueba) pend = pend.slice(0, PRUEBA_MAX);
  const minutos = Math.max(1, Math.round((pend.length * (M.cfg.pausaMs + 1500)) / 60000));
  const msg = prueba
    ? `Se enviarán ${pend.length} correos de PRUEBA a tu correo (${destinoPrueba}). Los donantes no reciben nada.`
    : `Vas a enviar ${pend.length} certificados a los DONANTES desde ${M.cfg.buzon}.\n\nTardará unos ${minutos} minutos. Una vez enviados, no se pueden recuperar.\n\n¿Enviar ahora?`;
  if (!confirm(msg)) return;
  M.enviando = true;
  const t = { ok: 0, error: 0 };
  $('#envio-progreso').hidden = false;
  for (let k = 0; k < pend.length; k++) {
    const f = pend[k];
    const base = { fecha_registro: new Date().toISOString(), lote: lote.nombre, numero_certificado: f.numero_certificado, documento: f.documento, nombre: f.nombre, correo: f.correo, monto_total: f.monto_total, archivo: f.archivo };
    let idx = null, aceptado = false;
    try {
      if (!correoValido(f.correo)) throw new Error('Correo inválido');
      const it = lote.pdfs.get(f.archivo);
      if (!it) throw new Error('No se encontró el PDF en SharePoint');
      const bytes = await descargar(it);
      if (!bytes.length) throw new Error('PDF vacío');
      if (!prueba) idx = await registrar({ ...base, estado: 'ENVIANDO' }); // reserva antes de enviar
      await graph('POST', `/users/${encodeURIComponent(M.cfg.buzon)}/sendMail`, {
        message: {
          subject: asuntoCorreo(f, prueba),
          body: { contentType: 'HTML', content: cuerpoCorreo(f) },
          toRecipients: [{ emailAddress: { address: prueba ? destinoPrueba : f.correo } }],
          attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: f.archivo, contentType: 'application/pdf', contentBytes: b64(bytes) }],
          ...marcaCorreo(lote, f),
        },
        saveToSentItems: true,
      });
      aceptado = true; // desde aquí el correo ya salió: un fallo del registro NO es un error de envío
      const ok = prueba ? await confirmarRegistro(lote, { ...base, estado: 'PRUEBA_ENVIADA', fecha_envio: new Date().toISOString(), detalle: 'a ' + destinoPrueba }, null)
        : await confirmarRegistro(lote, { ...base, estado: 'ACEPTADO_MS', fecha_envio: new Date().toISOString(), detalle: 'Microsoft aceptó el envío (falta verificar en Elementos enviados)' }, idx);
      if (!ok) { t.sinRegistro = (t.sinRegistro || 0) + 1; aviso(`${f.numero_certificado}: se envió, pero no se pudo anotar en el registro. Quedó una confirmación en la carpeta del lote; no se volverá a enviar.`, 'warn'); }
      t.ok++;
    } catch (e) {
      if (!aceptado) {
        t.error++;
        try {
          if (idx !== null) await actualizarFila(idx, { ...base, estado: 'ERROR', detalle: e.message });
          else await registrar({ ...base, estado: 'ERROR', detalle: e.message });
        } catch (e2) { /* si el registro también falla, queda ENVIANDO (en duda) y no se reenvía solo */ }
        aviso(`${f.numero_certificado}: no se envió (${e.message}).`, 'error');
      }
    }
    $('#envio-barra').value = Math.round(((k + 1) / pend.length) * 100);
    const resta = Math.max(0, Math.round(((pend.length - k - 1) * (M.cfg.pausaMs + 1500)) / 60000));
    $('#envio-texto').textContent = `Enviando ${k + 1} de ${pend.length}… (enviados: ${t.ok}${t.error ? `, con problema: ${t.error}` : ''}). ${resta ? `Faltan unos ${resta} min. ` : ''}No cierres esta pestaña.`;
    if (k < pend.length - 1) await new Promise((ok) => setTimeout(ok, M.cfg.pausaMs));
  }
  M.enviando = false;
  await abrirRegistro();
  pintarLotes();
  $('#envio-texto').textContent = prueba
    ? `Terminado (prueba): se enviaron ${t.ok} correos a ${destinoPrueba}. Revisa tu bandeja: que el PDF se abra y que los datos estén bien.`
    : `Terminado: ${t.ok} enviados${t.sinRegistro ? ` (${t.sinRegistro} sin anotar en el registro: pulsa "Regularizar registro")` : ''}${t.error ? `, ${t.error} con problema (normalmente un correo mal escrito: búscalos abajo en "¿Un donante dice que no le llegó?", corrige el correo y reenvía)` : ''}${inciertos.length ? `. ${inciertos.length} quedaron en duda de un envío anterior: revisa Elementos enviados de ${M.cfg.buzon}` : ''}.`;
  aviso(prueba ? 'Prueba enviada a tu correo.' : `Envío terminado: ${t.ok} enviados${t.error ? `, ${t.error} con problema` : ''}.`, t.error ? 'warn' : 'ok');
}

/* ------------------------------------------------------------ reenviar a un donante */
async function reenviar(nombreLote, numero, correo) {
  if (M.enviando) return;
  const lote = M.lotes.find((l) => l.nombre === nombreLote);
  const f = lote && lote.filas.find((x) => x.numero_certificado === numero);
  if (!f) throw new Error('No se encontró ese certificado.');
  if (lote.prueba) { aviso('Ese certificado es de un lote de PRUEBA: no se envía a donantes.', 'error'); return; }
  if (lote.incidente) { aviso('Ese certificado tiene un número que ya usaba otro lote: no se envía. Usa el certificado reemitido.', 'error'); return; }
  correo = limpiar(correo).toLowerCase();
  if (!correoValido(correo)) { aviso('Ese correo no parece válido. Revísalo.', 'warn'); return; }
  if (!confirm(`Se reenviará el certificado N.º ${numero} de ${f.nombre} a ${correo}. ¿Continuar?`)) return;
  M.enviando = true;
  try {
    await abrirRegistro();
    const it = lote.pdfs.get(f.archivo);
    if (!it) throw new Error('No se encontró el PDF en SharePoint');
    const bytes = await descargar(it);
    await graph('POST', `/users/${encodeURIComponent(M.cfg.buzon)}/sendMail`, {
      message: {
        subject: asuntoCorreo(f, lote.prueba),
        body: { contentType: 'HTML', content: cuerpoCorreo(f) },
        toRecipients: [{ emailAddress: { address: correo } }],
        attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: f.archivo, contentType: 'application/pdf', contentBytes: b64(bytes) }],
        ...marcaCorreo(lote, f),
      },
      saveToSentItems: true,
    });
    const okReg = await confirmarRegistro(lote, { fecha_registro: new Date().toISOString(), lote: lote.nombre, numero_certificado: f.numero_certificado, documento: f.documento, nombre: f.nombre, correo, monto_total: f.monto_total, archivo: f.archivo, estado: 'REENVIADO', fecha_envio: new Date().toISOString(), detalle: 'reenvío aceptado por Microsoft' + (correo !== f.correo ? '; correo corregido (antes ' + f.correo + ')' : '') }, null);
    if (!okReg) aviso('El certificado se reenvió, pero no se pudo anotar en el registro. Quedó una confirmación en la carpeta del lote.', 'warn');
    if (correo !== f.correo && typeof guardarCorreccion === 'function') guardarCorreccion(normDoc(f.documento), { correo }, 'Correo corregido al reenviar', '', { silencioso: true });
    f.correo = correo;
    await abrirRegistro();
    aviso(`Certificado reenviado a ${correo}.`, 'ok');
  } finally { M.enviando = false; }
  pintarLotes(); pintarReenvio();
}

function pintarReenvio() {
  const caja = $('#resultados-reenvio'); if (!caja) return;
  const q = sinTildes($('#buscar-reenvio').value);
  if (q.length < 3) { caja.innerHTML = ''; return; }
  const res = [];
  for (const l of M.lotes) for (const f of l.filas) if (sinTildes(f.nombre + ' ' + f.documento).includes(q)) res.push({ l, f });
  if (!res.length) { caja.innerHTML = '<p class="muted">No hay certificados emitidos para esa búsqueda.</p>'; return; }
  const est = { aceptado: 'Aceptado por Microsoft', enviado: 'Enviado (verificado)', entregado: 'Entrega confirmada', error: 'No se pudo enviar', duda: 'En duda', revisar: 'Destinatario no coincide', pendiente: 'Sin enviar' };
  caja.innerHTML = `<table style="margin-top:10px"><thead><tr><th>Nombre</th><th>DNI</th><th>N.º</th><th>Estado</th><th>Correo</th><th></th></tr></thead><tbody>${res.slice(0, 20).map(({ l, f }, k) => {
    const e = envioDe(l, f);
    completarCorreo(f);
    return `<tr><td>${esc(f.nombre)}</td><td>${esc(f.documento)}</td><td>${esc(f.numero_certificado.slice(SERIE.length))}</td><td>${esc(l.incidente ? 'Número duplicado: no válido' : est[e.estado] || e.estado)}</td>
      <td><input class="correo-reenvio" data-k="${k}" value="${esc(f.correo)}"></td><td><button class="sec btn-reenviar" data-k="${k}" data-l="${esc(l.nombre)}" data-n="${esc(f.numero_certificado)}">Reenviar</button></td></tr>`;
  }).join('')}</tbody></table>`;
}

/* ------------------------------------------------------------ interfaz */
function pintarSesion() {
  const dentro = !!M.token;
  $('#sesion').innerHTML = dentro
    ? `<span>👤 ${esc((M.yo && (M.yo.displayName || M.yo.mail)) || 'Sesión iniciada')}</span> <button id="btn-salir">Salir</button>`
    : '';
  if (dentro) $('#btn-salir').onclick = cerrarSesion;
  $('#btn-sp').hidden = !dentro;
  $('#btn-generar-sp').hidden = !dentro;
  $('#btn-generar').hidden = dentro;
  $('#paso4-sp').hidden = !dentro;
  $('#paso4-local').hidden = dentro;
  $('#buzon-texto').textContent = M.cfg.buzon;
  $('#ayuda-paso1').innerHTML = dentro
    ? 'La app lee sola la carpeta <b>' + esc(M.cfg.carpeta) + '</b> de SharePoint: reportes de pago, base de correos, certificados ya emitidos y plantillas.'
    : 'Modo sin conexión: arrastra los reportes, la base de donantes y las plantillas en <b>Agregar un archivo</b>.';
  if (typeof uxSesion === 'function') uxSesion(dentro);
}

function rangoLote(l) {
  const m = /^lote_(\d{4})(\d{2})(\d{2})\d{4}_(\d+)-(\d+)$/.exec(l.nombre);
  return m ? { desde: m[4], hasta: m[5], fecha: `${m[3]}/${m[2]}/${m[1]}` } : { desde: '', hasta: '', fecha: '' };
}

function pintarLotes() {
  const caja = $('#lista-lotes');
  if (!caja) return;
  if (!M.lotes.length) { caja.innerHTML = '<p class="caja info">Todavía no hay certificados creados. Créalos en el paso 3.</p>'; return; }
  const pruebas = M.registro ? M.registro.pruebaLotes : new Set();
  const peso = (l) => (l.prueba ? -1e6 : 0) + l.faltan.length * 1000 + pendientesDe(l).pend.length;
  const orden = [...M.lotes].sort((a, b) => peso(b) - peso(a) || b.nombre.localeCompare(a.nombre));
  caja.innerHTML = orden.map((l) => {
    const p = pendientesDe(l); const r = rangoLote(l); const n = esc(l.nombre);
    const probado = pruebas.has(l.nombre) || M.probados.has(l.nombre);
    const sa = sinAnotar(l);
    const titulo = `<h3>${l.prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}Certificados N.º ${r.desde} al ${r.hasta}</h3><p class="muted small" style="margin:0">${l.filas.length.toLocaleString('es-PE')} certificado(s)${l.ejercicio ? ` · ejercicio ${l.ejercicio}` : ''} · creados el ${r.fecha}${l.prueba ? ' · sin valor oficial: no cuenta para la numeración ni bloquea a nadie' : ''}</p>`;
    const avisos = [];
    if (l.faltan.length) avisos.push(`<div class="caja mal"><b>Lote incompleto:</b> faltan ${l.faltan.length} PDF (la subida se cortó). No se puede enviar hasta completarlo. <button class="sec completar-lote" data-l="${n}">Completar lote</button></div>`);
    if (sa.length) avisos.push(`<div class="caja warn"><b>${sa.length} certificado(s) no están anotados en Emitidos</b> (Contabilidad no los verá). <button class="sec anotar-lote" data-l="${n}">Anotar en Emitidos</button></div>`);
    if (l.incidente) avisos.push(`<div class="caja mal"><b>Números duplicados:</b> estos certificados usan números que ya tenía otro lote. Se conservan (PDF, manifiesto y sustento), pero no son válidos ni se envían.${M.lotes.some((x) => x.reemplazaA === l.nombre) ? ` Ya se volvieron a emitir en ${esc(M.lotes.find((x) => x.reemplazaA === l.nombre).nombre)}.` : ` <button class="sec reemitir-lote" data-l="${n}">Volver a emitir con números nuevos</button>`}</div>`);
    else if (!l.prueba && l.filas.some((f) => M.lotes.some((o) => o !== l && !o.prueba && !o.incidente && o.filas.some((x) => x.numero_certificado === f.numero_certificado)))) {
      const otro = M.lotes.find((o) => o !== l && !o.prueba && !o.incidente && o.filas.some((x) => l.filas.some((f) => f.numero_certificado === x.numero_certificado)));
      const posterior = otro && (otro.nombre < l.nombre);
      avisos.push(`<div class="caja mal"><b>Números repetidos con el lote ${esc(otro ? otro.nombre : '')}.</b> ${posterior ? 'Este lote es el posterior: sus certificados no son válidos.' : 'Este es el lote original.'} ${posterior ? `<button class="sec marcar-incidente" data-l="${n}">Marcar como numeración duplicada</button>` : ''}</div>`);
    }
    if (p.revisar.length) avisos.push(`<div class="caja warn"><b>${p.revisar.length} envío(s) anotados a un destinatario distinto del certificado.</b> No se cuentan como enviados ni se reenvían solos: revisa en Elementos enviados.</div>`);
    if (p.enviados.length && !l.prueba && l.filas.some((f) => envioDe(l, f).estado === 'aceptado')) avisos.push(`<div class="caja info">«Aceptado por Microsoft» no confirma que el correo salió ni que llegó. <button class="sec verificar-envios" data-l="${n}">Verificar en Elementos enviados</button></div>`);
    const sr = sinRegistrar(l);
    if (sr.length) avisos.push(`<div class="caja warn"><b>${sr.length} envío(s) salieron pero no quedaron en el registro.</b> Microsoft los aceptó; no se volverán a enviar. <button class="sec regularizar-lote" data-l="${n}">Regularizar registro</button></div>`);
    if (p.sinCorreo.length) avisos.push(`<div class="caja info">${p.sinCorreo.length} certificado(s) sin correo válido: no se envían. Puedes descargarlos o, cuando tengas el correo, enviarlos desde "¿Un donante dice que no le llegó?".</div>`);
    const marcar = l.prueba ? '' : `<button class="link marcar-prueba" data-l="${n}">Marcar como lote de prueba</button>`;
    const det = (() => { const c = { aceptado: 0, enviado: 0, entregado: 0 }; for (const f of l.filas) { const e = envioDe(l, f).estado; if (e in c) c[e]++; } return c; })();
    const detTxt = `Aceptados por Microsoft: ${det.aceptado} · enviados (verificados): ${det.enviado} · entrega confirmada: ${det.entregado}`;
    if (l.incidente) return `<div class="lote">${titulo}${avisos.join('')}<p class="caja info" style="margin-bottom:0">${p.bloqueados.length} certificado(s) retenidos. ${p.enviados.length ? detTxt : 'Ninguno se envió.'}</p></div>`;
    if (!p.pend.length) {
      return `<div class="lote">${titulo}${avisos.join('')}<p class="caja ok" style="margin-bottom:0">✓ ${l.prueba ? 'Lote de prueba.' : detTxt + '.'}${p.inciertos.length ? ` ${p.inciertos.length} en duda: revisa Elementos enviados.` : ''}</p>${marcar}</div>`;
    }
    const bloqueado = l.faltan.length > 0;
    const mPrueba = Math.min(PRUEBA_MAX, p.pend.length);
    return `<div class="lote">${titulo}${avisos.join('')}
      <p style="margin:10px 0 0"><b>${p.enviados.length.toLocaleString('es-PE')}</b> enviados · <b>${p.pend.length.toLocaleString('es-PE')}</b> por enviar${p.inciertos.length ? ` · <b>${p.inciertos.length}</b> en duda` : ''}</p>
      <div class="etapas">
        <div class="etapa ${probado ? 'hecha' : ''}"><h4>${probado ? '✓ ' : ''}a) Envíate una prueba</h4><p>Te llega${mPrueba > 1 ? 'n' : ''} ${mPrueba} correo(s) de ejemplo a ti. Revisa que el PDF se abra y que todo esté bien.</p>
          <button class="sec enviar-prueba" data-l="${n}" ${bloqueado ? 'disabled' : ''}>Enviarme ${mPrueba} de prueba</button></div>
        ${l.prueba ? '<div class="etapa"><h4>b) Envío a donantes</h4><p>No disponible: es un lote de prueba.</p></div>' : `<div class="etapa"><h4>b) Envía a los donantes</h4><p>${probado ? 'Cuando hayas revisado la prueba en tu correo.' : 'Se activa después de la prueba.'}</p>
          <button class="enviar-lote" data-l="${n}" ${probado && !bloqueado ? '' : 'disabled'}>Enviar a ${p.pend.length.toLocaleString('es-PE')} donante(s)</button></div>`}
      </div>${marcar}</div>`;
  }).join('');
}

function pintarCfg() {
  for (const k of Object.keys(CFG_DEFECTO)) { const el = $('#cfg-' + k); if (el) el.value = M.cfg[k]; }
}

async function iniciarM365() {
  M.probados = new Set();
  cargarCfg(); pintarCfg();
  $('#cfg-guardar').addEventListener('click', () => {
    for (const k of Object.keys(CFG_DEFECTO)) { const el = $('#cfg-' + k); if (el) M.cfg[k] = k === 'pausaMs' ? Math.max(2000, +el.value || 2500) : el.value.trim(); }
    guardarCfg(); M.siteId = null; M.driveBase = null; aviso('Configuración guardada.', 'ok');
  });
  $('#btn-sp').addEventListener('click', actualizarDesdeSharePoint);
  $('#btn-entrar-grande').addEventListener('click', iniciarSesion);
  $('#cfg-preparar').addEventListener('click', async () => {
    try { await prepararCarpeta(); } catch (e) { aviso('No se pudo preparar la carpeta: ' + e.message, 'error'); }
  });
  $('#btn-generar-sp').addEventListener('click', async () => {
    $('#btn-generar-sp').disabled = true;
    try { await generarEnSharePoint(); } catch (e) { $('#progreso').hidden = true; aviso(e.cambioNumero ? e.message : 'No se pudieron guardar los certificados en SharePoint: ' + e.message + ' Si el lote quedó a medias, en el paso 4 aparecerá "Completar lote".', e.cambioNumero ? 'warn' : 'error'); if (!e.cambioNumero) { try { await leerLotes(); pintarLotes(); } catch (e2) { /* se verá al volver a leer la carpeta */ } } }
    actualizarPaso3();
  });
  $('#btn-descargar-filas').addEventListener('click', () => {
    const L = M.ultimoLote; if (!L) return;
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([L.control['filas_para_REPORTE.txt']], { type: 'text/plain;charset=utf-8' }));
    a.download = `filas para el Excel - N ${L.n} al ${L.n + L.listos.length - 1}.txt`;
    document.body.appendChild(a); a.click(); a.remove();
  });
  $('#lista-lotes').addEventListener('click', async (e) => {
    const r = e.target.closest('.completar-lote, .anotar-lote, .marcar-prueba, .regularizar-lote, .verificar-envios, .marcar-incidente, .reemitir-lote');
    if (r) {
      r.disabled = true;
      try {
        if (r.classList.contains('completar-lote')) await completarLote(r.dataset.l);
        else if (r.classList.contains('anotar-lote')) await anotarPendientes(r.dataset.l);
        else if (r.classList.contains('regularizar-lote')) await regularizarRegistro(r.dataset.l);
        else if (r.classList.contains('verificar-envios')) { const t = await verificarEnvios(r.dataset.l); aviso(`Verificación: ${t.enviados} hallado(s) en Elementos enviados, ${t.entregados} con acuse de entrega, ${t.sinEvidencia} sin evidencia todavía. No se envió ningún correo.`, t.sinEvidencia ? 'warn' : 'ok'); }
        else if (r.classList.contains('marcar-incidente')) {
          const motivo = prompt('Motivo (queda en la carpeta del lote). Los certificados se conservan y dejan de poder enviarse:', 'Números ya usados por otro lote');
          if (motivo === null) { r.disabled = false; return; }
          const k = await marcarNumeracionDuplicada(r.dataset.l, motivo); await leerLotes(); aviso(`Lote marcado: ${k} certificado(s) con número duplicado quedan retenidos. No se borró nada.`, 'ok');
        } else if (r.classList.contains('reemitir-lote')) {
          if (!confirm('Se crearán certificados NUEVOS, con números correlativos nuevos, para los mismos donantes, montos y sustento. El lote original se conserva sin cambios. No se envía ningún correo. ¿Continuar?')) { r.disabled = false; return; }
          const x = await reemitirLote(r.dataset.l); aviso(`Reemitidos ${x.cantidad} certificado(s): N.º ${x.desde} al ${x.hasta} (lote ${x.nombre}). Todavía no se envió nada.`, 'ok');
        } else await marcarPrueba(r.dataset.l);
        pintarLotes();
      } catch (err) { aviso('No se pudo completar la acción: ' + err.message, 'error'); }
      r.disabled = false; return;
    }
    const b = e.target.closest('.enviar-lote, .enviar-prueba'); if (!b) return;
    const prueba = b.classList.contains('enviar-prueba');
    b.disabled = true;
    try { await enviarLote(b.dataset.l, prueba); if (prueba) M.probados.add(b.dataset.l); } catch (err) { M.enviando = false; aviso('Error en el envío: ' + err.message, 'error'); }
    pintarLotes();
  });
  $('#buscar-reenvio').addEventListener('input', pintarReenvio);
  $('#resultados-reenvio').addEventListener('click', async (e) => {
    const b = e.target.closest('.btn-reenviar'); if (!b) return;
    const correo = $(`.correo-reenvio[data-k="${b.dataset.k}"]`).value;
    b.disabled = true;
    try { await reenviar(b.dataset.l, b.dataset.n, correo); } catch (err) { M.enviando = false; aviso('No se pudo reenviar: ' + err.message, 'error'); }
    b.disabled = false;
  });
  window.addEventListener('beforeunload', (e) => { if (M.enviando) { e.preventDefault(); e.returnValue = ''; } });
  try { await completarInicio(); } catch (e) { aviso(e.message, 'error'); }
  if (M.token) { try { M.yo = await graph('GET', '/me?$select=displayName,mail,userPrincipalName'); } catch (e) { M.token = null; sessionStorage.removeItem('cd_token'); aviso('La sesión venció. Vuelve a entrar.', 'warn'); } }
  pintarSesion();
}
window.addEventListener('DOMContentLoaded', iniciarM365);
