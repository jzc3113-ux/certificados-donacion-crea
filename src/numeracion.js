/* Numeración única, identidad de envíos y estados de correo (incidente del 28/12/2026: N.º 794-827 duplicados).

   Reglas:
   1. Un número de la serie se usa UNA sola vez, sea cual sea el ejercicio del certificado (2024, 2025, 2026…).
      El número inicial de un lote oficial debe ser mayor que el último usado en CUALQUIER fuente: lotes de 04_LOTES
      (manifiesto y nombre de carpeta), Emitidos, registro de envíos, reservas vigentes, Excel oficial y archivos previos.
      Además, ningún número del rango puede estar en uso. Si una fuente obligatoria no se pudo leer, no se crea nada.
   2. Un envío del registro solo vale para el certificado que tiene el MISMO lote, número y documento del donante;
      además se valida el destinatario. Una fila de otro lote con el mismo número nunca marca a otro certificado.
   3. Estados de correo: ACEPTADO_MS (Microsoft aceptó el envío: HTTP 202), ENVIADO (copia hallada en Elementos
      enviados del buzón) y ENTREGA_CONFIRMADA (llegó el acuse de entrega). Las filas ENVIADO/REENVIADO anteriores a
      este cambio se anotaron al recibir el 202: se leen como «aceptado por Microsoft», no como verificadas. */
'use strict';

const NUM = { reservas: [], reservasLeidas: false, error: null };
const PROP_CERT = 'String {8f5e5c1a-2b7d-4c39-9a51-3d0c6f1b7e42} Name CreaCertificado';

const numDe = (s) => {
  s = limpiar(s);
  if (!s.startsWith(SERIE)) return null;
  const n = parseInt(s.slice(SERIE.length), 10);
  return Number.isFinite(n) && n > 0 ? n : null;
};
/* Rango del nombre de la carpeta: lote_AAAAMMDDhhmm_<desde>-<hasta> */
function rangoDeNombre(nombre) {
  const m = /^lote_(?!PRUEBA_)\d{12}_(\d+)-(\d+)$/.exec(nombre || '');
  return m ? { desde: +m[1], hasta: +m[2] } : null;
}
function parseReserva(nombreArchivo, texto) {
  const v = {}; for (const l of String(texto || '').split(/\r?\n/)) { const i = l.indexOf(':'); if (i > 0) v[l.slice(0, i).trim()] = l.slice(i + 1).trim(); }
  const desde = numDe(v.numero_inicial) || parseInt(nombreArchivo, 10);
  const cantidad = Math.max(1, parseInt(v.cantidad, 10) || 1);
  return { archivo: nombreArchivo, desde, cantidad, hasta: desde + cantidad - 1, por: v.reservado_por || '', fecha: v.fecha || '', lote: v.lote || '' };
}

/* Lee 04_LOTES/_reservas. Una reserva con su archivo <n>.liberada.txt deja de contar. */
async function leerReservas() {
  NUM.reservasLeidas = false;
  const hijos = await listar(`${RUTAS.lotes}/_reservas`);
  const liberadas = new Set(hijos.filter((h) => /\.liberada\.txt$/.test(h.name)).map((h) => h.name.replace(/\.liberada\.txt$/, '')));
  const out = [];
  for (const h of hijos) {
    const m = /^(\d+)\.txt$/.exec(h.name);
    if (!m || liberadas.has(m[1])) continue;
    const r = parseReserva(m[1], await decodificar(await descargar(h)));
    r.modificado = h.lastModifiedDateTime || '';
    out.push(r);
  }
  NUM.reservas = out;
  NUM.reservasLeidas = true;
  return out;
}

/* Una reserva sin lote, de más de 2 horas, se considera abandonada y no ocupa números. */
function reservaVigente(r, ahora = Date.now()) {
  const conLote = (M.lotes || []).some((l) => !l.prueba && rangoDeNombre(l.nombre) && rangoDeNombre(l.nombre).desde === r.desde);
  if (conLote) return true;
  const t = Date.parse(r.fecha || r.modificado || '');
  return !(t && ahora - t > 2 * 3600e3);
}

/* Todos los números ocupados, cada uno con su fuente. Devuelve intervalos {desde, hasta, fuente, ref}. */
function ocupados({ sinReservas = false } = {}) {
  const out = [];
  const add = (desde, hasta, fuente, ref) => { if (desde && hasta && hasta >= desde) out.push({ desde, hasta, fuente, ref }); };
  for (const l of (typeof M !== 'undefined' && M.lotes) || []) {
    if (l.prueba) continue;
    const r = rangoDeNombre(l.nombre); if (r) add(r.desde, r.hasta, 'lote en 04_LOTES', l.nombre);
    for (const f of l.filas) { const n = numDe(f.numero_certificado); if (n) add(n, n, 'manifiesto del lote', l.nombre); }
  }
  if (typeof M !== 'undefined' && M.emitidosNums) for (const s of M.emitidosNums) { const n = numDe(s); if (n) add(n, n, 'Emitidos', s); }
  if (typeof M !== 'undefined' && M.registro) for (const r of M.registro.todas) { if (r.estado === 'PRUEBA_ENVIADA') continue; const n = numDe(r.numero_certificado); if (n) add(n, n, 'registro de envíos', r.lote); }
  if (!sinReservas) for (const r of NUM.reservas) if (reservaVigente(r)) add(r.desde, r.hasta, 'reserva de numeración', `_reservas/${r.archivo}.txt (${r.por})`);
  if (S.oficial && !S.oficial.error && S.oficial.max) add(1, S.oficial.max, 'Excel oficial (REPORTE)', S.oficial.nombre || '');
  if (S.maxEmitido) add(S.maxEmitido, S.maxEmitido, 'archivos de certificados ya emitidos', '');
  for (const lista of S.previos.values()) for (const p of lista) { const n = numDe(p.num || p.numero || p); if (n) add(n, n, 'certificados previos', ''); }
  return out;
}
function ultimoUsado(opc) {
  let max = 0, fuente = '';
  for (const o of ocupados(opc)) if (o.hasta > max) { max = o.hasta; fuente = `${o.fuente}${o.ref ? ' · ' + o.ref : ''}`; }
  return { max, fuente, siguiente: max + 1 };
}
/* Fuentes obligatorias para emitir un lote oficial conectado a SharePoint. */
function fuentesIncompletas() {
  if (typeof M === 'undefined' || !M.token) return [];
  const f = [];
  if (!M.leido) f.push('la carpeta de SharePoint (lotes)');
  if (!M.registro) f.push('el registro de envíos');
  if (!M.emitidosNums) f.push('Emitidos');
  if (!NUM.reservasLeidas) f.push('las reservas de numeración');
  return f;
}
/* Problemas del rango [n, n+cantidad-1]. Lista vacía = se puede usar. */
/* opc.sinReservas: la pantalla no bloquea por reservas (pueden caducar); el control definitivo al crear sí las incluye. */
function problemasRango(n, cantidad, opc = {}) {
  if (!n) return ['Falta el número del primer certificado.'];
  const hasta = n + Math.max(1, cantidad) - 1;
  const p = [];
  const falta = fuentesIncompletas();
  if (falta.length) p.push(`No se pudo leer ${falta.join(', ')}: por seguridad no se crea ningún certificado oficial. Pulsa "Leer la carpeta otra vez".`);
  const u = ultimoUsado(opc);
  if (n <= u.max) p.push(`El N.º ${SERIE}${n} no es correlativo: el último número usado es el ${SERIE}${u.max} (${u.fuente}). Usa el ${u.siguiente}.`);
  const choques = ocupados(opc).filter((o) => o.desde <= hasta && o.hasta >= n);
  const vistos = new Set();
  for (const o of choques) {
    const k = o.fuente + o.ref; if (vistos.has(k)) continue; vistos.add(k);
    p.push(`Números ${Math.max(n, o.desde)}–${Math.min(hasta, o.hasta)} ya usados en ${o.fuente}${o.ref ? ` (${o.ref})` : ''}.`);
    if (vistos.size >= 4) break;
  }
  return p;
}

/* ------------------------------------------------------------ identidad de un envío */
const claveEnvio = (lote, numero, documento) => `${lote}|${limpiar(numero)}|${normDoc(documento)}`;
const RANGO_ESTADO = { ENTREGA_CONFIRMADA: 7, ENVIADO_VERIFICADO: 6, ACEPTADO_MS: 5, ENVIADO: 5, REENVIADO: 5, ENVIANDO: 3, ERROR: 2, PRUEBA_ENVIADA: 1 };
/* Las filas ENVIADO solo cuentan como verificadas si se anotaron con la evidencia de Elementos enviados. */
const estadoEfectivo = (r) => (r.estado === 'ENVIADO' && /^Verificado en Elementos enviados/.test(r.detalle || '') ? 'ENVIADO_VERIFICADO' : r.estado);
const ACEPTADOS = new Set(['ACEPTADO_MS', 'ENVIADO', 'REENVIADO', 'ENVIADO_VERIFICADO', 'ENTREGA_CONFIRMADA']);
const esAceptado = (r) => !!r && ACEPTADOS.has(estadoEfectivo(r));

function indexarRegistro(filas) {
  const porClave = new Map();
  for (const reg of filas) {
    const k = claveEnvio(reg.lote, reg.numero_certificado, reg.documento);
    const previo = porClave.get(k);
    if (!previo || (RANGO_ESTADO[estadoEfectivo(reg)] || 0) >= (RANGO_ESTADO[estadoEfectivo(previo)] || 0)) porClave.set(k, reg);
  }
  return porClave;
}
const normCorreo = (c) => limpiar(c).toLowerCase();
/* El destinatario anotado debe ser el del manifiesto (o, si el manifiesto no traía correo, el completado al enviar).
   Un reenvío a un correo corregido es válido. */
function destinatarioValido(r, f) {
  if (!r || !r.correo) return true;
  const man = normCorreo(f.correo_manifiesto != null ? f.correo_manifiesto : f.correo);
  if (!man) return true;
  return normCorreo(r.correo) === man || r.estado === 'REENVIADO' || /^(reenv[ií]o|correo corregido)/i.test(r.detalle || '');
}
/* Estado de envío de UN certificado de UN lote. */
function envioDe(lote, f) {
  const r = typeof M !== 'undefined' && M.registro && M.registro.porClave ? M.registro.porClave.get(claveEnvio(lote.nombre, f.numero_certificado, f.documento)) || null : null;
  let estado = 'pendiente';
  if (r && esAceptado(r)) estado = destinatarioValido(r, f) ? ({ ENTREGA_CONFIRMADA: 'entregado', ENVIADO_VERIFICADO: 'enviado' }[estadoEfectivo(r)] || 'aceptado') : 'revisar';
  else if (lote.confirmados && lote.confirmados.has(archivoConfirmacion(f.numero_certificado))) estado = 'aceptado';
  else if (r && r.estado === 'ENVIANDO') estado = 'duda';
  else if (r && r.estado === 'ERROR') estado = 'error';
  return { r, estado };
}
const ENVIADO_ALGUNO = new Set(['aceptado', 'enviado', 'entregado']);

/* ------------------------------------------------------------ verificación de envíos (evidencia) */
/* Busca en Elementos enviados del buzón la copia de cada correo aceptado (propiedad CreaCertificado = lote|número|doc)
   y, si existe, anota ENVIADO con el id del mensaje. Si hay acuse de entrega en la Bandeja de entrada, anota
   ENTREGA_CONFIRMADA. No envía nada; sin evidencia, el estado no cambia. */
async function verificarEnvios(nombreLote) {
  const lote = M.lotes.find((l) => l.nombre === nombreLote);
  await abrirRegistro();
  const buzon = encodeURIComponent(M.cfg.buzon);
  const t = { enviados: 0, entregados: 0, sinEvidencia: 0 };
  for (const f of lote.filas) {
    const e = envioDe(lote, f);
    if (!['aceptado', 'enviado'].includes(e.estado) || !e.r) continue;
    const valor = claveEnvio(lote.nombre, f.numero_certificado, f.documento);
    const base = { fecha_registro: new Date().toISOString(), lote: lote.nombre, numero_certificado: f.numero_certificado, documento: f.documento, nombre: f.nombre, correo: e.r.correo, monto_total: f.monto_total, archivo: f.archivo };
    if (e.estado === 'aceptado') {
      const filtro = `singleValueExtendedProperties/Any(ep: ep/id eq '${PROP_CERT}' and ep/value eq '${valor.replace(/'/g, "''")}')`;
      const j = await graph('GET', `/users/${buzon}/mailFolders/SentItems/messages?$filter=${encodeURIComponent(filtro)}&$select=id,internetMessageId,sentDateTime,subject,toRecipients&$top=5`);
      const msg = (j.value || []).find((m) => (m.toRecipients || []).some((x) => normCorreo(x.emailAddress && x.emailAddress.address) === normCorreo(e.r.correo)));
      if (!msg) { t.sinEvidencia++; continue; }
      await registrar({ ...base, estado: 'ENVIADO', fecha_envio: msg.sentDateTime || '', detalle: `Verificado en Elementos enviados: ${msg.internetMessageId || msg.id}` });
      t.enviados++;
      e.msg = msg;
    }
    if (M.cfg.acuseEntrega) {
      const desde = (e.msg && e.msg.sentDateTime) || e.r.fecha_envio || e.r.fecha_registro;
      const q = `receivedDateTime ge ${new Date(desde).toISOString()}`;
      const j = await graph('GET', `/users/${buzon}/mailFolders/Inbox/messages?$filter=${encodeURIComponent(q)}&$select=id,subject,receivedDateTime,internetMessageId&$top=50`);
      const asunto = asuntoCorreo(f, false);
      const acuse = (j.value || []).find((m) => /^(Entregado|Delivered)\s*:/i.test(m.subject || '') && (m.subject || '').includes(asunto));
      if (acuse) { await registrar({ ...base, estado: 'ENTREGA_CONFIRMADA', fecha_envio: acuse.receivedDateTime || '', detalle: `Acuse de entrega: ${acuse.internetMessageId || acuse.id}` }); t.entregados++; }
    }
  }
  await abrirRegistro();
  return t;
}

/* ------------------------------------------------------------ regularización de un lote con números duplicados */
const MARCA_INCIDENTE = 'INCIDENTE_NUMERACION.txt';
/* Deja constancia en la carpeta del lote (archivo nuevo; no se cambia ni borra nada). El lote deja de poder enviarse;
   sus PDF, manifiesto y sustento se conservan. */
async function marcarNumeracionDuplicada(nombreLote, motivo) {
  const lote = M.lotes.find((l) => l.nombre === nombreLote);
  if (!lote) throw new Error('No existe el lote ' + nombreLote);
  const choques = lote.filas.map((f) => ({ f, otros: M.lotes.filter((o) => o !== lote && !o.prueba && !o.incidente && o.filas.some((x) => x.numero_certificado === f.numero_certificado)) })).filter((c) => c.otros.length);
  if (!choques.length) throw new Error('Este lote no tiene números repetidos en otro lote: no se marca.');
  const texto = [`incidente: numeración duplicada`, `lote: ${lote.nombre}`, `marcado_por: ${M.yo ? (M.yo.mail || M.yo.userPrincipalName) : ''}`, `fecha: ${new Date().toISOString()}`, `motivo: ${motivo || ''}`, '',
    'numero_certificado;documento_en_este_lote;lote_que_ya_usaba_el_numero', ...choques.map((c) => `${c.f.numero_certificado};${c.f.documento};${c.otros.map((o) => o.nombre).join(' ')}`)].join('\r\n');
  await subir(`${lote.rel}/${MARCA_INCIDENTE}`, new TextEncoder().encode(texto), false);
  return choques.length;
}

/* Vuelve a emitir, con números nuevos y correlativos, los certificados de un lote marcado. Conserva donante, montos,
   período, fecha de emisión y sustento (las mismas filas de pago, con el número nuevo); el lote original no se toca.
   Solo genera si los montos actuales coinciden con los del certificado original. */
/* avance(texto): muestra el progreso. Entre un PDF y otro se cede el control al navegador para que la página no se congele. */
async function reemitirLote(nombreLote, avance = () => {}) {
  const viejo = M.lotes.find((l) => l.nombre === nombreLote);
  if (!viejo || !viejo.incidente) throw new Error('Primero marca el lote como «numeración duplicada».');
  if (M.lotes.some((l) => l.reemplazaA === viejo.nombre)) throw new Error('Este lote ya se volvió a emitir.');
  const periodos = new Set(viejo.filas.map((f) => `${f.periodo_desde}|${f.periodo_hasta}`));
  if (periodos.size !== 1) throw new Error('El lote mezcla períodos: reemítelo por partes.');
  const [pd, ph] = [...periodos][0].split('|');
  const P = params();
  if (!P.desde || !P.hasta || fechaIso(P.desde) !== pd || fechaIso(P.hasta) !== ph) throw new Error(`Cambia el período del paso 3 a ${pd} – ${ph} (el de los certificados originales) y vuelve a intentarlo.`);
  if (!S.donantes.length) consolidar();
  const items = [];
  for (const f of viejo.filas) {
    const d = S.donantes.find((x) => x.doc === normDoc(f.documento));
    if (!d) throw new Error(`${f.numero_certificado}: no se encontraron los pagos del donante en los reportes cargados. No se creó nada.`);
    if (Math.abs(d.total - Number(f.monto_total)) > 0.005) throw new Error(`${f.numero_certificado}: el monto cambió (${f.monto_total} → ${d.total.toFixed(2)}). Revisar con Contabilidad. No se creó nada.`);
    items.push({ f, d });
  }
  await actualizarNumeracion();
  const n = ultimoUsado().siguiente;
  const prob = problemasRango(n, items.length);
  if (prob.length) throw new Error(prob.join(' '));
  await reservarNumero(n, items.length);
  const sustentoViejo = [];
  const sv = viejo.sustentoItem ? await decodificar(await descargar(viejo.sustentoItem)) : '';
  let cab = null;
  recorrerCSV(sv, (r) => { if (!cab) { cab = r; return; } if (r.some((x) => limpiar(x))) sustentoViejo.push(r); });
  const mapa = new Map(items.map((it, k) => [it.f.numero_certificado, SERIE + (n + k)]));
  const plant = { personas: await plantillaDe('personas'), empresas: S.plantillas.empresas ? await plantillaDe('empresas') : null };
  const manifiesto = [['numero_certificado', 'tipo', 'documento', 'nombre', 'correo', 'periodo_desde', 'periodo_hasta', 'cantidad_pagos', 'monto_total', 'moneda', 'archivo', 'fecha_emision', 'plataformas', 'reemplaza_a', 'lote_original']];
  const reporte = []; const pdfs = [];
  const pausa = () => new Promise((ok) => setTimeout(ok, 0));
  for (const [k, { f, d }] of items.entries()) {
    avance(`Generando PDF ${k + 1} de ${items.length}… no cierres esta pestaña`); await pausa();
    const num = mapa.get(f.numero_certificado);
    const Pf = params(); Pf.emision = fecha(f.fecha_emision) || Pf.emision;
    const archivo = `CERTIFICADO DE DONACIÓN - ${num} - ${d.doc}.pdf`;
    pdfs.push({ archivo, bytes: await pdfCertificado(d, num, Pf, plant[d.tipo], false) });
    manifiesto.push([num, f.tipo, f.documento, f.nombre, f.correo_manifiesto != null ? f.correo_manifiesto : f.correo, f.periodo_desde, f.periodo_hasta, f.cantidad_pagos, f.monto_total, f.moneda || 'PEN', archivo, f.fecha_emision, f.plataformas, f.numero_certificado, viejo.nombre]);
    const fila = [d.tipo === 'empresas' ? 'Donación EMPRESAS' : 'Donación PERSONAS', num, Pf.inmobiliaria, d.nombre, d.doc, d.tipo === 'empresas' ? d.direccion : '-'];
    for (let j = 0; j < MAX_LINEAS; j++) { const l = d.lineas[j]; fila.push(l ? mesesTexto(l.meses, l.anio, Pf.concepto, S.metric, LAYOUT[d.tipo].size, LAYOUT[d.tipo].filas.descMaxW) : '', l ? l.cantidad : '', l ? l.valor.toFixed(2) : ''); }
    fila.push('SOLES', d.total.toFixed(2), Pf.ciudad, ftexto(Pf.emision));
    reporte.push(fila);
  }
  const sustento = [cab || ['numero_certificado', 'documento', 'plataforma', 'id_pago', 'fecha_pago', 'monto', 'estado_original', 'archivo_origen'], ...sustentoViejo.map((r) => [mapa.get(limpiar(r[0])) || r[0], ...r.slice(1)])];
  const marca = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
  const nombre = `lote_${marca}_${n}-${n + items.length - 1}`;
  const rel = `${RUTAS.lotes}/${nombre}`;
  const equivalencias = [['numero_anterior_duplicado', 'numero_nuevo', 'documento', 'lote_original'], ...items.map(({ f }) => [f.numero_certificado, mapa.get(f.numero_certificado), f.documento, viejo.nombre])];
  const control = {
    'manifiesto_envio.csv': csv(manifiesto),
    'sustento_pagos.csv': csv(sustento),
    'filas_para_REPORTE.txt': '﻿' + reporte.map((f) => f.join('\t')).join('\r\n'),
    'REEMISION.csv': csv(equivalencias),
    'LEEME.txt': `Reemisión del ${new Date().toLocaleString('es-PE')} por numeración duplicada.\r\nReemplaza al lote ${viejo.nombre} (se conserva sin cambios).\r\nNúmeros nuevos: ${SERIE}${n} a ${SERIE}${n + items.length - 1}.\r\nEquivalencias en REEMISION.csv.\r\n`,
  };
  for (const [nom, txt] of Object.entries(control)) await subir(`${rel}/${nom}`, new TextEncoder().encode(txt));
  for (const [k, p] of pdfs.entries()) { avance(`Guardando PDF ${k + 1} de ${pdfs.length} en SharePoint… no cierres esta pestaña`); await subir(`${rel}/certificados/${p.archivo}`, p.bytes); }
  avance('Anotando en Emitidos…');
  await anotarEmitidos({ reporte, nombreLote: nombre });
  await subir(`${RUTAS.control}/incidentes/reemision_${nombre}.csv`, new TextEncoder().encode(csv(equivalencias)), false);
  await leerLotes(); await leerEmitidos();
  return { nombre, desde: n, hasta: n + items.length - 1, cantidad: items.length };
}

/* Relee todas las fuentes de numeración (antes de crear o reemitir). */
async function actualizarNumeracion() {
  await leerLotes();
  await abrirRegistro();
  await leerEmitidos();
  await leerReservas();
}

/* Marca cada correo con su identidad (lote|número|documento) para poder hallarlo después en Elementos enviados.
   El acuse de entrega solo se pide si está activado en la configuración (acuseEntrega). */
function marcaCorreo(lote, f) {
  return {
    singleValueExtendedProperties: [{ id: PROP_CERT, value: claveEnvio(lote.nombre, f.numero_certificado, f.documento) }],
    ...(M.cfg.acuseEntrega ? { isDeliveryReceiptRequested: true } : {}),
  };
}
