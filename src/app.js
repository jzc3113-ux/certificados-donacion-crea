/* Certificados de donación Crea+ — app local (todo se procesa en este navegador). */
'use strict';
const { PDFDocument, StandardFonts, rgb, degrees } = PDFLib;

/* ------------------------------------------------------------------ constantes */
const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
  'septiembre', 'octubre', 'noviembre', 'diciembre'];
const MESES_CORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'set', 'oct', 'nov', 'dic'];
const SERIE = '002-000021,';
const SERIE_PRUEBA = 'PRUEBA-';
const PAGE_W = 595.304, PAGE_H = 841.89;
const MAX_LINEAS = 8;

/* Posiciones medidas sobre la plantilla oficial (puntos PDF, origen abajo-izquierda). */
const LAYOUT = {
  personas: {
    size: 9.41, numero: { x: 439.2, y: 604.66 }, nombre: { x: 154.2, y: 456.38, maxW: 365 },
    doc: { x: 154.2, y: 432.45 },
    filas: { ys: [392.72, 374.42, 356.11, 337.81, 319.5, 301.19, 282.89, 264.58], cantCx: 107.5, descX: 154.2, descMaxW: 280, valorRx: 521.2, monedaX: 447.8 },
    total: { rx: 521.0, y: 236.55, size: 9.91 }, ciudad: { x: 69.7, y: 161.76 }, fecha: { x: 101.0, y: 161.76 },
  },
  empresas: {
    size: 9.21, numero: { x: 435.2, y: 612.81 }, nombre: { x: 165.7, y: 467.66, maxW: 345 },
    doc: { x: 165.7, y: 444.24 }, direccion: { x: 165.7, y: 421.19, size: 8.29, maxW: 345 },
    filas: { ys: [381.99, 357.16, 339.25, 321.33, 303.42, 285.5, 267.58, 249.67], cantCx: 115.9, descX: 165.7, descMaxW: 270, valorRx: 515.3, monedaX: 443.5 },
    total: { rx: 515.2, y: 222.21, size: 9.6 }, ciudad: { x: 69.7, y: 149.03 }, fecha: { x: 109.9, y: 149.03 },
  },
};

/* ------------------------------------------------------------------ estado */
const S = {
  archivos: [],          // {nombre, tipo, filas, exitosos, mensaje}
  pagos: new Map(),      // id -> pago (todos los estados)
  duplicados: 0,
  base: new Map(),       // doc -> {nombres:Set, correos:Set}
  basePorCorreo: new Map(),
  emitidos: new Map(),   // "doc|ejercicio" -> número (lotes oficiales de esta app: bloquean SOLO ese ejercicio)
  previos: new Map(),    // doc -> [{num, anio}] (certificados del Excel oficial u otros registros: solo informan)
  maxEmitido: 0,
  donantes: [],          // resultado de la consolidación
  sinDoc: [],            // pagos exitosos sin documento
  plantillas: { personas: null, empresas: null }, // Uint8Array
  muestrasVistas: new Set(),
  metric: null,          // fuente para medir textos
  pagina: 0,
  version: 0,            // sube cada vez que se releen las fuentes (invalida cálculos guardados)
  cambiosEstado: [],     // misma transacción con estados distintos en reportes distintos
  suscripciones: 0,      // filas de reportes de suscripciones (no son pagos)
  afiliaciones: new Map(), // doc -> Map(plataforma|id de suscripción -> último estado {estado, f, archivo, orden}) (no son pagos)
  docCorregido: new Map(), // documento mal escrito en los reportes -> documento correcto (CORREGIR_DOC en Correcciones_Manuales)
  excluidos: new Map(),  // id de pago -> corrección que lo excluye (p. ej. pago repetido entre plataformas)
  noDuplicado: new Set(),// pares "idA|idB" confirmados como pagos distintos
  asignados: new Map(),  // id de pago sin DNI -> DNI asignado a mano (verificado)
  correcciones: new Map(), // doc -> {campo: {valor, fuente, responsable, fecha}} (Correcciones_Manuales.xlsx)
  locales: [],           // archivos cargados a mano (para releerlos si se reinicia)
};

/* ------------------------------------------------------------------ utilidades */
const $ = (s) => document.querySelector(s);
const limpiar = (v) => String(v == null ? '' : v).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
const sinTildes = (s) => limpiar(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const importe = (n) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const soles = (n) => 'S/ ' + importe(n);
const correoValido = (c) => /^[^\s@,;]+@[^\s@,;]+\.[a-z]{2,}$/i.test(c);

function numero(v) {
  let s = limpiar(v).replace(/[^\d.,-]/g, '');
  if (!s) return NaN;
  if (s.includes(',') && s.includes('.')) s = s.replace(/,/g, '');
  else if (s.includes(',')) s = /,\d{1,2}$/.test(s) ? s.replace(',', '.') : s.replace(/,/g, '');
  return parseFloat(s);
}

function normDoc(v) {
  let d = limpiar(v).replace(/[^0-9]/g, '');
  if (d.length === 7) d = '0' + d;
  return d;
}

/* Fecha → {y,m,d}. Acepta dd/mm/yyyy, yyyy-mm-dd (con hora) y número serial de Excel. */
function fecha(v) {
  const s = limpiar(v);
  if (!s) return null;
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return { y: +m[3], m: +m[2], d: +m[1] };
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return { y: +m[1], m: +m[2], d: +m[3] };
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const dt = new Date(Date.UTC(1899, 11, 30) + Math.floor(+s) * 86400000);
    return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
  }
  return null;
}
const fkey = (f) => f ? f.y * 10000 + f.m * 100 + f.d : 0;
const claveEm = (doc, anio) => `${doc}|${anio}`;
const ejercicioActual = () => { const f = fecha($('#p-desde').value); return f ? f.y : new Date().getFullYear(); };
const anioDe = (v) => { const f = fecha(v); if (f) return f.y; const m = /(19|20)\d\d/.exec(limpiar(v)); return m ? +m[0] : 0; };
function agregarPrevio(doc, num, anio) { const l = S.previos.get(doc) || []; if (!l.some((x) => x.num === num)) l.push({ num, anio }); S.previos.set(doc, l); }
const seleccionados = () => S.donantes.filter((d) => d.sel && d.estado === 'LISTO');
const ftexto = (f) => `${f.d} de ${MESES[f.m - 1]} de ${f.y}`;

function aviso(texto, tipo = 'info') {
  const el = document.createElement('div');
  el.className = 'aviso ' + tipo;
  el.textContent = texto;
  const caja = $('#avisos');
  caja.prepend(el);
  while (caja.children.length > 4) caja.lastChild.remove();
  if (tipo !== 'error') setTimeout(() => el.remove(), 9000);
}

/* ------------------------------------------------------------------ lectura CSV / XLSX */
async function decodificar(buf) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf).replace(/^﻿/, ''); }
  catch (e) { return new TextDecoder('windows-1252').decode(buf); }
}

function separador(linea) {
  const c = { ',': 0, ';': 0, '\t': 0 };
  let q = false;
  for (const ch of linea) { if (ch === '"') q = !q; else if (!q && ch in c) c[ch]++; }
  return Object.entries(c).sort((a, b) => b[1] - a[1])[0][0];
}

/* Recorre el CSV fila por fila sin guardar todo en memoria. */
function recorrerCSV(texto, alFila) {
  const nl = texto.indexOf('\n');
  const sep = separador(nl > 0 ? texto.slice(0, nl) : texto);
  let fila = [], campo = '', q = false, i = 0;
  const n = texto.length;
  while (i < n) {
    const ch = texto[i];
    if (q) {
      if (ch === '"') { if (texto[i + 1] === '"') { campo += '"'; i++; } else q = false; }
      else campo += ch;
    } else if (ch === '"') q = true;
    else if (ch === sep) { fila.push(campo); campo = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && texto[i + 1] === '\n') i++;
      fila.push(campo); campo = '';
      if (fila.length > 1 || fila[0] !== '') alFila(fila);
      fila = [];
    } else campo += ch;
    i++;
  }
  if (campo !== '' || fila.length) { fila.push(campo); alFila(fila); }
}

async function leerXLSX(buf) {
  const zip = await JSZip.loadAsync(buf);
  const parser = new DOMParser();
  const xml = async (p) => { const f = zip.file(p); return f ? parser.parseFromString(await f.async('string'), 'application/xml') : null; };
  const compartidas = [];
  const ss = await xml('xl/sharedStrings.xml');
  if (ss) for (const si of ss.getElementsByTagName('si')) {
    let t = ''; for (const x of si.getElementsByTagName('t')) t += x.textContent; compartidas.push(t);
  }
  const wb = await xml('xl/workbook.xml');
  const rels = await xml('xl/_rels/workbook.xml.rels');
  const destino = {};
  for (const r of rels.getElementsByTagName('Relationship')) destino[r.getAttribute('Id')] = r.getAttribute('Target');
  const hojas = [];
  for (const sh of wb.getElementsByTagName('sheet')) {
    const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    let ruta = destino[rid] || '';
    ruta = ruta.startsWith('/') ? ruta.slice(1) : 'xl/' + ruta.replace(/^\.\//, '');
    const doc = await xml(ruta);
    if (!doc) continue;
    const filas = [];
    for (const row of doc.getElementsByTagName('row')) {
      const f = [];
      for (const c of row.getElementsByTagName('c')) {
        const ref = c.getAttribute('r') || '';
        const letras = ref.replace(/\d+/g, '');
        let col = 0; for (const L of letras) col = col * 26 + (L.charCodeAt(0) - 64); col -= 1;
        const t = c.getAttribute('t');
        let v = '';
        if (t === 'inlineStr') { for (const x of c.getElementsByTagName('t')) v += x.textContent; }
        else {
          const ve = c.getElementsByTagName('v')[0];
          v = ve ? ve.textContent : '';
          if (t === 's') v = compartidas[+v] || '';
        }
        f[col < 0 ? f.length : col] = v;
      }
      for (let k = 0; k < f.length; k++) if (f[k] === undefined) f[k] = '';
      filas.push(f);
    }
    hojas.push({ nombre: sh.getAttribute('name'), filas });
  }
  return hojas;
}

/* ------------------------------------------------------------------ reconocimiento de formatos */
const FIRMAS = {
  NIUBIZ: ['id.transaccion', 'estado cargo', 'importe cargo', 'num. iden. beneficiario'],
  AFRUS: ['id', 'status', 'amount', 'identification'],
  MC: ['numero recibo', 'estado transaccion', 'accion', 'importe cargo'],
};

function indice(cab) {
  const ix = {};
  cab.forEach((c, i) => { const k = sinTildes(c); if (k && !(k in ix)) ix[k] = i; });
  return ix;
}

function reconocer(cab) {
  const ix = indice(cab);
  for (const [tipo, cols] of Object.entries(FIRMAS)) if (cols.every((c) => c in ix)) return { tipo, ix };
  if ('numero_certificado' in ix && ('documento' in ix || 'dni' in ix)) return { tipo: 'REGISTRO', ix };
  const claves = Object.keys(ix);
  if (claves.some((k) => /afiliac|suscrip|subscription/.test(k)) && claves.some((k) => /frecuen|frequency|interval|periodicidad|proximo|next/.test(k))) return { tipo: 'SUSCRIPCIONES', ix };
  const doc = claves.find((k) => /^(dni|dni\/ruc|ruc|documento|nro\.? ?documento|n° documento|numero de documento|identificacion|doc|dni_ruc|dni o ruc)$/.test(k) || /^dni\b/.test(k));
  const correo = claves.find((k) => /(correo|e-?mail|mail)/.test(k));
  if (doc && correo) {
    const nombre = claves.find((k) => /^(nombre completo|nombre_completo|nombres y apellidos|nombre|nombres|razon social|senor\(es\)\/razon social)$/.test(k));
    const ape = claves.find((k) => /^(apellidos?|apellido paterno)$/.test(k));
    return { tipo: 'BASE', ix, cols: { doc: ix[doc], correo: ix[correo], nombre: nombre != null ? ix[nombre] : null, ape: ape != null ? ix[ape] : null } };
  }
  return null;
}

/* ------------------------------------------------------------------ normalización por plataforma */
function agregarPago(p) {
  const prev = S.pagos.get(p.id);
  if (!prev) { S.pagos.set(p.id, p); return true; }
  S.duplicados++;
  // La misma transacción aparece en dos reportes: vale el estado del reporte más reciente.
  const nuevo = (p.orden || 0) >= (prev.orden || 0) ? p : prev, viejo = nuevo === p ? prev : p;
  if (viejo.ok !== nuevo.ok || viejo.estado !== nuevo.estado) {
    S.cambiosEstado.push({ id: p.id, plataforma: p.plataforma, doc: nuevo.doc || viejo.doc, monto: nuevo.monto, f: nuevo.f || viejo.f,
      antes: viejo.estado, despues: nuevo.estado, okAntes: viejo.ok, ok: nuevo.ok, archivoAntes: viejo.archivo, archivo: nuevo.archivo });
  }
  S.pagos.set(p.id, nuevo);
  return false;
}

/* Reportes de suscripciones (afiliaciones): tienen documento y estado, pero no son cobros; nunca suman montos.
   Para el filtro «Donantes desafiliados» se guarda cada suscripción por separado (plataforma + id de suscripción,
   nunca solo el DNI) con su estado más reciente. Una fila sin id de suscripción queda como registro aparte. */
function plataformaDeTexto(t) {
  const s = sinTildes(t);
  return /niubiz/.test(s) ? 'Niubiz' : /afrus/.test(s) ? 'AFRUS' : /\bmc\b|izipay|mc ?procesos/.test(s) ? 'MC Procesos' : '';
}
// Fecha del estado (cancelación, baja, actualización). La fecha de creación de la suscripción no sirve.
function fechaEstado(ix, r) {
  for (const k of Object.keys(ix)) if (/cancel|baja|desafili|updated|modific|fecha.*estado|status.*(date|at)$/.test(k)) { const f = fecha(r[ix[k]]); if (f) return f; }
  return null;
}
// Más reciente: la fecha del estado; si empatan o falta, el archivo más reciente; al final, el orden de lectura.
function masReciente(a, b) {
  const fa = a.f ? fkey(a.f) : -1, fb = b.f ? fkey(b.f) : -1;
  if (fa !== fb) return fa > fb;
  if ((a.orden || 0) !== (b.orden || 0)) return (a.orden || 0) > (b.orden || 0);
  return a.seq > b.seq;
}
function anotarAfiliacion(doc, a) {
  doc = normDoc(doc); const estado = limpiar(a.estado).toUpperCase(); const sub = limpiar(a.sub);
  if (!doc || !estado) return;
  S.afilSeq = (S.afilSeq || 0) + 1;
  const rec = { ...a, sub, estado, seq: S.afilSeq, sinId: !sub };
  const clave = sub ? `${a.plataforma}|${sub}` : `${a.plataforma}|sin-id|${S.afilSeq}`;
  const m = S.afiliaciones.get(doc) || new Map(); const prev = m.get(clave);
  if (!prev || masReciente(rec, prev)) m.set(clave, rec);
  S.afiliaciones.set(doc, m);
}
const ESTADO_COBRO = /^(SUCCEEDED|FAILED|REFUNDED|PENDING|DECLINED|ERROR|CHARGEBACK|AUTORIZADO|DENEGADO|RECHAZADO|EXTORNADO|ANULADO|DEPOSIT)/i;
const ESTADO_SUSCRIPCION = /^(ACTIVE|ACTIVO|ACTIVA|INACTIVE|INACTIVO|INACTIVA|PAUSED|PAUSADO|PAUSADA|CANCELED|CANCELLED|CANCELADO|CANCELADA|SUSPENDIDO|SUSPENDIDA|DESAFILIADO|AFILIADO|EXPIRED|VENCIDO)$/i;
function esReporteSuscripciones(pagos) {
  if (!pagos.length) return false;
  // Reporte de suscripciones de AFRUS: todas las filas son de tipo «Subscription» y sus estados son de suscripción
  // (activa, cancelada) o FAILED (último cobro rechazado). Si hubiera algún cobro exitoso o reembolsado, es un reporte de cobros.
  if (pagos.every((p) => p.suscripcion) && pagos.every((p) => ESTADO_SUSCRIPCION.test(p.estado) || p.estado === 'FAILED') &&
      pagos.some((p) => ESTADO_SUSCRIPCION.test(p.estado))) return true;
  if (pagos.some((p) => ESTADO_COBRO.test(p.estado))) return false;
  return pagos.filter((p) => ESTADO_SUSCRIPCION.test(p.estado)).length >= pagos.length * 0.8;
}

function nombreMC(v) {
  const s = limpiar(v);
  if (!s.includes(',')) return s;
  const [ap, no] = s.split(',');
  return limpiar(no + ' ' + ap);
}

function procesarFila(tipo, ix, r, archivo) {
  const g = (k) => limpiar(r[ix[k]]);
  if (tipo === 'NIUBIZ') {
    const estado = g('estado cargo').toUpperCase();
    const doc = normDoc(g('num. iden. beneficiario'));
    const f = fecha(g('fecha proceso pago')) || fecha(g('fecha estimada pago'));
    const idt = g('id.transaccion'), aut = g('cod.autorizacion');
    const ok = estado === 'AUTORIZADO' && !!aut;
    // Algunos CSV contienen la secuencia UTF-8 de la Ñ interpretada como Latin-1 o Windows-1252.
    const nombre = (g('nom. beneficiario') || g('nom. tarjeta habiente'))
      .replace(/Ã[\u0091‘]/g, 'Ñ').replace(/Ã±/g, 'ñ');
    const id = 'NIUBIZ:' + (idt || ['SIN-ID', g('nro. lote'), doc, g('fecha proceso pago'), g('nro. reintento'), g('importe cargo'), aut].join('|'));
    // «Fecha Desafiliación» llena = Niubiz registró la baja de esa afiliación (confirmada). «Fecha Suspensión» NO es baja.
    const fDesaf = fecha(g('fecha desafiliacion'));
    const afil = g('fecha afiliacion') || g('num. token') || '';
    return { id, plataforma: 'Niubiz', ok, estado, doc, f, monto: numero(g('importe cargo')), nombre, correo: '', archivo, fDesaf, afil };
  }
  if (tipo === 'AFRUS') {
    const estado = g('status').toUpperCase();
    const f = fecha(g('created_at_utc_x_usuario')) || fecha(g('created_at')) ||
      (ix.year != null ? { y: +g('year'), m: +g('month'), d: +g('day') } : null);
    const moneda = sinTildes(g('currency'));
    return {
      id: 'AFRUS:' + g('id'), plataforma: 'AFRUS', ok: estado === 'SUCCEEDED' && (!moneda || moneda.includes('sol')), estado,
      doc: normDoc(g('identification')), f, monto: numero(g('amount')),
      nombre: limpiar(g('first_name') + ' ' + g('last_name')), correo: g('email').toLowerCase(), campana: g('campaign'), archivo,
      suscripcion: /^subscription$/i.test(g('type')),
    };
  }
  if (tipo === 'MC') {
    const estado = g('estado transaccion');
    const accion = g('accion');
    const ok = accion.toLowerCase() === 'aprobado' && estado.toLowerCase().startsWith('deposit');
    const cs = normDoc(g('codigo servicio'));
    return {
      id: 'MC:' + g('numero recibo'), plataforma: 'MC Procesos', ok, estado: estado + ' / ' + accion,
      doc: /^\d{8}$/.test(cs) ? cs : '', f: fecha(g('fecha deposito')) || fecha(g('fecha autorizacion')),
      monto: numero(g('importe cargo')), nombre: nombreMC(g('tarjetahabiente') || g('usuario')), correo: '', archivo,
    };
  }
  return null;
}

async function cargarArchivo(file) {
  const buf = await file.arrayBuffer();
  const esXlsx = /\.xls[xm]$/i.test(file.name);
  const info = { nombre: file.name, tipo: '?', filas: 0, exitosos: 0, mensaje: '' };
  const tratarTabla = (cabecera, recorrer) => {
    const rec = reconocer(cabecera);
    if (!rec) return false;
    info.tipo = rec.tipo;
    if (rec.tipo === 'BASE') {
      recorrer((r) => {
        const doc = normDoc(r[rec.cols.doc]);
        if (!doc) return;
        info.filas++;
        const e = S.base.get(doc) || { nombres: new Set(), correos: new Set() };
        let nom = rec.cols.nombre != null ? limpiar(r[rec.cols.nombre]) : '';
        if (rec.cols.ape != null) nom = limpiar(nom + ' ' + limpiar(r[rec.cols.ape]));
        if (nom) e.nombres.add(nom);
        for (const c of limpiar(r[rec.cols.correo]).toLowerCase().split(/[;,\s]+/)) if (c) {
          e.correos.add(c);
          const l = S.basePorCorreo.get(c) || new Set(); l.add(doc); S.basePorCorreo.set(c, l);
        }
        S.base.set(doc, e);
      });
      return true;
    }
    if (rec.tipo === 'REGISTRO') {
      const kdoc = 'documento' in rec.ix ? 'documento' : 'dni';
      const esLote = 'correo' in rec.ix && 'archivo' in rec.ix; // manifiesto generado por esta app
      info.tipo = esLote ? 'REGISTRO' : 'PREVIOS';
      recorrer((r) => {
        const num = limpiar(r[rec.ix.numero_certificado]); const doc = normDoc(r[rec.ix[kdoc]]);
        if (!num || !doc || num.startsWith(SERIE_PRUEBA)) return;
        info.filas++;
        const anio = 'periodo_desde' in rec.ix ? anioDe(r[rec.ix.periodo_desde]) : 0;
        if (esLote && anio) S.emitidos.set(claveEm(doc, anio), num);
        else agregarPrevio(doc, num, anio);
        if (num.startsWith(SERIE)) { const n = parseInt(num.slice(SERIE.length), 10); if (n > S.maxEmitido) S.maxEmitido = n; }
      });
      return true;
    }
    if (rec.tipo === 'SUSCRIPCIONES') {
      const ks = Object.keys(rec.ix);
      const kDoc = ks.find((k) => /^(dni|ruc|documento|identification|identificacion|nro\.? ?documento|numero de documento|dni\/ruc|dni_ruc)$/.test(k));
      const kEst = ks.find((k) => /^(estado|status|estado de (la )?(afiliacion|suscripcion))$/.test(k));
      const kId = ks.find((k) => /^(id|id[ _]?(de )?(la )?(suscripcion|afiliacion)|subscription[ _]?id|codigo de afiliacion)$/.test(k));
      const kPlat = ks.find((k) => /^(plataforma|platform|pasarela|aplicativo)$/.test(k));
      recorrer((r) => {
        if (!r.some((x) => limpiar(x))) return;
        info.filas++;
        if (kDoc && kEst) anotarAfiliacion(r[rec.ix[kDoc]], { plataforma: (kPlat && plataformaDeTexto(r[rec.ix[kPlat]])) || plataformaDeTexto(file.name) || 'Desconocida',
          sub: kId ? r[rec.ix[kId]] : '', estado: r[rec.ix[kEst]], f: fechaEstado(rec.ix, r), archivo: file.name, orden: file.orden || 0 });
      });
      S.suscripciones += info.filas;
      info.mensaje = 'Reporte de suscripciones o afiliaciones: no son cobros, no se usa para montos.';
      return true;
    }
    const tmp = [], filasTmp = [];
    recorrer((r) => {
      const p = procesarFila(rec.tipo, rec.ix, r, file.name);
      if (!p || !p.id || /:$/.test(p.id)) return;
      p.orden = file.orden || 0;
      tmp.push(p); filasTmp.push(r);
    });
    if (esReporteSuscripciones(tmp)) {
      info.tipo = 'SUSCRIPCIONES'; info.filas = tmp.length; S.suscripciones += tmp.length;
      tmp.forEach((p, i) => anotarAfiliacion(p.doc, { plataforma: p.plataforma, sub: p.id, estado: p.estado, f: fechaEstado(rec.ix, filasTmp[i]), archivo: file.name, orden: p.orden, inferida: p.plataforma === 'AFRUS' }));
      info.mensaje = `Tiene columnas de ${rec.tipo === 'MC' ? 'MC' : rec.tipo === 'AFRUS' ? 'AFRUS' : 'Niubiz'}, pero sus estados son de suscripción (activa, cancelada…), no de cobro: no se usa para montos.`;
      return true;
    }
    for (const p of tmp) {
      info.filas++; if (agregarPago(p) && p.ok) info.exitosos++;
      // Baja explícita en el reporte de cargos de Niubiz (una por afiliación, aunque se repita en varias filas).
      if (p.fDesaf && p.doc) anotarAfiliacion(p.doc, { plataforma: 'Niubiz', sub: 'NIUBIZ-AFIL:' + (p.afil || p.doc), estado: 'DESAFILIADO', f: p.fDesaf, archivo: file.name, orden: p.orden });
    }
    return true;
  };

  if (esXlsx) {
    const hojas = await leerXLSX(buf);
    let alguna = false;
    for (const h of hojas) {
      for (let i = 0; i < Math.min(25, h.filas.length); i++) {
        if (reconocer(h.filas[i])) {
          tratarTabla(h.filas[i], (fn) => { for (let k = i + 1; k < h.filas.length; k++) fn(h.filas[k]); });
          alguna = true; break;
        }
      }
    }
    if (!alguna) info.tipo = 'DESCONOCIDO';
  } else {
    const texto = await decodificar(buf);
    let cab = null, filas = [], ok = false;
    // Buscar la fila de encabezados entre las primeras 25 líneas.
    const primeras = [];
    recorrerCSV(texto.slice(0, 20000), (r) => { if (primeras.length < 25) primeras.push(r); });
    const pos = primeras.findIndex((r) => reconocer(r));
    if (pos >= 0) {
      cab = primeras[pos];
      ok = tratarTabla(cab, (fn) => { let k = 0; recorrerCSV(texto, (r) => { if (k++ > pos) fn(r); }); });
    }
    if (!ok) info.tipo = 'DESCONOCIDO';
  }
  const nombres = { NIUBIZ: 'Niubiz', AFRUS: 'AFRUS', MC: 'MC Procesos / Izipay', BASE: 'Base de donantes', SUSCRIPCIONES: 'Suscripciones (no son pagos)', REGISTRO: 'Lote anterior de esta app (bloquea reenvío)', PREVIOS: 'Certificados emitidos antes en Excel (solo aviso)', DESCONOCIDO: 'No reconocido' };
  info.tipoTexto = nombres[info.tipo] || info.tipo;
  if (info.tipo === 'DESCONOCIDO') info.mensaje = 'No reconozco las columnas de este archivo. No se usó.';
  S.archivos.push(info);
  return info;
}

/* Vacía lo leído de las fuentes para volver a leerlas desde cero (p. ej. si un archivo se reemplazó con el mismo nombre). */
function reiniciarDatos() {
  S.archivos = []; S.pagos = new Map(); S.duplicados = 0; S.base = new Map(); S.basePorCorreo = new Map();
  S.emitidos = new Map(); S.previos = new Map(); S.maxEmitido = 0; S.sinDoc = []; S.cambiosEstado = []; S.suscripciones = 0; S.afiliaciones = new Map();
  S.version++;
}

/* ------------------------------------------------------------------ consolidación */
function params() {
  return {
    desde: fecha($('#p-desde').value), hasta: fecha($('#p-hasta').value),
    emision: fecha($('#p-emision').value), ciudad: limpiar($('#p-ciudad').value) || 'Lima,',
    concepto: limpiar($('#p-concepto').value) || 'Donación Amigo Crea+',
    inmobiliaria: limpiar($('#p-inmob').value) || 'Amigos Crea+',
  };
}

// Meses distintos con pago exitoso en el período (informativo: no cambia quién es elegible).
function nMeses(d) { return new Set(d.pagos.filter((p) => p.f).map((p) => p.f.m)).size; }
function badgeMeses(d) {
  const n = nMeses(d);
  const faltan = [...Array(12).keys()].map((i) => i + 1).filter((m) => !d.pagos.some((p) => p.f && p.f.m === m)).map((m) => MESES_CORTO[m - 1]);
  const tip = n === 12 ? 'Donó en los 12 meses' : `Sin pago en: ${faltan.join(', ')}`;
  return `<span class="small ${n === 12 ? '' : 'muted'}" title="${tip}" style="white-space:nowrap;${n === 12 ? 'color:#2e7d32;font-weight:700' : ''}">${n === 12 ? '✓ ' : ''}${n}/12 meses</span>`;
}
function mesesTexto(meses, anio, concepto, font, size, maxW) {
  const ms = [...new Set(meses)].sort((a, b) => a - b);
  const pref = `${concepto} – Período ${anio} (`;
  const lista = ms.map((m) => MESES[m - 1]).join(', ');
  const rangos = []; let ini = ms[0], prev = ms[0];
  for (const m of ms.slice(1).concat([99])) {
    if (m === prev + 1) { prev = m; continue; }
    rangos.push(ini === prev ? MESES[ini - 1] : (prev === ini + 1 ? `${MESES[ini - 1]}, ${MESES[prev - 1]}` : `${MESES[ini - 1]} a ${MESES[prev - 1]}`));
    ini = prev = m;
  }
  const corto = ms.map((m) => MESES_CORTO[m - 1]).join(', ');
  const opciones = [pref + lista + ')', pref + rangos.join(', ') + ')', pref + corto + ')'];
  if (!font) return opciones[0];
  // Preferir el texto más legible que quepa, aceptando reducir la letra hasta 8.4 pt.
  for (const tam of [size, 8.4]) for (const o of opciones) if (font.widthOfTextAtSize(o, tam) <= maxW) return o;
  return opciones[2];
}

function consolidar() {
  const P = params();
  const kd = fkey(P.desde), kh = fkey(P.hasta);
  const ejercicio = P.desde ? P.desde.y : 0;
  const porDoc = new Map();
  S.sinDoc = [];
  let fueraPeriodo = 0;
  for (const p of S.pagos.values()) {
    if (!p.ok) continue;
    if (!p.f || fkey(p.f) < kd || fkey(p.f) > kh) { fueraPeriodo++; continue; }
    if (S.excluidos.has(p.id)) continue; // excluido a mano (con responsable y fuente en Correcciones_Manuales)
    if (!(p.monto > 0)) continue;
    let doc = (p.doc && (S.docCorregido.get(p.doc) || p.doc)) || S.asignados.get(p.id) || '';
    if (!doc && p.correo && S.basePorCorreo.has(p.correo) && S.basePorCorreo.get(p.correo).size === 1) doc = [...S.basePorCorreo.get(p.correo)][0];
    if (!doc) { S.sinDoc.push(p); continue; }
    if (!porDoc.has(doc)) porDoc.set(doc, []);
    porDoc.get(doc).push(p);
  }
  const anterior = new Map(S.donantes.map((d) => [d.doc, d]));
  S.donantes = [];
  for (const [doc, pagos] of porDoc) {
    pagos.sort((a, b) => fkey(a.f) - fkey(b.f));
    const base = S.base.get(doc);
    const nombresPlat = pagos.map((p) => p.nombre).filter(Boolean);
    const correosPlat = [...new Set(pagos.map((p) => p.correo).filter(Boolean))];
    const prev = anterior.get(doc);
    const corr = S.correcciones.get(doc) || {};
    const cv = (k) => (corr[k] && corr[k].valor) || '';
    // Prioridad del nombre: corrección manual verificada > edición de esta sesión > base > cartera > plataforma de pago.
    const nomCartera = nombreEnCarteras(doc);
    const nombre = cv('nombre') || (prev && prev.editadoNombre ? prev.nombre : '') || (base && base.nombres.size ? [...base.nombres][0] : '') || nomCartera || nombresPlat[nombresPlat.length - 1] || '';
    const fuenteNombre = cv('nombre') ? 'Corrección manual' : prev && prev.editadoNombre ? 'Editado en esta sesión' : base && base.nombres.size ? 'Base de donantes' : nomCartera ? 'Cartera Codex' : nombre ? 'Plataforma de pago' : '';
    const correosBase = base && base.correos.size ? [...base.correos] : correosPlat;
    const d = {
      doc, pagos, nombre, fuenteNombre,
      tipo: doc.length === 11 ? 'empresas' : 'personas',
      correos: cv('correo') ? [cv('correo'), ...correosBase.filter((c) => c !== cv('correo'))] : correosBase,
      celular: cv('celular'), observacion: cv('observaciones'), corregido: Object.keys(corr).some((k) => corr[k].valor),
      nombresFuentes: [...new Set([...(base ? base.nombres : []), nomCartera, ...nombresPlat].filter(Boolean))],
      correo: '', direccion: prev ? prev.direccion || '' : '',
      // Autorización manual de Carné de Extranjería (9 dígitos): SI/NO en Correcciones_Manuales; sin corrección, vale la de esta sesión.
      ceAut: cv('autorizar_ce') === 'SI' ? true : cv('autorizar_ce') === 'NO' ? false : !!(prev && prev.ceAut),
      editadoNombre: prev ? prev.editadoNombre : false, editadoCorreo: prev ? prev.editadoCorreo : false,
      sel: prev ? prev.sel : false,
      docDe: [...S.docCorregido].filter(([, r]) => r === doc).map(([w]) => w), // documentos mal escritos que se unieron a este
      ejercicio,
      emitido: S.emitidos.get(claveEm(doc, ejercicio)) || '',
      previos: (S.previos.get(doc) || []).filter((x) => !x.anio || x.anio === ejercicio).map((x) => x.num),
      total: Math.round(pagos.reduce((s, p) => s + p.monto, 0) * 100) / 100,
      plataformas: [...new Set(pagos.map((p) => p.plataforma))].join(', '),
      variosNombresBase: base && !cv('nombre') ? base.nombres.size > 1 : false,
      posiblesDup: posiblesDuplicados(pagos),
    };
    d.correo = cv('correo') || (prev && prev.editadoCorreo ? prev.correo : (d.correos.length === 1 ? d.correos[0] : ''));
    // Líneas: una por importe distinto.
    const porMonto = new Map();
    for (const p of pagos) { const k = p.monto.toFixed(2); if (!porMonto.has(k)) porMonto.set(k, []); porMonto.get(k).push(p); }
    d.lineas = [...porMonto.entries()].sort((a, b) => fkey(a[1][0].f) - fkey(b[1][0].f)).map(([k, ps]) => ({
      cantidad: ps.length, valor: +k, meses: ps.map((p) => p.f.m), anio: ps[0].f.y,
    }));
    validar(d);
    if (d.estado !== 'LISTO') d.sel = false;
    S.donantes.push(d);
  }
  S.donantes.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  return { fueraPeriodo };
}

/* Nombre que traen las carteras de Codex (insumo operativo): solo si la base no tiene uno. */
function nombreEnCarteras(doc) {
  if (typeof Pn === 'undefined' || !Pn.segmentos) return '';
  for (const s of Pn.segmentos) { const r = s.regs.get(doc); if (r && r.nombre && !/^sin /i.test(r.nombre)) return r.nombre; }
  return '';
}
/* Posible pago repetido entre plataformas: mismo DNI, mismo monto y fechas a un día o menos. Nunca se quita solo. */
const diaDe = (f) => Math.round(Date.UTC(f.y, f.m - 1, f.d) / 864e5);
const clavePar = (a, b) => [a, b].sort().join('|');
function posiblesDuplicados(pagos) {
  const out = [];
  for (let i = 0; i < pagos.length; i++) for (let j = i + 1; j < pagos.length; j++) {
    const a = pagos[i], b = pagos[j];
    if (a.plataforma === b.plataforma || Math.abs(a.monto - b.monto) > 0.004 || Math.abs(diaDe(a.f) - diaDe(b.f)) > 1) continue;
    if (S.noDuplicado.has(clavePar(a.id, b.id))) continue;
    out.push({ a, b });
  }
  return out;
}

// Botón para emitir con un Carné de Extranjería (9 dígitos): el documento no se cambia, solo se autoriza.
// Botón para corregir un documento mal escrito en los reportes (p. ej. 77777): la corrección se guarda y se aplica en cada carga.
function botonDoc(d, i) {
  if (d.emitido) return '';
  const raro = d.tipo === 'personas' && !/^\d{8}$/.test(d.doc) && !(d.ceAut && /^\d{9}$/.test(d.doc));
  if (!raro && !(d.docDe || []).length) return '';
  return (d.docDe || []).length
    ? `<br><button type="button" class="sec corr-doc" data-i="${i}" data-deshacer="1">Deshacer corrección de documento</button>`
    : `<br><button type="button" class="sec corr-doc" data-i="${i}">Corregir documento</button>`;
}
async function corregirDocumento(d, deshacer) {
  const origen = deshacer ? d.docDe[0] : d.doc;
  if (deshacer) {
    if (!confirm(`Se quitará la corrección: los pagos volverán a figurar con el documento ${origen}. ¿Continuar?`)) return;
    return guardarCorreccion(origen, { documento: '' }, 'Corrección de documento deshecha en Emitir certificados', '', { tipo: 'CORREGIR_DOC', mensaje: 'Corrección de documento deshecha.' });
  }
  const nuevo = normDoc(prompt(`Documento correcto para «${d.nombre || d.doc}» (hoy figura como ${d.doc}).\nEscribe el DNI (8 dígitos), el CE (9) o el RUC (11):`) || '');
  if (!nuevo) return;
  if (nuevo === d.doc) { aviso('Es el mismo documento.', 'warn'); return; }
  if (![8, 9, 11].includes(nuevo.length)) { aviso('Ese documento no es válido: debe tener 8 (DNI), 9 (CE) u 11 (RUC) dígitos.', 'warn'); return; }
  const otro = S.donantes.find((x) => x.doc === nuevo);
  const ya = S.emitidos.get(claveEm(nuevo, d.ejercicio));
  if (ya && !confirm(`El documento ${nuevo} ya tiene el certificado ${ya} de ${d.ejercicio}. Si continúas, este pago se sumará a esa persona y no se emitirá otro certificado. ¿Continuar?`)) return;
  if (otro && !ya && !confirm(`El documento ${nuevo} ya figura como «${otro.nombre || 'sin nombre'}». Los pagos de ambos se juntarán en un solo certificado. ¿Continuar?`)) return;
  const fuente = prompt('¿Con qué se verificó el documento? (por ejemplo: ficha, consulta RENIEC, correo del donante)', 'Verificado por el responsable') || '';
  return guardarCorreccion(d.doc, { documento: nuevo }, fuente || 'Corrección en Emitir certificados', '', { tipo: 'CORREGIR_DOC', mensaje: `Documento corregido: ${d.doc} → ${nuevo}.` });
}
function botonCE(d, i) {
  if (d.tipo !== 'personas' || d.emitido || !/^\d{9}$/.test(d.doc)) return '';
  return d.ceAut
    ? `<br><span class="muted">CE autorizado</span> <button type="button" class="sec aut-ce" data-i="${i}" data-quitar="1">Quitar</button>`
    : `<br><button type="button" class="sec aut-ce" data-i="${i}">Autorizar CE</button>`;
}
function validar(d) {
  const obs = [];
  for (const { a, b } of d.posiblesDup || []) obs.push(`Posible pago repetido: ${soles(a.monto)} en ${a.plataforma} y en ${b.plataforma} (${String(a.f.d).padStart(2, '0')}/${String(a.f.m).padStart(2, '0')}). Confírmalo en la ficha`);
  if (d.tipo === 'personas' && !/^\d{8}$/.test(d.doc) && !(d.ceAut && /^\d{9}$/.test(d.doc))) obs.push(`Documento de ${d.doc.length} dígitos: no parece DNI${/^\d{9}$/.test(d.doc) ? ' (si es Carné de Extranjería, usa «Autorizar CE»)' : ''}`);
  if (d.tipo === 'empresas' && !d.direccion) obs.push('Empresa: falta la dirección');
  if (!d.nombre) obs.push('Sin nombre');
  if (d.variosNombresBase && !d.editadoNombre) obs.push('La base tiene más de un nombre para este documento');
  if (d.lineas.length > MAX_LINEAS) obs.push(`Tiene ${d.lineas.length} importes distintos (máximo ${MAX_LINEAS})`);
  if (new Set(d.lineas.map((l) => l.anio)).size > 1) obs.push('Pagos de más de un año en el mismo certificado');
  if (S.metric && d.nombre) {
    try {
      const nombre = d.nombre.normalize('NFC');
      const imprimible = filtrarTexto(S.metric, nombre);
      if (imprimible !== nombre) obs.push('El nombre tiene caracteres no compatibles con el PDF. Verifica y corrige el nombre');
      else if (S.metric.widthOfTextAtSize(imprimible, 7) > LAYOUT[d.tipo].nombre.maxW) obs.push('Nombre demasiado largo para el certificado');
    } catch {
      obs.push('No se pudo medir el nombre para el PDF. Verifica y corrige el nombre');
    }
  }
  d.obs = obs;
  // Lo que falta para ENVIAR por correo no impide EMITIR: el certificado se puede crear y descargar.
  d.obsEnvio = !d.correo ? (d.correos.length > 1 ? `Hay ${d.correos.length} correos: elige uno para enviarlo` : 'Sin correo: se emite, pero no se envía')
    : !correoValido(d.correo) ? 'Correo inválido: corrígelo para enviarlo' : '';
  d.nota = ((d.docDe || []).length ? `Documento corregido: en los reportes figura como ${d.docDe.join(', ')}. ` : '') + (d.previos.length ? `Tenía certificado(s) anterior(es): ${d.previos.join(', ')}. Este certificado anual lo(s) reemplaza.` : '');
  d.estado = d.emitido ? 'EMITIDO' : obs.length ? 'REVISAR' : 'LISTO';
  if (d.estado !== 'LISTO') d.sel = false;
}

/* ------------------------------------------------------------------ PDF */
function filtrarTexto(font, t) {
  const permitidos = new Set(font.getCharacterSet());
  let out = '';
  for (const ch of String(t)) {
    if (permitidos.has(ch.codePointAt(0))) out += ch;
    else { const base = ch.normalize('NFD').replace(/[̀-ͯ]/g, ''); out += [...base].every((c) => permitidos.has(c.codePointAt(0))) ? base : '?'; }
  }
  return out;
}

function ajustar(font, texto, size, maxW, min = 6.5) {
  let s = size;
  while (s > min && font.widthOfTextAtSize(texto, s) > maxW) s -= 0.2;
  return s;
}

async function pdfCertificado(d, numeroCert, P, plantillaDoc, prueba = false) {
  const L = LAYOUT[d.tipo];
  const doc = await PDFDocument.create();
  doc.setTitle(`Certificado de donación ${numeroCert}`);
  doc.setAuthor('Asociación Civil CREA MAS PERÚ');
  doc.setCreator('Certificados de donación Crea+');
  const [fondo] = await doc.embedPages([plantillaDoc.getPage(0)]);
  const page = doc.addPage([PAGE_W, PAGE_H]);
  page.drawPage(fondo, { x: 0, y: 0, width: PAGE_W, height: PAGE_H });
  const reg = await doc.embedFont(StandardFonts.Helvetica);
  const neg = await doc.embedFont(StandardFonts.HelveticaBold);
  const negro = rgb(0, 0, 0);
  const T = (txt, x, y, size, font = reg) => page.drawText(filtrarTexto(font, txt), { x, y, size, font, color: negro });
  const Tder = (txt, rx, y, size, font = reg) => { const t = filtrarTexto(font, txt); T(t, rx - font.widthOfTextAtSize(t, size), y, size, font); };
  const Tcen = (txt, cx, y, size, font = reg) => { const t = filtrarTexto(font, txt); T(t, cx - font.widthOfTextAtSize(t, size) / 2, y, size, font); };

  T(numeroCert, L.numero.x, L.numero.y, L.size);
  const nom = filtrarTexto(reg, d.nombre.normalize('NFC'));
  T(nom, L.nombre.x, L.nombre.y, ajustar(reg, nom, L.size, L.nombre.maxW));
  T(d.doc, L.doc.x, L.doc.y, L.size);
  if (L.direccion) { const dir = filtrarTexto(reg, d.direccion || ''); T(dir, L.direccion.x, L.direccion.y, ajustar(reg, dir, L.direccion.size, L.direccion.maxW)); }
  d.lineas.slice(0, MAX_LINEAS).forEach((l, i) => {
    const y = L.filas.ys[i];
    Tcen(String(l.cantidad), L.filas.cantCx, y, L.size);
    const desc = filtrarTexto(reg, mesesTexto(l.meses, l.anio, P.concepto, reg, L.size, L.filas.descMaxW));
    T(desc, L.filas.descX, y, ajustar(reg, desc, L.size, L.filas.descMaxW));
    T('S/', L.filas.monedaX, y, L.size);
    Tder(importe(l.valor), L.filas.valorRx, y, L.size);
  });
  T('S/', L.filas.monedaX, L.total.y, L.total.size);
  Tder(importe(d.total), L.total.rx, L.total.y, L.total.size);
  T(`${P.ciudad} ${ftexto(P.emision)}`, L.ciudad.x, L.ciudad.y, L.size, neg);
  if (prueba) {
    page.drawText('PRUEBA - SIN VALOR', { x: 95, y: 250, size: 54, font: neg, color: rgb(0.85, 0.1, 0.1), opacity: 0.28, rotate: degrees(45) });
    page.drawText('Documento de prueba generado con datos de ensayo. No es un certificado oficial.', { x: 40, y: 20, size: 8, font: reg, color: rgb(0.7, 0.1, 0.1) });
  }
  return doc.save({ useObjectStreams: true });
}

/* ------------------------------------------------------------------ interfaz */
function pintarArchivos() {
  const tb = $('#tabla-archivos tbody');
  tb.innerHTML = S.archivos.map((a) => `<tr class="${a.tipo === 'DESCONOCIDO' ? 'mal' : ''}"><td>${esc(a.nombre)}</td><td>${esc(a.tipoTexto)}</td>
    <td class="num">${a.filas.toLocaleString('es-PE')}</td><td class="num">${['NIUBIZ', 'AFRUS', 'MC'].includes(a.tipo) ? a.exitosos.toLocaleString('es-PE') : '—'}</td><td>${esc(a.mensaje)}</td></tr>`).join('');
  $('#resumen-archivos').textContent = S.archivos.length
    ? `Pagos leídos: ${S.pagos.size.toLocaleString('es-PE')} (duplicados descartados: ${S.duplicados}). Personas en la base de donantes: ${S.base.size.toLocaleString('es-PE')}.`
    : '';
  const hayPagos = [...S.pagos.values()].some((p) => p.ok);
  $('#btn-revisar').disabled = !hayPagos;
}

// Al menos un cobro exitoso (válido y no excluido) en diciembre del ejercicio, sin importar cuántos meses aportó.
function aportoEnDiciembre(d) { return d.pagos.some((p) => p.f && p.f.m === 12 && p.f.y === d.ejercicio); }
function palabrasNombre(d) { return limpiar(d.nombre || '').split(/\s+/).filter(Boolean).length; }
function filtrados() {
  const f = $('#filtro').value, q = sinTildes($('#buscar').value);
  const num = (id) => { const v = parseFloat(String($('#' + id).value).replace(',', '.')); return Number.isFinite(v) ? v : null; };
  const min = num('monto-min'), max = num('monto-max');
  const lista = S.donantes.filter((d) => (f === 'TODOS' || (f === 'SEL' ? d.sel : f === 'SINCORREO' ? d.estado === 'LISTO' && !!d.obsEnvio : f === 'M12' ? d.estado === 'LISTO' && nMeses(d) === 12 : f === 'MFALTAN' ? d.estado === 'LISTO' && nMeses(d) < 12 : f === 'NCORTO' ? d.tipo === 'personas' && palabrasNombre(d) <= 2 : f === 'DIC' ? aportoEnDiciembre(d) : f === 'DESAF' ? (desafiliacion(d) || {}).estado === 'CONFIRMADA' : d.estado === f)) &&
    (min === null || d.total >= min) && (max === null || d.total <= max) &&
    (!q || sinTildes(d.nombre + ' ' + d.doc + ' ' + d.correo).includes(q)));
  const o = ($('#orden') || {}).value || 'NOMBRE';
  const porNombre = (x, y) => x.nombre.localeCompare(y.nombre, 'es');
  if (o === 'TOT_D') lista.sort((x, y) => y.total - x.total || porNombre(x, y));
  else if (o === 'TOT_A') lista.sort((x, y) => x.total - y.total || porNombre(x, y));
  else if (o === 'MES_D') lista.sort((x, y) => nMeses(y) - nMeses(x) || y.total - x.total || porNombre(x, y));
  else if (o === 'MES_A') lista.sort((x, y) => nMeses(x) - nMeses(y) || x.total - y.total || porNombre(x, y));
  return lista;
}

/* Excel (.xlsx) de la lista que se ve en pantalla, antes de emitir. Se descarga en tu computadora; no se guarda en otro sitio ni lleva correos. */
async function descargarExcelLista() {
  const lista = filtrados();
  if (!lista.length) { aviso('No hay registros en esta lista para descargar.', 'warn'); return; }
  const cab = ['DNI / RUC', 'Nombre', 'Tipo', 'Estado', 'Qué falta', 'Total donado (S)', 'Pagos', 'Meses donados', 'Meses sin pago', 'Plataformas', 'Ejercicio', 'Certificado ya emitido'];
  const filas = lista.map((d) => {
    const con = new Set(d.pagos.filter((p) => p.f).map((p) => p.f.m));
    const sin = [...Array(12).keys()].map((i) => i + 1).filter((m) => !con.has(m)).map((m) => MESES_CORTO[m - 1]).join(', ');
    return [d.doc, d.nombre, d.tipo === 'empresas' ? 'Empresa' : 'Persona', d.estado === 'LISTO' ? 'Elegible' : d.estado === 'EMITIDO' ? 'Ya emitido' : 'Observado',
      d.obs.join(' | '), d.total, d.pagos.length, con.size, con.size === 12 ? '—' : sin, d.plataformas, d.ejercicio || '', d.emitido || ''];
  });
  const col = (n) => { let s = ''; for (n += 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  const x = (t) => String(t).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const celda = (v, r, c, est) => typeof v === 'number' ? `<c r="${col(c)}${r}"${est ? ` s="${est}"` : ''}><v>${v}</v></c>` : `<c r="${col(c)}${r}" t="inlineStr"${est ? ` s="${est}"` : ''}><is><t xml:space="preserve">${x(v)}</t></is></c>`;
  const hoja = [cab, ...filas].map((f, i) => `<row r="${i + 1}">${f.map((v, c) => celda(v, i + 1, c, i === 0 ? 1 : (c === 5 ? 2 : 0))).join('')}</row>`).join('');
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Donaciones" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="14" customWidth="1"/><col min="2" max="2" width="38" customWidth="1"/><col min="3" max="4" width="12" customWidth="1"/><col min="5" max="5" width="44" customWidth="1"/><col min="6" max="8" width="14" customWidth="1"/><col min="9" max="9" width="30" customWidth="1"/><col min="10" max="12" width="20" customWidth="1"/></cols><sheetData>${hoja}</sheetData><autoFilter ref="A1:${col(cab.length - 1)}${filas.length + 1}"/></worksheet>`);
  const blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const hoy = new Date(); const p2 = (n) => String(n).padStart(2, '0');
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
  a.download = `Donaciones antes de emitir ${hoy.getFullYear()}-${p2(hoy.getMonth() + 1)}-${p2(hoy.getDate())}.xlsx`;
  document.body.appendChild(a); a.click(); a.remove();
  aviso(`Se descargó el Excel con ${lista.length.toLocaleString('es-PE')} registro(s) de la lista que ves. No incluye correos.`, 'ok');
}

function pintarRevision() {
  const c = { LISTO: 0, REVISAR: 0, EMITIDO: 0 }; let totalListo = 0;
  for (const d of S.donantes) { c[d.estado]++; if (d.estado === 'LISTO') totalListo += d.total; }
  const sel = seleccionados(); const totalSel = sel.reduce((t, d) => t + d.total, 0);
  const f = $('#filtro').value;
  const tarj = (val, n, txt, cls) => `<button class="metrica ${cls} ${f === val ? 'sel' : ''}" data-f="${val}"><b>${n.toLocaleString('es-PE')}</b><span>${txt}</span></button>`;
  $('#contadores').innerHTML = tarj('LISTO', c.LISTO, `elegibles · ${soles(totalListo)}`, 'ok') + tarj('REVISAR', c.REVISAR, 'observados (necesitan tu ayuda)', c.REVISAR ? 'warn' : '') +
    tarj('EMITIDO', c.EMITIDO, `ya tienen certificado ${ejercicioActual()}`, '') + tarj('SEL', sel.length, `seleccionados · ${soles(totalSel)}`, sel.length ? 'elegido' : '');
  $('#ayuda-filtro').hidden = !(f === 'REVISAR' && c.REVISAR);
  $('#ayuda-filtro').innerHTML = 'A estas personas les falta algo para poder emitir su certificado (lo dice la columna <b>Qué falta</b>). Corrígelo en la misma fila y pasarán a <b>Elegibles</b>.';
  const lista = filtrados();
  const elegFiltrados = lista.filter((d) => d.estado === 'LISTO' && !d.sel).length;
  $('#barra-sel').innerHTML = `<span><b>${sel.length.toLocaleString('es-PE')}</b> seleccionado(s) · <b>${soles(totalSel)}</b></span>
    <button class="sec" id="sel-filtrados" ${elegFiltrados ? '' : 'disabled'}>Seleccionar los ${elegFiltrados.toLocaleString('es-PE')} elegibles que se ven en esta lista</button>
    <button class="sec" id="sel-campana" ${c.LISTO ? '' : 'disabled'}>Campaña anual: seleccionar a todos los elegibles (${c.LISTO.toLocaleString('es-PE')})</button>
    <button class="link" id="sel-ninguno" ${sel.length ? '' : 'disabled'}>Desmarcar todos</button>`;
  const POR = 50; const pags = Math.max(1, Math.ceil(lista.length / POR));
  S.pagina = Math.min(S.pagina, pags - 1);
  const vis = lista.slice(S.pagina * POR, S.pagina * POR + POR);
  $('#tabla-donantes tbody').innerHTML = vis.map((d) => {
    const i = S.donantes.indexOf(d);
    const correoCampo = d.correos.length > 1 && !d.editadoCorreo
      ? `<select data-i="${i}" class="ed-correo-sel"><option value="">— elegir —</option>${d.correos.map((x) => `<option ${x === d.correo ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`
      : `<input data-i="${i}" class="ed-correo" value="${esc(d.correo)}" placeholder="correo@ejemplo.com">`;
    return `<tr class="${d.estado === 'LISTO' ? (d.sel ? 'elegido' : 'listo') : d.estado === 'EMITIDO' ? 'excluido' : 'revisar'}">
      <td><input type="checkbox" data-i="${i}" class="ed-sel" ${d.sel ? 'checked' : ''} ${d.estado === 'LISTO' ? '' : 'disabled'} aria-label="Seleccionar a ${esc(d.nombre || d.doc)}"></td>
      <td><span class="estado ${d.estado}">${d.estado === 'LISTO' ? 'Elegible' : d.estado === 'EMITIDO' ? 'Ya emitido' : 'Observado'}</span></td>
      <td><input data-i="${i}" class="ed-nombre" value="${esc(d.nombre)}"></td>
      <td>${esc(d.doc)}</td><td>${correoCampo}</td>
      <td class="num">${d.pagos.length}<br>${badgeMeses(d)}</td><td class="num">${soles(d.total)}</td>
      <td class="small" style="white-space:nowrap">${d.lineas.map((l) => `${l.cantidad} × ${soles(l.valor)}`).join('<br>')}<br><span class="muted">${esc(d.plataformas)}</span></td>
      <td class="small">${d.tipo === 'empresas' ? `<input data-i="${i}" class="ed-dir" value="${esc(d.direccion)}" placeholder="Dirección de la empresa"><br>` : ''}${d.emitido ? `Ya tiene el certificado ${esc(d.emitido)} de ${d.ejercicio}<br>` : ''}${d.obs.map(esc).join('<br>')}${botonCE(d, +i)}${botonDoc(d, +i)}${d.obsEnvio ? `<br><span class="aviso-envio">✉ ${esc(d.obsEnvio)}</span>` : ''}${d.nota ? `<br><span class="muted">${esc(d.nota)}</span>` : ''}${notaDesafiliacion(d)}</td>
      <td><button class="sec ver" data-i="${i}" style="padding:5px 12px;white-space:nowrap">Ver PDF</button></td></tr>`;
  }).join('') || '<tr><td colspan="10" class="muted">No hay registros con este filtro.</td></tr>';
  $('#paginas').innerHTML = pags > 1 ? Array.from({ length: pags }, (_, k) => `<button class="pag ${k === S.pagina ? 'act' : ''}" data-p="${k}">${k + 1}</button>`).join('') : '';
  $('#sin-doc').innerHTML = S.sinDoc.length ? `<details><summary>${S.sinDoc.length} pagos exitosos no tienen DNI y no se pudieron asignar a nadie (no se incluyen)</summary>
    <table><thead><tr><th>Plataforma</th><th>Fecha</th><th>Monto</th><th>Nombre</th><th>Correo</th></tr></thead><tbody>${S.sinDoc.slice(0, 300).map((p) => `<tr><td>${p.plataforma}</td><td>${p.f ? ftexto(p.f) : ''}</td><td>${soles(p.monto)}</td><td>${esc(p.nombre)}</td><td>${esc(p.correo)}</td></tr>`).join('')}</tbody></table></details>` : '';
  actualizarPaso3();
}

function muestrasNecesarias() { return Math.min(3, seleccionados().length); }
function muestrasHechas() { const docs = new Set(seleccionados().map((d) => d.doc)); return [...S.muestrasVistas].filter((x) => docs.has(x)).length; }

function actualizarPaso3() {
  const selL = seleccionados(); const listos = selL.length;
  const plantillasOk = S.plantillas.personas && (S.plantillas.empresas || !selL.some((d) => d.tipo === 'empresas'));
  const prueba = $('#p-prueba').checked;
  const sig = prueba ? 1 : siguienteNumero();
  const necesarias = muestrasNecesarias(); const muestras = Math.min(muestrasHechas(), necesarias);
  $('#estado-muestras').innerHTML = necesarias
    ? Array.from({ length: necesarias }, (_, k) => `<span class="punto ${k < muestras ? 'ok' : ''}">${k < muestras ? '✓' : k + 1}</span>`).join('') + `<span class="muted small" style="margin-left:6px">${muestras} de ${necesarias} ejemplo(s) vistos de las personas seleccionadas</span>`
    : '<span class="muted small">Primero selecciona a las personas.</span>';
  const ofi = S.oficial && !S.oficial.error ? S.oficial : null;
  $('#caja-numero').hidden = prueba;
  $('#num-auto').hidden = !ofi; $('#num-manual').hidden = !!ofi;
  // Control de numeración en TODAS las fuentes y para todo el rango (también en modo manual, sin Excel oficial).
  const probNum = prueba ? [] : problemasRango(sig, Math.max(1, listos), { sinReservas: true });
  const u = prueba ? null : ultimoUsado({ sinReservas: true });
  $('#num-bloqueo').hidden = !probNum.length;
  $('#num-bloqueo').innerHTML = probNum.length ? '✕ <b>No se puede usar este número.</b> ' + probNum.map(esc).join(' ') : '';
  if (probNum.length) $('#confirmo-num').checked = false;
  if (ofi && !prueba) {
    const libre = sig !== null && sig >= ofi.siguiente && !probNum.length;
    $('#confirmo-num').checked = libre;
    $('#num-auto').className = 'caja ' + (libre ? 'ok' : 'mal');
    const hora = ofi.leido.toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });
    $('#num-auto').innerHTML = libre
      ? `✓ <b>Número revisado en el Excel oficial</b> (hoy a las ${hora}): el último usado es el <b>${SERIE}${ofi.max}</b>, así que este número está libre. No tienes que abrir el Excel.`
      : sig !== null && sig < ofi.siguiente ? `✕ <b>Ese número ya está usado en el Excel oficial.</b> El último usado es el ${SERIE}${ofi.max}: usa el <b>${u.siguiente}</b>.`
        : `✕ <b>Ese número ya está usado por la app</b> aunque todavía no figure en el Excel oficial (último usado: ${SERIE}${u.max}). Usa el <b>${u.siguiente}</b>.`;
  } else if (!ofi) {
    $('#num-manual-motivo').innerHTML = S.oficial && S.oficial.error ? `No se pudo revisar el número automáticamente: ${esc(S.oficial.error)}.` : '';
  }
  const numOk = prueba || ($('#confirmo-num').checked && !probNum.length);
  const ok = listos > 0 && plantillasOk && sig !== null && muestras >= necesarias && numOk && $('#confirmo').checked;
  const etiqueta = prueba ? `Crear ${listos.toLocaleString('es-PE')} certificado(s) de PRUEBA` : listos === 1 ? 'Crear 1 certificado' : `Crear ${listos.toLocaleString('es-PE')} certificados`;
  $('#btn-generar').disabled = !ok; $('#btn-generar').textContent = listos ? etiqueta + ' y descargar ZIP' : 'Crear y descargar ZIP';
  const sp = $('#btn-generar-sp'); if (sp) { sp.disabled = !ok; sp.textContent = listos ? etiqueta : 'Crear certificados'; }
  $('#caja-plantillas').hidden = !!plantillasOk;
  $('#estado-plantillas').innerHTML = `<b>Falta la plantilla de ${S.plantillas.personas ? 'empresas' : 'personas'}.</b> Normalmente se lee sola de la carpeta 05_HERRAMIENTA; si no está ahí, elígela aquí.`;
  // Resumen previo a emitir: quiénes, cuánto, qué ejercicio, hasta qué fecha, y quiénes quedan fuera.
  const P = params(); const total = selL.reduce((t, d) => t + d.total, 0);
  const corte = selL.reduce((m, d) => Math.max(m, ...d.pagos.map((p) => fkey(p.f))), 0);
  const fc = corte ? { y: Math.floor(corte / 10000), m: Math.floor(corte / 100) % 100, d: corte % 100 } : null;
  const c = { REVISAR: 0, EMITIDO: 0, LISTO: 0 }; for (const d of S.donantes) c[d.estado]++;
  const sinCorreo = selL.filter((d) => d.obsEnvio).length;
  $('#resumen-crear').innerHTML = listos ? `${prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}Se crearán <b>${listos.toLocaleString('es-PE')} certificado(s)</b>${!prueba && sig !== null ? `, del N.º <b>${sig}</b> al <b>${sig + listos - 1}</b>` : ''}, por un total de <b>${soles(total)}</b>.` : 'Todavía no has seleccionado a nadie. Vuelve al paso 2 y marca a las personas.';
  $('#resumen-sel').innerHTML = listos ? `<table class="resumen"><tbody>
      <tr><th>Ejercicio</th><td>${P.desde ? P.desde.y : '—'}</td><th>Período certificado</th><td>${P.desde ? ftexto(P.desde) : '—'} al ${P.hasta ? ftexto(P.hasta) : '—'}</td></tr>
      <tr><th>Último pago incluido</th><td>${fc ? ftexto(fc) : '—'}</td><th>Fecha de emisión</th><td>${P.emision ? ftexto(P.emision) : '—'}</td></tr>
      <tr><th>Quedan fuera</th><td colspan="3">${c.REVISAR.toLocaleString('es-PE')} observado(s) · ${c.EMITIDO.toLocaleString('es-PE')} con certificado ya emitido este ejercicio · ${(c.LISTO - listos).toLocaleString('es-PE')} elegible(s) no seleccionado(s)</td></tr>
      ${sinCorreo ? `<tr><th>Sin correo</th><td colspan="3">${sinCorreo} de los seleccionados se emitirán pero <b>no se podrán enviar</b> hasta que tengan un correo válido (se pueden descargar).</td></tr>` : ''}
    </tbody></table>` : '';
  if (!prueba && sig !== null && listos) $('#rango-numeros').textContent = `→ hasta el ${SERIE}${sig + listos - 1}`;
  else $('#rango-numeros').textContent = '';
  $('#texto-confirmo-num').innerHTML = sig !== null ? `Revisé el Excel oficial: el N.º <b>${SERIE}${sig}</b> está libre (no tiene nombre en la hoja REPORTE).` : 'Escribe arriba el número del primer certificado.';
  const motivo = !listos ? 'No hay personas seleccionadas.' : !plantillasOk ? 'Falta una plantilla.' : sig === null ? 'Falta el número del primer certificado.' : muestras < necesarias ? `Faltan ${necesarias - muestras} ejemplo(s) por mirar (paso 2).` : probNum.length ? 'El número de certificado no es válido (ver arriba).' : !numOk ? 'Confirma el número en el Excel.' : !$('#confirmo').checked ? 'Marca la casilla de confirmación.' : '';
  $('#motivo-3').textContent = motivo;
  if (typeof uxActualizar === 'function') uxActualizar();
}

function siguienteNumero() {
  const v = limpiar($('#p-numero').value);
  if (!v) return null;
  const n = parseInt(v.split(',').pop(), 10);
  return Number.isFinite(n) && n > 0 ? n : null;
}

async function plantillaDe(tipo) {
  if (!S.plantillas[tipo]) throw new Error('Falta la plantilla de ' + tipo);
  return PDFDocument.load(S.plantillas[tipo]);
}

async function verMuestra(i) {
  const d = S.donantes[i];
  if (!S.plantillas[d.tipo]) {
    aviso(`Falta la plantilla de ${d.tipo} (plantilla_${d.tipo}.pdf). Debe estar en la carpeta 05_HERRAMIENTA de SharePoint.`, 'warn');
    return;
  }
  try {
    const bytes = await pdfCertificado(d, ($('#p-prueba').checked ? SERIE_PRUEBA : SERIE) + 'MUESTRA', params(), await plantillaDe(d.tipo), $('#p-prueba').checked);
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
    const sinVisor = navigator.pdfViewerEnabled === false;
    $('#visor').hidden = sinVisor; $('#visor-alt').hidden = !sinVisor;
    if (!sinVisor) $('#visor').src = url;
    const dl = $('#descargar-muestra'); dl.href = url; dl.download = `MUESTRA - ${d.nombre || d.doc}.pdf`;
    $('#modal').hidden = false;
    S.muestrasVistas.add(d.doc); actualizarPaso3();
  } catch (e) { aviso('No se pudo crear la muestra: ' + e.message, 'error'); }
}

function csv(filas) {
  return '﻿' + filas.map((f) => f.map((c) => {
    const s = String(c == null ? '' : c);
    return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }).join(';')).join('\r\n');
}

const fechaIso = (f) => `${f.y}-${String(f.m).padStart(2, '0')}-${String(f.d).padStart(2, '0')}`;

/* Crea todos los PDF y archivos de control de un lote (no descarga ni sube nada). */
async function prepararLote() {
  const P = params();
  const listos = seleccionados();
  const prueba = $('#p-prueba').checked;
  const n = prueba ? 1 : siguienteNumero();
  const serie = prueba ? SERIE_PRUEBA : SERIE;
  const plant = { personas: await plantillaDe('personas'), empresas: S.plantillas.empresas ? await plantillaDe('empresas') : null };
  const manifiesto = [['numero_certificado', 'tipo', 'documento', 'nombre', 'correo', 'periodo_desde', 'periodo_hasta', 'cantidad_pagos', 'monto_total', 'moneda', 'archivo', 'fecha_emision', 'plataformas']];
  const sustento = [['numero_certificado', 'documento', 'plataforma', 'id_pago', 'fecha_pago', 'monto', 'estado_original', 'archivo_origen']];
  const reporte = [];
  const pdfs = [];
  $('#progreso').hidden = false;
  for (let k = 0; k < listos.length; k++) {
    const d = listos[k];
    const num = serie + (n + k);
    const archivo = $('#p-docnombre').checked ? `CERTIFICADO DE DONACIÓN - ${num} - ${d.doc}.pdf` : `CERTIFICADO DE DONACIÓN - ${num}.pdf`;
    const bytes = await pdfCertificado(d, num, P, plant[d.tipo], prueba);
    pdfs.push({ archivo, bytes, num, d });
    manifiesto.push([num, d.tipo === 'empresas' ? 'EMPRESA' : 'PERSONA', d.doc, d.nombre, d.correo, fechaIso(P.desde), fechaIso(P.hasta), d.pagos.length, d.total.toFixed(2), 'PEN', archivo, fechaIso(P.emision), d.plataformas]);
    for (const p of d.pagos) sustento.push([num, d.doc, p.plataforma, p.id, fechaIso(p.f), p.monto.toFixed(2), p.estado, p.archivo]);
    const fila = [d.tipo === 'empresas' ? 'Donación EMPRESAS' : 'Donación PERSONAS', num, P.inmobiliaria, d.nombre, d.doc, d.tipo === 'empresas' ? d.direccion : '-'];
    for (let j = 0; j < MAX_LINEAS; j++) {
      const l = d.lineas[j];
      fila.push(l ? mesesTexto(l.meses, l.anio, P.concepto, S.metric, LAYOUT[d.tipo].size, LAYOUT[d.tipo].filas.descMaxW) : '', l ? l.cantidad : '', l ? l.valor.toFixed(2) : '');
    }
    fila.push('SOLES', d.total.toFixed(2), P.ciudad, ftexto(P.emision));
    reporte.push(fila);
    if (k % 5 === 0 || k === listos.length - 1) {
      $('#barra').value = Math.round(((k + 1) / listos.length) * 100);
      $('#progreso-texto').textContent = `Generando ${k + 1} de ${listos.length}…`;
      await new Promise((r) => setTimeout(r, 0));
    }
  }
  const marca = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
  const nombreLote = `lote_${prueba ? 'PRUEBA_' : ''}${marca}_${n}-${n + listos.length - 1}`;
  const control = {
    'manifiesto_envio.csv': csv(manifiesto),
    'sustento_pagos.csv': csv(sustento),
    'filas_para_REPORTE.txt': '﻿' + reporte.map((f) => f.join('\t')).join('\r\n'),
    'LEEME.txt': `Lote generado el ${new Date().toLocaleString('es-PE')}\r\nCertificados: ${listos.length}\r\nNúmeros: ${SERIE}${n} a ${SERIE}${n + listos.length - 1}\r\nPeríodo: ${fechaIso(P.desde)} a ${fechaIso(P.hasta)}\r\n\r\n` +
      `1. filas_para_REPORTE.txt: pegar en la hoja REPORTE del libro oficial, columna B de la fila del número ${SERIE}${n}.\r\n` +
      `2. manifiesto_envio.csv: lista para el envío de correos.\r\n3. sustento_pagos.csv: qué pagos respaldan cada certificado.\r\n`,
  };
  if (prueba) control['PRUEBA.txt'] = 'LOTE DE PRUEBA: certificados sin valor oficial. No cuenta para la numeración ni bloquea donantes.\r\n';
  return { listos, n, pdfs, control, nombreLote, manifiesto, reporte, prueba };
}

/* Después de generar: bloquear a esos donantes y avanzar la numeración. */
function cerrarLote(L) {
  if (L.prueba) L.listos.forEach((d) => { d.sel = false; });
  else {
    L.listos.forEach((d, k) => { d.emitido = SERIE + (L.n + k); S.emitidos.set(claveEm(d.doc, d.ejercicio), d.emitido); d.sel = false; validar(d); });
    $('#p-numero').value = String(L.n + L.listos.length);
  }
  $('#confirmo').checked = false; $('#confirmo-num').checked = false;
  S.muestrasVistas.clear();
  guardarAjustes();
  pintarRevision();
}

/* Modo sin conexión: descarga un ZIP. */
async function generar() {
  const L = await prepararLote();
  const zip = new JSZip();
  const carpeta = zip.folder('certificados');
  for (const p of L.pdfs) carpeta.file(p.archivo, p.bytes);
  for (const [nom, txt] of Object.entries(L.control)) zip.file(nom, txt);
  const blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `certificados_${L.nombreLote}.zip`;
  document.body.appendChild(a); a.click(); a.remove();
  $('#progreso-texto').textContent = `Listo: ${L.listos.length} certificados generados. Se descargó el archivo ${a.download}.`;
  cerrarLote(L);
  irA(4);
  aviso(`Se generaron ${L.listos.length} certificados. El siguiente número disponible ahora es ${SERIE}${L.n + L.listos.length}.`, 'ok');
}

/* ------------------------------------------------------------------ almacenamiento local */
function guardarAjustes() {
  try {
    const a = {}; for (const id of ['p-desde', 'p-hasta', 'p-ciudad', 'p-concepto', 'p-inmob', 'p-numero']) a[id] = $('#' + id).value;
    localStorage.setItem('cd_ajustes', JSON.stringify(a));
  } catch (e) { /* almacenamiento no disponible */ }
}
function b64(bytes) { let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s); }
function deb64(s) { const b = atob(s); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }

async function cargarPlantilla(file, tipo) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await PDFDocument.load(bytes);
  const p = pdf.getPage(0); const { width, height } = p.getSize();
  if (Math.abs(width - PAGE_W) > 2 || Math.abs(height - PAGE_H) > 2) throw new Error('La plantilla no tiene tamaño A4.');
  S.plantillas[tipo] = bytes; // solo en memoria: la plantilla firmada no se guarda en el navegador
}

/* ------------------------------------------------------------------ inicio */
async function iniciar() {
  const hoy = new Date();
  $('#p-emision').value = hoy.toISOString().slice(0, 10);
  try {
    const a = JSON.parse(localStorage.getItem('cd_ajustes') || '{}');
    for (const [k, v] of Object.entries(a)) if ($('#' + k) && v) $('#' + k).value = v;
    for (const t of ['personas', 'empresas']) localStorage.removeItem('cd_plantilla_' + t); // versiones anteriores las guardaban
  } catch (e) { /* sin almacenamiento */ }
  const tmp = await PDFDocument.create();
  S.metric = await tmp.embedFont(StandardFonts.Helvetica);

  const zona = $('#zona');
  const recibir = async (files) => {
    $('#cargando').hidden = false;
    for (const f of files) {
      try {
        if (/\.pdf$/i.test(f.name)) {
          const tipo = /empresa/i.test(f.name) ? 'empresas' : 'personas';
          await cargarPlantilla(f, tipo);
          continue;
        }
        f.orden = f.lastModified || Date.now();
        S.locales.push(f);
        const info = await cargarArchivo(f);
        if (info.tipo === 'DESCONOCIDO') aviso(`${f.name}: no se reconoció este archivo y no se usa.`, 'error');
      } catch (e) { aviso(`${f.name}: no se pudo leer (${e.message}).`, 'error'); }
    }
    $('#cargando').hidden = true;
    { const u = ultimoUsado(); const v = siguienteNumero(); if (u.max && (!v || v <= u.max)) $('#p-numero').value = String(u.siguiente); }
    pintarArchivos(); actualizarPaso3();
  };
  zona.addEventListener('dragover', (e) => { e.preventDefault(); zona.classList.add('sobre'); });
  zona.addEventListener('dragleave', () => zona.classList.remove('sobre'));
  zona.addEventListener('drop', (e) => { e.preventDefault(); zona.classList.remove('sobre'); recibir([...e.dataTransfer.files]); });
  $('#input-archivos').addEventListener('change', (e) => { recibir([...e.target.files]); e.target.value = ''; });

  $('#btn-revisar').addEventListener('click', () => {
    consolidar();
    $('#filtro').value = 'LISTO';
    S.pagina = 0;
    pintarRevision();
    irA(2);
  });
  $('#contadores').addEventListener('click', (e) => { const b = e.target.closest('[data-f]'); if (b) { $('#filtro').value = b.dataset.f; S.pagina = 0; pintarRevision(); } });
  $('#btn-reiniciar').addEventListener('click', () => { if (confirm('¿Borrar todos los archivos cargados y empezar de nuevo? (las plantillas y ajustes se conservan)')) location.reload(); });
  for (const id of ['filtro', 'buscar', 'orden', 'monto-min', 'monto-max']) $('#' + id).addEventListener('input', () => { S.pagina = 0; pintarRevision(); });
  $('#btn-excel-lista').addEventListener('click', () => { descargarExcelLista().catch((e) => aviso('No se pudo crear el Excel: ' + e.message, 'mal')); });
  $('#paginas').addEventListener('click', (e) => { if (e.target.dataset.p) { S.pagina = +e.target.dataset.p; pintarRevision(); } });
  $('#tabla-donantes').addEventListener('change', (e) => {
    const i = e.target.dataset.i; if (i === undefined) return;
    const d = S.donantes[+i];
    if (e.target.classList.contains('ed-sel')) d.sel = e.target.checked && d.estado === 'LISTO';
    const guardar = (campo, valor) => { if (typeof guardarCorreccion === 'function' && enSesion() && valor) guardarCorreccion(d.doc, { [campo]: valor }, 'Edición en Emitir certificados', '', { silencioso: true }); };
    if (e.target.classList.contains('ed-nombre')) { d.nombre = limpiar(e.target.value); d.editadoNombre = true; guardar('nombre', d.nombre); }
    if (e.target.classList.contains('ed-correo') || e.target.classList.contains('ed-correo-sel')) { d.correo = limpiar(e.target.value).toLowerCase(); d.editadoCorreo = !!d.correo; if (correoValido(d.correo)) guardar('correo', d.correo); }
    if (e.target.classList.contains('ed-dir')) d.direccion = limpiar(e.target.value);
    validar(d); pintarRevision();
  });
  $('#tabla-donantes').addEventListener('click', (e) => {
    if (e.target.classList.contains('ver')) verMuestra(+e.target.dataset.i);
    if (e.target.classList.contains('corr-doc')) { const d = S.donantes[+e.target.dataset.i]; if (d) corregirDocumento(d, !!e.target.dataset.deshacer); }
    if (e.target.classList.contains('aut-ce')) {
      const d = S.donantes[+e.target.dataset.i]; if (!d) return;
      d.ceAut = !e.target.dataset.quitar; validar(d); pintarRevision();
      if (typeof guardarCorreccion === 'function' && enSesion()) guardarCorreccion(d.doc, { autorizar_ce: d.ceAut ? 'SI' : 'NO' }, 'Autorización de CE en Emitir certificados', '', { silencioso: true });
    }
  });
  $('#barra-sel').addEventListener('click', (e) => {
    const id = e.target.id;
    if (id === 'sel-filtrados') filtrados().forEach((d) => { if (d.estado === 'LISTO') d.sel = true; });
    else if (id === 'sel-ninguno') S.donantes.forEach((d) => { d.sel = false; });
    else if (id === 'sel-campana') {
      if (typeof permisoCampana === 'function') { const g = permisoCampana(); if (!g.ok) { aviso(g.motivo, 'warn'); return; } }
      const el = S.donantes.filter((d) => d.estado === 'LISTO'); const tot = el.reduce((t, d) => t + d.total, 0);
      const obs = S.donantes.filter((d) => d.estado === 'REVISAR').length;
      if (!confirm(`CAMPAÑA ANUAL ${ejercicioActual()}\n\nSe seleccionarán las ${el.length} personas elegibles (${soles(tot)}).\n${obs} observada(s) quedan fuera hasta que se corrijan.\n\nTodavía no se crea nada: después revisarás los ejemplos y confirmarás. ¿Seleccionar a todos los elegibles?`)) return;
      el.forEach((d) => { d.sel = true; });
    } else return;
    pintarRevision();
  });
  $('#p-prueba').addEventListener('change', actualizarPaso3);
  $('#cerrar-modal').addEventListener('click', () => { $('#modal').hidden = true; });
  for (const id of ['p-desde', 'p-hasta', 'p-concepto', 'p-ciudad', 'p-inmob', 'p-numero', 'p-emision']) $('#' + id).addEventListener('change', () => {
    guardarAjustes();
    if (S.donantes.length && ['p-desde', 'p-hasta'].includes(id)) { consolidar(); pintarRevision(); } else actualizarPaso3();
  });
  $('#confirmo').addEventListener('change', actualizarPaso3);
  $('#confirmo-num').addEventListener('change', actualizarPaso3);
  $('#p-numero').addEventListener('input', () => { $('#confirmo-num').checked = false; actualizarPaso3(); });
  $('#input-plantillas').addEventListener('change', async (e) => {
    for (const f of e.target.files) {
      try {
        const tipo = /empresa/i.test(f.name) ? 'empresas' : 'personas';
        await cargarPlantilla(f, tipo);
        aviso(`Plantilla de ${tipo} cargada (${f.name}).`, 'ok');
      } catch (err) { aviso(`${f.name}: no es una plantilla válida (${err.message}).`, 'error'); }
    }
    e.target.value = '';
    actualizarPaso3();
  });
  $('#btn-generar').addEventListener('click', async () => {
    $('#btn-generar').disabled = true;
    try { await generar(); } catch (e) { aviso('Error al generar: ' + e.message, 'error'); }
    actualizarPaso3();
  });
  actualizarPaso3();
}
window.addEventListener('DOMContentLoaded', iniciar);
