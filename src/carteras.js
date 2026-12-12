/* Carteras operativas (07_CARTERAS_OPERATIVAS): importación auditada, hoja por hoja.
   - Cada hoja se reconoce por su nombre y sus columnas; las hojas de resumen o metodología no son listas de donantes.
   - La versión VIGENTE (01_VIGENTE) define los segmentos; la HISTÓRICA (02_HISTORICO) solo se audita y compara.
   - Las carteras sirven para SELECCIONAR personas. Los montos siempre se recalculan desde los reportes de pago. */
'use strict';
const CART_DIR = '07_CARTERAS_OPERATIVAS';
const ROLES = {
  maestra: ['Cartera maestra', 'Universo de referencia operativo de la cartera.'],
  candidatos: ['Candidatos a prueba', 'Personas propuestas para la primera prueba. No son certificados autorizados.'],
  pendientes: ['Pendientes de validación', 'Sin pago identificado o con validación adicional pendiente. No equivale a exclusión.'],
  solicitudes: ['Solicitudes por correo', 'Personas que pidieron su certificado por correo. Que exista la solicitud no prueba que se haya atendido.'],
  pausas: ['Pausas y reducciones', 'Personas que pidieron pausar o reducir su aporte. No es una baja definitiva.'],
  desafiliados: ['Desafiliados Niubiz', 'Personas con desafiliación registrada en Niubiz según la cartera.'],
  formularios: ['Formularios de origen', 'Respuestas de formularios (pueden repetirse por persona).'],
  nieto: ['Nieto Crea+ (cruce)', 'Personas del programa Nieto Crea+ cruzadas con la cartera.'],
  exclusiones: ['Exclusiones', 'Personas que la cartera propone excluir. Requiere validación antes de aplicarse.'],
  otra: ['Otra lista', 'Hoja con documentos, sin un uso definido.'],
};
/* Hojas que se reconocen por su nombre. null = no es una lista de donantes. */
function rolDeHoja(nombre, archivo) {
  const n = sinTildes(nombre).replace(/\s+/g, '_');
  if (/^(resumen|fuentes_criterios|metodologia|indice|leeme|notas?)$/.test(n)) return null;
  if (/^pagos_confirmados/.test(n)) return 'pagos';
  if (/cartera_maestra/.test(n)) return 'maestra';
  if (/cartera_prueba|importacion_plataforma/.test(n)) return 'candidatos';
  if (/pendientes/.test(n)) return 'pendientes';
  if (/solicitudes/.test(n)) return 'solicitudes';
  if (/pausa|reduccion/.test(n)) return 'pausas';
  if (/desafiliad/.test(n)) return 'desafiliados';
  if (/formulario/.test(n)) return 'formularios';
  if (/nieto/.test(n)) return 'nieto';
  if (/exclusion/.test(n)) return 'exclusiones';
  if (archivo && /lote_prueba|prueba/i.test(archivo)) return 'candidatos';
  return 'otra';
}
// DNI/RUC desde texto o número (Excel puede guardar 20123456789 como 2.0123456789E10 o quitar el 0 inicial).
const docDe = (v) => { const t = limpiar(v); return /^\d+(\.\d+)?e\+?\d+$/i.test(t) ? normDoc(Number(t).toFixed(0)) : normDoc(t.replace(/\.0+$/, '')); };
const pareceDoc = (v) => { const d = docDe(v); return d.length === 8 || d.length === 11; };

/* Encabezado y columnas de UNA hoja (cada hoja se analiza por separado). */
function analizarHoja(filas) {
  for (let i = 0; i < Math.min(30, filas.length); i++) {
    const cab = filas[i].map(sinTildes);
    const muestra = filas.slice(i + 1, i + 41).filter((r) => r.some((c) => limpiar(c)));
    if (!muestra.length) continue;
    // Columna de documento: por nombre (DNI/RUC, documento…) y confirmada por sus valores (mayoría con 8 u 11 dígitos).
    const cands = cab.map((c, k) => [c, k]).filter(([c]) => /(^|[^a-z])(dni|ruc)([^a-z]|$)|documento|^doc\b|identificacion|num\.? iden/.test(c));
    const col = cands.map(([, k]) => k).find((k) => muestra.filter((r) => pareceDoc(r[k])).length >= Math.max(1, muestra.length * 0.5));
    if (col === undefined) continue;
    const buscar = (re) => cab.findIndex((c) => re.test(c));
    return {
      fila: i, doc: col, nombre: buscar(/^nombre/), correo: buscar(/^correo|e-?mail/), id: buscar(/^id_cartera|^id cartera/),
      monto: buscar(/^monto/), estados: cab.map((c, k) => [c, k]).filter(([c]) => /estado|prioridad|tratamiento|tipo de solicitud|preparacion|motivo|segmento|programa/.test(c)).slice(0, 3).map(([, k]) => k),
      // Columnas que pueden confirmar una baja (estado de afiliación, del proveedor u operativo, o «desafiliación corroborada»).
      afil: cab.map((c, k) => [c, k]).filter(([c]) => /afiliacion|estado proveedor|estado formulario|estado operativo|corroborad/.test(c)).map(([, k]) => k),
      cab: filas[i],
    };
  }
  return null;
}

/* Lee la carpeta. Devuelve un estado claro: inexistente, sin acceso, vacía o con archivos. */
async function leerCarteras() {
  Pn.importacion = { estado: 'leyendo', mensaje: 'Leyendo carteras…', archivos: [] };
  Pn.segmentos = []; Pn.carteras = Pn.segmentos;
  try { await graph('GET', rutaDrive(CART_DIR)); }
  catch (e) {
    Pn.importacion = e.status === 404
      ? { estado: 'inexistente', mensaje: `No existe la carpeta ${CART_DIR} dentro de "${M.cfg.carpeta}".`, archivos: [] }
      : e.status === 403 || e.status === 401
        ? { estado: 'denegado', mensaje: `Tu cuenta no tiene acceso a la carpeta ${CART_DIR}.`, archivos: [] }
        : { estado: 'error', mensaje: `No se pudo abrir la carpeta ${CART_DIR}: ${e.message}`, archivos: [] };
    return;
  }
  let items;
  try { items = await listarTodo(CART_DIR); }
  catch (e) { Pn.importacion = { estado: e.status === 403 ? 'denegado' : 'error', mensaje: `No se pudo listar ${CART_DIR}: ${e.message}`, archivos: [] }; return; }
  const archivos = [];
  for (const it of items) {
    if (/^~\$/.test(it.name)) continue;
    const version = /01_VIGENTE/i.test(it.rel) ? 'vigente' : /02_HISTORICO/i.test(it.rel) ? 'historica' : 'sin carpeta';
    const A = { archivo: it.name, rel: it.rel, version, modificado: it.lastModifiedDateTime ? new Date(it.lastModifiedDateTime) : null, hojas: [], estado: 'ok', mensaje: '' };
    archivos.push(A);
    if (!/\.(csv|xlsx)$/i.test(it.name)) { A.estado = 'no_reconocido'; A.mensaje = 'Formato no admitido (usa .xlsx o .csv).'; continue; }
    let bytes;
    try { bytes = await descargar(it); } catch (e) { A.estado = 'error_descarga'; A.mensaje = e.message; continue; }
    try {
      let hojas;
      if (/\.xlsx$/i.test(it.name)) hojas = await leerXLSX(bytes);
      else { const f = []; recorrerCSV(await decodificar(bytes), (r) => f.push(r)); hojas = [{ nombre: it.name.replace(/\.csv$/i, ''), filas: f }]; }
      for (const h of hojas) {
        const rol = rolDeHoja(h.nombre, it.name);
        const H = { hoja: h.nombre, rol, filas: 0, validos: 0, descartados: 0, duplicados: 0, regs: new Map(), nota: '' };
        A.hojas.push(H);
        if (rol === null) { H.nota = 'Hoja informativa (resumen o metodología): no es una lista de donantes.'; continue; }
        const an = analizarHoja(h.filas);
        if (!an) { H.nota = 'No se encontró una columna de DNI/RUC.'; H.rol = rol === 'otra' ? null : rol; H.sinDoc = true; continue; }
        if (rol === 'pagos') H.nota = 'Pagos según Codex: solo referencia. Los montos se recalculan desde los reportes.';
        for (const r of h.filas.slice(an.fila + 1)) {
          if (!r.some((c) => limpiar(c))) continue;
          H.filas++;
          const doc = docDe(r[an.doc]);
          if (!(doc.length === 8 || doc.length === 11)) { H.descartados++; continue; }
          H.validos++;
          if (H.regs.has(doc)) { H.duplicados++; H.regs.get(doc).veces++; continue; }
          H.regs.set(doc, { veces: 1,
            doc, nombre: an.nombre >= 0 ? limpiar(r[an.nombre]) : '', correo: an.correo >= 0 ? limpiar(r[an.correo]).toLowerCase() : '',
            id: an.id >= 0 ? limpiar(r[an.id]) : '', montoRef: an.monto >= 0 ? numero(r[an.monto]) : NaN,
            detalle: an.estados.map((k) => limpiar(r[k])).filter(Boolean).join(' · '),
            bajas: evidenciasBaja(an.afil.map((k) => [limpiar(an.cab[k]), limpiar(r[k])]).filter(([, v]) => v), `${A.archivo} › ${H.hoja}`),
          });
        }
      }
      if (!A.hojas.some((h) => h.regs.size)) { A.estado = 'no_reconocido'; A.mensaje = 'Ninguna hoja tiene una lista de DNI/RUC.'; }
    } catch (e) { A.estado = 'error_proceso'; A.mensaje = e.message; }
  }
  // Segmentos: SOLO de la versión vigente (si no hay vigente, de la histórica más reciente). Mismo rol en varias hojas o archivos = un segmento, sin duplicar.
  const fuente = archivos.some((a) => a.version === 'vigente' && a.estado === 'ok') ? 'vigente' : 'historica';
  const porRol = new Map();
  for (const A of archivos.filter((a) => a.version === fuente && a.estado === 'ok')) {
    for (const H of A.hojas) {
      if (!H.rol || H.rol === 'pagos' || !H.regs.size) continue;
      const s = porRol.get(H.rol) || { id: H.rol, rol: H.rol, nombre: ROLES[H.rol][0], def: ROLES[H.rol][1], version: fuente, origen: [], filas: 0, validos: 0, regs: new Map() };
      s.origen.push(`${A.archivo} › ${H.hoja}`); s.filas += H.filas; s.validos += H.validos;
      for (const [d, r] of H.regs) { if (!s.regs.has(d)) s.regs.set(d, { ...r }); else { const x = s.regs.get(d); x.veces += r.veces || 1; x.bajas = [...(x.bajas || []), ...(r.bajas || [])]; } }
      porRol.set(H.rol, s);
    }
  }
  const orden = ['maestra', 'candidatos', 'desafiliados', 'pausas', 'solicitudes', 'pendientes', 'nieto', 'formularios', 'exclusiones', 'otra'];
  Pn.segmentos = orden.filter((r) => porRol.has(r)).map((r) => { const s = porRol.get(r); s.docs = new Set(s.regs.keys()); return s; });
  Pn.carteras = Pn.segmentos;
  // Comparación con la histórica: personas que solo están en la versión anterior.
  const vig = new Set(); const hist = new Set();
  for (const A of archivos) for (const H of A.hojas) if (H.rol === 'maestra' || H.rol === 'candidatos') for (const d of H.regs.keys()) (A.version === 'vigente' ? vig : hist).add(d);
  const soloHist = [...hist].filter((d) => !vig.has(d)).length;
  const ok = archivos.filter((a) => a.estado === 'ok').length;
  Pn.importacion = {
    estado: !archivos.length ? 'vacia' : ok ? 'ok' : 'sin_listas', archivos, fuente, soloHist,
    mensaje: !archivos.length ? `La carpeta ${CART_DIR} está vacía.` : ok ? `Importación correcta: ${ok} de ${archivos.length} archivo(s) con listas de donantes. Los segmentos salen de la versión ${fuente}.` : 'Se encontraron archivos, pero ninguno tiene una lista de DNI/RUC reconocible.',
  };
}

/* Cruce de un segmento con los pagos actualizados del ejercicio. */
function cruceSegmento(s) {
  const E = anioEj(); const conPago = new Set();
  for (const p of S.pagos.values()) if (p.ok && p.doc) conPago.add(p.doc);
  const porDoc = new Map(S.donantes.map((d) => [d.doc, d]));
  const r = { filas: s.filas, validos: s.validos, unicos: s.docs.size, encontrados: 0, sinCoincidencia: [], conAportes: 0, monto: 0, emitidos: 0, observados: 0, elegibles: [] };
  for (const doc of s.docs) {
    if (conPago.has(doc)) r.encontrados++; else r.sinCoincidencia.push(doc);
    const d = porDoc.get(doc);
    if (d) { r.conAportes++; r.monto += d.total; if (d.estado === 'REVISAR') r.observados++; if (d.estado === 'LISTO') r.elegibles.push(d); }
    if (S.emitidos.has(claveEm(doc, E)) || (S.previos.get(doc) || []).some((x) => !x.anio || x.anio === E)) r.emitidos++;
  }
  return r;
}

const ESTADO_IMP = { ok: ['Importación correcta', 'ok'], vacia: ['Carpeta vacía', 'warn'], inexistente: ['Carpeta inexistente', 'mal'], denegado: ['Acceso denegado', 'mal'], error: ['Error de lectura', 'mal'], sin_listas: ['Sin listas reconocidas', 'warn'], leyendo: ['Leyendo…', ''] };
const ESTADO_ARCH = { ok: ['Importado', 'ok'], no_reconocido: ['No reconocido', 'warn'], error_descarga: ['Error de descarga', 'mal'], error_proceso: ['Error de procesamiento', 'mal'] };

/* Auditoría de la importación (se muestra en Fuentes de datos y en Carteras). */
function htmlAuditoriaCarteras() {
  const I = Pn.importacion;
  if (!I) return `<p class="muted">Las carteras se leen al leer la carpeta.</p>`;
  const [t, c] = ESTADO_IMP[I.estado] || [I.estado, ''];
  return `<p><span class="etq ${c}">${t}</span> ${esc(I.mensaje)}</p>
  ${I.archivos.length ? `<div class="tabla-scroll"><table><thead><tr><th>Archivo</th><th>Versión</th><th>Modificado</th><th>Estado</th><th>Hoja</th><th>Uso</th><th class="num">Filas</th><th class="num">Importados</th><th class="num">Descartados</th><th class="num">Duplicados</th></tr></thead><tbody>
  ${I.archivos.map((A) => {
    const [ta, ca] = ESTADO_ARCH[A.estado];
    const cabeza = `<td rowspan="${Math.max(1, A.hojas.length)}"><b>${esc(A.archivo)}</b>${A.mensaje ? `<br><span class="small muted">${esc(A.mensaje)}</span>` : ''}</td><td rowspan="${Math.max(1, A.hojas.length)}">${A.version === 'vigente' ? '<span class="etq ok">Vigente</span>' : A.version === 'historica' ? '<span class="etq">Histórica</span>' : esc(A.version)}</td><td rowspan="${Math.max(1, A.hojas.length)}" class="small">${A.modificado ? A.modificado.toLocaleDateString('es-PE') : '—'}</td><td rowspan="${Math.max(1, A.hojas.length)}"><span class="etq ${ca}">${ta}</span></td>`;
    if (!A.hojas.length) return `<tr>${cabeza}<td colspan="6" class="muted">—</td></tr>`;
    return A.hojas.map((H, k) => `<tr>${k === 0 ? cabeza : ''}<td>${esc(H.hoja)}</td><td class="small">${H.rol && ROLES[H.rol] ? ROLES[H.rol][0] : H.rol === 'pagos' ? 'Referencia (no se usa para montos)' : `<span class="muted">${esc(H.nota || 'No se usa')}</span>`}</td>
      <td class="num">${H.rol === null ? '—' : fmt(H.filas)}</td><td class="num">${H.rol === null ? '—' : fmt(H.regs.size)}</td><td class="num">${H.rol === null ? '—' : fmt(H.descartados)}</td><td class="num">${H.rol === null ? '—' : fmt(H.duplicados)}</td></tr>`).join('');
  }).join('')}</tbody></table></div>
  <p class="small muted">Filas = registros con datos en la hoja · Importados = personas únicas con DNI/RUC válido · Descartados = sin DNI/RUC válido · Duplicados = la misma persona repetida en la hoja.${I.soloHist ? ` La versión histórica tiene ${fmt(I.soloHist)} persona(s) que no están en la vigente (no se usan).` : ''}</p>` : ''}`;
}

function pintarCarteras() {
  const E = anioEj(); const I = Pn.importacion;
  const segs = Pn.segmentos || [];
  const sel = Pn.segVer ? segs.find((s) => s.id === Pn.segVer) : null;
  let detalle = '';
  if (sel) {
    const cr = cruceSegmento(sel); const porDoc = new Map(S.donantes.map((d) => [d.doc, d]));
    const filas = [...sel.regs.values()].map((r) => ({ r, d: porDoc.get(r.doc) })).sort((a, b) => (b.d ? b.d.total : -1) - (a.d ? a.d.total : -1));
    detalle = `<div class="tarjeta" id="detalle-seg" style="margin-top:14px"><h3>${esc(sel.nombre)} · ${fmt(cr.unicos)} personas</h3>
      <p class="small muted">Origen: ${sel.origen.map(esc).join(' · ')}. "Referencia cartera" es el monto que traía el archivo: <b>no se usa</b>; el certificado usa el aporte recalculado.</p>
      <div class="filtros"><button class="sec" data-exp-sin="${esc(sel.id)}" ${cr.sinCoincidencia.length ? '' : 'disabled'}>Exportar los ${fmt(cr.sinCoincidencia.length)} sin coincidencia</button>
        <button class="sec" data-usar-cartera="${esc(sel.id)}" ${cr.elegibles.length ? '' : 'disabled'}>Seleccionar sus ${fmt(cr.elegibles.length)} elegibles para emitir</button><button class="link" data-seg-ver="">Cerrar detalle</button></div>
      <div class="tabla-scroll"><table><thead><tr><th>Nombre</th><th>DNI/RUC</th><th>ID cartera</th><th>Dato de la cartera</th><th class="num">Aporte ${E} recalculado</th><th class="num">Referencia cartera</th><th>Estado</th><th></th></tr></thead><tbody>
      ${filas.slice(0, 600).map(({ r, d }) => `<tr><td>${esc((d && d.nombre) || r.nombre)}</td><td>${esc(r.doc)}</td><td class="small">${esc(r.id)}</td><td class="small">${esc(r.detalle)}</td>
        <td class="num">${d ? soles(d.total) : '<span class="muted">sin pagos en ' + E + '</span>'}</td><td class="num muted">${Number.isFinite(r.montoRef) ? soles(r.montoRef) : '—'}${d && Number.isFinite(r.montoRef) && Math.abs(r.montoRef - d.total) > 0.005 ? ' <span class="etq warn">difiere</span>' : ''}</td>
        <td>${d ? (d.estado === 'LISTO' ? '<span class="etq ok">Elegible</span>' : d.estado === 'EMITIDO' ? '<span class="etq">Ya emitido</span>' : '<span class="etq mal">Observado</span>') : '<span class="etq warn">Sin coincidencia en ' + E + '</span>'}</td>
        <td><button class="sec" data-ficha="${esc(r.doc)}" style="padding:4px 10px">Ficha</button></td></tr>`).join('')}
      </tbody></table></div>${filas.length > 600 ? `<p class="small muted">Se muestran 600 de ${fmt(filas.length)}.</p>` : ''}</div>`;
  }
  $('#mod-carteras').innerHTML = `<h2 class="h-mod">Carteras operativas</h2>
  <p class="sub">Listas preparadas (por ejemplo, por Codex) para <b>elegir a quién emitir</b>. Se usa la versión vigente; la histórica solo se compara. El monto de cada certificado siempre se recalcula desde los reportes de pago, nunca desde la cartera.</p>
  ${segs.length ? `<div class="grid-seg">${segs.map((s) => { const c = cruceSegmento(s); const m = (t, v, fuerte) => `<div><span>${t}</span><b class="${fuerte ? 'fuerte' : ''}">${v}</b></div>`;
      return `<div class="seg"><h3>${esc(s.nombre)}</h3><p class="small muted">${esc(s.def)}</p>
        <div class="seg-m">${m('Filas de origen', fmt(c.filas))}${m('DNI/RUC válidos', fmt(c.validos))}${m('Personas únicas', fmt(c.unicos))}${m('Con pagos (cualquier año)', fmt(c.encontrados))}${m('Sin coincidencia', fmt(c.sinCoincidencia.length))}${m(`Con aportes ${E}`, fmt(c.conAportes))}${m(`Monto ${E} recalculado`, soles(c.monto))}${m(`Con certificado ${E}`, fmt(c.emitidos))}${m('Observados', fmt(c.observados))}${m('Elegibles', fmt(c.elegibles.length), true)}</div>
        <div class="filtros" style="margin-bottom:0"><button class="sec" data-seg-ver="${esc(s.id)}">Ver personas</button><button class="link" data-usar-cartera="${esc(s.id)}" ${c.elegibles.length ? '' : 'disabled'}>Seleccionar ${fmt(c.elegibles.length)} elegibles</button></div></div>`; }).join('')}</div>
    <p class="small muted">Los segmentos se superponen (una persona puede estar en varios): no se suman entre sí. "Con pagos" usa todos los reportes cargados; "Con aportes ${E}" solo los pagos válidos del ejercicio. ${S.pagos.size ? '' : '<b>Todavía no hay reportes de pago leídos: los cruces saldrán en cero hasta leerlos.</b>'}</p>`
    : `<div class="vacio-mod"><p><b>${I ? esc(I.mensaje) : 'Las carteras todavía no se han leído.'}</b></p><p>Los archivos (.xlsx o .csv con una columna DNI/RUC) van en <b>${CART_DIR}/01_VIGENTE</b> (versión actual) y <b>02_HISTORICO</b> (versiones anteriores). Después pulsa <b>Leer la carpeta otra vez</b> en Fuentes de datos.</p></div>`}
  ${detalle}
  <details class="mas" ${segs.length ? '' : 'open'}><summary>Auditoría de la importación</summary>${htmlAuditoriaCarteras()}</details>`;
}

function exportarSinCoincidencia(id) {
  const s = (Pn.segmentos || []).find((x) => x.id === id); const c = cruceSegmento(s);
  descargarCSV(`sin_coincidencia_${id}.csv`, [['segmento', 'dni_ruc', 'nombre', 'id_cartera', 'dato_cartera', 'motivo'],
    ...c.sinCoincidencia.map((d) => { const r = s.regs.get(d); return [s.nombre, d, r.nombre, r.id, r.detalle, 'No aparece en los reportes de pago cargados']; })]);
}

/* Evidencias de baja de una fila de la cartera: plataforma, fecha y fuente. Solo cuentan bajas registradas o
   corroboradas; nunca solicitudes, pausas, «no consta» ni «no identificado». */
function evidenciasBaja(pares, hoja) {
  const app = pares.find(([c]) => /aplicativo/.test(sinTildes(c)));
  const platFila = app ? plataformaDeTexto(app[1]) : '';
  const fechaDe = (v) => { const m = String(v).match(/\d{1,2}\/\d{1,2}\/\d{4}|\d{4}-\d{2}-\d{2}/); return m ? fecha(m[0]) : null; };
  const out = [];
  for (const [cab, v] of pares) {
    const t = sinTildes(v), c = sinTildes(cab);
    const baja = /desafiliacion (registrada|confirmada)|^desafiliad[oa]$|^dad[oa] de baja$/.test(t) && !/solicit|pausa|no consta|no identificad/.test(t);
    const corroborada = /desafiliacion.*(corroborada|confirmada)/.test(c) && /^(true|verdadero|si|1|x)$/.test(t);
    if (!baja && !corroborada) continue;
    out.push({ plataforma: plataformaDeTexto(corroborada ? cab : v) || platFila || 'Desconocida', sub: '', estado: 'DESAFILIADO', f: baja ? fechaDe(v) : null,
      archivo: `Cartera › ${hoja} › ${cab}`, texto: corroborada ? `${cab} = Sí` : v, cartera: true });
  }
  for (const e of out) if (!e.f) { const o = out.find((x) => x.f && x.plataforma === e.plataforma); if (o) e.f = o.f; } // «corroborada» toma la fecha de la baja de la misma fila
  return out;
}

/* Estado de afiliación del donante en el ejercicio, con la evidencia que lo sustenta:
   CONFIRMADA   cada plataforma en la que aportó tiene una baja fechada, no hay suscripciones vigentes ni aportes posteriores;
   REVISAR      hay baja, pero también aportes posteriores a ella;
   ACTIVA       alguna suscripción sigue activa según su evidencia más reciente;
   INSUFICIENTE hay datos, pero no alcanzan (plataforma sin evidencia, baja sin fecha o sin plataforma, estados no concluyentes).
   La falta de datos de una plataforma (p. ej. AFRUS o MC Procesos) nunca se toma como baja. */
const AFIL_BAJA = /^(CANCELED|CANCELLED|CANCELADO|CANCELADA|DESAFILIADO|DESAFILIADA)$/;
const AFIL_ACTIVA = /^(ACTIVE|ACTIVO|ACTIVA|AFILIADO|AFILIADA)$/;
const fTxtAfil = (f) => (f ? `${String(f.d).padStart(2, '0')}/${String(f.m).padStart(2, '0')}/${f.y}` : 'sin fecha');
const evAfil = (e) => `${e.plataforma}, ${fTxtAfil(e.f)}, ${e.cartera ? e.archivo : `reporte ${e.archivo}${e.sub ? ` (suscripción ${e.sub})` : ''}`}`;
/* MC Procesos no informa la baja: quien se desafilia deja de aparecer en el reporte del mes siguiente.
   Regla (inferencia, nunca confirmada): con cobros de MC (de cualquier resultado) en al menos MC_MIN_MESES de los
   MC_VENTANA meses cerrados anteriores al último mes cerrado, y ninguno en el último mes cerrado.
   «Mes cerrado» se mide contra la última fecha que traen los reportes de MC, no contra el día de hoy. */
const MC_VENTANA = 6, MC_MIN_MESES = 3;
let mcCache = { n: -1, ult: null, porDoc: null };
function mcMeses() {
  const n = S.pagos ? S.pagos.size : 0;
  if (mcCache.n === n) return mcCache;
  const porDoc = new Map(); let max = 0;
  if (S.pagos) for (const p of S.pagos.values()) {
    if (p.plataforma !== 'MC Procesos' || !p.doc || !p.f) continue;
    const doc = S.docCorregido.get(p.doc) || p.doc;
    const k = p.f.y * 12 + (p.f.m - 1);
    if (k > max) max = k;
    const e = porDoc.get(doc) || { meses: new Set(), ult: null };
    e.meses.add(k); if (!e.ult || fkey(p.f) > fkey(e.ult)) e.ult = p.f; porDoc.set(doc, e);
  }
  mcCache = { n, ult: max ? max - 1 : null, porDoc }; // último mes cerrado = el anterior al último mes con datos
  return mcCache;
}
function bajaInferidaMC(doc) {
  const { ult, porDoc } = mcMeses(); const e = porDoc && porDoc.get(doc);
  if (!e || ult == null || e.meses.has(ult) || [...e.meses].some((k) => k > ult)) return null;
  let n = 0; for (let k = ult - MC_VENTANA; k < ult; k++) if (e.meses.has(k)) n++;
  if (n < MC_MIN_MESES) return null;
  const mm = (k) => `${String((k % 12) + 1).padStart(2, '0')}/${Math.floor(k / 12)}`;
  return { plataforma: 'MC Procesos', sub: '', estado: 'DESAFILIADO', f: e.ult, inferida: true, sinId: true,
    archivo: `MC: último cobro ${fTxtAfil(e.ult)}, sin cobros en ${mm(ult)}` };
}
function desafiliacion(d) {
  const docs = [d.doc, ...(d.docDe || [])]; // el documento correcto y los mal escritos que se le unieron
  const recs = docs.flatMap((x) => [...((S.afiliaciones && S.afiliaciones.get(x)) || new Map()).values()]);
  if (!recs.some((r) => r.plataforma === 'MC Procesos' && AFIL_BAJA.test(r.estado))) { const b = bajaInferidaMC(d.doc); if (b) recs.push(b); }
  for (const c of Pn.segmentos || []) for (const x of docs) { const r = c.regs.get(x); if (r && r.bajas) recs.push(...r.bajas); }
  if (!recs.length) return null;
  const porPlat = new Map();
  for (const r of recs) { const l = porPlat.get(r.plataforma) || []; l.push(r); porPlat.set(r.plataforma, l); }
  const ev = [], insuf = []; let revisar = '';
  for (const [P, l] of porPlat) {
    const bajas = l.filter((r) => AFIL_BAJA.test(r.estado));
    const ult = bajas.filter((r) => r.f).sort((a, b) => fkey(b.f) - fkey(a.f))[0];
    for (const r of l.filter((x) => !AFIL_BAJA.test(x.estado))) {
      // FAILED (último cobro rechazado) no es una baja ni una suscripción vigente: no anula una baja ya registrada.
      if (/^FAILED$/.test(r.estado) && bajas.length) continue;
      // Superada por una baja posterior de la misma plataforma que no distingue suscripción (cartera o fila sin id).
      if (r.f && bajas.some((b) => b.f && fkey(b.f) > fkey(r.f) && (b.cartera || b.sinId || r.sinId))) continue;
      if (AFIL_ACTIVA.test(r.estado)) {
        if (r.f || !bajas.length) return { estado: 'ACTIVA', texto: `Afiliación activa: ${evAfil(r)}`, ev: [r] };
        insuf.push(`${P}: afiliación activa sin fecha y una baja registrada; no se sabe cuál es más reciente`);
      } else insuf.push(`${P}: estado ${r.estado} (${evAfil(r)})`);
    }
    if (P === 'Desconocida' || !bajas.length) continue;
    if (!ult) { insuf.push(`${P}: baja sin fecha (${evAfil(bajas[0])})`); continue; }
    ev.push(ult);
    const post = d.pagos.filter((p) => p.plataforma === P && p.f && fkey(p.f) > fkey(ult.f));
    if (post.length && !revisar) revisar = `aporte del ${fTxtAfil(post[post.length - 1].f)} en ${P} posterior a la baja (${evAfil(ult)})`;
  }
  for (const P of new Set(d.pagos.map((p) => p.plataforma))) {
    if (!ev.some((e) => e.plataforma === P) && !insuf.some((t) => t.startsWith(P + ':'))) insuf.push(`${P}: tiene aportes y no hay evidencia de baja en esa plataforma`);
  }
  const otras = (porPlat.get('Desconocida') || []).filter((r) => AFIL_BAJA.test(r.estado)).map((r) => `${r.texto || r.estado} (${r.archivo}, sin plataforma)`);
  if (revisar) return { estado: 'REVISAR', texto: `Desafiliación por revisar: ${revisar}${insuf.length ? '; ' + insuf.join('; ') : ''}`, ev };
  if (insuf.length || !ev.length) return { estado: 'INSUFICIENTE', texto: `Desafiliación con información insuficiente: ${[...insuf, ...otras].join('; ')}`, ev };
  // Las bajas de AFRUS salen del estado «cancelada» de su reporte de suscripciones: se muestran como inferidas.
  const inferida = ev.every((e) => e.inferida);
  return { estado: 'CONFIRMADA', texto: `Desafiliación ${inferida ? 'inferida' : 'confirmada'}: ${ev.map(evAfil).join(' · ')}`, ev };
}
function notaDesafiliacion(d) {
  const x = desafiliacion(d);
  return x ? `<br><span class="${x.estado === 'REVISAR' ? 'aviso-envio' : 'muted'}">${esc(x.texto)}</span>` : '';
}
