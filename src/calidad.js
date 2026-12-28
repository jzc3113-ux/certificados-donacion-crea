/* Fase 3: correcciones manuales permanentes, calidad de datos, ficha por pestañas, bandeja de trabajo,
   segmentos guardados, cierre anual y ciclo de vida del certificado.
   Reglas: nada se borra ni se fusiona solo; cada cambio queda con responsable, fecha y fuente de verificación. */
'use strict';
const RUTA_CORR = '02_BASE_DONANTES/Correcciones_Manuales.xlsx';
const CORR_COLS = ['fecha_registro', 'documento', 'tipo', 'campo', 'valor', 'valor_anterior', 'fuente_verificacion', 'responsable', 'observacion', 'referencia'];
const CORR_PLANTILLA_B64 = '/*__CORRECCIONES_B64__*/';
const RUTA_SEGMENTOS = '03_CONTROL/segmentos_guardados.json';
const rutaCierre = (E) => `03_CONTROL/cierre_ejercicio_${E}.json`;
const FUENTES_VERIF = ['Formulario del donante', 'Correo del donante', 'Llamada o mensaje con el donante', 'Documento de identidad mostrado por el donante', 'Base de donantes', 'Cartera Codex', 'Contabilidad', 'Otra (detallar en observación)'];
const CAMPOS = { nombre: 'Nombre completo', correo: 'Correo electrónico', celular: 'Celular', observaciones: 'Observaciones' };
const Q = { corr: null, filas: [], tile: 'sinnombre', imp: null, segGuardados: [], cierre: {}, tab: 'resumen', doc: '' };

const yoCorreo = () => (typeof M !== 'undefined' && M.yo ? (M.yo.mail || M.yo.userPrincipalName || M.yo.displayName || '') : '');
const fechaCorta = (iso) => { const d = new Date(iso); return isNaN(d) ? String(iso || '—') : d.toLocaleString('es-PE', { dateStyle: 'short', timeStyle: 'short' }); };

/* ------------------------------------------------------------ Correcciones_Manuales.xlsx (solo se agregan filas) */
async function abrirCorrecciones(crear) {
  let item;
  try { item = await graph('GET', rutaDrive(RUTA_CORR)); }
  catch (e) {
    if (e.status !== 404) throw e;
    if (!crear) return null;
    item = await subir(RUTA_CORR, deb64(CORR_PLANTILLA_B64));
    aviso('Se creó "Correcciones_Manuales.xlsx" en 02_BASE_DONANTES. Ahí quedan guardadas todas las correcciones.', 'ok');
  }
  Q.corr = { base: `${M.driveBase}/items/${item.id}/workbook/tables/Correcciones`, webUrl: item.webUrl || '' };
  return Q.corr;
}
async function leerCorrecciones() {
  S.correccionesError = '';
  const c = await abrirCorrecciones(false);
  Q.filas = [];
  if (c) {
    for (let salto = 0; ; salto += 500) {
      const v = (await graph('GET', `${c.base}/rows?$top=500&$skip=${salto}`)).value || [];
      for (const f of v) {
        const r = Object.fromEntries(CORR_COLS.map((k, i) => [k, limpiar(f.values[0][i])]));
        if (r.documento || r.referencia) Q.filas.push(r);
      }
      if (v.length < 500) break;
    }
  }
  aplicarCorrecciones();
}
/* La última fila de cada documento y campo es la que vale. Un valor vacío quita la corrección (vuelve a lo importado). */
function aplicarCorrecciones() {
  S.correcciones = new Map(); S.docCorregido = new Map(); S.excluidos = new Map(); S.noDuplicado = new Set(); S.asignados = new Map();
  Q.solicitudes = new Map();
  for (const r of Q.filas) {
    const doc = normDoc(r.documento);
    if (r.tipo === 'DATOS') {
      const m = S.correcciones.get(doc) || {};
      m[r.campo] = { valor: r.valor, fuente: r.fuente_verificacion, responsable: r.responsable, fecha: r.fecha_registro, observacion: r.observacion };
      S.correcciones.set(doc, m);
    } else if (r.tipo === 'CORREGIR_DOC') { if (normDoc(r.valor)) S.docCorregido.set(doc, normDoc(r.valor)); else S.docCorregido.delete(doc); }
    else if (r.tipo === 'EXCLUIR_PAGO') S.excluidos.set(r.referencia, r);
    else if (r.tipo === 'INCLUIR_PAGO') S.excluidos.delete(r.referencia);
    else if (r.tipo === 'NO_DUPLICADO') S.noDuplicado.add(r.referencia);
    else if (r.tipo === 'ASIGNAR_PAGO') { if (r.valor) S.asignados.set(r.referencia, normDoc(r.valor)); else S.asignados.delete(r.referencia); }
    else if (r.tipo === 'SOLICITUD_RECTIFICACION' || r.tipo === 'SOLICITUD_ANULACION') Q.solicitudes.set(r.referencia + '|' + r.tipo, { ...r, doc, estado: 'Pendiente de Contabilidad' });
    else if (r.tipo === 'SOLICITUD_ATENDIDA') for (const [k, s] of Q.solicitudes) if (s.referencia === r.referencia && s.estado.startsWith('Pendiente')) { s.estado = 'Atendida'; s.resultado = r.valor; s.atendidaPor = r.responsable; s.atendidaEl = r.fecha_registro; Q.solicitudes.set(k, s); }
  }
  S.corrVersion = (S.corrVersion || 0) + 1;
}
/* Agrega filas al Excel de correcciones. Nunca sobrescribe ni borra filas existentes. */
async function agregarCorrecciones(filas, { silencioso = false } = {}) {
  if (!enSesion()) { aviso('Inicia sesión para que la corrección quede guardada en SharePoint.', 'warn'); return false; }
  if (!filas.length) return true;
  try {
    const c = Q.corr || await abrirCorrecciones(true);
    await graph('POST', `${c.base}/rows`, { values: filas.map((f) => CORR_COLS.map((k) => (f[k] == null ? '' : String(f[k])))) });
  } catch (e) { aviso('No se pudo guardar en SharePoint: ' + e.message + '. No se cambió nada.', 'error'); return false; }
  Q.filas.push(...filas);
  aplicarCorrecciones();
  if (!silencioso) {
    // Recalcular sin perder selecciones y repintar lo visible.
    consolidar(); Pn.clave = '';
    if (U.paso === 2 && !$('#paso2').hidden) pintarRevision();
    refrescarModulo();
  }
  return true;
}
function valorActual(doc, campo) {
  const d = S.donantes.find((x) => x.doc === doc);
  if (!d) { const c = S.correcciones.get(doc); return c && c[campo] ? c[campo].valor : ''; }
  return { nombre: d.nombre, correo: d.correo, celular: d.celular, observaciones: d.observacion }[campo] || '';
}
/* Los lotes guardan el correo que la persona tenía al emitir. Si entonces no tenía y después se corrigió o se eligió uno,
   se usa el actual (solo en pantalla y al enviar; el manifiesto original no se modifica). */
function completarCorreo(f) {
  if (!f || correoValido(f.correo)) return f;
  const doc = normDoc(f.documento);
  const c = S.correcciones && S.correcciones.get(doc); const v = c && c.correo && limpiar(c.correo.valor).toLowerCase();
  const d = !(v && correoValido(v)) && S.donantes.find((x) => x.doc === doc);
  const actual = v && correoValido(v) ? v : d && correoValido(d.correo) ? d.correo : '';
  if (actual) { f.correoEmitido = f.correo || ''; f.correo = actual; }
  return f;
}
async function guardarCorreccion(doc, cambios, fuente, observacion = '', op = {}) {
  const filas = Object.entries(cambios).map(([campo, valor]) => ({
    fecha_registro: new Date().toISOString(), documento: doc, tipo: op.tipo || 'DATOS', campo, valor: limpiar(valor),
    valor_anterior: op.tipo && op.tipo !== 'DATOS' ? '' : valorActual(doc, campo), fuente_verificacion: fuente, responsable: yoCorreo(), observacion, referencia: op.referencia || '',
  }));
  const ok = await agregarCorrecciones(filas, op);
  if (ok && !op.silencioso) aviso(op.mensaje || `Guardado en SharePoint (${filas.length} cambio${filas.length > 1 ? 's' : ''}).`, 'ok');
  return ok;
}

/* ------------------------------------------------------------ calidad de datos */
const tokens = (n) => new Set(sinTildes(n).split(/[^a-zñ]+/).filter((t) => t.length >= 3));
function nombresContradictorios(lista) {
  for (let i = 0; i < lista.length; i++) for (let j = i + 1; j < lista.length; j++) {
    const a = tokens(lista[i]), b = tokens(lista[j]);
    if (a.size && b.size && ![...a].some((t) => b.has(t))) return [lista[i], lista[j]];
  }
  return null;
}
// Nombre de una o dos palabras en una persona (no empresa): puede faltar un apellido. Incluye nombres ya corregidos.
const PARECE_EMPRESA = /\b(s\.?\s?a\.?\s?c?|e\.?\s?i\.?\s?r\.?\s?l|s\.?\s?r\.?\s?l|sociedad|empresa|inversiones|corporacion|asociacion|fundacion|consorcio|grupo)\b\.?/;
const nombreIncompleto = (d) => d.tipo !== 'empresas' && !!d.nombre && palabrasNombre(d) <= 2 && !PARECE_EMPRESA.test(sinTildes(d.nombre));
const ceAutorizado = (d) => { const c = S.correcciones && S.correcciones.get(d); return !!(c && c.autorizar_ce && c.autorizar_ce.valor === 'SI'); };
const docValido = (d) => (d.length === 11 ? /^(10|15|17|20)\d{9}$/.test(d) : /^\d{8}$/.test(d) || (/^\d{9}$/.test(d) && ceAutorizado(d)));
function problemasCalidad() {
  const D = S.donantes;
  const porCorreo = new Map();
  const anota = (c, doc) => { if (!c) return; const s = porCorreo.get(c) || new Set(); s.add(doc); porCorreo.set(c, s); };
  for (const d of D) for (const c of new Set([d.correo, ...d.correos])) anota(c, d.doc);
  for (const [c, docs] of S.basePorCorreo) for (const doc of docs) anota(c, doc);
  const item = (d, detalle, extra = {}) => ({ doc: d.doc, nombre: d.nombre, detalle, d, ...extra });
  const T = {
    sinnombre: { t: 'Sin nombre', def: 'Personas con aportes del ejercicio que no tienen nombre en ninguna fuente. No se les puede emitir.', l: D.filter((d) => !d.nombre).map((d) => item(d, `${d.pagos.length} pago(s), ${soles(d.total)}`)) },
    sincorreo: { t: 'Sin correo válido', def: 'Personas sin un correo válido elegido. Se les puede emitir, pero no enviar.', l: D.filter((d) => !correoValido(d.correo)).map((d) => item(d, d.correos.length > 1 ? `${d.correos.length} correos posibles: ${d.correos.join(', ')}` : d.correos.length ? `Correo inválido: ${d.correos[0]}` : 'Ningún correo en las fuentes')) },
    dni: { t: 'DNI o RUC inválido', def: 'Documentos que no tienen 8 dígitos (DNI) ni forma de RUC (11 dígitos que empiezan en 10, 15, 17 o 20).', l: D.filter((d) => !docValido(d.doc)).map((d) => item(d, `${d.doc.length} dígitos`)) },
    correos: { t: 'Correo con varios documentos', def: 'Un mismo correo aparece con documentos distintos. Puede ser una familia o un error de digitación. No se une a nadie solo.', l: [...porCorreo].filter(([, s]) => s.size > 1).map(([c, s]) => ({ doc: [...s][0], nombre: c, detalle: `Documentos: ${[...s].join(', ')}`, docs: [...s] })) },
    nombrecorto: { t: 'Nombres posiblemente incompletos', def: 'Personas (no empresas) cuyo nombre tiene una o dos palabras: puede faltar un apellido. Incluye los ya corregidos a mano. Exporta la lista, complétala en Excel e impórtala.', l: D.filter(nombreIncompleto).map((d) => { const c = (S.correcciones.get(d.doc) || {}).nombre; return item(d, `${palabrasNombre(d)} palabra(s) · origen: ${d.fuenteNombre || 'sin dato'}${c && c.valor ? ` (corregido por ${c.responsable || '—'} el ${fechaCorta(c.fecha)})` : ''}`); }) },
    nombres: { t: 'Nombres contradictorios', def: 'Las fuentes traen nombres que no comparten ninguna palabra (base, cartera y plataformas). Se corrige eligiendo el nombre verificado.', l: D.filter((d) => !(S.correcciones.get(d.doc) || {}).nombre).map((d) => [d, nombresContradictorios(d.nombresFuentes || [])]).filter(([, c]) => c).map(([d, c]) => item(d, `«${c[0]}» vs «${c[1]}»`)) },
    sinident: { t: 'Pagos sin identificación', def: 'Pagos exitosos del ejercicio sin DNI. No entran en ningún certificado hasta asignarlos a una persona.', l: S.sinDoc.map((p) => ({ doc: '', nombre: p.nombre || '(sin nombre)', detalle: `${p.plataforma} · ${soles(p.monto)} · ${p.f ? ftexto(p.f) : 'sin fecha'}${p.correo ? ' · ' + p.correo : ''}`, pago: p })) },
    duplicados: { t: 'Posibles pagos repetidos', def: 'Mismo DNI, mismo monto y fechas a un día o menos en dos plataformas (por ejemplo AFRUS y Niubiz). Nunca se quita solo: confírmalo.', l: D.flatMap((d) => (d.posiblesDup || []).map((x) => item(d, `${soles(x.a.monto)} · ${x.a.plataforma} ${ftexto(x.a.f)} y ${x.b.plataforma} ${ftexto(x.b.f)}`, { par: x }))) },
    cambios: { t: 'Estados que cambiaron', def: 'La misma transacción aparece en dos reportes con estados distintos. Vale el del reporte más reciente.', l: S.cambiosEstado.map((c) => ({ doc: c.doc, nombre: (S.donantes.find((d) => d.doc === c.doc) || {}).nombre || '', detalle: `${c.plataforma} · ${soles(c.monto || 0)} · ${c.antes} → ${c.despues} (vale el de ${c.archivo})` })) },
    corregidos: { t: 'Corregidos a mano', def: 'Personas con datos corregidos y guardados en Correcciones_Manuales.xlsx.', l: [...S.correcciones].filter(([, m]) => Object.values(m).some((x) => x.valor)).map(([doc, m]) => ({ doc, nombre: (m.nombre && m.nombre.valor) || valorActual(doc, 'nombre'), detalle: Object.entries(m).filter(([, x]) => x.valor).map(([k, x]) => `${CAMPOS[k] || k} (${x.fuente || 'sin fuente'}, ${x.responsable || '—'})`).join(' · ') })) },
    solicitudes: { t: 'Solicitudes de rectificación o anulación', def: 'Pedidos registrados sobre certificados ya emitidos. Los resuelve Contabilidad; la app no cambia ni borra certificados.', l: [...(Q.solicitudes || new Map()).values()].map((s) => ({ doc: s.doc, nombre: valorActual(s.doc, 'nombre'), detalle: `${s.tipo === 'SOLICITUD_ANULACION' ? 'Anulación' : 'Rectificación'} del ${s.referencia}: ${s.valor} · ${s.estado}`, sol: s })) },
  };
  return T;
}

function pintarCalidad() {
  const T = problemasCalidad();
  if (!T[Q.tile]) Q.tile = 'sinnombre';
  const sel = T[Q.tile];
  const accion = (x) => {
    const b = [];
    if (x.doc && !x.docs) b.push(`<button class="sec" data-ficha="${esc(x.doc)}" data-tab="datos" style="padding:5px 12px">Corregir</button>`);
    if (x.docs) b.push(...x.docs.map((d) => `<button class="link" data-ficha="${esc(d)}">${esc(d)}</button>`));
    if (x.par) b.push(`<button class="link" data-nodup="${esc(x.par.a.id)}|${esc(x.par.b.id)}|${esc(x.doc)}">No es repetido</button>`, `<button class="link" data-excluir="${esc(x.par.b.id)}|${esc(x.doc)}">Excluir el de ${esc(x.par.b.plataforma)}</button>`);
    if (x.pago) b.push(`<button class="link" data-asignar="${esc(x.pago.id)}">Asignar a un DNI</button>`);
    if (x.sol && x.sol.estado.startsWith('Pendiente')) b.push(`<button class="link" data-atendida="${esc(x.sol.referencia)}|${esc(x.doc)}">Marcar atendida</button>`);
    return b.join(' ');
  };
  const POR = 100;
  const exportable = ['sinnombre', 'sincorreo', 'nombrecorto', 'nombres', 'dni'].includes(Q.tile);
  $('#mod-calidad').innerHTML = `<h2 class="h-mod">Calidad de datos</h2>
  <p class="sub">Ejercicio <b>${anioEj()}</b>. Cada tarjeta es un tipo de problema; púlsala para ver la lista y resolverla. Las correcciones quedan en <b>02_BASE_DONANTES/Correcciones_Manuales.xlsx</b> con responsable, fecha y fuente.${S.correccionesError ? ` <span class="etq mal">No se pudieron leer las correcciones: ${esc(S.correccionesError)}</span>` : ''}</p>
  <div class="tiles">${Object.entries(T).map(([k, x]) => `<button class="tile ${k === Q.tile ? 'act' : ''} ${x.l.length ? (['corregidos', 'cambios'].includes(k) ? 'info' : 'pend') : 'ok'}" data-tile="${k}" aria-pressed="${k === Q.tile}"><span class="n">${fmt(x.l.length)}</span><span class="t">${x.t}</span></button>`).join('')}</div>
  <div class="tarjeta"><h3>${sel.t} <span class="muted small">(${fmt(sel.l.length)})</span></h3><p class="small muted">${sel.def}</p>
    <div class="acciones" style="margin:8px 0">${exportable ? `<button class="sec" data-exp-cal="${Q.tile}" ${sel.l.length ? '' : 'disabled'}>Exportar para completar (CSV)</button>` : ''}
      <label class="sec boton-archivo">Importar correcciones (CSV o Excel)<input type="file" id="imp-cal" accept=".csv,.xlsx" hidden></label></div>
    <div id="imp-vista"></div>
    ${sel.l.length ? `<div class="tabla-scroll"><table><thead><tr><th>DNI / RUC</th><th>Nombre o correo</th><th>Detalle</th><th></th></tr></thead><tbody>
      ${sel.l.slice(0, POR).map((x) => `<tr><td>${esc(x.doc || '—')}</td><td>${esc(x.nombre || '—')}</td><td class="small">${esc(x.detalle)}</td><td style="white-space:nowrap">${accion(x)}</td></tr>`).join('')}
    </tbody></table></div>${sel.l.length > POR ? `<p class="small muted">Se muestran ${POR} de ${fmt(sel.l.length)}. Exporta la lista para verlos todos.</p>` : ''}` : '<p class="muted">Nada pendiente en esta categoría. ✓</p>'}
  </div>`;
  Q.lista = sel.l;
  if (Q.imp) pintarImportacion();
}

/* Exportar los incompletos para completarlos en Excel e importarlos con vista previa. */
const COLS_IMP = ['documento', 'nombre_actual', 'correo_actual', 'celular_actual', 'problema', 'nombre_nuevo', 'correo_nuevo', 'celular_nuevo', 'observaciones', 'fuente_verificacion'];
function exportarCalidad(tile) {
  const T = problemasCalidad()[tile];
  descargarCSV(`completar_${tile}_${anioEj()}.csv`, [COLS_IMP, ...T.l.filter((x) => x.doc).map((x) => [x.doc, x.d ? x.d.nombre : x.nombre, x.d ? x.d.correo : '', x.d ? x.d.celular || '' : '', `${T.t}: ${x.detalle}`, '', '', '', '', ''])]);
}
async function leerImportacion(file) {
  const buf = new Uint8Array(await file.arrayBuffer());
  let filas = [];
  if (/\.xlsx$/i.test(file.name)) { const h = await leerXLSX(buf.buffer); filas = h[0] ? h[0].filas : []; }
  else recorrerCSV(await decodificar(buf.buffer), (r) => filas.push(r));
  const cab = (filas.shift() || []).map((c) => sinTildes(c).replace(/\s+/g, '_'));
  const ix = (k) => cab.indexOf(k);
  if (ix('documento') < 0) throw new Error('El archivo no tiene la columna "documento". Usa el CSV que exporta la app.');
  const g = (r, k) => (ix(k) >= 0 ? limpiar(r[ix(k)]) : '');
  const vista = [];
  for (const r of filas) {
    if (!r.some((c) => limpiar(c))) continue;
    const doc = normDoc(g(r, 'documento'));
    const cambios = {};
    if (g(r, 'nombre_nuevo')) cambios.nombre = g(r, 'nombre_nuevo');
    if (g(r, 'correo_nuevo')) cambios.correo = g(r, 'correo_nuevo').toLowerCase();
    if (g(r, 'celular_nuevo')) cambios.celular = g(r, 'celular_nuevo');
    if (g(r, 'observaciones')) cambios.observaciones = g(r, 'observaciones');
    const problemas = [];
    if (!docValido(doc)) problemas.push('documento inválido');
    if (cambios.correo && !correoValido(cambios.correo)) problemas.push('correo inválido');
    if (!Object.keys(cambios).length) continue; // filas sin cambios no se importan
    const conocido = S.donantes.some((d) => d.doc === doc) || S.base.has(doc);
    vista.push({ doc, cambios, fuente: g(r, 'fuente_verificacion') || `Importación del archivo ${file.name}`, problemas, conocido, antes: Object.fromEntries(Object.keys(cambios).map((k) => [k, valorActual(doc, k)])) });
  }
  Q.imp = { archivo: file.name, vista };
  pintarImportacion();
}
function pintarImportacion() {
  const caja = $('#imp-vista'); if (!caja || !Q.imp) return;
  const v = Q.imp.vista; const validas = v.filter((x) => !x.problemas.length);
  caja.innerHTML = `<div class="caja info"><b>Vista previa de ${esc(Q.imp.archivo)}:</b> ${fmt(v.length)} fila(s) con cambios, ${fmt(validas.length)} válidas${v.length - validas.length ? `, <b>${fmt(v.length - validas.length)} con problemas (no se guardan)</b>` : ''}. Revisa antes de guardar.
    <div class="tabla-scroll" style="max-height:320px;margin-top:8px"><table><thead><tr><th>DNI / RUC</th><th>Cambio</th><th>Fuente</th><th>Estado</th></tr></thead><tbody>
    ${v.map((x) => `<tr class="${x.problemas.length ? 'mal' : ''}"><td>${esc(x.doc)}</td><td class="small">${Object.entries(x.cambios).map(([k, val]) => `${CAMPOS[k]}: <s>${esc(x.antes[k] || '—')}</s> → <b>${esc(val)}</b>`).join('<br>')}</td><td class="small">${esc(x.fuente)}</td><td class="small">${x.problemas.length ? esc(x.problemas.join(', ')) : x.conocido ? 'Listo para guardar' : 'Listo (sin aportes en el ejercicio)'}</td></tr>`).join('')}
    </tbody></table></div>
    <div class="acciones" style="margin-top:8px"><button id="imp-guardar" ${validas.length ? '' : 'disabled'}>Guardar ${fmt(validas.length)} corrección(es) en SharePoint</button> <button class="sec" id="imp-cancelar">Cancelar</button></div></div>`;
}
async function guardarImportacion() {
  const validas = Q.imp.vista.filter((x) => !x.problemas.length);
  const filas = validas.flatMap((x) => Object.entries(x.cambios).map(([campo, valor]) => ({ fecha_registro: new Date().toISOString(), documento: x.doc, tipo: 'DATOS', campo, valor, valor_anterior: x.antes[campo] || '', fuente_verificacion: x.fuente, responsable: yoCorreo(), observacion: `Importado de ${Q.imp.archivo}`, referencia: '' })));
  if (await agregarCorrecciones(filas)) { aviso(`Se guardaron ${filas.length} cambio(s) de ${validas.length} persona(s).`, 'ok'); Q.imp = null; pintarCalidad(); }
}

/* ------------------------------------------------------------ bandeja de trabajo (se suma a las alertas del panel) */
function tareasBandeja(I) {
  const A = []; const ir = (mod, txt, extra = '') => `<button class="sec" data-ir-mod="${mod}" ${extra}>${txt}</button>`;
  if (!S.pagos.size) return A;
  const T = problemasCalidad();
  const incompletos = T.sinnombre.l.length;
  if (incompletos) A.push(['advertencia', `Completar datos: ${fmt(incompletos)} persona(s) sin nombre`, 'No se les puede emitir hasta tener su nombre verificado.', ir('calidad', 'Completar', 'data-tile="sinnombre"')]);
  if (T.duplicados.l.length) A.push(['advertencia', `Revisar ${fmt(T.duplicados.l.length)} posible(s) pago(s) repetido(s) entre plataformas`, 'Esas personas quedan observadas hasta que confirmes si es el mismo pago.', ir('calidad', 'Revisar', 'data-tile="duplicados"')]);
  if (T.nombres.l.length) A.push(['info', `${fmt(T.nombres.l.length)} persona(s) con nombres contradictorios`, 'Elige el nombre verificado antes de emitir.', ir('calidad', 'Revisar', 'data-tile="nombres"')]);
  if (T.cambios.l.length) A.push(['info', `${fmt(T.cambios.l.length)} transacción(es) cambiaron de estado entre reportes`, 'Se usa el estado del reporte más reciente. Conviene revisarlas.', ir('calidad', 'Ver', 'data-tile="cambios"')]);
  const solP = T.solicitudes.l.filter((x) => x.sol.estado.startsWith('Pendiente')).length;
  if (solP) A.push(['advertencia', `Atender ${solP} solicitud(es) de rectificación o anulación`, 'Coordínalas con Contabilidad y márcalas como atendidas.', ir('calidad', 'Ver', 'data-tile="solicitudes"')]);
  if (typeof M !== 'undefined' && M.lotes) {
    const sr = M.lotes.reduce((t, l) => t + sinRegistrar(l).length, 0);
    if (sr) A.push(['advertencia', `${sr} envío(s) salieron pero no están en el registro`, 'Microsoft los aceptó. Regulariza el registro (no se envía nada).', ir('envios', 'Regularizar')]);
  }
  if (I.elegibles) A.push(['info', `Emitir: ${fmt(I.elegibles)} persona(s) listas para su certificado`, 'Emítelas cuando corresponda (individual, selectiva o campaña autorizada).', ir('donantes', 'Ver', 'data-estado="LISTO"')]);
  const c = cobertura();
  if (c.parciales.length) A.push(['advertencia', 'Hay meses cubiertos solo en parte', esc(c.parciales.join(' · ')) + '. Descarga el reporte del mes completo.', ir('fuentes', 'Actualizar')]);
  if (S.correccionesError) A.push(['advertencia', 'No se pudieron leer las correcciones manuales', esc(S.correccionesError), ir('fuentes', 'Ver')]);
  return A;
}

/* ------------------------------------------------------------ segmentos (predefinidos y guardados) */
const SEG_PRE = {
  'p:desaf': ['Desafiliados con aportes', 'En la cartera de desafiliados y con pagos válidos en el ejercicio. La cartera no confirma la desafiliación.'],
  'p:solrec': ['Solicitantes recurrentes', 'Aparecen dos o más veces en las solicitudes de la cartera vigente. Una solicitud no es un certificado emitido.'],
  'p:sinevid': ['Sin evidencia de emisión', 'Con aportes en el ejercicio y sin certificado de la app ni del Excel oficial. Que no haya evidencia no prueba que nunca se emitió.'],
  'p:pendenv': ['Certificados pendientes de envío', 'Tienen certificado del ejercicio que aún no se envió (pendiente, error, en duda o sin correo).'],
  'p:incomp': ['Información incompleta', 'Sin nombre o sin correo válido.'],
  'p:hist': ['Donantes históricos', 'Aportaron en años anteriores, pero no en este ejercicio.'],
  'p:corr': ['Corregidos a mano', 'Con datos corregidos en Correcciones_Manuales.xlsx.'],
};
function docsSegmento(id) {
  const E = anioEj(); const docs = new Set(); const extra = [];
  if (id.startsWith('g:')) {
    const g = Q.segGuardados.find((x) => x.id === id);
    if (!g) return { docs: new Set(universo().map((d) => d.doc)), extra };
    return g.filtros.seg ? docsSegmento(g.filtros.seg) : { docs: new Set(universo().map((d) => d.doc)), extra };
  }
  const D = S.donantes;
  if (id === 'p:desaf') { const c = cartera('desafiliados'); if (c) D.forEach((d) => c.docs.has(d.doc) && docs.add(d.doc)); }
  else if (id === 'p:solrec') { const c = cartera('solicitudes'); if (c) for (const [doc, r] of c.regs) if ((r.veces || 1) >= 2) docs.add(doc); }
  else if (id === 'p:sinevid') D.forEach((d) => !d.emitido && !(d.previos || []).length && docs.add(d.doc));
  else if (id === 'p:pendenv') certificados().filter((c) => c.ejercicio === E && ['pendiente', 'error', 'duda', 'sincorreo'].includes(c.envio)).forEach((c) => docs.add(c.doc));
  else if (id === 'p:incomp') D.forEach((d) => (!d.nombre || !correoValido(d.correo)) && docs.add(d.doc));
  else if (id === 'p:corr') { for (const [doc, m] of S.correcciones) if (Object.values(m).some((x) => x.valor)) docs.add(doc); }
  else if (id === 'p:hist') {
    const actuales = new Set(D.map((d) => d.doc)); const otros = new Map();
    for (const p of S.pagos.values()) if (p.ok && p.doc && p.f && p.f.y !== E && !actuales.has(p.doc) && !S.excluidos.has(p.id)) { const o = otros.get(p.doc) || { anios: new Set(), nombre: '' }; o.anios.add(p.f.y); o.nombre = o.nombre || p.nombre; otros.set(p.doc, o); }
    for (const [doc, o] of otros) {
      const corr = S.correcciones.get(doc) || {}; const b = S.base.get(doc);
      extra.push({ doc, nombre: (corr.nombre && corr.nombre.valor) || (b && [...b.nombres][0]) || nombreEnCarteras(doc) || o.nombre, correo: (corr.correo && corr.correo.valor) || (b && [...b.correos][0]) || '', pagos: [], total: 0, plataformas: '', emitido: '', estado: 'HISTORICO', obs: [`Aportó en ${[...o.anios].sort().join(', ')}`], obsEnvio: '' });
    }
  }
  return { docs, extra };
}
function opcionesSegmentos(actual) {
  const o = (v, t) => `<option value="${esc(v)}" ${actual === v ? 'selected' : ''}>${esc(t)}</option>`;
  return o('', 'Todos') + `<optgroup label="Segmentos Crea+">${Object.entries(SEG_PRE).map(([k, [t]]) => o(k, t)).join('')}</optgroup>` +
    (Q.segGuardados.length ? `<optgroup label="Guardados">${Q.segGuardados.map((g) => o(g.id, g.nombre)).join('')}</optgroup>` : '');
}
async function leerSegmentos() {
  try { const it = await graph('GET', rutaDrive(RUTA_SEGMENTOS)); Q.segGuardados = (JSON.parse(await decodificar((await descargar(it)).buffer)).segmentos) || []; }
  catch (e) { if (e.status !== 404) S.segmentosError = e.message; Q.segGuardados = []; }
}
async function guardarSegmentos() {
  await subir(RUTA_SEGMENTOS, new TextEncoder().encode(JSON.stringify({ actualizado: new Date().toISOString(), segmentos: Q.segGuardados }, null, 2)), true);
}

/* ------------------------------------------------------------ cierre anual */
const APROB = {
  montos: ['Contabilidad validó la conciliación de montos del ejercicio', 'Contabilidad'],
  numeracion: ['Contabilidad confirmó la numeración a usar (copia de Emitidos o bloque reservado)', 'Contabilidad'],
  direccion: ['Dirección General autorizó la emisión anual', 'Dirección General'],
  parcial: ['Autorización expresa para emitir con información parcial o con el ejercicio sin cerrar', 'Dirección General'],
};
async function leerCierre(E) {
  if (!enSesion()) return;
  try { const it = await graph('GET', rutaDrive(rutaCierre(E))); Q.cierre[E] = JSON.parse(await decodificar((await descargar(it)).buffer)); }
  catch (e) { Q.cierre[E] = { ejercicio: E, eventos: [], error: e.status === 404 ? '' : e.message }; }
}
function aprobacion(E, clave) {
  const ev = ((Q.cierre[E] || {}).eventos || []).filter((x) => x.clave === clave);
  const u = ev[ev.length - 1];
  return u && u.accion === 'aprobar' ? u : null;
}
async function registrarAprobacion(E, clave, accion, nota) {
  await leerCierre(E);
  const c = Q.cierre[E] || { ejercicio: E, eventos: [] };
  c.eventos = c.eventos || [];
  c.eventos.push({ clave, accion, por: yoCorreo(), fecha: new Date().toISOString(), nota });
  await subir(rutaCierre(E), new TextEncoder().encode(JSON.stringify(c, null, 2)), true);
  Q.cierre[E] = c;
}
function controlesCierre(E) {
  const hoy = new Date();
  const cerrado = hoy > new Date(E, 11, 31, 23, 59, 59);
  const cob = cobertura();
  const corte = corteDe(E);
  const T = problemasCalidad();
  const lotesE = typeof M !== 'undefined' ? M.lotes.filter((l) => l.ejercicio === E) : [];
  const oficiales = lotesE.filter((l) => !l.prueba);
  const sinAn = oficiales.reduce((t, l) => t + sinAnotar(l).length, 0);
  const incompletos = oficiales.filter((l) => l.faltan.length).length;
  const pruebasEnv = typeof M !== 'undefined' && M.registro ? lotesE.some((l) => M.registro.pruebaLotes.has(l.nombre)) : false;
  const parciales = certificados().filter((c) => c.ejercicio === E && c.tipo === 'Parcial').length;
  const obs = S.donantes.filter((d) => d.estado === 'REVISAR').length;
  const C = [
    ['El ejercicio terminó (31 de diciembre)', cerrado ? 'ok' : 'mal', cerrado ? `Cerrado.` : `Aún no termina: los aportes de lo que queda de ${E} no estarían en el certificado.`, `el ejercicio ${E} no ha terminado`],
    ['Reportes de los 12 meses en cada plataforma', !cob.faltan.length && !cob.parciales.length && cerrado ? 'ok' : 'mal', cob.faltan.length || cob.parciales.length ? [...cob.faltan, ...cob.parciales].join(' · ') : cerrado ? 'Completos.' : 'Faltan los meses que aún no terminan.', 'faltan reportes de algunos meses'],
    ['Pagos registrados hasta fin de año', corte && corte.m === 12 && corte.d >= 25 ? 'ok' : 'mal', corte ? `Último pago: ${ftexto(corte)}.` : 'Sin pagos.', 'los pagos no llegan a fin de año'],
    ['Pagos sin identificar', T.sinident.l.length ? 'warn' : 'ok', T.sinident.l.length ? `${fmt(T.sinident.l.length)} pago(s) sin DNI no entrarán en ningún certificado.` : 'Ninguno.'],
    ['Posibles pagos repetidos entre plataformas', T.duplicados.l.length ? 'mal' : 'ok', T.duplicados.l.length ? `${fmt(T.duplicados.l.length)} por confirmar.` : 'Ninguno pendiente.', 'hay posibles pagos repetidos sin confirmar'],
    ['Transacciones que cambiaron de estado', T.cambios.l.length ? 'warn' : 'ok', T.cambios.l.length ? `${fmt(T.cambios.l.length)}: se usa el estado más reciente.` : 'Ninguna.'],
    ['Casos observados', obs ? 'warn' : 'ok', obs ? `${fmt(obs)} persona(s) quedan fuera hasta corregirse.` : 'Ninguno.'],
    ['Certificados anteriores del ejercicio', parciales ? 'warn' : 'ok', parciales ? `${fmt(parciales)} certificado(s) parciales: el anual dirá que los reemplaza (texto por aprobar, D3).` : 'Ninguno parcial.'],
    ['Numeración', S.oficial && !S.oficial.error && !sinAn && !incompletos ? 'ok' : 'mal', S.oficial && S.oficial.error ? 'No se pudo leer el Excel oficial.' : sinAn || incompletos ? `${sinAn} sin anotar en Emitidos, ${incompletos} lote(s) incompleto(s).` : S.oficial ? `Último número del Excel oficial: ${SERIE}${S.oficial.max}.` : 'Excel oficial no leído.', 'la numeración no está conciliada (Excel oficial, Emitidos o lotes incompletos)'],
    ['Plantilla oficial cargada', S.plantillas.personas ? 'ok' : 'mal', S.plantillas.personas ? 'Lista.' : 'Falta plantilla_personas.pdf en 05_HERRAMIENTA.', 'falta la plantilla oficial'],
    ['Prueba de emisión del ejercicio', lotesE.some((l) => l.prueba) ? 'ok' : 'warn', lotesE.some((l) => l.prueba) ? 'Hay un lote de prueba.' : 'Haz un lote de prueba antes de la campaña.'],
    ['Prueba de envío del ejercicio', pruebasEnv ? 'ok' : 'warn', pruebasEnv ? 'Se envió una prueba a la operadora.' : 'Envíate una prueba antes de la campaña.'],
  ];
  return { E, cerrado, C, rojos: C.filter((c) => c[1] === 'mal').length };
}
function permisoCampana() {
  const E = anioEj(); const K = controlesCierre(E);
  if (!K.rojos) return { ok: true };
  const faltan = K.C.filter((c) => c[1] === 'mal').map((c) => c[3] || c[0]).join('; ');
  if (!enSesion()) return confirm(`El ejercicio ${E} tiene controles pendientes (${faltan}).\n\nSin sesión no se puede registrar la autorización. ¿Continuar solo para revisar? No emitas certificados oficiales así.`) ? { ok: true } : { ok: false, motivo: 'Campaña anual cancelada.' };
  if (aprobacion(E, 'parcial')) return { ok: true };
  return { ok: false, motivo: `La campaña anual ${E} está bloqueada: ${faltan}. Para emitir con información parcial hace falta la autorización registrada en "Cierre anual". Mientras tanto puedes emitir certificados individuales o selectivos.` };
}
function pintarCierre() {
  const E = anioEj();
  if (enSesion() && !Q.cierre[E]) { Q.cierre[E] = { eventos: [] }; leerCierre(E).then(() => Pn.mod === 'cierre' && pintarCierre()); }
  const K = controlesCierre(E);
  const ico = { ok: '<span class="ico ok">✓</span>', warn: '<span class="ico warn">!</span>', mal: '<span class="ico mal">✕</span>' };
  const ap = Object.entries(APROB).filter(([k]) => k !== 'parcial' || K.rojos);
  $('#mod-cierre').innerHTML = `<h2 class="h-mod">Cierre anual ${E}</h2>
  <p class="sub">Prepara la emisión anual del ejercicio. Los <b>controles automáticos</b> los calcula la app; las <b>aprobaciones</b> las registra una persona y quedan en <b>03_CONTROL/cierre_ejercicio_${E}.json</b>.</p>
  ${K.cerrado ? '' : `<div class="caja warn"><b>El ejercicio ${E} todavía no está cerrado.</b> Un certificado emitido hoy no incluye los aportes que faltan del año.</div>`}
  <div class="grid-2">
    <div class="tarjeta"><h3>Controles automáticos</h3><ul class="checklist">${K.C.map(([t, e, d]) => `<li>${ico[e]}<div><b>${t}</b><div class="det">${esc(d)}</div></div></li>`).join('')}</ul></div>
    <div class="tarjeta"><h3>Aprobaciones humanas</h3><ul class="checklist">${ap.map(([k, [t, quien]]) => { const a = aprobacion(E, k); return `<li>${a ? ico.ok : ico.warn}<div><b>${t}</b><div class="det">${a ? `Registrada por ${esc(a.por)} el ${fechaCorta(a.fecha)}${a.nota ? ` · «${esc(a.nota)}»` : ''}` : `Pendiente · corresponde a ${quien}`}</div>
      ${enSesion() ? (a ? `<button class="link" data-retirar="${k}">Retirar</button>` : `<button class="sec" data-aprobar="${k}" style="margin-top:6px">Registrar aprobación</button>`) : ''}</div></li>`; }).join('')}</ul>
      <p class="small muted">Registrar una aprobación no la reemplaza: debe existir el visto bueno real (correo o acta). Escribe en la nota quién aprobó y por qué medio.</p></div>
  </div>
  <div class="tarjeta"><h3>Campaña anual</h3><p>${K.rojos ? (aprobacion(E, 'parcial') ? `<span class="etq warn">Autorizada con información parcial</span> Hay ${K.rojos} control(es) en rojo, pero existe la autorización registrada.` : `<span class="etq mal">Bloqueada</span> Hay ${K.rojos} control(es) en rojo y no hay autorización para emitir con información parcial.`) : '<span class="etq ok">Habilitada</span> Todos los controles críticos están en verde.'}</p>
    <button class="sec" data-ir-mod="emision" data-paso="2">Ir a Emitir certificados</button></div>`;
}

/* ------------------------------------------------------------ ficha del donante por pestañas */
const TABS = [['resumen', 'Resumen'], ['datos', 'Datos personales'], ['aportes', 'Historial de aportes'], ['certificados', 'Certificados'], ['solicitudes', 'Solicitudes'], ['actividad', 'Actividad']];
function abrirFichaV2(doc, tab) {
  Q.doc = doc; Q.tab = tab || (Q.doc === doc && Q.tabMantener ? Q.tab : 'resumen'); Q.tabMantener = false;
  const d = S.donantes.find((x) => x.doc === doc);
  const base = S.base.get(doc); const corr = S.correcciones.get(doc) || {};
  const certs = certificados({ incluirPrueba: true }).filter((c) => c.doc === doc);
  const nombre = (d && d.nombre) || (corr.nombre && corr.nombre.valor) || (certs[0] && certs[0].f.nombre) || (base && [...base.nombres][0]) || nombreEnCarteras(doc) || '—';
  $('#ficha-titulo').textContent = nombre === '—' ? `Ficha · ${doc} (sin nombre)` : `Ficha · ${nombre}`;
  $('#ficha-cuerpo').innerHTML = `<div class="tabs" role="tablist">${TABS.map(([k, t]) => `<button role="tab" class="tab ${k === Q.tab ? 'act' : ''}" aria-selected="${k === Q.tab}" data-ftab="${k}">${t}</button>`).join('')}</div>
    <div class="tabpanel" role="tabpanel">${contenidoTab(Q.tab, doc, d, nombre, certs)}</div>`;
  $('#ficha').hidden = false;
  const f = document.querySelector('#ficha .tab.act'); if (f) f.focus();
}
function contenidoTab(tab, doc, d, nombre, certs) {
  const E = anioEj(); const corr = S.correcciones.get(doc) || {}; const base = S.base.get(doc);
  const correos = d ? d.correos : base ? [...base.correos] : [];
  if (tab === 'resumen') {
    const segs = (Pn.segmentos || []).filter((c) => c.docs.has(doc)).map((c) => { const r = c.regs.get(doc); return c.nombre + (r && r.detalle ? ` (${r.detalle})` : ''); });
    const ult = certs.filter((c) => !c.l.prueba).sort((a, b) => String(b.f.numero_certificado).localeCompare(String(a.f.numero_certificado)))[0];
    return `<div class="dl"><div><span>Nombre</span><b>${esc(nombre)}</b>${d && d.fuenteNombre ? `<small class="muted">${esc(d.fuenteNombre)}</small>` : ''}</div><div><span>DNI / RUC</span><b>${esc(doc)}</b></div>
      <div><span>Correo para el envío</span><b>${d && d.correo ? esc(d.correo) : correos.length ? `Sin elegir (${correos.length})` : 'Sin correo'}</b></div><div><span>Celular</span><b>${esc((corr.celular && corr.celular.valor) || '—')}</b></div>
      <div><span>Aportes ${E}</span><b>${d ? `${soles(d.total)} · ${d.pagos.length} pago(s)` : 'Sin aportes válidos'}</b></div><div><span>Certificado ${E}</span><b>${d && d.emitido ? esc(d.emitido) : d && d.estado === 'LISTO' ? 'Pendiente de emisión' : d ? 'Observado' : '—'}</b></div>
      <div><span>Segmentos / carteras</span><b>${segs.length ? segs.map(esc).join(', ') : 'Ninguno importado'}</b></div><div><span>Observaciones internas</span><b>${esc((corr.observaciones && corr.observaciones.valor) || '—')}</b></div></div>
      ${d && [...d.obs, d.obsEnvio].filter(Boolean).length ? `<div class="caja warn"><b>Por resolver:</b><br>${[...d.obs, d.obsEnvio].filter(Boolean).map(esc).join('<br>')}</div>` : ''}
      <div class="acciones">${d && d.estado === 'LISTO' ? `<button id="ficha-emitir" data-doc="${esc(doc)}">Emitir su certificado ${E}</button>` : ''}
        <button class="sec" data-ftab="datos">Corregir datos</button>
        ${ult ? `<button class="sec" data-pdf="${esc(ult.l.nombre)}|${esc(ult.f.archivo)}">Descargar último certificado</button><button class="sec" data-reenviar="${esc(doc)}">Reenviar</button>` : ''}</div>`;
  }
  if (tab === 'datos') {
    const fila = (k, tipo) => { const c = corr[k]; const actual = valorActual(doc, k) || ''; return `<div class="campo"><label for="fd-${k}">${CAMPOS[k]}</label>${tipo === 'area' ? `<textarea id="fd-${k}" rows="2">${esc(actual)}</textarea>` : `<input id="fd-${k}" type="${tipo || 'text'}" value="${esc(actual)}" ${k === 'correo' ? 'list="fd-correos" autocomplete="off"' : ''}>`}
      <small class="muted">${c && c.valor ? `Corregido por ${esc(c.responsable || '—')} el ${fechaCorta(c.fecha)} · fuente: ${esc(c.fuente || '—')} <button class="link" data-quitar="${k}">Volver al dato importado</button>` : k === 'nombre' && d ? `Origen: ${esc(d.fuenteNombre || 'sin dato')}` : k === 'correo' && correos.length ? `En las fuentes: ${correos.map(esc).join(', ')}` : 'Sin corrección'}</small></div>`; };
    return `<p class="small muted">Lo que guardes aquí queda en SharePoint (Correcciones_Manuales.xlsx) y se usa siempre, aunque se actualicen los reportes o cambies de computadora. Las importaciones futuras no lo sobrescriben.</p>
      <datalist id="fd-correos">${correos.map((c) => `<option value="${esc(c)}">`).join('')}</datalist>
      <div class="form-ficha">${fila('nombre')}${fila('correo', 'email')}${fila('celular', 'tel')}${fila('observaciones', 'area')}
      <div class="campo"><label for="fd-fuente">Fuente de verificación (obligatoria)</label><select id="fd-fuente"><option value="">Elige cómo se verificó…</option>${FUENTES_VERIF.map((f) => `<option>${esc(f)}</option>`).join('')}</select></div>
      <div class="campo"><label for="fd-nota">Detalle de la verificación</label><input id="fd-nota" placeholder="Ej.: respondió el correo del 03/12"></div></div>
      <div class="acciones"><button id="fd-guardar" data-doc="${esc(doc)}" ${enSesion() ? '' : 'disabled title="Inicia sesión para guardar"'}>Guardar en SharePoint</button><span class="small muted" id="fd-msg"></span></div>`;
  }
  if (tab === 'aportes') {
    const pagos = [...S.pagos.values()].filter((p) => p.doc === doc || S.asignados.get(p.id) === doc).sort((a, b) => (b.f ? fkey(b.f) : 0) - (a.f ? fkey(a.f) : 0));
    const dup = new Set((d && d.posiblesDup || []).flatMap((x) => [x.a.id, x.b.id]));
    if (!pagos.length) return `<p class="muted">${ND} en los reportes cargados.</p>`;
    return `<p class="small muted">Todos los pagos de esta persona en los reportes de 01_REPORTES (todos los años y estados). Solo los válidos y no excluidos entran en un certificado.</p>
      <div class="tabla-scroll" style="max-height:420px"><table><thead><tr><th>Fecha</th><th>Ejercicio</th><th>Plataforma</th><th class="num">Monto</th><th>Estado</th><th>En certificado</th><th></th></tr></thead><tbody>
      ${pagos.map((p) => { const ex = S.excluidos.get(p.id); return `<tr class="${dup.has(p.id) ? 'warn' : ''}"><td>${p.f ? `${String(p.f.d).padStart(2, '0')}/${String(p.f.m).padStart(2, '0')}/${p.f.y}` : '—'}</td><td>${p.f ? p.f.y : '—'}</td><td>${esc(p.plataforma)}</td><td class="num">${soles(p.monto || 0)}</td><td class="small">${esc(p.estado)}</td>
        <td>${!p.ok ? '<span class="etq">No (no exitoso)</span>' : ex ? `<span class="etq mal" title="${esc(ex.observacion || '')}">Excluido</span>` : dup.has(p.id) ? '<span class="etq warn">¿Repetido?</span>' : '<span class="etq ok">Sí</span>'}</td>
        <td style="white-space:nowrap">${p.ok && enSesion() ? (ex ? `<button class="link" data-incluir="${esc(p.id)}|${esc(doc)}">Volver a incluir</button>` : `<button class="link" data-excluir="${esc(p.id)}|${esc(doc)}">Excluir</button>`) : ''}</td></tr>`; }).join('')}
      </tbody></table></div>
      ${d && d.posiblesDup && d.posiblesDup.length ? `<div class="caja warn">Posibles pagos repetidos: ${d.posiblesDup.map((x) => `${soles(x.a.monto)} en ${esc(x.a.plataforma)} y ${esc(x.b.plataforma)} <button class="link" data-nodup="${esc(x.a.id)}|${esc(x.b.id)}|${esc(doc)}">Son pagos distintos</button>`).join('<br>')}</div>` : ''}`;
  }
  if (tab === 'certificados') {
    const prev = S.previos.get(doc) || [];
    const sols = [...(Q.solicitudes || new Map()).values()].filter((s) => s.doc === doc);
    if (!certs.length && !prev.length) return `<p class="muted">No hay certificados registrados (eso no prueba que nunca se haya emitido uno).</p>${d && d.estado === 'LISTO' ? `<div class="acciones"><button id="ficha-emitir" data-doc="${esc(doc)}">Emitir su certificado ${E}</button></div>` : ''}`;
    return `<div class="tabla-scroll"><table><thead><tr><th>N.º</th><th>Ejercicio</th><th>Tipo</th><th class="num">Monto</th><th>Emisión</th><th>Envío</th><th>Acciones</th></tr></thead><tbody>
      ${certs.map((c) => { const s = sols.filter((x) => x.referencia === c.f.numero_certificado); const k = `${esc(c.l.nombre)}|${esc(c.f.archivo)}`; return `<tr><td>${c.l.prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}${esc(c.f.numero_certificado)}${s.map((x) => `<br><span class="etq warn">${x.tipo === 'SOLICITUD_ANULACION' ? 'Anulación' : 'Rectificación'}: ${esc(x.estado)}</span>`).join('')}</td><td>${c.ejercicio || '—'}</td><td>${c.l.prueba ? 'Prueba' : c.tipo}</td><td class="num">${soles(c.monto)}</td><td>${c.emision ? ftexto(c.emision) : '—'}</td><td>${etqEnvio(c.envio)}</td>
        <td class="acc-cert"><button class="link" data-ver="${k}">Ver</button> <button class="link" data-pdf="${k}">Descargar</button> ${c.l.prueba ? '' : `<button class="link" data-reenviar="${esc(doc)}">${ENVIADO_ALGUNO.has(c.envio) ? 'Reenviar' : 'Enviar'}</button> <button class="link" data-sustento="${esc(c.f.numero_certificado)}">Sustento</button> <button class="link" data-solicitar="SOLICITUD_RECTIFICACION|${esc(c.f.numero_certificado)}|${esc(doc)}">Solicitar rectificación</button> <button class="link" data-solicitar="SOLICITUD_ANULACION|${esc(c.f.numero_certificado)}|${esc(doc)}">Solicitar anulación</button>`}</td></tr>`; }).join('')}
      ${prev.map((p) => `<tr><td>${esc(p.num)}</td><td>${p.anio || '—'}</td><td>—</td><td colspan="2" class="muted">Emitido fuera de la app (Excel oficial)</td><td>—</td><td></td></tr>`).join('')}</tbody></table></div>
      <div id="sustento"></div>
      <p class="small muted">Un certificado emitido no se edita ni se borra. Si hay un error, se solicita la rectificación o la anulación: la decide Contabilidad y el original se conserva.</p>`;
  }
  if (tab === 'solicitudes') {
    const sc = cartera('solicitudes'); const r = sc && sc.regs.get(doc);
    const sols = [...(Q.solicitudes || new Map()).values()].filter((s) => s.doc === doc);
    return `<h3>Solicitudes de certificado (cartera vigente)</h3>${r ? `<p>${esc(r.detalle || 'Registrada')} · aparece ${r.veces || 1} vez/veces. <span class="muted small">Una solicitud no prueba que se haya atendido.</span></p>` : `<p class="muted">No aparece en las solicitudes de la cartera vigente.</p>`}
      <h3>Rectificaciones y anulaciones</h3>${sols.length ? `<table><thead><tr><th>Certificado</th><th>Tipo</th><th>Motivo</th><th>Registrada</th><th>Estado</th><th></th></tr></thead><tbody>${sols.map((s) => `<tr><td>${esc(s.referencia)}</td><td>${s.tipo === 'SOLICITUD_ANULACION' ? 'Anulación' : 'Rectificación'}</td><td class="small">${esc(s.valor)}</td><td class="small">${esc(s.responsable)} · ${fechaCorta(s.fecha_registro)}</td><td>${esc(s.estado)}${s.resultado ? `<br><small>${esc(s.resultado)}</small>` : ''}</td><td>${s.estado.startsWith('Pendiente') && enSesion() ? `<button class="link" data-atendida="${esc(s.referencia)}|${esc(doc)}">Marcar atendida</button>` : ''}</td></tr>`).join('')}</tbody></table>` : '<p class="muted">Ninguna.</p>'}`;
  }
  if (tab === 'actividad') {
    const ev = [];
    for (const r of Q.filas) if (normDoc(r.documento) === doc) ev.push([r.fecha_registro, r.tipo === 'DATOS' ? `Corrección de ${CAMPOS[r.campo] || r.campo}: «${r.valor_anterior || '—'}» → «${r.valor || '(vuelve al dato importado)'}»` : r.tipo === 'EXCLUIR_PAGO' ? `Pago excluido (${r.referencia}): ${r.observacion}` : r.tipo === 'INCLUIR_PAGO' ? `Pago vuelto a incluir (${r.referencia})` : r.tipo === 'NO_DUPLICADO' ? 'Confirmado: los pagos parecidos son distintos' : r.tipo === 'ASIGNAR_PAGO' ? `Pago ${r.referencia} asignado` : `${r.tipo.replace('SOLICITUD_', 'Solicitud de ').toLowerCase()} del ${r.referencia}: ${r.valor}`, `${r.responsable || '—'}${r.fuente_verificacion ? ' · ' + r.fuente_verificacion : ''}`]);
    if (typeof M !== 'undefined' && M.registro && M.registro.todas) for (const r of M.registro.todas) if (normDoc(r.documento) === doc) ev.push([r.fecha_envio || r.fecha_registro, `Envío ${r.numero_certificado}: ${r.estado}${r.correo ? ' a ' + r.correo : ''}${r.detalle ? ' · ' + r.detalle : ''}`, 'Registro de envíos']);
    for (const c of certs) if (c.emision) ev.push([`${c.emision.y}-${String(c.emision.m).padStart(2, '0')}-${String(c.emision.d).padStart(2, '0')}`, `Emitido ${c.f.numero_certificado}${c.l.prueba ? ' (prueba)' : ''} por ${soles(c.monto)}`, 'Lotes de 04_LOTES']);
    ev.sort((a, b) => String(b[0]).localeCompare(String(a[0])));
    return ev.length ? `<ul class="timeline">${ev.map(([f, t, q]) => `<li><time>${fechaCorta(f)}</time><div>${esc(t)}<div class="small muted">${esc(q)}</div></div></li>`).join('')}</ul>` : '<p class="muted">Sin actividad registrada.</p>';
  }
  return '';
}
function verSustento(numero) {
  const c = certificados().find((x) => x.f.numero_certificado === numero); if (!c) return;
  const desde = fecha(c.f.periodo_desde), hasta = fecha(c.f.periodo_hasta);
  const ps = [...S.pagos.values()].filter((p) => p.ok && p.doc === c.doc && p.f && (!desde || fkey(p.f) >= fkey(desde)) && (!hasta || fkey(p.f) <= fkey(hasta)) && (!c.emision || fkey(p.f) <= fkey(c.emision)) && !S.excluidos.has(p.id));
  const tot = Math.round(ps.reduce((t, p) => t + p.monto, 0) * 100) / 100;
  const dif = Math.abs(tot - c.monto) > 0.004;
  $('#sustento').innerHTML = `<div class="caja ${dif ? 'warn' : 'info'}"><b>Sustento del ${esc(numero)}</b> según los reportes cargados hoy: ${ps.length} pago(s), ${soles(tot)}. Certificado: ${soles(c.monto)} (${esc(c.f.cantidad_pagos || '?')} pago(s), ${esc(c.f.plataformas || '')}).
    ${dif ? '<br><b>No coincide:</b> los reportes cambiaron desde la emisión (pagos nuevos, excluidos o estados distintos). Si el certificado está mal, solicita su rectificación.' : '<br>Coincide con lo emitido.'}
    <div class="tabla-scroll" style="max-height:220px;margin-top:6px"><table><tbody>${ps.map((p) => `<tr><td>${ftexto(p.f)}</td><td>${esc(p.plataforma)}</td><td class="num">${soles(p.monto)}</td><td class="small">${esc(p.archivo || '')}</td></tr>`).join('')}</tbody></table></div></div>`;
}

/* ------------------------------------------------------------ eventos */
function calidadIniciar() {
  document.addEventListener('click', async (e) => {
    const t = e.target.closest('[data-tile],[data-exp-cal],#imp-guardar,#imp-cancelar,[data-ftab],#fd-guardar,[data-quitar],[data-excluir],[data-incluir],[data-nodup],[data-asignar],[data-atendida],[data-solicitar],[data-sustento],[data-ver],[data-aprobar],[data-retirar],#seg-guardar,#seg-borrar');
    if (!t) return;
    if (t.dataset.tile && !t.dataset.irMod) { Q.tile = t.dataset.tile; Q.imp = null; pintarCalidad(); return; }
    if (t.dataset.expCal) { exportarCalidad(t.dataset.expCal); return; }
    if (t.matches('#imp-guardar')) { t.disabled = true; await guardarImportacion(); return; }
    if (t.matches('#imp-cancelar')) { Q.imp = null; $('#imp-vista').innerHTML = ''; return; }
    if (t.dataset.ftab) { Q.tab = t.dataset.ftab; Q.tabMantener = true; abrirFichaV2(Q.doc, t.dataset.ftab); return; }
    const recargarFicha = () => { if (!$('#ficha').hidden) { Q.tabMantener = true; abrirFichaV2(Q.doc, Q.tab); } };
    if (t.matches('#fd-guardar')) {
      const doc = t.dataset.doc; const fuente = $('#fd-fuente').value; const nota = limpiar($('#fd-nota').value);
      if (!fuente) { $('#fd-msg').textContent = 'Elige la fuente de verificación.'; $('#fd-fuente').focus(); return; }
      const cambios = {};
      for (const k of Object.keys(CAMPOS)) { const v = limpiar($('#fd-' + k).value); if (v !== limpiar(valorActual(doc, k))) cambios[k] = k === 'correo' ? v.toLowerCase() : v; }
      if (cambios.correo && !correoValido(cambios.correo)) { $('#fd-msg').textContent = 'Ese correo no parece válido.'; return; }
      if (cambios.nombre === '') { $('#fd-msg').textContent = 'Para quitar una corrección usa "Volver al dato importado".'; return; }
      if (!Object.keys(cambios).length) { $('#fd-msg').textContent = 'No hay cambios.'; return; }
      t.disabled = true;
      if (await guardarCorreccion(doc, cambios, fuente, nota)) recargarFicha(); else t.disabled = false;
      return;
    }
    if (t.dataset.quitar) {
      if (!confirm(`Se quitará la corrección de "${CAMPOS[t.dataset.quitar]}" y se volverá a usar el dato importado. La corrección anterior queda en el historial. ¿Continuar?`)) return;
      if (await guardarCorreccion(Q.doc, { [t.dataset.quitar]: '' }, 'Corrección retirada', '')) recargarFicha();
      return;
    }
    if (t.dataset.excluir) {
      const [id, doc] = t.dataset.excluir.split('|'); const p = S.pagos.get(id);
      const motivo = prompt(`Excluir de los certificados el pago de ${soles(p.monto)} en ${p.plataforma} (${p.f ? ftexto(p.f) : ''}).\n\nEscribe el motivo y cómo se verificó (obligatorio). El pago original no se borra de ningún reporte:`);
      if (!motivo || !limpiar(motivo)) return;
      if (await guardarCorreccion(doc, { pago: id }, 'Revisión manual', limpiar(motivo), { tipo: 'EXCLUIR_PAGO', referencia: id, mensaje: 'Pago excluido de los certificados (queda en el historial).' })) recargarFicha();
      return;
    }
    if (t.dataset.incluir) { const [id, doc] = t.dataset.incluir.split('|'); if (await guardarCorreccion(doc, { pago: id }, 'Revisión manual', '', { tipo: 'INCLUIR_PAGO', referencia: id, mensaje: 'El pago vuelve a contar.' })) recargarFicha(); return; }
    if (t.dataset.nodup) {
      const [a, b, doc] = t.dataset.nodup.split('|');
      if (!confirm('¿Confirmas que son dos pagos distintos (no es el mismo pago repetido)? Ambos contarán en el certificado.')) return;
      if (await guardarCorreccion(doc, { pares: clavePar(a, b) }, 'Revisión manual', '', { tipo: 'NO_DUPLICADO', referencia: clavePar(a, b), mensaje: 'Marcados como pagos distintos.' })) recargarFicha();
      return;
    }
    if (t.dataset.asignar) {
      const p = S.pagos.get(t.dataset.asignar);
      const doc = normDoc(prompt(`¿A qué DNI o RUC pertenece el pago de ${soles(p.monto)} (${p.plataforma}, ${p.nombre || 'sin nombre'})? Solo si está verificado:`) || '');
      if (!doc) return;
      if (!docValido(doc)) { aviso('Ese documento no es válido.', 'warn'); return; }
      const fuente = prompt('¿Cómo se verificó? (p. ej. "Correo del donante del 03/12")');
      if (!fuente) return;
      await guardarCorreccion(doc, { pago: doc }, limpiar(fuente), '', { tipo: 'ASIGNAR_PAGO', referencia: p.id, mensaje: 'Pago asignado.' });
      return;
    }
    if (t.dataset.atendida) {
      const [num, doc] = t.dataset.atendida.split('|');
      const res = prompt(`¿Qué resolvió Contabilidad sobre el ${num}? (p. ej. "Se emitió el 002-000021,350 en reemplazo")`);
      if (!res) return;
      if (await guardarCorreccion(doc, { solicitud: res }, 'Contabilidad', '', { tipo: 'SOLICITUD_ATENDIDA', referencia: num, mensaje: 'Solicitud marcada como atendida.' })) { recargarFicha(); if (Pn.mod === 'calidad') pintarCalidad(); }
      return;
    }
    if (t.dataset.solicitar) {
      const [tipo, num, doc] = t.dataset.solicitar.split('|');
      const motivo = prompt(`${tipo === 'SOLICITUD_ANULACION' ? 'Solicitar la ANULACIÓN' : 'Solicitar la RECTIFICACIÓN'} del certificado ${num}.\n\nNo cambia ni borra el certificado: queda registrada para que Contabilidad la resuelva. Escribe el motivo:`);
      if (!motivo || !limpiar(motivo)) return;
      if (await guardarCorreccion(doc, { certificado: limpiar(motivo) }, 'Solicitud', '', { tipo, referencia: num, mensaje: 'Solicitud registrada. Coordínala con Contabilidad.' })) recargarFicha();
      return;
    }
    if (t.dataset.sustento) { verSustento(t.dataset.sustento); return; }
    if (t.dataset.ver) {
      const [ln, arch] = t.dataset.ver.split('|'); const l = M.lotes.find((x) => x.nombre === ln); const it = l && l.pdfs.get(arch);
      if (!it) { aviso('No se encontró ese PDF en SharePoint.', 'warn'); return; }
      const url = URL.createObjectURL(new Blob([await descargar(it)], { type: 'application/pdf' }));
      if (navigator.pdfViewerEnabled === false) { const a = document.createElement('a'); a.href = url; a.download = arch; a.click(); return; }
      $('#visor').src = url; $('#descargar-muestra').href = url; $('#descargar-muestra').download = arch; $('#modal').hidden = false;
      return;
    }
    if (t.dataset.aprobar || t.dataset.retirar) {
      const E = anioEj(); const k = t.dataset.aprobar || t.dataset.retirar;
      const nota = prompt(t.dataset.aprobar ? `${APROB[k][0]}.\n\nEscribe quién aprobó y por qué medio (p. ej. "María, Contabilidad, correo del 02/01"):` : 'Motivo para retirar la aprobación:');
      if (!nota || !limpiar(nota)) return;
      t.disabled = true;
      try { await registrarAprobacion(E, k, t.dataset.aprobar ? 'aprobar' : 'retirar', limpiar(nota)); aviso('Registrado en 03_CONTROL.', 'ok'); }
      catch (err) { aviso('No se pudo registrar: ' + err.message, 'error'); }
      pintarCierre(); return;
    }
    if (t.matches('#seg-guardar')) {
      const nombre = prompt('Nombre del segmento (p. ej. "Elegibles de Niubiz sin correo"):');
      if (!nombre || !limpiar(nombre)) return;
      Q.segGuardados.push({ id: 'g:' + Date.now(), nombre: limpiar(nombre), filtros: { estado: Pn.don.estado || '', seg: Pn.don.seg && !Pn.don.seg.startsWith('g:') ? Pn.don.seg : '', q: Pn.don.q || '' }, creado_por: yoCorreo(), fecha: new Date().toISOString() });
      try { if (enSesion()) await guardarSegmentos(); aviso(`Segmento "${limpiar(nombre)}" guardado${enSesion() ? ' en 03_CONTROL' : ' (solo en esta sesión)'}.`, 'ok'); }
      catch (err) { aviso('No se pudo guardar el segmento: ' + err.message, 'error'); }
      Pn.don.seg = Q.segGuardados[Q.segGuardados.length - 1].id; pintarDonantes(); return;
    }
    if (t.matches('#seg-borrar')) {
      const g = Q.segGuardados.find((x) => x.id === Pn.don.seg);
      if (!g || !confirm(`¿Quitar el segmento guardado "${g.nombre}"? Solo se quita el filtro; no se borra ningún dato.`)) return;
      Q.segGuardados = Q.segGuardados.filter((x) => x !== g);
      try { if (enSesion()) await guardarSegmentos(); } catch (err) { aviso('No se pudo guardar: ' + err.message, 'error'); }
      Pn.don.seg = ''; pintarDonantes();
    }
  });
  document.addEventListener('change', async (e) => {
    if (e.target.id === 'imp-cal' && e.target.files[0]) {
      try { await leerImportacion(e.target.files[0]); } catch (err) { aviso('No se pudo leer el archivo: ' + err.message, 'error'); }
      e.target.value = '';
    }
    if (e.target.id === 'd-seg') {
      const v = e.target.value; Pn.don.seg = v; Pn.don.pag = 0;
      const g = Q.segGuardados.find((x) => x.id === v);
      if (g) { Pn.don.estado = g.filtros.estado || ''; Pn.don.q = g.filtros.q || ''; }
      pintarDonantes();
    }
  });
}
window.addEventListener('DOMContentLoaded', calidadIniciar);
