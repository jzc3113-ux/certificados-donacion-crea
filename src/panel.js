/* Panel de control y módulos: navegación, indicadores, histórico, donantes, carteras y ayuda.
   Todo se calcula con los datos ya leídos de SharePoint (reportes, lotes, registro y Excel oficial).
   Si un dato no existe, se muestra "Sin información disponible": nunca se inventa ni se pone cero. */
'use strict';
const Pn = { mod: null, plataforma: '', segmento: '', actualizado: null, carteras: [], segmentos: [], importacion: null, segVer: '', hist: { anio: '', estado: '', q: '', pag: 0 }, don: { estado: '', q: '', pag: 0 }, clave: '' };
const ND = 'Sin información disponible';
const fmt = (n) => Number(n).toLocaleString('es-PE');
const PLAT = [['Niubiz', 'Niubiz'], ['AFRUS', 'AFRUS'], ['MC Procesos', 'MC / Izipay']];

/* ------------------------------------------------------------ navegación */
function irModulo(m, opciones = {}) {
  const destino = m === 'envios' ? 'emision' : m === 'fuentes' ? 'emision' : m;
  Pn.mod = m;
  for (const s of document.querySelectorAll('.modulo')) s.hidden = s.id !== 'mod-' + destino;
  for (const b of document.querySelectorAll('.mbtn')) { b.classList.toggle('act', b.dataset.mod === m); if (b.dataset.mod === m) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); }
  if (m === 'envios') irA(4); else if (m === 'fuentes') irA(1); else if (m === 'emision') irA(opciones.paso || (U.paso > 1 ? U.paso : 1));
  refrescarModulo();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function refrescarModulo() {
  if (!Pn.mod || !enSesion()) return;
  asegurarConsolidado();
  pintarContexto();
  if (Pn.mod === 'panel') pintarPanel();
  else if (Pn.mod === 'historico') pintarHistorico();
  else if (Pn.mod === 'donantes') pintarDonantes();
  else if (Pn.mod === 'carteras') pintarCarteras();
  else if (Pn.mod === 'ayuda') pintarAyuda();
  else if (Pn.mod === 'calidad') pintarCalidad();
  else if (Pn.mod === 'cierre') pintarCierre();
}

/* La lista de donantes del ejercicio se recalcula solo cuando cambian los pagos o el ejercicio (no altera selecciones). */
function asegurarConsolidado() {
  const clave = `${S.version}|${S.corrVersion || 0}|${S.pagos.size}|${$('#p-desde').value}|${$('#p-hasta').value}|${S.emitidos.size}|${(Pn.segmentos || []).length}`;
  if (S.pagos.size && clave !== Pn.clave) { consolidar(); Pn.clave = clave; }
}

/* ------------------------------------------------------------ datos comunes */
const anioEj = () => ejercicioActual();
function ejerciciosDisponibles() {
  const a = new Set([new Date().getFullYear(), new Date().getFullYear() + 1, anioEj()]);
  for (const p of S.pagos.values()) if (p.ok && p.f) a.add(p.f.y);
  if (typeof M !== 'undefined') for (const l of M.lotes) if (l.ejercicio) a.add(l.ejercicio);
  return [...a].filter(Boolean).sort((x, y) => y - x);
}
function cambiarEjercicio(anio) {
  $('#p-desde').value = `${anio}-01-01`; $('#p-hasta').value = `${anio}-12-31`;
  guardarAjustes(); consolidar(); Pn.clave = ''; S.muestrasVistas.clear();
  pintarRevision(); refrescarModulo();
  if (Pn.mod === 'fuentes') pintarEstado1();
}
function corteDe(anio, plataforma) {
  let max = 0;
  for (const p of S.pagos.values()) if (p.ok && p.f && p.f.y === anio && (!plataforma || p.plataforma === plataforma)) max = Math.max(max, fkey(p.f));
  return max ? { y: Math.floor(max / 10000), m: Math.floor(max / 100) % 100, d: max % 100 } : null;
}
function cartera(id) { return (Pn.segmentos || []).find((c) => c.id === id) || null; }
function universo() {
  const c = Pn.segmento ? cartera(Pn.segmento) : null;
  return S.donantes.filter((d) => (!Pn.plataforma || d.pagos.some((p) => p.plataforma === Pn.plataforma)) && (!c || c.docs.has(d.doc)));
}
/* Todos los certificados de los lotes, con su estado de envío. */
function certificados({ incluirPrueba = false } = {}) {
  if (typeof M === 'undefined') return [];
  const out = [];
  for (const l of M.lotes) {
    if (l.prueba && !incluirPrueba) continue;
    if (l.incidente) continue; // números duplicados: no son certificados válidos (se ven en Envíos)
    for (const f of l.filas) {
      // El estado se toma solo de filas del registro con el mismo lote, número y documento (envioDe).
      const e = envioDe(l, f); const r = e.r;
      if (!l.prueba && !ENVIADO_ALGUNO.has(e.estado)) completarCorreo(f);
      let envio = 'pendiente';
      if (l.prueba) envio = 'prueba';
      else if (ENVIADO_ALGUNO.has(e.estado)) envio = e.estado;
      else if (e.estado === 'revisar' || e.estado === 'duda') envio = e.estado;
      else if (!correoValido(f.correo)) envio = 'sincorreo';
      else if (e.estado === 'error') envio = 'error';
      const ejercicio = anioDe(f.periodo_desde) || l.ejercicio; const emision = fecha(f.fecha_emision);
      // Parcial: emitido antes de que termine el ejercicio (no puede incluir todo el año). Anual: emitido con el ejercicio cerrado.
      const tipo = emision && ejercicio && emision.y > ejercicio ? 'Anual' : 'Parcial';
      out.push({ f, l, envio, reg: r, ejercicio, tipo, doc: normDoc(f.documento), monto: Number(f.monto_total) || 0, emision, envioFecha: r && r.fecha_envio ? fecha(r.fecha_envio) : null });
    }
  }
  return out;
}
const ENVIO_TXT = { aceptado: ['Aceptado por Microsoft', 'ok'], enviado: ['Enviado (verificado)', 'ok'], entregado: ['Entrega confirmada', 'ok'], revisar: ['Destinatario no coincide', 'mal'], pendiente: ['Pendiente de envío', 'warn'], sincorreo: ['Sin correo', 'warn'], error: ['Error de envío', 'mal'], duda: ['En duda', 'mal'], prueba: ['Prueba', ''] };
const etqEnvio = (e) => `<span class="etq ${ENVIO_TXT[e][1]}">${ENVIO_TXT[e][0]}</span>`;

/* ------------------------------------------------------------ barra de contexto (todas las pantallas) */
function pintarContexto() {
  const E = anioEj(); const corte = corteDe(E);
  const cob = PLAT.map(([k, n]) => { const meses = new Set(); for (const p of S.pagos.values()) if (p.ok && p.plataforma === k && p.f && p.f.y === E) meses.add(p.f.m); return `${n} ${meses.size}/12`; });
  $('#contexto').hidden = false;
  $('#contexto').innerHTML = `<label for="ctx-ejercicio">Ejercicio</label><select id="ctx-ejercicio">${ejerciciosDisponibles().map((a) => `<option ${a === E ? 'selected' : ''}>${a}</option>`).join('')}</select>
    <span class="dato">Pagos registrados hasta: <b>${corte ? ftexto(corte) : ND}</b></span>
    <span class="dato">Meses con pagos: <b>${S.pagos.size ? cob.join(' · ') : ND}</b></span>
    <span class="dato">Última lectura: <b>${Pn.actualizado ? Pn.actualizado.toLocaleString('es-PE', { dateStyle: 'short', timeStyle: 'short' }) : (M.leyendo ? 'leyendo…' : ND)}</b></span>`;
}

/* ------------------------------------------------------------ indicadores (definiciones en DICC) */
const DICC = {
  identificados: ['Donantes identificados', 'Personas únicas (por DNI) con al menos un pago válido en el ejercicio. Una persona cuenta una sola vez aunque use varias plataformas.', 'Reportes de 01_REPORTES'],
  elegibles: ['Pendientes de emisión', 'Personas identificadas sin observaciones y sin certificado del ejercicio: se les puede emitir ya.', 'Reportes + lotes de 04_LOTES'],
  observados: ['Casos observados', 'Personas identificadas a las que les falta algo para emitir (DNI dudoso, nombre, más de 8 importes…).', 'Validaciones de la app'],
  certificable: ['Monto certificable', 'Suma de los aportes válidos (brutos) de todas las personas identificadas del ejercicio.', 'Reportes de 01_REPORTES'],
  emitidos: ['Certificados emitidos', 'Certificados oficiales del ejercicio creados por la app (lotes de prueba excluidos).', 'Manifiestos de 04_LOTES'],
  certificado: ['Monto certificado', 'Suma de los montos de los certificados oficiales emitidos del ejercicio.', 'Manifiestos de 04_LOTES'],
  avance: ['Avance de emisión', 'Certificados emitidos ÷ (emitidos + pendientes de emisión + observados) del ejercicio y filtros elegidos.', 'Cálculo de la app'],
  enviados: ['Certificados enviados', 'Certificados del ejercicio que Microsoft aceptó enviar. Se distingue: aceptado por Microsoft, enviado (copia hallada en Elementos enviados) y entrega confirmada (acuse de entrega).', 'Registro de 03_CONTROL'],
  pendEnvio: ['Pendientes de envío', 'Certificados emitidos del ejercicio con correo válido que aún no se enviaron.', 'Registro + manifiestos'],
  errores: ['Envíos con error', 'Certificados cuyo último intento de envío falló (o quedó en duda).', 'Registro de 03_CONTROL'],
  sincorreo: ['Emitidos sin correo', 'Certificados emitidos que no se pueden enviar porque la persona no tiene un correo válido.', 'Manifiestos'],
  sindni: ['Pagos sin DNI', 'Pagos válidos del ejercicio que no se pudieron asignar a ninguna persona (no entran a ningún certificado).', 'Reportes'],
  desafiliados: ['Desafiliados con aportes', 'Personas del segmento "Desafiliados Niubiz" de la cartera vigente que tienen pagos válidos en el ejercicio. La cartera no confirma la desafiliación por sí sola.', 'Cartera vigente + reportes'],
  solicitudes: ['Solicitudes registradas', 'Personas únicas en el segmento "Solicitudes por correo" de la cartera vigente. Que exista una solicitud no prueba que se haya atendido.', 'Cartera vigente'],
};
function indicadores() {
  const E = anioEj(); const U = universo(); const docsU = new Set(U.map((d) => d.doc));
  const filtrado = !!(Pn.plataforma || Pn.segmento);
  const certs = certificados().filter((c) => c.ejercicio === E && (!filtrado || docsU.has(c.doc)));
  const docsCert = new Set(certs.map((c) => c.doc));
  const cuenta = (e) => U.filter((d) => d.estado === e);
  const eleg = cuenta('LISTO'), obs = cuenta('REVISAR');
  const denominador = new Set([...docsCert, ...eleg.map((d) => d.doc), ...obs.map((d) => d.doc)]).size;
  const sum = (a, f) => a.reduce((t, x) => t + f(x), 0);
  // Con filtro de plataforma, el monto es solo lo pagado por esa plataforma (no el total del donante).
  const montoD = (d) => (Pn.plataforma ? Math.round(d.pagos.filter((p) => p.plataforma === Pn.plataforma).reduce((t, p) => t + p.monto, 0) * 100) / 100 : d.total);
  const sinDoc = S.sinDoc.filter((p) => !Pn.plataforma || p.plataforma === Pn.plataforma);
  const hay = S.pagos.size > 0;
  const desaf = cartera('desafiliados'); const solic = cartera('solicitudes');
  return {
    E, U, certs, hay,
    identificados: hay ? U.length : null, elegibles: hay ? eleg.length : null, observados: hay ? obs.length : null,
    certificable: hay ? sum(U, montoD) : null, pendMonto: hay ? sum(eleg, montoD) : null, porPlataforma: !!Pn.plataforma,
    emitidos: M.lotes ? docsCert.size : null, certificado: M.lotes ? sum(certs, (c) => c.monto) : null,
    avance: denominador ? docsCert.size / denominador : null, denominador,
    enviados: certs.filter((c) => ENVIADO_ALGUNO.has(c.envio)).length, pendEnvio: certs.filter((c) => c.envio === 'pendiente').length,
    errores: certs.filter((c) => c.envio === 'error' || c.envio === 'duda' || c.envio === 'revisar').length, sincorreo: certs.filter((c) => c.envio === 'sincorreo').length,
    sindni: hay ? sinDoc.length : null, sindniMonto: sum(sinDoc, (p) => p.monto),
    desafiliados: desaf && hay ? U.filter((d) => desaf.docs.has(d.doc)).length : null, solicitudes: solic ? solic.docs.size : null,
  };
}

/* ------------------------------------------------------------ gráficos (SVG sin librerías) */
function barras(datos, { color = '#0C00C0', fmtV = fmt, accion = '', alto = 190 } = {}) {
  if (!datos.length || datos.every((d) => !d.v)) return `<p class="vacio">${ND}</p>`;
  const W = 560, H = alto, pad = 26, n = datos.length, bw = (W - 20) / n;
  const max = Math.max(...datos.map((d) => d.v)) || 1;
  const rs = datos.map((d, i) => {
    const h = Math.round(((H - pad * 2) * d.v) / max); const x = 10 + i * bw + bw * 0.15; const y = H - pad - h;
    return `<g><title>${esc(d.k)}: ${fmtV(d.v)}</title><rect ${accion ? `class="clic" data-accion="${accion}" data-valor="${esc(d.id || d.k)}"` : ''} x="${x}" y="${y}" width="${bw * 0.7}" height="${Math.max(h, d.v ? 2 : 0)}" rx="4" fill="${d.c || color}"></rect>
      ${d.v ? `<text x="${x + bw * 0.35}" y="${y - 5}" font-size="11" text-anchor="middle" fill="#1D1D1B">${fmtV(d.v)}</text>` : ''}
      <text x="${x + bw * 0.35}" y="${H - 8}" font-size="11.5" text-anchor="middle" fill="#5f6470">${esc(d.k)}</text></g>`;
  }).join('');
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(datos.map((d) => `${d.k}: ${fmtV(d.v)}`).join('; '))}">${rs}</svg>`;
}
const MCORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'set', 'oct', 'nov', 'dic'];

/* ------------------------------------------------------------ alertas */
function alertas(I) {
  const A = []; const ir = (mod, txt, extra = '') => `<button class="sec" data-ir-mod="${mod}" ${extra}>${txt}</button>`;
  if (typeof M !== 'undefined' && M.lotes) {
    const oficiales = M.lotes.filter((l) => !l.prueba);
    const inc = oficiales.filter((l) => l.faltan.length).length;
    if (inc) A.push(['critico', `${inc} lote(s) incompleto(s)`, 'La subida de PDF se cortó. Esos certificados no se pueden enviar hasta completarlos.', ir('envios', 'Completar')]);
    const sa = oficiales.reduce((t, l) => t + sinAnotar(l).length, 0);
    if (sa) A.push(['advertencia', `${sa} certificado(s) sin anotar en Emitidos`, 'Contabilidad no los verá en el Excel de Emitidos.', ir('envios', 'Anotar')]);
    if (S.oficial && !S.oficial.error) {
      const fuera = certificados().filter((c) => c.f.numero_certificado.startsWith(SERIE) && parseInt(c.f.numero_certificado.slice(SERIE.length), 10) > S.oficial.max).length;
      if (fuera) A.push(['advertencia', `${fuera} certificado(s) de la app aún no están en el Excel oficial`, `Contabilidad debe copiarlos desde "Emitidos" a la hoja REPORTE para que nadie más use esos números (último número del Excel: ${SERIE}${S.oficial.max}).`, '']);
    } else if (S.oficial && S.oficial.error) A.push(['advertencia', 'No se pudo leer el Excel oficial', `${esc(S.oficial.error)}. El número inicial habrá que confirmarlo a mano.`, '']);
  }
  if (I.errores) A.push(['advertencia', `${I.errores} envío(s) con error o en duda`, 'Normalmente es un correo mal escrito. Corrígelo y reenvía.', ir('historico', 'Ver', 'data-estado="error"')]);
  if (I.pendEnvio) A.push(['info', `${fmt(I.pendEnvio)} certificado(s) emitidos pendientes de envío`, 'Ya están creados; falta enviarlos por correo.', ir('envios', 'Ir a enviar')]);
  if (S.pagos.size) {
    const c = cobertura();
    if (c.faltan.length) A.push(['advertencia', 'Faltan reportes de algunos meses', esc(c.faltan.join(' · ')) + '. Sin ellos los montos anuales quedan incompletos.', ir('fuentes', 'Ver fuentes')]);
    const corte = corteDe(I.E); const hoy = new Date();
    if (corte && I.E === hoy.getFullYear()) {
      const dias = Math.round((hoy - new Date(corte.y, corte.m - 1, corte.d)) / 86400000);
      if (dias > 40) A.push(['advertencia', 'Fuentes desactualizadas', `El último pago registrado es del ${ftexto(corte)} (hace ${dias} días). Descarga los reportes recientes.`, ir('fuentes', 'Actualizar')]);
    }
  } else A.push(['critico', 'Todavía no hay reportes de pago', 'Guarda los reportes en 01_REPORTES y vuelve a leer la carpeta.', ir('fuentes', 'Ver fuentes')]);
  if (I.sindni) A.push(['advertencia', `${fmt(I.sindni)} pago(s) válidos sin DNI (${soles(I.sindniMonto)})`, 'No entran en ningún certificado hasta identificar a la persona.', ir('emision', 'Revisar', 'data-paso="2"')]);
  if (I.observados) A.push(['info', `${fmt(I.observados)} caso(s) observados`, 'Les falta algo para poder emitir su certificado.', ir('donantes', 'Ver', 'data-estado="REVISAR"')]);
  const multi = I.U.filter((d) => d.correos.length > 1 && !d.editadoCorreo).length;
  if (multi) A.push(['info', `${multi} persona(s) con correos distintos`, 'Hay que elegir uno antes de enviarles su certificado.', ir('donantes', 'Ver', 'data-estado="SINCORREO"')]);
  const raros = S.archivos.filter((a) => a.tipo === 'DESCONOCIDO').length;
  if (raros) A.push(['advertencia', `${raros} archivo(s) no reconocidos`, 'No se usan. Suelen ser archivos abiertos y guardados en Excel o que no son reportes.', ir('fuentes', 'Ver')]);
  if (!S.base.size && S.pagos.size) A.push(['advertencia', 'No hay base de correos', 'Sin ella muchas personas quedarán sin correo. Va en 02_BASE_DONANTES.', ir('fuentes', 'Ver')]);
  if (typeof tareasBandeja === 'function') A.push(...tareasBandeja(I));
  const orden = { critico: 0, advertencia: 1, info: 2 };
  return A.sort((a, b) => orden[a[0]] - orden[b[0]]);
}

/* ------------------------------------------------------------ panel */
function pintarPanel() {
  const I = indicadores();
  const kpi = (id, valor, sub, accion, principal) => {
    const [t, def] = DICC[id];
    const nd = valor === null || valor === undefined;
    return `<button class="kpi ${principal ? 'principal' : ''}" ${accion && !nd ? accion : 'disabled'} title="${esc(def)}"><span class="t">${t}</span><span class="v ${nd ? 'nd' : ''}">${nd ? ND : valor}</span><span class="s">${sub || ''}</span></button>`;
  };
  const avance = I.avance === null ? null : `${Math.round(I.avance * 100)}%`;
  const certs = I.certs;
  const porMesEm = Array(12).fill(0), porMesEnv = Array(12).fill(0);
  for (const c of certs) { if (c.emision && c.emision.y === I.E) porMesEm[c.emision.m - 1]++; if (ENVIADO_ALGUNO.has(c.envio) && c.envioFecha) porMesEnv[c.envioFecha.m - 1]++; }
  const aportesMes = Array(12).fill(0);
  for (const d of I.U) for (const p of d.pagos) if (!Pn.plataforma || p.plataforma === Pn.plataforma) aportesMes[p.f.m - 1] += p.monto;
  const porPlat = PLAT.map(([k, n]) => ({ k: n, id: k, v: I.U.reduce((t, d) => t + d.pagos.filter((p) => p.plataforma === k).reduce((s, p) => s + p.monto, 0), 0) }));
  const estados = [['aceptado', '#5b8c3a'], ['enviado', '#2f6b12'], ['entregado', '#1d4a0a'], ['revisar', '#7a2e0e'], ['pendiente', '#0C00C0'], ['sincorreo', '#c99a00'], ['error', '#b42318'], ['duda', '#a3155f']].map(([e, c]) => ({ k: ENVIO_TXT[e][0], id: e, v: certs.filter((x) => x.envio === e).length, c }));
  const A = alertas(I);
  const lotes = (M.lotes || []).slice().sort((a, b) => b.nombre.localeCompare(a.nombre)).slice(0, 6);
  const segOpts = (Pn.segmentos || []).map((c) => `<option value="${esc(c.id)}" ${Pn.segmento === c.id ? 'selected' : ''}>${esc(c.nombre)} (${fmt(c.docs.size)})</option>`).join('');
  $('#mod-panel').innerHTML = `
  <h2 class="h-mod">Panel de control</h2>
  <p class="sub">Estado de los certificados del ejercicio <b>${I.E}</b>. Pulsa una tarjeta, un gráfico o una alerta para ver el detalle.</p>
  <div class="filtros">
    <div class="campo"><label for="f-plat">Plataforma</label><select id="f-plat"><option value="">Todas</option>${PLAT.map(([k, n]) => `<option value="${k}" ${Pn.plataforma === k ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    <div class="campo"><label for="f-seg">Segmento</label><select id="f-seg" ${(Pn.segmentos || []).length ? '' : 'disabled'}><option value="">${(Pn.segmentos || []).length ? 'Todos los donantes' : 'Sin carteras importadas'}</option>${segOpts}</select></div>
    <button class="sec" id="exp-panel" ${I.hay ? '' : 'disabled'}>Exportar a CSV</button>
  </div>
  <div class="grid-kpi">
    ${kpi('identificados', I.identificados === null ? null : fmt(I.identificados), I.certificable === null ? '' : `${soles(I.certificable)} en aportes válidos`, 'data-ir-mod="donantes" data-estado=""', true)}
    ${kpi('emitidos', I.emitidos === null ? null : fmt(I.emitidos), I.certificado === null ? '' : `${soles(I.certificado)} certificados${I.porPlataforma ? ' (certificados completos, todas sus plataformas)' : ''}`, 'data-ir-mod="historico"', true)}
    ${kpi('avance', avance, avance === null ? '' : `<span class="barra-avance"><i style="width:${Math.round(I.avance * 100)}%"></i></span>${fmt(I.emitidos)} de ${fmt(I.denominador)} personas`, 'data-ir-mod="historico"', true)}
    ${kpi('enviados', fmt(I.enviados), `de ${fmt(certs.length)} emitidos · enviado ≠ entregado`, 'data-ir-mod="historico" data-estado="enviado"', true)}
  </div>
  <div class="grupo-t">Emisión</div>
  <div class="grid-kpi">
    ${kpi('elegibles', I.elegibles === null ? null : fmt(I.elegibles), I.pendMonto === null ? '' : soles(I.pendMonto), 'data-ir-mod="donantes" data-estado="LISTO"')}
    ${kpi('observados', I.observados === null ? null : fmt(I.observados), 'requieren corrección', 'data-ir-mod="donantes" data-estado="REVISAR"')}
    ${kpi('sindni', I.sindni === null ? null : fmt(I.sindni), I.sindni ? soles(I.sindniMonto) : '', 'data-ir-mod="emision" data-paso="2"')}
    ${kpi('certificable', I.certificable === null ? null : soles(I.certificable), I.porPlataforma ? `solo lo pagado por ${esc(Pn.plataforma)}, bruto` : 'aportes brutos, sin comisiones', 'data-ir-mod="donantes" data-estado=""')}
  </div>
  <div class="grupo-t">Envíos</div>
  <div class="grid-kpi">
    ${kpi('pendEnvio', fmt(I.pendEnvio), '', 'data-ir-mod="historico" data-estado="pendiente"')}
    ${kpi('errores', fmt(I.errores), 'error o en duda', 'data-ir-mod="historico" data-estado="error"')}
    ${kpi('sincorreo', fmt(I.sincorreo), 'se pueden descargar', 'data-ir-mod="historico" data-estado="sincorreo"')}
  </div>
  <div class="grupo-t">Carteras y solicitudes</div>
  <div class="grid-kpi">
    ${kpi('desafiliados', I.desafiliados === null ? null : fmt(I.desafiliados), cartera('desafiliados') ? `de ${fmt(cartera('desafiliados').docs.size)} en la cartera` : '', 'data-ir-mod="carteras" data-seg="desafiliados"')}
    ${kpi('solicitudes', I.solicitudes === null ? null : fmt(I.solicitudes), 'de la cartera vigente', 'data-ir-mod="carteras" data-seg="solicitudes"')}
  </div>
  <div class="grid-2">
    <div class="tarjeta graf"><h3>Aportes válidos por mes de donación</h3>${barras(aportesMes.map((v, i) => ({ k: MCORTO[i], v: Math.round(v) })), { fmtV: (v) => 'S/ ' + fmt(v) })}</div>
    <div class="tarjeta graf"><h3>Certificados por mes de emisión</h3>${barras(porMesEm.map((v, i) => ({ k: MCORTO[i], v })), { accion: 'hist' })}</div>
    <div class="tarjeta graf"><h3>Estado de los certificados emitidos</h3>${barras(estados, { accion: 'estado' })}</div>
    <div class="tarjeta graf"><h3>Aportes por plataforma</h3>${barras(porPlat.map((x) => ({ ...x, v: Math.round(x.v) })), { accion: 'plat', fmtV: (v) => 'S/ ' + fmt(v) })}</div>
    <div class="tarjeta graf"><h3>Certificados enviados por mes de envío</h3>${barras(porMesEnv.map((v, i) => ({ k: MCORTO[i], v })), { color: '#2f6b12', accion: 'hist-env' })}</div>
    <div class="tarjeta"><h3>Actividad reciente</h3>${lotes.length ? `<table><thead><tr><th>Creado</th><th>Lote</th><th class="num">Cert.</th><th>Envío</th></tr></thead><tbody>${lotes.map((l) => {
      const r = rangoLote(l); const p = pendientesDe(l);
      return `<tr><td>${r.fecha}</td><td>${l.prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}<button class="link" data-ir-mod="historico" data-lote="${esc(l.nombre)}">N.º ${r.desde}–${r.hasta}</button>${l.ejercicio ? ` · ${l.ejercicio}` : ''}</td><td class="num">${l.filas.length}</td><td>${l.faltan.length ? '<span class="etq mal">Incompleto</span>' : l.prueba ? '<span class="etq">Prueba</span>' : p.pend.length ? `<span class="etq warn">${p.pend.length} por enviar</span>` : '<span class="etq ok">Completo</span>'}</td></tr>`;
    }).join('')}</tbody></table>` : `<p class="vacio">${ND}</p>`}
      <p class="small muted" style="margin-bottom:0">Última lectura de fuentes: ${Pn.actualizado ? Pn.actualizado.toLocaleString('es-PE') : ND}</p></div>
  </div>
  <div class="tarjeta" style="margin-top:14px" id="bandeja"><h3>Mi bandeja de trabajo</h3><p class="small muted" style="margin-top:-6px">Lo que necesita una acción tuya, de lo más urgente a lo informativo. Cada botón abre la lista para resolverlo.</p>${A.length ? A.map(([n, t, d, acc]) => `<div class="alerta"><span class="nivel ${n}">${n === 'critico' ? 'Crítico' : n === 'advertencia' ? 'Advertencia' : 'Info'}</span><div style="flex:1"><b>${t}</b><div class="small muted">${d}</div></div>${acc}</div>`).join('') : '<p class="muted">No hay alertas. ✓</p>'}</div>
  <details class="mas"><summary>¿Qué significa cada indicador?</summary><table><thead><tr><th>Indicador</th><th>Definición</th><th>Fuente</th></tr></thead><tbody>${Object.values(DICC).map(([t, d, f]) => `<tr><td><b>${t}</b></td><td>${d}</td><td>${f}</td></tr>`).join('')}</tbody></table></details>`;
}

/* ------------------------------------------------------------ histórico de certificados */
function pintarHistorico() {
  const H = Pn.hist; const todos = certificados({ incluirPrueba: true });
  const anios = [...new Set(todos.map((c) => c.ejercicio).filter(Boolean))].sort((a, b) => b - a);
  const q = sinTildes(H.q);
  const lista = todos.filter((c) => (!H.anio || String(c.ejercicio) === H.anio) && (!H.lote || c.l.nombre === H.lote) &&
    (!H.estado || (H.estado === 'error' ? c.envio === 'error' || c.envio === 'duda' || c.envio === 'revisar' : H.estado === 'enviado' ? ENVIADO_ALGUNO.has(c.envio) : c.envio === H.estado)) &&
    (!q || sinTildes(`${c.f.nombre} ${c.doc} ${c.f.numero_certificado}`).includes(q)))
    .sort((a, b) => b.f.numero_certificado.localeCompare(a.f.numero_certificado, 'es', { numeric: true }));
  const POR = 50; const pags = Math.max(1, Math.ceil(lista.length / POR)); H.pag = Math.min(H.pag, pags - 1);
  const total = lista.filter((c) => c.envio !== 'prueba').reduce((t, c) => t + c.monto, 0);
  const opt = (v, t, sel) => `<option value="${v}" ${sel === v ? 'selected' : ''}>${t}</option>`;
  $('#mod-historico').innerHTML = `<h2 class="h-mod">Histórico de certificados</h2>
  <p class="sub">Todos los certificados creados con la app, de todos los ejercicios. Puedes descargar el PDF original o reenviarlo sin crear otro.</p>
  <div class="filtros">
    <div class="campo"><label for="h-q">Buscar</label><input id="h-q" value="${esc(H.q)}" placeholder="Nombre, DNI o N.º de certificado"></div>
    <div class="campo"><label for="h-anio">Ejercicio</label><select id="h-anio">${opt('', 'Todos', H.anio)}${anios.map((a) => opt(String(a), a, H.anio)).join('')}</select></div>
    <div class="campo"><label for="h-estado">Estado de envío</label><select id="h-estado">${opt('', 'Todos', H.estado)}${Object.entries(ENVIO_TXT).filter(([k]) => k !== 'duda').map(([k, [t]]) => opt(k, k === 'error' ? 'Error o en duda' : t, H.estado)).join('')}</select></div>
    ${H.lote ? `<span class="etq">Lote ${esc(rangoLote({ nombre: H.lote }).desde)}–${esc(rangoLote({ nombre: H.lote }).hasta)} <button class="link" id="h-sin-lote">quitar</button></span>` : ''}
    <button class="sec" id="exp-hist" ${lista.length ? '' : 'disabled'}>Exportar a CSV</button>
  </div>
  <p class="small"><b>${fmt(lista.length)}</b> certificado(s) · <b>${soles(total)}</b> (sin contar pruebas)</p>
  ${todos.length ? `<div class="tabla-scroll"><table><thead><tr><th>N.º</th><th>Ejercicio</th><th>Nombre</th><th>DNI</th><th class="num">Monto</th><th>Emisión</th><th>Envío</th><th></th></tr></thead><tbody>
  ${lista.slice(H.pag * POR, H.pag * POR + POR).map((c) => `<tr><td style="white-space:nowrap">${c.l.prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}${esc(c.f.numero_certificado)}</td><td>${c.ejercicio || '—'}</td>
    <td><button class="link" data-ficha="${esc(c.doc)}">${esc(c.f.nombre)}</button></td><td>${esc(c.doc)}</td><td class="num">${soles(c.monto)}</td><td>${c.emision ? ftexto(c.emision) : '—'}</td><td>${etqEnvio(c.envio)}</td>
    <td style="white-space:nowrap"><button class="sec" data-pdf="${esc(c.l.nombre)}|${esc(c.f.archivo)}" style="padding:5px 10px">Descargar PDF</button> ${c.l.prueba ? '' : `<button class="link" data-reenviar="${esc(c.doc)}">Reenviar</button>`}</td></tr>`).join('') || '<tr><td colspan="8" class="muted">Ningún certificado con estos filtros.</td></tr>'}
  </tbody></table></div><div id="h-pags">${pags > 1 ? Array.from({ length: pags }, (_, k) => `<button class="pag ${k === H.pag ? 'act' : ''}" data-hpag="${k}">${k + 1}</button>`).join('') : ''}</div>`
    : `<p class="vacio-mod">Todavía no hay certificados creados con la app.<br><button class="sec" data-ir-mod="emision" style="margin-top:10px">Emitir certificados</button></p>`}
  ${S.previos.size ? `<p class="small muted">Además hay ${fmt([...S.previos.values()].reduce((t, l) => t + l.length, 0))} certificado(s) emitidos fuera de la app (Excel oficial). Se ven en la ficha de cada donante.</p>` : ''}`;
  Pn.histLista = lista;
}

/* ------------------------------------------------------------ donantes */
function pintarDonantes() {
  const D = Pn.don; const q = sinTildes(D.q); const E = anioEj();
  const certPorDoc = new Map(); for (const c of certificados()) { const l = certPorDoc.get(c.doc) || []; l.push(c); certPorDoc.set(c.doc, l); }
  // Segmento (predefinido o guardado): se recalcula en cada visita con las fuentes actuales.
  const seg = D.seg && typeof docsSegmento === 'function' ? docsSegmento(D.seg) : null;
  const universoSeg = seg ? [...universo().filter((d) => seg.docs.has(d.doc)), ...seg.extra] : universo();
  const lista = universoSeg.filter((d) => (!D.estado || (D.estado === 'SINCORREO' ? d.estado === 'LISTO' && d.obsEnvio : d.estado === D.estado)) &&
    (!q || sinTildes(`${d.nombre} ${d.doc} ${d.correo} ${(certPorDoc.get(d.doc) || []).map((c) => c.f.numero_certificado).join(' ')}`).includes(q)));
  const POR = 50; const pags = Math.max(1, Math.ceil(lista.length / POR)); D.pag = Math.min(D.pag, pags - 1);
  const opt = (v, t) => `<option value="${v}" ${D.estado === v ? 'selected' : ''}>${t}</option>`;
  $('#mod-donantes').innerHTML = `<h2 class="h-mod">Donantes</h2>
  <p class="sub">Personas con aportes válidos en el ejercicio <b>${E}</b>. Abre la ficha para ver su historial, sus certificados y emitir o reenviar.</p>
  <div class="filtros">
    <div class="campo"><label for="d-q">Buscar</label><input id="d-q" value="${esc(D.q)}" placeholder="Nombre, DNI, correo o N.º de certificado"></div>
    <div class="campo"><label for="d-estado">Estado</label><select id="d-estado">${opt('', 'Todos')}${opt('LISTO', 'Pendientes de emisión (elegibles)')}${opt('REVISAR', 'Observados')}${opt('EMITIDO', 'Con certificado del ejercicio')}${opt('SINCORREO', 'Elegibles sin correo o con varios')}</select></div>
    ${typeof opcionesSegmentos === 'function' ? `<div class="campo"><label for="d-seg">Segmento</label><select id="d-seg">${opcionesSegmentos(D.seg)}</select></div>
    <button class="sec" id="seg-guardar" title="Guarda esta combinación de filtros para usarla después">Guardar como segmento</button>${D.seg && D.seg.startsWith('g:') ? '<button class="link" id="seg-borrar">Quitar este segmento guardado</button>' : ''}` : ''}
    <button class="sec" id="exp-don" ${lista.length ? '' : 'disabled'}>Exportar a CSV</button>
  </div>
  <p class="small"><b>${fmt(lista.length)}</b> persona(s) · <b>${soles(lista.reduce((t, d) => t + d.total, 0))}</b> en aportes válidos</p>
  ${S.donantes.length ? `<div class="tabla-scroll"><table><thead><tr><th>Nombre</th><th>DNI</th><th class="num">Pagos</th><th class="num">Aportes ${E}</th><th>Plataformas</th><th>Certificado ${E}</th><th>Observaciones</th><th></th></tr></thead><tbody>
  ${lista.slice(D.pag * POR, D.pag * POR + POR).map((d) => `<tr><td>${esc(d.nombre)}</td><td>${esc(d.doc)}</td><td class="num">${d.pagos.length}</td><td class="num">${soles(d.total)}</td><td class="small">${esc(d.plataformas)}</td>
    <td>${d.emitido ? `<span class="etq ok">${esc(d.emitido)}</span>` : d.estado === 'LISTO' ? '<span class="etq warn">Pendiente</span>' : d.estado === 'HISTORICO' ? `<span class="etq">Sin aportes ${E}</span>` : '<span class="etq mal">Observado</span>'}</td>
    <td class="small">${[...d.obs, d.obsEnvio].filter(Boolean).map(esc).join('<br>')}</td><td><button class="sec" data-ficha="${esc(d.doc)}" style="padding:5px 12px">Ficha</button></td></tr>`).join('') || '<tr><td colspan="8" class="muted">Nadie con estos filtros.</td></tr>'}
  </tbody></table></div><div>${pags > 1 ? Array.from({ length: pags }, (_, k) => `<button class="pag ${k === D.pag ? 'act' : ''}" data-dpag="${k}">${k + 1}</button>`).join('') : ''}</div>`
    : `<p class="vacio-mod">${ND}: todavía no se leyeron reportes de pago.</p>`}`;
  Pn.donLista = lista;
}

function abrirFicha(doc, tab) {
  if (typeof abrirFichaV2 === 'function') return abrirFichaV2(doc, tab); // ficha por pestañas (calidad.js)
  const d = S.donantes.find((x) => x.doc === doc);
  const porAnio = new Map();
  for (const p of S.pagos.values()) if (p.ok && p.doc === doc && p.f) { const a = porAnio.get(p.f.y) || { n: 0, monto: 0, plat: new Set() }; a.n++; a.monto += p.monto; a.plat.add(p.plataforma); porAnio.set(p.f.y, a); }
  const certs = certificados({ incluirPrueba: true }).filter((c) => c.doc === doc);
  const prev = S.previos.get(doc) || [];
  const base = S.base.get(doc);
  const nombre = (d && d.nombre) || (certs[0] && certs[0].f.nombre) || (base && [...base.nombres][0]) || '—';
  const correos = d ? d.correos : base ? [...base.correos] : [];
  const segs = (Pn.segmentos || []).filter((c) => c.docs.has(doc)).map((c) => { const r = c.regs.get(doc); return c.nombre + (r && r.detalle ? ` (${r.detalle})` : ''); });
  $('#ficha-titulo').textContent = `Ficha · ${nombre}`;
  $('#ficha-cuerpo').innerHTML = `
    <div class="dl"><div><span>Nombre</span><b>${esc(nombre)}</b></div><div><span>DNI / RUC</span><b>${esc(doc)}</b></div>
      <div><span>Correo(s)</span><b>${correos.length ? correos.map(esc).join('<br>') : 'Sin correo'}</b></div>
      <div><span>Segmentos / carteras</span><b>${segs.length ? segs.map(esc).join(', ') : 'Ninguno importado'}</b></div>
      <div><span>Estado de afiliación</span><b>${ND}</b></div></div>
    <h3>Aportes válidos por ejercicio</h3>
    ${porAnio.size ? `<table><thead><tr><th>Ejercicio</th><th class="num">Transacciones</th><th class="num">Monto</th><th>Plataformas</th></tr></thead><tbody>${[...porAnio.entries()].sort((a, b) => b[0] - a[0]).map(([a, x]) => `<tr><td>${a}</td><td class="num">${x.n}</td><td class="num">${soles(x.monto)}</td><td>${[...x.plat].join(', ')}</td></tr>`).join('')}</tbody></table><p class="small muted">Solo de los reportes que hay en 01_REPORTES.</p>` : `<p class="muted">${ND} en los reportes cargados.</p>`}
    <h3>Certificados</h3>
    ${certs.length || prev.length ? `<table><thead><tr><th>N.º</th><th>Ejercicio</th><th class="num">Monto</th><th>Emisión</th><th>Envío</th><th></th></tr></thead><tbody>
      ${certs.map((c) => `<tr><td>${c.l.prueba ? '<span class="etq-prueba">PRUEBA</span> ' : ''}${esc(c.f.numero_certificado)}</td><td>${c.ejercicio || '—'}</td><td class="num">${soles(c.monto)}</td><td>${c.emision ? ftexto(c.emision) : '—'}</td><td>${etqEnvio(c.envio)}</td>
        <td style="white-space:nowrap"><button class="sec" data-pdf="${esc(c.l.nombre)}|${esc(c.f.archivo)}" style="padding:5px 10px">Descargar PDF</button> ${c.l.prueba ? '' : `<button class="link" data-reenviar="${esc(doc)}">Reenviar</button>`}</td></tr>`).join('')}
      ${prev.map((p) => `<tr><td>${esc(p.num)}</td><td>${p.anio || '—'}</td><td colspan="2" class="muted">Emitido fuera de la app (Excel oficial)</td><td>—</td><td></td></tr>`).join('')}</tbody></table>` : '<p class="muted">No hay certificados registrados (eso no prueba que nunca se haya emitido uno).</p>'}
    <h3>Observaciones</h3>
    <p>${d ? ([...d.obs, d.obsEnvio].filter(Boolean).map(esc).join('<br>') || 'Ninguna.') : `No tiene aportes válidos en ${anioEj()}.`}</p>
    <div class="acciones">${d && d.estado === 'LISTO' ? `<button id="ficha-emitir" data-doc="${esc(doc)}">Emitir su certificado ${anioEj()}</button>` : d && d.estado === 'EMITIDO' ? `<span class="muted">Ya tiene su certificado ${anioEj()} (${esc(d.emitido)}).</span>` : ''}</div>`;
  $('#ficha').hidden = false;
  $('#cerrar-ficha').focus();
}

/* ------------------------------------------------------------ ayuda */
function pintarAyuda() {
  const P = [
    ['¿Cómo emito el certificado de una sola persona?', 'Ve a Donantes, búscala y abre su ficha. Pulsa "Emitir su certificado". También puedes ir a Emitir certificados, buscarla y marcar su casilla.'],
    ['¿Cómo hago la campaña anual?', 'En Emitir certificados, paso 2, pulsa "Campaña anual: seleccionar a todos los elegibles". La app te pedirá confirmar y te mostrará un resumen antes de crear.'],
    ['Un donante dice que no le llegó', 'Ve a Histórico, búscalo y pulsa "Reenviar" (puedes corregir el correo). Pídele que revise su carpeta de spam. "Enviado" no significa "entregado".'],
    ['La app dice que faltan reportes', 'Descarga el reporte del mes desde la plataforma (Niubiz, AFRUS o MC/Izipay) sin abrirlo en Excel, guárdalo en 01_REPORTES y pulsa "Leer la carpeta otra vez" en Fuentes de datos.'],
    ['Un lote quedó incompleto o sin anotar', 'En Centro de envíos aparecen los botones "Completar lote" y "Anotar en Emitidos". Usan los mismos números: no se duplica nada.'],
    ['¿Qué es un lote de prueba?', 'Un lote para practicar: números PRUEBA-1, marca de agua y nunca se envía a donantes. No afecta la numeración oficial.'],
    ['¿Cómo cambio de año?', 'Con el selector "Ejercicio" de la barra superior. No hay que tocar nada más.'],
    ['El envío falla con "acceso denegado"', 'Tu cuenta necesita el permiso "Enviar como" sobre amigos@creamas.org. Lo da el administrador de Exchange.'],
  ];
  $('#mod-ayuda').innerHTML = `<h2 class="h-mod">Ayuda</h2>
  <div class="tarjeta faq"><h3>Preguntas frecuentes</h3>${P.map(([q, a]) => `<details><summary>${q}</summary><p>${a}</p></details>`).join('')}</div>
  <div class="tarjeta"><h3>Soporte</h3><p>Escribe a <b>jcabrera@creamas.org</b>. Si algo no funciona, indica qué pantalla y qué mensaje viste (una captura ayuda).</p>
  <p class="small muted">Configuración técnica (solo personal autorizado de TI): abrir la app con <b>#ti</b> al final de la dirección.</p></div>`;
}

/* ------------------------------------------------------------ exportaciones (sin correos ni datos innecesarios) */
function descargarCSV(nombre, filas) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv(filas)], { type: 'text/csv;charset=utf-8' }));
  a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
}
function exportarDonantes(lista) {
  const E = anioEj();
  descargarCSV(`donantes_${E}.csv`, [['ejercicio', 'dni', 'nombre', 'pagos_validos', 'monto_valido', 'plataformas', 'estado_emision', 'numero_certificado', 'observaciones'],
    ...lista.map((d) => [E, d.doc, d.nombre, d.pagos.length, d.total.toFixed(2), d.plataformas, d.estado === 'LISTO' ? 'pendiente' : d.estado === 'EMITIDO' ? 'emitido' : 'observado', d.emitido, [...d.obs, d.obsEnvio].filter(Boolean).join(' | ')])]);
}

/* ------------------------------------------------------------ eventos */
function panelIniciar() {
  $('#menu').addEventListener('click', (e) => { const b = e.target.closest('.mbtn'); if (b) irModulo(b.dataset.mod); });
  document.addEventListener('click', async (e) => {
    const t = e.target.closest('[data-ir-mod],[data-ficha],[data-pdf],[data-reenviar],[data-usar-cartera],[data-seg-ver],[data-exp-sin],[data-hpag],[data-dpag],rect.clic,#ficha-emitir,#cerrar-ficha,#exp-panel,#exp-hist,#exp-don,#h-sin-lote');
    if (!t) return;
    if (t.matches('#cerrar-ficha')) { $('#ficha').hidden = true; return; }
    if (t.dataset.irMod) {
      const m = t.dataset.irMod;
      if (m === 'historico') { Pn.hist = { anio: String(anioEj()), estado: t.dataset.estado || '', q: '', pag: 0, lote: t.dataset.lote || '' }; if (t.dataset.lote) Pn.hist.anio = ''; }
      if (m === 'donantes') Pn.don = { estado: t.dataset.estado || '', q: '', pag: 0, seg: t.dataset.dseg || '' };
      if (m === 'calidad' && typeof Q !== 'undefined') Q.tile = t.dataset.tile || Q.tile;
      if (m === 'carteras') Pn.segVer = t.dataset.seg || '';
      $('#ficha').hidden = true;
      irModulo(m, { paso: t.dataset.paso ? +t.dataset.paso : undefined });
      return;
    }
    if (t.dataset.ficha) { abrirFicha(t.dataset.ficha, t.dataset.tab); return; }
    if (t.dataset.segVer !== undefined) { Pn.segVer = t.dataset.segVer; pintarCarteras(); if (Pn.segVer) $('#detalle-seg').scrollIntoView({ behavior: 'smooth' }); return; }
    if (t.dataset.expSin) { exportarSinCoincidencia(t.dataset.expSin); return; }
    if (t.dataset.hpag) { Pn.hist.pag = +t.dataset.hpag; pintarHistorico(); return; }
    if (t.dataset.dpag) { Pn.don.pag = +t.dataset.dpag; pintarDonantes(); return; }
    if (t.matches('#h-sin-lote')) { Pn.hist.lote = ''; pintarHistorico(); return; }
    if (t.dataset.pdf) {
      const [ln, arch] = t.dataset.pdf.split('|'); const l = M.lotes.find((x) => x.nombre === ln); const it = l && l.pdfs.get(arch);
      if (!it) { aviso('No se encontró ese PDF en SharePoint. Si el lote está incompleto, complétalo en el Centro de envíos.', 'warn'); return; }
      t.disabled = true;
      try { const b = await descargar(it); const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([b], { type: 'application/pdf' })); a.download = arch; document.body.appendChild(a); a.click(); a.remove(); }
      catch (err) { aviso('No se pudo descargar: ' + err.message, 'error'); }
      t.disabled = false; return;
    }
    if (t.dataset.reenviar) { $('#ficha').hidden = true; irModulo('envios'); $('#buscar-reenvio').value = t.dataset.reenviar; pintarReenvio(); $('#buscar-reenvio').scrollIntoView({ behavior: 'smooth', block: 'center' }); return; }
    if (t.dataset.usarCartera) {
      const c = cartera(t.dataset.usarCartera); const el = S.donantes.filter((d) => d.estado === 'LISTO' && c.docs.has(d.doc));
      if (!confirm(`Se seleccionarán ${el.length} persona(s) elegibles del segmento "${c.nombre}" (se suman a las ya seleccionadas). Sus montos salen de los reportes de pago, no de la cartera. Todavía no se crea nada. ¿Continuar?`)) return;
      el.forEach((d) => { d.sel = true; }); $('#filtro').value = 'SEL'; S.pagina = 0; pintarRevision(); irModulo('emision', { paso: 2 }); return;
    }
    if (t.matches('#ficha-emitir')) {
      S.donantes.forEach((d) => { d.sel = false; }); const d = S.donantes.find((x) => x.doc === t.dataset.doc); d.sel = true;
      $('#ficha').hidden = true; $('#filtro').value = 'SEL'; S.pagina = 0; pintarRevision(); irModulo('emision', { paso: 2 });
      aviso(`${d.nombre} quedó seleccionado/a (solo esta persona). Mira su ejemplo y continúa.`, 'info'); return;
    }
    if (t.matches('rect.clic')) {
      const a = t.dataset.accion, v = t.dataset.valor;
      if (a === 'estado') { Pn.hist = { anio: String(anioEj()), estado: v, q: '', pag: 0 }; irModulo('historico'); }
      else if (a === 'plat') { Pn.plataforma = Pn.plataforma === v ? '' : v; pintarPanel(); }
      else if (a === 'hist' || a === 'hist-env') { Pn.hist = { anio: String(anioEj()), estado: a === 'hist-env' ? 'enviado' : '', q: '', pag: 0 }; irModulo('historico'); }
      return;
    }
    if (t.matches('#exp-panel')) exportarDonantes(universo());
    if (t.matches('#exp-don')) exportarDonantes(Pn.donLista || []);
    if (t.matches('#exp-hist')) descargarCSV(`certificados_${Pn.hist.anio || 'todos'}.csv`, [['numero_certificado', 'ejercicio', 'dni', 'nombre', 'monto', 'fecha_emision', 'estado_envio', 'lote'],
      ...(Pn.histLista || []).map((c) => [c.f.numero_certificado, c.ejercicio, c.doc, c.f.nombre, c.monto.toFixed(2), c.f.fecha_emision, ENVIO_TXT[c.envio][0], c.l.nombre])]);
  });
  document.addEventListener('change', (e) => {
    const id = e.target.id;
    if (id === 'ctx-ejercicio') cambiarEjercicio(+e.target.value);
    else if (id === 'f-plat') { Pn.plataforma = e.target.value; pintarPanel(); }
    else if (id === 'f-seg') { Pn.segmento = e.target.value; pintarPanel(); }
    else if (id === 'h-anio' || id === 'h-estado') { Pn.hist[id === 'h-anio' ? 'anio' : 'estado'] = e.target.value; Pn.hist.pag = 0; pintarHistorico(); }
    else if (id === 'd-estado') { Pn.don.estado = e.target.value; Pn.don.pag = 0; pintarDonantes(); }
  });
  document.addEventListener('input', (e) => {
    if (e.target.id === 'h-q') { Pn.hist.q = e.target.value; Pn.hist.pag = 0; clearTimeout(Pn.t); Pn.t = setTimeout(() => { pintarHistorico(); const i = $('#h-q'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 250); }
    if (e.target.id === 'd-q') { Pn.don.q = e.target.value; Pn.don.pag = 0; clearTimeout(Pn.t); Pn.t = setTimeout(() => { pintarDonantes(); const i = $('#d-q'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 250); }
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') { $('#ficha').hidden = true; $('#modal').hidden = true; } });
}
window.addEventListener('DOMContentLoaded', panelIniciar);
