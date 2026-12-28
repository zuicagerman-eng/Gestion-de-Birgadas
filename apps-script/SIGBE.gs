/**
 * SIGBE 4 - Sistema de Gestión de Brigadas (backend de la app web)
 *
 * PROYECTO INDEPENDIENTE de Apps Script. Archivos: SIGBE.gs (este), LibroNuevo.gs, SincronizarBrigadas.gs,
 * Index.html y appsscript.json.
 *
 * DE DÓNDE LEE Y DÓNDE GUARDA LA APP
 *  - Hasta el corte (ver LibroNuevo.gs):
 *      · lista de asistencia "2026 Brigadistas HOLCIM" → en el 2.0 (SIGBE_ID_DESTINO)
 *      · INHOUSE, cronograma, Indicador., temario y demás pestañas → en el 1.0 (SIGBE_ID_ORIGEN)
 *    Lo que se guarda desde la app llega al libro nuevo ~1 minuto después (actualización rápida).
 *  - Después del corte: todo en el libro nuevo (LIBRO_NUEVO_ID).
 *  - Historial ("Bitácora SIGBE"): en el libro nuevo (o en el 2.0 si todavía no existe).
 *
 * VELOCIDAD: la app pide UNA sola vez todos los datos (getDatos) y filtra en el navegador. El servidor lee
 * cada pestaña una vez, arma un "modelo" compacto y lo guarda en caché (SIGBE_MINUTOS_CACHE). Cualquier
 * guardado desde la app o la tarea de cada hora invalida la caché.
 *
 * CAMBIOS HECHOS EN EL EXCEL: la tarea de cada hora (libroNuevoActualizar) llama a sigbeVigilar_, que compara
 * los datos con la pasada anterior y anota en el historial, como "Excel (detectado)", lo que no se hizo desde la app.
 *
 * PROGRAMACIÓN Y MÓDULOS: guardarCronograma escribe fechas/estado/observaciones en el cronograma y crearModulo agrega
 * las columnas del módulo a la lista y su fila "(M12)" al cronograma (ver la sección PROGRAMACIÓN).
 * USUARIOS: el principal (SIGBE_USUARIO) y los que él cree (SIGBE_USUARIOS, p. ej. Ambipar); ver la sección USUARIOS.
 *
 * SEGUROS AL ESCRIBIR: sesión obligatoria; personas por cédula (+ nombre) y columnas por encabezado; solo
 * casillas de asistencia y campos editables; si la celda cambió desde que se cargó la pantalla no se pisa;
 * no se marca asistencia en sesiones que el cronograma dice que no aplican; respaldo del archivo antes del
 * primer cambio de cada día; todo queda en el historial.
 */

// Versión de la app. Debe ser la misma en SIGBE.gs e Index.html; la app avisa si no coinciden.
const SIGBE_VERSION = '4.28.1';
const SIGBE_MINUTOS_AVISOS = 5; // los avisos por correo se juntan y salen como resumen a los 5 minutos

const SIGBE_HOJA_HOLCIM = '2026 Brigadistas HOLCIM';
const SIGBE_HOJA_INHOUSE = '2026 Brigadistas INHOUSE';
const SIGBE_HOJA_INDICADOR = 'Indicador';
const SIGBE_HOJA_CRONOGRAMA = '2026 Cronograma Nacional Brigadas';
const SIGBE_HOJA_BITACORA = 'Bitácora SIGBE';
const SIGBE_HOJA_SEGUIMIENTO = '2026 Seguimiento';
const SIGBE_HOJA_PANEL = 'PANEL'; // la cobertura para el Panel del Centro de formación
const SIGBE_HOJA_RESTRICCIONES = 'Restricciones médicas SIGBE';
const SIGBE_HOJA_EVIDENCIAS = 'Evidencias SIGBE';
const SIGBE_CARPETA_EVIDENCIAS = 'SIGBE Evidencias (listas firmadas y fotos)';
const SIGBE_EVID_MAX_MB = 5; // por archivo (las fotos llegan reducidas desde el navegador)
const SIGBE_HORAS_SESION = 6;
const SIGBE_MINUTOS_CACHE = 10;
// El modelo dura más: lo guardado desde la app lo renueva al momento y la tarea de cada hora trae lo cambiado en el
// Excel. Así casi siempre se abre desde la caché (el botón ↻ vuelve a leer las hojas cuando se quiera).
const SIGBE_MINUTOS_MODELO = 65;
const SIGBE_MAX_CAMBIOS = 300;       // máximo de cambios del Excel que se anotan uno por uno en cada pasada
const SIGBE_FILAS_CRONOGRAMA = 120;  // el cronograma tiene ~20 filas de entrenamientos; no se leen las 1.000 vacías

// Datos del brigadista que se pueden diligenciar desde la app. Si la columna no existe en la hoja, se crea al
// guardar el primer dato (con el título "titulo", al final de la fila de encabezados).
const SIGBE_CAMPOS = {
  cedula: { etiqueta: 'Cédula', titulo: 'CÉDULA', buscar: ['CEDULA'] },
  grupo: { etiqueta: 'Grupo sanguíneo', titulo: 'GRUPO SANGUÍNEO', buscar: ['GRUPO SANGUINEO', 'GRUPO SANGUINEO Y RH', 'RH'] },
  fechaIngreso: { etiqueta: 'Fecha de ingreso', titulo: 'FECHA DE INGRESO A LA BRIGADA', buscar: ['FECHA DE INGRESO'], fecha: true },
  empresa: { etiqueta: 'Empresa', titulo: 'EMPRESA', buscar: ['EMPRESA'], buscarInhouse: ['CONTRATISTA', 'EMPRESA'] },
  clase1: { etiqueta: 'Brigadista Clase I', titulo: 'BRIGADISTA CLASE I', buscar: ['BRIGADISTA CLASE I', 'CLASE I'] },
  estado: { etiqueta: 'Estado', titulo: 'ESTADO', buscar: ['ESTADO'] },
  fechaRetiro: { etiqueta: 'Fecha de retiro', titulo: 'FECHA DE RETIRO', buscar: ['FECHA DE RETIRO', 'FECHA RETIRO'], fecha: true },
  certificado: { etiqueta: 'Certificado 0256', titulo: 'CERTIFICADO 0256', buscar: ['CERTIFICADO'] },
  planta: { etiqueta: 'Planta', titulo: 'PLANTA', buscar: ['PLANTA'] }, // cambiarla = traslado (la fila pasa al grupo de su planta)
  otrasPlantas: { etiqueta: 'Otras plantas', titulo: 'OTRAS PLANTAS', buscar: ['OTRAS PLANTAS'] }, // también va a las sesiones de estas
  obsRetiro: { etiqueta: 'Observaciones del retiro', titulo: 'OBSERVACIONES DEL RETIRO', buscar: ['OBSERVACIONES DEL RETIRO', 'OBSERVACIONES DE RETIRO', 'MOTIVO DE RETIRO', 'MOTIVO DEL RETIRO'] },
};
const SIGBE_GRUPOS = ['O+', 'O-', 'A+', 'A-', 'B+', 'B-', 'AB+', 'AB-'];
// Personal propio de la lista Holcim: su empresa es una de estas (lo demás de esa lista, p. ej. temporales, cuenta como Holcim)
const SIGBE_PROPIAS = ['HOLCIM', 'TRANSCEM', 'GEOCYCLE', 'FUNDACIÓN HOLCIM']; // las divisiones de Holcim (se eligen de una lista)
/** 'HOLCIM' | 'GEOCYCLE' | 'TRANSCEM' | 'FUNDACION' según el texto de la empresa ('' si no es propia). */
function sigbeEmpresaPropia_(empresa) {
  const n = sigbeNorm_(empresa);
  return ['GEOCYCLE', 'TRANSCEM', 'FUNDACION', 'HOLCIM'].find(k => n.indexOf(k) !== -1) || '';
}
const SIGBE_CLASE_I = ['41 horas', '21 horas', 'Pendiente']; // siempre estas, aunque la hoja tenga un desplegable viejo

// Sede: [nombre a mostrar, palabras que la identifican en cualquier hoja]
const SIGBE_SEDES = [
  ['Mondoñedo', ['MONDONEDO', 'MOSQUERA']],
  ['Tocancipá', ['TOCANCIPA', 'TQC', 'SOLUCIONES QUIMICAS']],
  ['Chía', ['CHIA']],
  ['Sibaté', ['SIBATE']],
  ['Puente Aranda', ['PUENTE ARANDA']],
  ['Bello', ['BELLO']],
  ['Valle', ['VALLE', 'PALMIRA', 'CALISUR', 'CALI']],
  ['Boyacá', ['BOYACA', 'TUNJA']],
  ['Nobsa', ['NOBSA', 'CEMENTO', 'GEOCYCLE']],
  ['Barranca', ['BARRANCA']],
  ['Teleport', ['TELEPORT']],
  ['Fundación', ['FUNDACION']],
  ['Transcem', ['TRANSCEM']],
];

/**
 * Arma la página: Index.html (pantallas y estilos) + App.html (código de las pantallas).
 * El código va en base64 (solo letras y números) para que ningún paso entre el editor y el navegador lo
 * altere, y sin pasar por el motor de plantillas (la app no usa <? ?>).
 */
function doGet() {
  // getRawContent: el texto de los archivos tal cual, sin que Google lo procese
  const codigo = HtmlService.createTemplateFromFile('App').getRawContent();
  const b64 = Utilities.base64Encode(codigo, Utilities.Charset.UTF_8);
  const html = HtmlService.createTemplateFromFile('Index').getRawContent().replace('__SIGBE_APP__', b64);
  return HtmlService.createHtmlOutput(html)
    .setTitle('SIGBE - Gestión de Brigadas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Código de las pantallas (App.html) en base64. La página lo pide al abrir si no le llegó incrustado:
 * por este camino (google.script.run) Google no procesa el texto, así que llega intacto.
 */
function getCodigoApp() {
  return Utilities.base64Encode(HtmlService.createTemplateFromFile('App').getRawContent(), Utilities.Charset.UTF_8);
}

// ═════════════════════════════ ARRANQUE Y DATOS ═════════════════════════════

/** Configuración y sesión (no lee las hojas: es rápido). */
function getContexto(token, conDatos) {
  const setup = sigbeEstadoSetup_(), usuario = sigbeUsuarioSesion_(token);
  if (!usuario && setup.listo) { delete setup.ejecutaComo; delete setup.destinoError; } // sin sesión no se muestra la cuenta dueña
  const r = { version: SIGBE_VERSION, setup: setup, usuario: usuario, perfil: sigbePerfil_(usuario), corte: !!prop_('LIBRO_NUEVO_CORTE') };
  // Al abrir, los datos vienen en la misma llamada (una ida al servidor menos)
  if (conDatos && usuario && setup.listo) { try { r.datos = getDatos(token, false); } catch (e) { /* la pantalla los pide aparte y muestra el error */ } }
  return r;
}

/**
 * Guardados que cambian lo que se ve en varias pantallas: guarda y devuelve en la misma llamada los datos ya
 * actualizados (antes eran dos idas al servidor, guardar y volver a leer). Los datos se leen después de soltar el
 * bloqueo y con los archivos que ya se abrieron para guardar.
 */
function guardarYLeer(token, funcion, args) {
  const f = { registrarBrigadistaNuevo: registrarBrigadistaNuevo, guardarCronograma: guardarCronograma, agregarSesion: agregarSesion,
    crearModulo: crearModulo, importarBrigadistas: importarBrigadistas, actualizarBrigadista: actualizarBrigadista }[funcion];
  if (!f) throw new Error('Esa acción no se puede usar así.');
  const r = f.apply(null, [token].concat(Array.isArray(args) ? args : []));
  if (r && r.exito) { try { r.datos = getDatos(token, false); } catch (e) { /* la pantalla los vuelve a pedir */ } }
  return r;
}

/**
 * Todos los datos que usan las pantallas, en un solo envío. forzar = true vuelve a leer las hojas
 * aunque haya una copia en caché (botón "Actualizar datos").
 */
function getDatos(token, forzar) {
  sigbeExigirSesion_(token);
  if (forzar && sigbeIdLibroCodigos_()) { try { props_().setProperty('SIGBE_CODIGOS_GEN', String(Date.now())); } catch (e) { /* sigue */ } }
  if (!forzar) {
    const m = sigbeCacheLeer_(sigbeClaveModelo_());
    if (m) { m.desdeCache = true; return m; }
  }
  const m = sigbeConstruirModelo_();
  sigbeCacheGuardar_(sigbeClaveModelo_(), m, SIGBE_MINUTOS_MODELO);
  return m;
}

/** Clave del modelo en la caché: cambia con cada guardado y con cada versión (una versión nueva no lee un modelo viejo). */
function sigbeClaveModelo_() { return 'sigbe_m_' + SIGBE_VERSION + '_' + sigbeGen_(); }

/**
 * Modelo compacto:
 *  sesiones: [{ key, clave, modulo, parte, n, titulo }]                (columnas de la lista de asistencia)
 *  plantas:  { planta: { sede, linea, enCrono, nSes, bloques, s: [{ a, f, i, o, e, mo }] } }  (una por sesión)
 *            a = 1 aplica / 0 no; f = fecha dd/MM/yyyy; i = yyyy-MM-dd; o = 'cronograma' | 'hoja'; e = estado; mo = motivo
 *  holcim:   [{ r, p, e, n, c, ce, fi, em, m, x }]  m = '0101…' (asistencia por sesión); x = { índice: texto/fecha propia }
 *  inhouse:  [{ r, p, k, n, c, ce, e }]
 *  crono:    [{ sede, pl, n, ses, mes, ent, pre, cl, f, i, amb, e, obs, br }]
 *  cobertura:[{ p, sede, per, perPropio, perInhouse, bri, metaN, faltan, pct, pctPer, empresas }]  (sigbeCoberturaPlantas_)
 *  seguimiento: [{ cap, pl, f, i, ah, ac, tot, ej, inf, cl }]  (pestaña "2026 Seguimiento": sesiones realizadas y asistentes)
 */
function sigbeConstruirModelo_() {
  const F = sigbeFuentesAbiertas_(); // el modelo usa los dos archivos (y así ya están sus avisos)
  const avisos = F.avisos.slice();
  const h = sigbeLeerHolcim_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM));
  let crono = { bloques: [], filas: [] };
  try { crono = sigbeLeerCronograma_(sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA)); }
  catch (e) { avisos.push('Cronograma: ' + e.message + ' Sin él, todas las sesiones se muestran como aplicables.'); }
  let inhouse = [], indicador = [];
  try { inhouse = sigbeLeerInhouse_(sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE)); } catch (e) { avisos.push('INHOUSE: ' + e.message); }
  try { indicador = sigbeLeerIndicador_(sigbeHoja_(F.datos, SIGBE_HOJA_INDICADOR)); } catch (e) { avisos.push('Indicador: ' + e.message); }
  let seguimiento = [];
  try { seguimiento = sigbeLeerSeguimiento_(sigbeHoja_(F.datos, SIGBE_HOJA_SEGUIMIENTO)); } catch (e) { /* pestaña opcional */ }

  const plantas = {};
  sigbeUnicos_(h.personas.map(p => p.planta)).forEach(pl => {
    plantas[pl] = sigbeInfoPlanta_(crono, pl, h.sesiones, h.personas.filter(p => p.planta === pl));
  });

  const holcim = h.personas.map(p => {
    const x = {};
    h.sesiones.forEach((s, i) => {
      const v = p.valores[s.colFecha - 1];
      if (v instanceof Date) { const t = sigbeTexto_(v); if (t !== plantas[p.planta].s[i].f) x[i] = t; }
      else if (String(v === null || v === undefined ? '' : v).trim() && !lnEsNota_(v)) x[i] = String(v).trim().slice(0, 60);
    });
    return {
      r: p.fila, p: p.planta, e: p.estado, n: p.nombre, c: p.cedula, ce: p.certificado, fi: p.fechaIngreso, em: p.empresa,
      gs: p.grupo, c1: p.clase1, fr: p.fechaRetiro, or: p.obsRetiro, op: p.otras,
      m: h.sesiones.map(s => p.valores[s.colAsis - 1] === true ? '1' : '0').join(''), x: x,
    };
  });

  const lista = sigbeListaCrono_(crono);

  const indicadorSinFila = sigbeAsignarListas_(indicador.filter(f => !f.tot), h.personas, inhouse);
  const sedes = sigbeUnicos_(h.personas.map(p => sigbeSede_(p.planta)).concat(inhouse.map(p => sigbeSede_(p.p)), lista.map(x => x.sede)));
  const m = {
    v: SIGBE_VERSION,
    generado: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
    hoy: sigbeHoy_(),
    fuentes: {
      corte: F.corte,
      asistencia: { nombre: F.asistencia.getName(), url: F.asistencia.getUrl(), id: F.asistencia.getId() },
      datos: { nombre: F.datos.getName(), url: F.datos.getUrl(), id: F.datos.getId() },
      soloLectura: F.soloLectura,
    },
    avisos: avisos,
    sesiones: h.sesiones.map(s => ({ key: s.key, clave: s.clave, modulo: s.modulo, parte: s.parte, n: s.n, titulo: s.titulo })),
    plantas: plantas,
    holcim: holcim,
    inhouse: inhouse.map(p => Object.assign(p, { sede: sigbeSede_(p.p) })),
    crono: lista,  // na = 1: "-" o gris (no aplica); las pantallas las muestran solo en el cronograma
    cronoFilas: crono.filas.map(f => ({ fila: f.fila, mes: f.mes, nombre: f.nombre, pre: f.prefijo, cl: f.clave })),
    cobertura: sigbeCoberturaPlantas_(indicador),
    sedePlanta: (() => { // planta → sede, para las listas y los filtros
      const o = {};
      h.personas.map(p => p.planta).concat(inhouse.map(p => p.p), h.personas.concat(inhouse).map(p => p.otras || p.op || '').join(',').split(','))
        .map(x => String(x || '').trim()).filter(Boolean).forEach(pl => { o[pl] = sigbeSede_(pl); });
      return o;
    })(),
    indicadorSinFila: indicadorSinFila,
    seguimiento: seguimiento,
    restr: (() => { try { return sigbeRestriccionesEfectivas_(h.personas.map(p => p.cedula).concat(inhouse.map(p => p.c))); } catch (e) { avisos.push('Restricciones médicas: ' + e.message); return {}; } })(),
    evid: (() => { try { return sigbeEvidenciasResumen_(); } catch (e) { return {}; } })(), // 'Sede|M1|1' → [listas firmadas, fotos, certificados]
    sedes: SIGBE_SEDES.map(s => s[0]).filter(s => sedes.indexOf(s) !== -1).concat(sedes.filter(s => !SIGBE_SEDES.some(x => x[0] === s))),
  };
  // Cada vez que se recalcula la cobertura, la hoja PANEL (solo si cambió algún número)
  try { sigbeEscribirPanel_(m, false); } catch (e) { console.log('Hoja PANEL: ' + e.message); }
  return m;
}

/** Cada sesión del cronograma (fila × bloque de planta), como la usan las pantallas y las alertas de pendientes. */
function sigbeListaCrono_(crono) {
  const lista = [];
  crono.filas.forEach(f => {
    // fila sin ninguna fecha (p. ej. la parte combinada de otra), salvo los módulos creados desde la app que aún no tienen fechas
    if (!f.celdas.some(c => c.tipo === 'fecha' || c.estado) && !f.tag) return;
    crono.bloques.forEach((b, i) => {
      const c = f.celdas[i];
      lista.push({ sede: b.sede, pl: b.nombre, n: b.n, ses: b.sesion, mes: f.mes, ent: f.nombre, pre: f.prefijo, cl: f.clave,
        f: c.fecha ? sigbeTexto_(c.fecha) : '', i: c.iso || '', amb: c.ambipar, e: c.estado, obs: c.obs, br: c.brig,
        fila: f.fila, b: i, na: c.tipo === 'noaplica' ? 1 : 0 });
    });
  });
  return lista;
}

/**
 * Cobertura de brigadistas por planta del Indicador. Es la única cuenta: la muestran Cobertura y el Dashboard (la
 * pantalla solo filtra por sede) y de ella salen los números de la hoja PANEL. Metas en personas enteras (no 0,6 personas).
 * indicador: filas de sigbeLeerIndicador_ con lis (brigadistas activos en las listas de la app) y nom (sus nombres).
 */
function sigbeCoberturaPlantas_(indicador) {
  const enteros = x => Math.ceil(Math.round(x * 10) / 10);
  const grupos = [];
  indicador.forEach(f => { let g = grupos.find(x => x.p === f.p); if (!g) grupos.push(g = { p: f.p, sede: f.sede, tot: null, emp: [] }); if (f.tot) g.tot = f; else g.emp.push(f); });
  return grupos.map(g => {
    const sum = k => g.emp.reduce((n, f) => n + (f[k] || 0), 0);
    const per = g.tot ? g.tot.per : sum('per'), bri = sum('lis'); // brigadistas: los de las listas de la app
    // Personal propio: las filas "Holcim…", "Geocycle…", "Transcem…" o "Fundación…" del Indicador (a las que van los brigadistas propios); el resto es inhouse
    const perPropio = g.emp.filter(f => sigbeEmpresaPropia_(f.emp)).reduce((n, f) => n + (f.per || 0), 0);
    const metaN = enteros(g.tot ? g.tot.meta : sum('meta')); // 20 % de la planta, hacia arriba
    return {
      p: g.p, sede: g.sede, per: per, perPropio: perPropio, perInhouse: Math.max(0, per - perPropio), bri: bri, metaN: metaN,
      faltan: Math.max(0, metaN - bri), pct: metaN ? Math.round(bri / metaN * 100) : 100, pctPer: per ? Math.round(bri / per * 1000) / 10 : 0,
      empresas: g.emp.filter(f => f.per > 0 || f.lis > 0).map(f => {
        const mf = enteros(f.meta);
        return Object.assign({}, f, { bri: f.lis || 0, metaN: mf, faltan: Math.max(0, mf - (f.lis || 0)), pct: mf ? Math.round((f.lis || 0) / mf * 100) : 100 });
      }),
    };
  });
}

/** Lo que muestra la pestaña Cobertura del Dashboard con todas las sedes (los totales de sigbeCoberturaPlantas_). */
function sigbeCoberturaTotal_(m) {
  const pl = m.cobertura, bri = pl.reduce((n, x) => n + x.bri, 0), meta = pl.reduce((n, x) => n + x.metaN, 0);
  const activos = l => l.filter(p => !/desvinculado/i.test(p.e)).length; // como la pantalla: activo = no desvinculado
  return { cobertura: meta ? Math.round(bri / meta * 100) : '', brigadistas: activos(m.holcim) + activos(m.inhouse), meta: meta,
    cumplen: pl.filter(x => !x.faltan).length, plantas: pl.length };
}

// ═════════════════════════════ RESTRICCIONES MÉDICAS ═════════════════════════════
// Aparte de las listas: una pestaña propia en el libro de registro (como el historial). Las registra Ambipar (o un
// gestor); Holcim las consulta, y en la lista de asistencia salen junto al nombre. Cada cambio es una fila nueva (queda
// la historia): vale la última de cada cédula, y si su texto está vacío es que se levantó. Es un dato de salud: el
// historial de cambios solo dice «registrada / actualizada / levantada», sin el texto.

function sigbeHojaRestricciones_(crear) {
  const ss = sigbeRegistro_();
  if (!ss) throw new Error('No se puede abrir el libro de SIGBE.');
  let sh = ss.getSheetByName(SIGBE_HOJA_RESTRICCIONES);
  if (!sh && crear) {
    sh = ss.insertSheet(SIGBE_HOJA_RESTRICCIONES);
    sh.getRange(1, 1, 1, 8).setValues([['Fecha', 'Registró', 'Cédula', 'Nombre', 'Planta', 'Restricción', 'Vigente hasta', 'Origen']])
      .setFontWeight('bold').setBackground('#1a252f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    try { sh.protect().setDescription('Restricciones médicas (dato de salud): solo la app escribe aquí').setWarningOnly(true); } catch (e) { /* sin permiso */ }
  } else if (sh && crear && !String(sh.getRange(1, 8).getValue()).trim()) {
    sh.getRange(1, 8).setValue('Origen').setFontWeight('bold').setBackground('#1a252f').setFontColor('#ffffff'); // hoja de la 4.13
  }
  return sh;
}

/**
 * Lo ajustado en SIGBE, por cédula: { cedula: { r: texto ('' = sin restricción, a propósito), h: 'yyyy-MM-dd' | '',
 * f: fecha, u: quién } }. Una fila con Origen «GSTOR» quita el ajuste: vuelve a valer lo de GSTOR.
 */
function sigbeRestricciones_() {
  const clave = 'sigbe_restr_' + (prop_('SIGBE_RESTR_GEN') || '0');
  const enCache = sigbeCacheLeer_(clave);
  if (enCache) return enCache;
  const o = {}, zona = Session.getScriptTimeZone();
  const dia = v => v instanceof Date ? Utilities.formatDate(v, zona, 'yyyy-MM-dd') : String(v || '').trim();
  const sh = sigbeHojaRestricciones_(false);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach(f => {
      const ced = String(f[2]).replace(/\D/g, '');
      if (!ced) return;
      if (/^GSTOR$/i.test(String(f[7] || '').trim())) { delete o[ced]; return; }
      o[ced] = { r: String(f[5] || '').trim(), h: dia(f[6]), f: dia(f[0]), u: String(f[1] || '').trim() };
    });
  }
  sigbeCacheGuardar_(clave, o, 360); // solo cambia desde la app (y entonces cambia la clave)
  return o;
}

/** Registra, cambia o levanta (texto vacío) la restricción médica de un brigadista. d: { cedula, restriccion, hasta }. */
function guardarRestriccion(token, d) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim', 'proveedor']);
    if (!sigbeBloquear_(lock, 20000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const r = sigbeRestriccion_(usuario, sigbeFuentes_(), d && d.cedula, d && d.restriccion, d && d.hasta, d && d.volverGstor);
    r.restrCambios = sigbeRestrCambio_(d && d.cedula);
    return r;
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * La guarda (con el bloqueo ya tomado): desde su pantalla o desde la ficha del brigadista (actualizarBrigadistasLote).
 * Lo que se guarda en SIGBE manda sobre lo de GSTOR (también «sin restricción»); volverGstor quita ese ajuste.
 */
function sigbeRestriccion_(usuario, F, cedula, restriccion, hastaIso, volverGstor) {
  const ced = String(cedula || '').replace(/\D/g, '');
  const texto = volverGstor ? '' : String(restriccion || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  const hasta = texto ? String(hastaIso || '').trim() : '';
  if (!ced) return { exito: false, mensaje: 'Para la restricción médica hace falta la cédula del brigadista.' };
  if (hasta && !/^\d{4}-\d{2}-\d{2}$/.test(hasta)) return { exito: false, mensaje: 'La fecha «vigente hasta» no es válida.' };
  const quien = sigbeQuienTieneCedula_(F, ced, {});
  if (!quien) return { exito: false, mensaje: 'La cédula ' + ced + ' no está en las listas de brigadistas.' };
  const ajuste = sigbeRestricciones_()[ced], ahora = sigbeRestriccionesEfectivas_([ced])[ced] || { r: '', h: '' };
  let que;
  if (volverGstor) {
    if (!ajuste) return { exito: true, cambio: false, mensaje: 'La restricción de ' + quien.n + ' ya es la de GSTOR.' };
    que = 'Vuelve a la de GSTOR';
  } else {
    if (ahora.r === texto && (ahora.h || '') === hasta) return { exito: true, cambio: false, mensaje: 'La restricción médica de ' + quien.n + ' no cambió.' };
    que = !texto ? 'Sin restricción' : ahora.r ? 'Actualizada' : 'Registrada';
  }
  const sh = sigbeHojaRestricciones_(true);
  sh.appendRow([new Date(), sigbeTxt_(sigbeEtiquetaUsuario_(usuario)), ced, sigbeTxt_(quien.n), sigbeTxt_(quien.p), sigbeTxt_(texto), hasta ? sigbeFecha_(hasta) : '', volverGstor ? 'GSTOR' : 'SIGBE']);
  props_().setProperty('SIGBE_RESTR_GEN', String(Date.now()));
  sigbeBitacora_(usuario, [['Restricción médica', SIGBE_HOJA_RESTRICCIONES, sh.getLastRow(), ced, quien.n, 'Restricción médica', ahora.r ? 'Tenía' : 'Sin restricción', que]]);
  sigbeInvalidar_();
  return { exito: true, cambio: true, que: que, mensaje: 'Restricción médica de ' + quien.n + ': ' + que.toLowerCase() + '.' };
}

/**
 * Restricción médica y examen médico que trae GSTOR (los toma del D6; GSTOR solo los lee de su copia):
 * { cedula: { r: 'Alturas', v: vencimiento del examen } }. Caché de 6 horas, que la tarea de cada hora renueva.
 * {} si GSTOR no está conectado, no responde o todavía no tiene la acción «restricciones».
 */
function sigbeRestriccionesGstor_(renovar) {
  if (!sigbeGstorConectado_()) return {};
  const clave = 'sigbe_restr_gstor';
  if (!renovar) { const c = sigbeCacheLeer_(clave); if (c) return c; }
  const o = {};
  let bien = false;
  try {
    const j = sigbeGstor_({ accion: 'restricciones' });
    if (j.ok) {
      bien = true;
      (j.lista || []).forEach(x => {
        const c = String(x.cedula || '').replace(/\D/g, '');
        if (c) o[c] = { r: String(x.restriccion || '').replace(/\s+/g, ' ').trim().slice(0, 120), v: String(x.vence || '').trim().slice(0, 30) };
      });
    } else console.log('GSTOR (restricciones): ' + (j.error || 'sin respuesta'));
  } catch (e) { console.log('GSTOR no responde (restricciones): ' + e.message); }
  sigbeCacheGuardar_(clave, o, bien ? 360 : 10); // si falló, se vuelve a intentar en 10 minutos
  return o;
}

/** «Sin restricción», «Ninguna», «No», vacío… = no tiene. */
function sigbeSinRestriccion_(t) { return !String(t || '').trim() || /^(sin|ningun|no\b|n\/a|na$)/i.test(sigbeNorm_(t)); }

/**
 * Lo que vale para cada cédula: lo ajustado en SIGBE o, si no hay, lo de GSTOR. cedulas: solo esas (las de las listas).
 * { cedula: { r: texto ('' = sin restricción), h, o: 'sigbe' | 'gstor', f, u, g: lo de GSTOR, ev: vence el examen } }
 */
function sigbeRestriccionesEfectivas_(cedulas) {
  const s = sigbeRestricciones_(), g = sigbeRestriccionesGstor_(), o = {};
  const quiero = cedulas ? cedulas.map(c => String(c || '').replace(/\D/g, '')).filter(Boolean) : Object.keys(s).concat(Object.keys(g));
  quiero.forEach(c => {
    if (o[c]) return;
    const gs = g[c] && !sigbeSinRestriccion_(g[c].r) ? g[c].r : '', ev = g[c] ? g[c].v : '';
    if (s[c]) o[c] = { r: s[c].r, h: s[c].h, o: 'sigbe', f: s[c].f, u: s[c].u, g: gs, ev: ev };
    else if (gs || ev) o[c] = { r: gs, h: '', o: 'gstor', g: gs, ev: ev };
  });
  return o;
}

/** Para la pantalla, después de guardar: { cedula: lo que vale ahora (o null) }. */
function sigbeRestrCambio_(cedula) {
  const c = String(cedula || '').replace(/\D/g, ''), o = {};
  if (c) o[c] = sigbeRestriccionesEfectivas_([c])[c] || null;
  return o;
}

// ═════════════════════════════ LISTAS DE ASISTENCIA EN FORMATO HOLCIM (PDF) ═════════════════════════════
// Cada sesión de un módulo en una planta es una lista. La app la arma con lo cargado en SIGBE (quiénes estaban
// convocados y quiénes asistieron) y aquí se llena UNA COPIA de la plantilla oficial de Holcim (propiedad
// SIGBE_PLANTILLA_ASISTENCIA = el enlace del Sheet «Lista de asistencia», el mismo que usan Capacitaciones y GSTOR),
// se pasa a PDF y la copia se borra aunque falle. No se guarda nada. Mismas celdas y tabla que Capacitaciones.
const SIGBE_LISTA_HOLCIM = { curso: 'E5', fechaIni: 'D6', fechaFin: 'H6', instructor: 'D7', duracion: 'H7', tipo: 'D8', modalidad: 'E10', lugar: 'H10', texto: 'E17' };

/**
 * d: { curso, ini, fin, instructor, tipo, modalidad, lugar, horas, sesion, p: [[documento, nombre, localidad, correo, posición, calificación, asistencia]] }
 * documento: la cédula; en el PDF se cambia por el código de empleado si está en la pestaña «Personal» (sigbeCodigos_).
 * asistencia: 'si' | 'no' | '' (vacía: lista para firmar). Devuelve { exito, nombre, pdf (base64) }. Cualquier usuario con sesión.
 */
function pdfListaAsistencia(token, d) {
  try {
    sigbeExigirSesion_(token);
    const id = sigbePlantillaAsistencia_();
    if (!id) return { exito: false, falta: true, mensaje: 'Falta la plantilla de la lista de asistencia de Holcim. Un gestor la configura en Configuración → Archivos → «Plantilla de la lista de asistencia».' };
    d = d || {};
    const txt = (v, n) => String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n || 120);
    const dia = t => { const m = String(t || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : ''; };
    if (!txt(d.curso) || !dia(d.ini)) return { exito: false, mensaje: 'A la lista le falta el módulo o la fecha.' };
    const gente = (Array.isArray(d.p) ? d.p : []).slice(0, 400).map(f => {
      const a = String((f || [])[6] || '');
      return [0, 1, 2, 3, 4, 5].map(k => sigbeTxt_(txt((f || [])[k], 80))).concat([a === 'si' ? '✓ Asistió' : a === 'no' ? '✗ No asistió' : '']);
    });
    // Código de empleado: el de la pestaña «Personal» por cédula; si la persona no está, su cédula
    const cods = sigbeCodigos_();
    let conCodigo = 0;
    gente.forEach(g => { const k = String(g[0]).replace(/\D/g, ''); if (k && cods.mapa[k]) { g[0] = sigbeTxt_(cods.mapa[k]); conCodigo++; } });
    const blob = sigbeLlenarListaHolcim_(id, {
      curso: txt(d.curso), ini: dia(d.ini), fin: dia(d.fin) || dia(d.ini), instructor: txt(d.instructor), tipo: txt(d.tipo, 30), modalidad: txt(d.modalidad, 30),
      lugar: txt(d.lugar), horas: txt(d.horas, 10), sesion: txt(d.sesion, 40), firmar: gente.every(g => !g[6]), gente: gente,
    });
    const key = /^M\d+(-\d+)?\|\d+$/.test(String(d.key || '')) ? String(d.key) : '', nSes = key ? ' S' + key.split('|')[1] : '';
    const nombre = (Utilities.formatDate(dia(d.ini), Session.getScriptTimeZone(), 'yyyy.MM.dd') + ' LISTA DE ASISTENCIA ' + sigbeNorm_(d.curso) + nSes + (d.lugar ? ' ' + txt(d.lugar) : ''))
      .normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9 .,()&-]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) + '.pdf';
    blob.setName(nombre);
    // Se guarda en Brigadas / sede / módulo. Si ya estaba (misma sesión, planta y fecha), la anterior va a la papelera.
    let guardada = null;
    const sede = txt(d.sede, 60);
    if (key && sede) {
      try {
        const f = sigbeCarpetaModulo_(sede, key, txt(d.curso));
        if (f) {
          const viejas = f.getFilesByName(nombre);
          while (viejas.hasNext()) { try { viejas.next().setTrashed(true); } catch (e) { /* sin permiso para quitarla: queda también */ } }
          f.createFile(blob);
          guardada = { ruta: sigbeRutaCarpeta_(f, sede), url: f.getUrl() };
        }
      } catch (e) { guardada = { error: e.message }; }
    }
    return { exito: true, nombre: nombre, pdf: Utilities.base64Encode(blob.getBytes()), guardada: guardada,
      codigos: { con: conCodigo, total: gente.length, conectado: !cods.sinLibro && !cods.error, error: cods.error || '' } };
  } catch (e) {
    return { exito: false, mensaje: 'No se pudo generar el PDF: ' + e.message };
  }
}

// ═════════════ CÓDIGO DE EMPLEADO PARA LAS LISTAS DE HOLCIM (4.28) ═════════════
// La plantilla de Holcim pide el código de empleado (el número de SAP), no la cédula. SIGBE lo busca por cédula en la
// pestaña «Personal» (o «PERSONAS») del libro que el gestor pega en Configuración → Archivos (el de GSTOR, o el maestro
// de Personal, como hacen Capacitaciones y Ambiental). Quien no está ahí sale con su cédula. No es una copia: SIGBE lee el
// libro y guarda lo leído en la caché mientras el libro no cambie (mira en Drive su última modificación); cuando el
// maestro se actualiza (p. ej. el corte mensual), la siguiente lista ya sale con los datos nuevos, sin hacer nada.
const SIGBE_HOJAS_CODIGOS = ['PERSONAL', 'PERSONAS'];

/** ID del libro (o ''). Sirve con SIGBE_LIBRO_CODIGOS o con PERSONAL, el mismo nombre que usan GSTOR y Capacitaciones. */
function sigbeIdLibroCodigos_() { const v = String(prop_('SIGBE_LIBRO_CODIGOS') || prop_('PERSONAL') || '').trim(); return v ? idDesdeTexto_(v) : ''; }

/**
 * ¿Qué columna es? 'ced' (cédula) o un número de prioridad para el código de empleado (0 = el mejor), o '' si ninguna.
 * Sirve con el maestro de Personal (CEDULA, SAP) y con el archivo de SAP tal como sale (Número ID = cédula, Nº pers. =
 * código; ojo: allí «Número de personal» es el NOMBRE, por eso va de último y se revisa que lo de abajo sean números).
 */
function sigbeTipoColumnaCodigo_(encabezado) {
  const t = sigbeNorm_(encabezado).replace(/[.:°º#]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!t) return '';
  if (/^(CEDULA|CEDULA DE CIUDADANIA|C C|CC|DOCUMENTO|N(O|UMERO)? (DE )?DOCUMENTO|IDENTIFICACION|N(O|UMERO)? (DE )?IDENTIFICACION|DOCUMENTO DE IDENTIDAD|N(O|UMERO)? (DE )?ID)$/.test(t)) return 'ced';
  if (/COSTO|COSTE|CARGO|AREA|PLANTA|POSTAL|CURSO|CAPACITACION|CIUDAD|JEFE|POSICION|FUNCION|UNIDAD|DIVISION|CONTRATO/.test(t)) return '';
  const orden = [
    /^(SAP|CODIGO SAP|N(O|UMERO)? (DE )?SAP)$/,
    /^N(O|UMERO)? (DE )?PERS(ONAL)? ?\(?SAP\)?$|^N PERS$|^NO PERS$/,
    /^(N(O|UMERO)? (DE )?EMPLEADO|CODIGO( DE| DEL)? (EMPLEADO|TRABAJADOR)|COD (DE |DEL )?(EMPLEADO|TRABAJADOR)|COD EMPLEADO|ID EMPLEADO|N(O|UMERO)? (DE )?NOMINA)$/,
    /^CODIGO$/,
    /^N(O|UMERO)? (DE )?PERSONAL$/,   // en el archivo de SAP es el nombre: solo si lo de abajo son números
    /^(N|NO)$/,                        // «Nº»: el código en el archivo de SAP, o un consecutivo (se descarta abajo)
  ];
  for (let i = 0; i < orden.length; i++) if (orden[i].test(t)) return i;
  return '';
}

/** Lee el libro: { mapa: { cédula: código }, n, libro, hoja, colCed, colCod }. Lanza un error claro si no sirve. */
function sigbeLeerCodigos_(id) {
  const ss = SpreadsheetApp.openById(id), hojas = ss.getSheets();
  // Primero las pestañas «PERSONAS» (el maestro) y «Personal»; si ninguna sirve, cualquier otra con las dos columnas
  const nom = h => sigbeNorm_(h.getName());
  const orden = hojas.filter(h => nom(h) === 'PERSONAS').concat(hojas.filter(h => nom(h) === 'PERSONAL'), hojas.filter(h => SIGBE_HOJAS_CODIGOS.indexOf(nom(h)) === -1));
  // Solo las cifras (sin puntos, espacios ni un «.0» del final); con letras no es un número
  const digitos = x => String(x === null || x === undefined ? '' : x).trim().replace(/\.0+$/, '').replace(/\D/g, '');
  const esNumero = (x, min, max) => !/[A-Za-zÀ-ÿ]/.test(String(x)) && new RegExp('^\\d{' + min + ',' + max + '}$').test(digitos(x));
  let visto = '';
  for (let q = 0; q < orden.length; q++) {
    const hoja = orden[q], v = hoja.getDataRange().getValues();
    for (let f = 0; f < Math.min(v.length, 15); f++) {
      const cab = v[f], muestra = v.slice(f + 1, f + 61);
      const pareja = k => muestra.map(r => r[k]).filter(x => String(x === null || x === undefined ? '' : x).trim() !== '');
      // La cédula: encabezado de cédula y, en lo de abajo, sobre todo números de 5 a 12 cifras
      const ced = cab.findIndex((x, k) => sigbeTipoColumnaCodigo_(x) === 'ced' && (vs => vs.length && vs.filter(y => esNumero(y, 5, 12)).length >= vs.length * 0.6)(pareja(k)));
      if (ced < 0) { if (!visto && cab.some(x => String(x).trim())) visto = '«' + hoja.getName() + '»: ' + cab.map(x => String(x).trim()).filter(Boolean).slice(0, 14).join(', '); continue; }
      // El código: por prioridad del encabezado, y que lo de abajo sean números (no nombres) que no sean un consecutivo 1, 2, 3…
      const candidatas = cab.map((x, k) => ({ k: k, p: sigbeTipoColumnaCodigo_(x) })).filter(c => typeof c.p === 'number' && c.k !== ced).sort((a, b) => a.p - b.p);
      const cod = (candidatas.find(c => {
        const vs = pareja(c.k);
        if (!vs.length || vs.filter(y => esNumero(y, 1, 12)).length < vs.length * 0.7) return false;
        const seguidos = muestra.filter((r, i) => digitos(r[c.k]) === String(i + 1)).length;
        return seguidos < vs.length * 0.8;
      }) || {}).k;
      if (cod === undefined) { visto = '«' + hoja.getName() + '»: está la cédula («' + String(cab[ced]).trim() + '») pero no una columna con el código de empleado (encabezados: ' + cab.map(x => String(x).trim()).filter(Boolean).slice(0, 14).join(', ') + ')'; continue; }
      const mapa = {};
      let n = 0;
      for (let r = f + 1; r < v.length; r++) {
        const c = digitos(v[r][ced]);
        const k = String(v[r][cod] === null || v[r][cod] === undefined ? '' : v[r][cod]).trim().replace(/\.0+$/, '');
        if (c && k && !mapa[c]) { mapa[c] = k.slice(0, 30); n++; }
      }
      return { mapa: mapa, n: n, libro: ss.getName(), hoja: hoja.getName(), colCed: String(cab[ced]).trim(), colCod: String(cab[cod]).trim() };
    }
  }
  throw new Error('en el libro «' + ss.getName() + '» no encontré una pestaña con la cédula y el código de empleado' + (visto ? ' (' + visto + ')' : ''));
}

/** { mapa, n, … } desde la caché o leído; sin libro → { mapa: {}, sinLibro: true }; si falla → { mapa: {}, error } (sin guardarlo). */
function sigbeCodigos_() {
  const id = sigbeIdLibroCodigos_();
  if (!id) return { mapa: {}, sinLibro: true };
  let ver = ''; // la última modificación del libro: si cambió, se vuelve a leer (si Drive no responde, vale la caché de 6 horas)
  try { ver = String(DriveApp.getFileById(id).getLastUpdated().getTime()); } catch (e) { ver = ''; }
  const clave = 'sigbe_cod_' + id.slice(-10) + '_' + (prop_('SIGBE_CODIGOS_GEN') || '0') + '_' + ver;
  const c = sigbeCacheLeer_(clave);
  if (c) return c;
  try {
    const r = sigbeLeerCodigos_(id);
    sigbeCacheGuardar_(clave, r, 360);
    return r;
  } catch (e) {
    return { mapa: {}, error: e.message }; // no se guarda: lo que no se pudo leer se vuelve a intentar
  }
}

/** Para la descarga en Excel: los códigos de esas cédulas (solo de esas). Con sesión. */
function codigosEmpleado(token, cedulas) {
  sigbeExigirSesion_(token);
  const r = sigbeCodigos_(), out = {};
  (Array.isArray(cedulas) ? cedulas : []).slice(0, 20000).forEach(x => { const k = String(x || '').replace(/\D/g, ''); if (k && r.mapa[k]) out[k] = r.mapa[k]; });
  return { codigos: out, conectado: !r.sinLibro && !r.error, error: r.error || '' };
}

/** ID de la plantilla (o ''). Sirve con cualquiera de los dos nombres: SIGBE_PLANTILLA_ASISTENCIA o PLANTILLA_ASISTENCIA (el de Capacitaciones). */
function sigbePlantillaAsistencia_() {
  const v = String(prop_('SIGBE_PLANTILLA_ASISTENCIA') || prop_('PLANTILLA_ASISTENCIA') || '').trim();
  return v ? idDesdeTexto_(v) : '';
}

function sigbeLlenarListaHolcim_(idPlantilla, d) {
  const L = SIGBE_LISTA_HOLCIM, tz = Session.getScriptTimeZone();
  const copia = DriveApp.getFileById(idPlantilla).makeCopy('(temporal) Lista de asistencia SIGBE · ' + d.curso.slice(0, 80));
  try {
    const libro = SpreadsheetApp.openById(copia.getId());
    const h = libro.getSheets().filter(x => sigbeNorm_(x.getName()).indexOf('LISTA DE ASISTENCIA') === 0)[0] || libro.getSheets()[0];
    const poner = (celda, v) => h.getRange(celda).setValue(v);
    poner(L.curso, d.curso);
    poner(L.fechaIni, d.ini);
    poner(L.fechaFin, d.fin);
    poner(L.instructor, d.instructor);
    const horas = Number(String(d.horas || '').replace(',', '.'));
    poner(L.duracion, horas > 0 ? horas : d.horas);
    if (d.tipo) poner(L.tipo, d.tipo);
    if (d.modalidad) poner(L.modalidad, d.modalidad);
    poner(L.lugar, d.lugar);
    poner(L.texto, 'Capacitación «' + d.curso + '»' + (d.sesion ? ' · ' + d.sesion : '') + (d.lugar ? ' · ' + d.lugar : '') + ' · ' + Utilities.formatDate(d.ini, tz, 'dd/MM/yyyy') +
      (d.firmar ? '. Generada desde SIGBE para firmar el día de la sesión.' : '. Generada desde SIGBE: la asistencia (✓) es la marcada en SIGBE.'));
    try { sigbeTablaListaHolcim_(h, d.gente); }
    catch (e) { sigbeTablaListaHolcim_(h, d.gente.map(f => f.slice(0, 6).concat([String(f[6]).replace(/^[✓✗]\s*/, '')]))); } // la celda solo admite «Asistió / No asistió»
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + libro.getId() + '/export?format=pdf&gid=' + h.getSheetId() +
      '&size=letter&portrait=false&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED' +
      '&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4';
    let resp = null;
    for (let i = 0; i < 3; i++) {
      resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) break;
      Utilities.sleep(1500 * (i + 1));
    }
    if (resp.getResponseCode() !== 200) throw new Error('Google devolvió el código ' + resp.getResponseCode() + ' al exportar el PDF');
    return resp.getBlob();
  } finally {
    try { copia.setTrashed(true); } catch (e) { console.log('No se pudo borrar la copia temporal: ' + e.message); }
  }
}

/**
 * La tabla de la plantilla: desde la fila de «N°» (columna B) hasta antes del texto legal («titular de los datos»).
 * gente: [documento, nombre, localidad, correo, posición, calificación, asistencia]; el N.º lo pone esta. Si hay más
 * personas que filas, se agregan con el formato y alto de la última; las que sobran quedan con su número y sus fórmulas.
 */
function sigbeTablaListaHolcim_(h, gente) {
  const ultima = Math.min(h.getLastRow(), 200), colB = h.getRange(1, 2, ultima, 1).getValues();
  let enc = -1, legal = -1;
  colB.forEach((f, i) => {
    const t = sigbeNorm_(f[0]).replace(/[^A-Z0-9 ]/g, '').trim();
    if (enc < 0 && (t === 'N' || t === 'NO' || String(f[0]).trim() === 'N°')) enc = i + 1;
    else if (enc > 0 && legal < 0 && sigbeNorm_(f[0]).indexOf('TITULAR DE LOS DATOS') !== -1) legal = i + 1;
  });
  if (enc < 0) enc = 18;
  if (legal < 0) legal = enc + 11;
  const desde = enc + 1, n = gente.length;
  let cupo = legal - desde;
  if (n > cupo) {
    const base = legal - 1, extra = n - cupo, ancho = h.getMaxColumns();
    h.insertRowsAfter(base, extra);
    h.getRange(base, 1, 1, ancho).copyTo(h.getRange(base + 1, 1, extra, ancho), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    h.setRowHeights(base + 1, extra, h.getRowHeight(base));
    cupo = n;
  }
  const formulas = h.getRange(desde, 3, cupo, 5).getFormulas(), filas = [];
  for (let r = 0; r < cupo; r++) {
    const a = gente[r];
    filas.push(a ? [r + 1].concat(a) : [r + 1, '', formulas[r][1] || '', formulas[r][2] || '', formulas[r][3] || '', formulas[r][4] || '', '', '']);
  }
  h.getRange(desde, 2, cupo, 8).setValues(filas);
}

// ═════════════════════════════ EVIDENCIAS: LISTA FIRMADA Y FOTOS DE CADA SESIÓN ═════════════════════════════
// Cada archivo va a una carpeta de Drive de la cuenta dueña (privada: se ve desde la app) y queda anotado en la pestaña
// «Evidencias SIGBE» del libro de registro, con una miniatura para mostrar las fotos sin abrir Drive. Una sesión es
// la sede + el módulo y la sesión (M1|1), como en Tomar asistencia. Quitar una evidencia la manda a la papelera de Drive
// y la marca en la pestaña (no se borra la fila: queda la historia).
const SIGBE_EV = { fecha: 1, subio: 2, sede: 3, key: 4, sesion: 5, tipo: 6, archivo: 7, id: 8, kb: 9, mini: 10, quitada: 11 };

function sigbeHojaEvidencias_(crear) {
  const ss = sigbeRegistro_();
  if (!ss) throw new Error('No se puede abrir el libro de SIGBE.');
  let sh = ss.getSheetByName(SIGBE_HOJA_EVIDENCIAS);
  if (!sh && crear) {
    sh = ss.insertSheet(SIGBE_HOJA_EVIDENCIAS);
    sh.getRange(1, 1, 1, 11).setValues([['Fecha', 'Subió', 'Sede', 'Sesión (clave)', 'Sesión', 'Tipo', 'Archivo', 'ID en Drive', 'KB', 'Miniatura', 'Quitada']])
      .setFontWeight('bold').setBackground('#1a252f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    try { sh.protect().setDescription('Evidencias de SIGBE: solo la app escribe aquí').setWarningOnly(true); } catch (e) { /* sin permiso */ }
  }
  return sh;
}

function sigbeCarpetaEvidencias_() {
  const it = DriveApp.getFoldersByName(SIGBE_CARPETA_EVIDENCIAS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SIGBE_CARPETA_EVIDENCIAS);
}

// ══ Carpeta de Drive «Brigadas» (4.25) ══
// Un gestor pega en Configuración el enlace de una carpeta de Drive (puede estar en una unidad compartida). Adentro SIGBE
// usa la carpeta «Brigadas» (o la enlazada, si ya se llama así) y crea lo que falte: Brigadas / sede / módulo. Ahí
// quedan las listas de asistencia de Holcim que se generan, las listas firmadas, las fotos y los certificados.
const SIGBE_CARPETA_BRIGADAS = 'Brigadas';

/** El ID de una carpeta a partir de su enlace (…/folders/ID, ?id=ID) o el ID solo. */
function sigbeIdCarpeta_(t) {
  const v = String(t || '').trim(), m = v.match(/\/folders\/([\w-]{10,})/) || v.match(/[?&]id=([\w-]{10,})/);
  return m ? m[1] : /^[\w-]{10,}$/.test(v) ? v : '';
}

/** Subcarpeta por nombre (la crea si no está). Con «empieza», también sirve una que empiece así (p. ej. «M6 - …»). */
function sigbeSubcarpeta_(padre, nombre, empieza) {
  const limpio = String(nombre).replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim().slice(0, 100) || 'Sin nombre';
  const exacta = padre.getFoldersByName(limpio);
  if (exacta.hasNext()) return exacta.next();
  if (empieza) {
    const it = padre.getFolders(), pre = sigbeNorm_(empieza);
    while (it.hasNext()) { const f = it.next(), n = sigbeNorm_(f.getName()); if (n === pre || n.indexOf(pre + ' ') === 0) return f; }
  }
  return padre.createFolder(limpio);
}

/**
 * La carpeta del módulo de una sesión: Brigadas / sede / «M6 - Título». null si no hay carpeta configurada.
 * Si la carpeta configurada no se puede abrir, lanza el error (quien llama decide qué hacer).
 */
function sigbeCarpetaModulo_(sede, key, titulo) {
  const id = sigbeIdCarpeta_(prop_('SIGBE_CARPETA_DRIVE'));
  if (!id) return null;
  const lock = LockService.getScriptLock(), tenia = lock.hasLock();
  if (!tenia && !lock.tryLock(15000)) throw new Error('el sistema está ocupado');
  try {
    const raiz = DriveApp.getFolderById(id);
    const brig = sigbeNorm_(raiz.getName()) === sigbeNorm_(SIGBE_CARPETA_BRIGADAS) ? raiz : sigbeSubcarpeta_(raiz, SIGBE_CARPETA_BRIGADAS);
    const clave = String(key).split('|')[0];
    if (!titulo) { try { const m = sigbeCacheLeer_(sigbeClaveModelo_()); const x = m && m.sesiones && m.sesiones.find(y => y.key === key); titulo = x ? x.titulo : ''; } catch (e) { titulo = ''; } }
    return sigbeSubcarpeta_(sigbeSubcarpeta_(brig, sede || 'Sin sede'), clave + (titulo ? ' - ' + titulo : ''), clave);
  } finally { if (!tenia) lock.releaseLock(); }
}

/** Dónde guardar una evidencia: la carpeta del módulo en «Brigadas» o, si no hay o falla, la carpeta de la app. */
function sigbeCarpetaParaEvidencia_(sede, key, titulo) {
  try { const f = sigbeCarpetaModulo_(sede, key, titulo); if (f) return { carpeta: f, aviso: '' }; }
  catch (e) { return { carpeta: sigbeCarpetaEvidencias_(), aviso: ' No se pudo guardar en la carpeta Brigadas de Drive (' + e.message + '): quedó en la carpeta de la app.' }; }
  return { carpeta: sigbeCarpetaEvidencias_(), aviso: '' };
}

/** «Brigadas / NOBSA / M6 - Primeros auxilios» para mostrarlo. */
function sigbeRutaCarpeta_(f, sede) {
  return SIGBE_CARPETA_BRIGADAS + ' / ' + sede + ' / ' + f.getName();
}

/** Cuántas hay de cada sesión: { 'Sede|M1|1': [listas firmadas, fotos] } (con caché; cambia la clave al subir o quitar). */
function sigbeEvidenciasResumen_() {
  const clave = 'sigbe_evid2_' + (prop_('SIGBE_EVID_GEN') || '0'); // evid2: ahora con certificados
  const enCache = sigbeCacheLeer_(clave);
  if (enCache) return enCache;
  const o = {}, sh = sigbeHojaEvidencias_(false);
  if (sh && sh.getLastRow() > 1) {
    const n = sh.getLastRow() - 1;
    const datos = sh.getRange(2, SIGBE_EV.sede, n, 4).getValues(), quitadas = sh.getRange(2, SIGBE_EV.quitada, n, 1).getValues();
    datos.forEach((f, k) => {
      if (!f[0] || !f[1] || String(quitadas[k][0]).trim()) return; // sede, clave de la sesión; las quitadas no cuentan
      const k2 = String(f[0]) + '|' + String(f[1]);
      o[k2] = o[k2] || [0, 0, 0];
      const t = sigbeTipoEvid_(f[3]);
      o[k2][t === 'lista' ? 0 : t === 'cert' ? 2 : 1]++;
    });
  }
  sigbeCacheGuardar_(clave, o, 360);
  return o;
}

/** Tipo de una evidencia por lo que dice la pestaña: 'lista', 'cert' o 'foto'. */
function sigbeTipoEvid_(t) { return /lista/i.test(t) ? 'lista' : /certificado/i.test(t) ? 'cert' : 'foto'; }
const SIGBE_EVID_NOMBRE = { lista: 'Lista firmada', cert: 'Certificado', foto: 'Foto' };

/** Las de una sesión, sin las quitadas: [{ id, tipo, archivo, f, u, kb, mini }]. */
function sigbeListaEvidencias_(sede, key) {
  const sh = sigbeHojaEvidencias_(false);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = sh.getLastRow() - 1, zona = Session.getScriptTimeZone();
  // Rápido: una sola lectura de las columnas cortas (sin la miniatura, que pesa) y las miniaturas solo de esta sesión
  const datos = sh.getRange(2, 1, n, SIGBE_EV.kb).getValues(), quitadas = sh.getRange(2, SIGBE_EV.quitada, n, 1).getValues();
  const filas = [];
  datos.forEach((f, k) => { if (String(f[SIGBE_EV.sede - 1]) === sede && String(f[SIGBE_EV.key - 1]) === key && !String(quitadas[k][0]).trim()) filas.push(k); });
  const ult = filas.slice(-40);
  if (!ult.length) return [];
  const minis = {}, a = ult[0], b = ult[ult.length - 1];
  if (b - a + 1 <= ult.length * 3) { // lo normal: se suben seguidas → un solo bloque
    const m = sh.getRange(2 + a, SIGBE_EV.mini, b - a + 1, 1).getValues();
    ult.forEach(k => { minis[k] = m[k - a][0]; });
  } else ult.forEach(k => { minis[k] = sh.getRange(2 + k, SIGBE_EV.mini).getValue(); });
  return ult.map(k => {
    const v = datos[k], mini = String(minis[k] || '');
    return { id: String(v[SIGBE_EV.id - 1]), tipo: sigbeTipoEvid_(v[SIGBE_EV.tipo - 1]), archivo: String(v[SIGBE_EV.archivo - 1]),
      f: v[0] instanceof Date ? Utilities.formatDate(v[0], zona, 'dd/MM/yyyy HH:mm') : '', u: String(v[SIGBE_EV.subio - 1]), kb: Number(v[SIGBE_EV.kb - 1]) || 0,
      mini: /^data:image\/(jpeg|png|webp);base64,/.test(mini) ? mini : '' };
  });
}

/**
 * Después de guardar asistencia: en vez de obligar a releer todas las hojas, el modelo que estaba en caché se corrige
 * con las casillas que se acaban de escribir y se guarda con la clave nueva (así quien abra la app después no espera).
 * Solo si ese modelo es de esta misma lista: mismas sesiones y cada persona en la misma fila.
 */
function sigbeParcharModelo_(m, h, escritas) {
  if (!m || !m.holcim || !escritas.length) return;
  try {
    const keys = h.sesiones.map(s => s.key);
    if (!m.sesiones || m.sesiones.length !== keys.length || m.sesiones.some((s, i) => s.key !== keys[i])) return;
    const enModelo = {}, enHoja = {};
    m.holcim.forEach(p => { enModelo[p.r] = p; });
    h.personas.forEach(p => { enHoja[p.fila] = p; });
    for (let k = 0; k < escritas.length; k++) {
      const e = escritas[k], i = h.sesiones.findIndex(s => s.colAsis === e.col), p = enModelo[e.fila], q = enHoja[e.fila];
      if (i === -1 || !p || !q || String(p.c) !== String(q.cedula) || p.n !== q.nombre) return; // algo no cuadra: se relee todo
      p.m = p.m.slice(0, i) + (e.v ? '1' : '0') + p.m.slice(i + 1);
    }
    delete m.desdeCache;
    sigbeCacheGuardar_(sigbeClaveModelo_(), m, SIGBE_MINUTOS_MODELO);
  } catch (e) { /* se releerá */ }
}

/** Fila de la pestaña de una evidencia (por su ID de Drive), o 0. Solo se abren archivos que la app subió. */
function sigbeFilaEvidencia_(sh, id) {
  if (!sh || sh.getLastRow() < 2 || !/^[\w-]{10,}$/.test(String(id || ''))) return 0;
  const ids = sh.getRange(2, SIGBE_EV.id, sh.getLastRow() - 1, 1).getValues();
  const k = ids.findIndex(f => String(f[0]) === String(id));
  return k === -1 ? 0 : 2 + k;
}

function getEvidencias(token, sede, key) {
  sigbeExigirSesion_(token);
  return sigbeListaEvidencias_(String(sede || ''), String(key || ''));
}

/**
 * Sube la lista firmada (PDF o foto), una foto o el certificado de la sesión.
 * d: { sede, key, tipo: 'lista'|'foto'|'cert', nombre, mime, datos (base64), mini, titulo }
 * El certificado solo lo sube Ambipar, y avisa por correo (con el archivo) a Holcim de la sede y a los de «con copia».
 */
function subirEvidencia(token, d) {
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim', 'proveedor']);
    d = d || {};
    const sede = String(d.sede || '').trim(), key = String(d.key || '').trim(), tipo = ['lista', 'foto', 'cert'].indexOf(d.tipo) !== -1 ? d.tipo : '';
    const mime = String(d.mime || '');
    if (!sede || !/^M\d+(-\d+)?\|\d+$/.test(key) || !tipo) return { exito: false, mensaje: 'Falta la sesión o el tipo de archivo.' };
    if (tipo === 'cert' && sigbeRol_(usuario) !== 'proveedor') return { exito: false, mensaje: 'El certificado lo sube Ambipar.' };
    if (!/^(image\/(jpeg|png|webp)|application\/pdf)$/.test(mime) || (tipo === 'foto' && mime === 'application/pdf')) return { exito: false, mensaje: 'Solo fotos (JPG o PNG) o, para la lista firmada y el certificado, también PDF.' };
    const datos = String(d.datos || '');
    if (!datos || datos.length > Math.ceil(SIGBE_EVID_MAX_MB * 1024 * 1024 * 4 / 3) + 8) return { exito: false, mensaje: 'El archivo pesa más de ' + SIGBE_EVID_MAX_MB + ' MB.' };
    const bytes = Utilities.base64Decode(datos);
    const etiqueta = key.replace(/\|/, ' · Sesión ');
    const ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : mime === 'image/webp' ? '.webp' : '.jpg';
    const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
    const nombre = (hoy + ' ' + sede + ' ' + etiqueta + ' - ' + SIGBE_EVID_NOMBRE[tipo] + ext).replace(/[\\/:*?"<>|]/g, '-');
    const blob = Utilities.newBlob(bytes, mime, nombre);
    const destino = sigbeCarpetaParaEvidencia_(sede, key, String(d.titulo || '').replace(/\s+/g, ' ').trim().slice(0, 120));
    const archivo = destino.carpeta.createFile(blob);
    const mini = /^data:image\/jpeg;base64,[A-Za-z0-9+/=]+$/.test(String(d.mini || '')) && String(d.mini).length < 45000 ? String(d.mini) : '';
    const sh = sigbeHojaEvidencias_(true);
    sh.appendRow([new Date(), sigbeTxt_(sigbeEtiquetaUsuario_(usuario)), sigbeTxt_(sede), key, etiqueta, SIGBE_EVID_NOMBRE[tipo],
      sigbeTxt_(String(d.nombre || nombre).slice(0, 120)), archivo.getId(), Math.round(bytes.length / 1024), mini, '']);
    props_().setProperty('SIGBE_EVID_GEN', String(Date.now()));
    const fila = sh.getLastRow();
    let aviso = destino.aviso;
    if (tipo === 'cert') aviso += ' ' + sigbeAvisarCertificado_(usuario, sede, etiqueta, String(d.titulo || '').replace(/\s+/g, ' ').trim().slice(0, 120), blob, key).mensaje;
    sigbeBitacora_(usuario, [['Evidencia de sesión', SIGBE_HOJA_EVIDENCIAS, fila, '', '', etiqueta + ' · ' + sede, '', SIGBE_EVID_NOMBRE[tipo] + (tipo === 'cert' ? ' subido' : ' subida') + aviso]]);
    return { exito: true, mensaje: SIGBE_EVID_NOMBRE[tipo] + (tipo === 'cert' ? ' guardado.' : ' guardada.') + aviso, lista: sigbeListaEvidencias_(sede, key), resumen: sigbeEvidenciasResumen_() };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

/**
 * Correo del certificado: UN correo para todos los de esa sede (Holcim, Ambipar y gestores) y los de copia, con el
 * archivo adjunto y la planta. Devuelve { enviados, mensaje } (nunca lanza error: el certificado ya quedó guardado).
 */
function sigbeAvisarCertificado_(quien, sede, etiqueta, titulo, blob, key) {
  try {
    const yo = sigbePerfil_(quien), de = (yo && yo.nombre) || quien;
    const g = sigbeGrupoCorreo_([sede], { mas: yo && yo.correo ? [yo] : [] });
    if (!g.n) return { enviados: 0, mensaje: 'No se avisó a nadie: no hay usuarios con correo y avisos activos en ' + sede + ' ni personas «con copia».' };
    // Las plantas de esa sede con esa sesión (y su fecha), del modelo en caché
    let plantas = [];
    try {
      const m = sigbeCacheLeer_(sigbeClaveModelo_()), i = m && m.sesiones ? m.sesiones.findIndex(x => x.key === key) : -1;
      if (i !== -1) plantas = Object.keys(m.plantas).filter(pl => (m.plantas[pl].sede || sigbeSede_(pl)) === sede && m.plantas[pl].s[i] && m.plantas[pl].s[i].a)
        .map(pl => pl + (m.plantas[pl].s[i].f ? ' (' + m.plantas[pl].s[i].f + ')' : ''));
    } catch (e) { plantas = []; }
    const adjunto = blob.getBytes().length <= SIGBE_EVID_MAX_MB * 1024 * 1024;
    const cuerpo = sigbeCorreoHtml_({
      titulo: 'Certificado ' + etiqueta + ' · ' + sede,
      intro: de + ' (Ambipar) subió el certificado de esta sesión.' + (adjunto ? ' Va adjunto.' : ''),
      bloques: [{ filas: [['Sede', sede], ['Planta', plantas.join(', ') || '—'], ['Módulo y sesión', etiqueta + (titulo ? ' · ' + titulo : '')], ['Subió', de + ' (Ambipar)'],
        ['Dónde verlo', 'SIGBE → Tomar asistencia → ' + sede + ' → ' + etiqueta + ' → Evidencias' + (adjunto ? '' : ' (pesa mucho para adjuntarlo)')]] }],
      url: sigbeUrlApp_(), grupo: g.nombres, pie: 'Llega a los usuarios con correo y avisos activos de la sede y a los de «Siempre con copia a».',
    });
    sigbeEnviarGrupo_(g, 'SIGBE · Certificado ' + etiqueta + ' · ' + sede + (plantas.length === 1 ? ' (' + plantas[0].replace(/ \(.*$/, '') + ')' : ''), cuerpo, adjunto ? [blob] : []);
    return { enviados: g.n, mensaje: 'Se avisó en un solo correo a ' + g.nombres + '.' };
  } catch (e) {
    return { enviados: 0, mensaje: 'El certificado quedó guardado, pero el correo no salió (' + e.message + ').' };
  }
}

/** El archivo para verlo o descargarlo: { nombre, mime, datos (base64) }. Solo los que la app subió y no se quitaron. */
function getEvidencia(token, id) {
  sigbeExigirSesion_(token);
  const sh = sigbeHojaEvidencias_(false), fila = sigbeFilaEvidencia_(sh, id);
  if (!fila || String(sh.getRange(fila, SIGBE_EV.quitada).getValue()).trim()) throw new Error('Esa evidencia ya no está.');
  const blob = DriveApp.getFileById(String(id)).getBlob();
  return { nombre: blob.getName(), mime: blob.getContentType(), datos: Utilities.base64Encode(blob.getBytes()) };
}

/** Quitar: quien la subió o un gestor. El archivo va a la papelera de Drive (se puede recuperar 30 días). */
function quitarEvidencia(token, id) {
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim', 'proveedor']);
    const sh = sigbeHojaEvidencias_(false), fila = sigbeFilaEvidencia_(sh, id);
    if (!fila) return { exito: false, mensaje: 'Esa evidencia ya no está.' };
    const v = sh.getRange(fila, 1, 1, SIGBE_EV.quitada).getValues()[0];
    if (String(v[SIGBE_EV.quitada - 1]).trim()) return { exito: false, mensaje: 'Esa evidencia ya se había quitado.' };
    const subio = String(v[SIGBE_EV.subio - 1]).split(' (')[0];
    if (sigbeRol_(usuario) !== 'gestor' && subio !== usuario) return { exito: false, mensaje: 'Solo quien la subió (' + subio + ') o un gestor la puede quitar.' };
    try { DriveApp.getFileById(String(id)).setTrashed(true); } catch (e) { /* ya no estaba en Drive */ }
    sh.getRange(fila, SIGBE_EV.quitada).setValue(sigbeTxt_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') + ' · ' + usuario));
    props_().setProperty('SIGBE_EVID_GEN', String(Date.now()));
    const sede = String(v[SIGBE_EV.sede - 1]), key = String(v[SIGBE_EV.key - 1]);
    sigbeBitacora_(usuario, [['Evidencia de sesión', SIGBE_HOJA_EVIDENCIAS, fila, '', '', String(v[SIGBE_EV.sesion - 1]) + ' · ' + sede, String(v[SIGBE_EV.tipo - 1]), 'Quitada']]);
    return { exito: true, mensaje: 'Evidencia quitada (queda 30 días en la papelera de Drive).', lista: sigbeListaEvidencias_(sede, key), resumen: sigbeEvidenciasResumen_() };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

// ═════════════════════════════ HOJA PANEL (PANEL DEL CENTRO DE FORMACIÓN) ═════════════════════════════
// Como la hoja PANEL de GSTOR: nombre en la columna A, valor en la B, una fila por dato, sin encabezados. El Panel la lee
// con la propiedad ID_SIGBE. Vive en el libro nuevo (el que queda después del corte; si todavía no hay, en el 2.0), así el
// Panel no tiene que cambiar de libro con el corte. Solo se escriben esas seis filas: ni se borra la hoja ni se da formato.

/** siempre = false: solo si cambió algún número (recalcular los datos no abre otro archivo cada vez). */
function sigbeEscribirPanel_(m, siempre) {
  const t = sigbeCoberturaTotal_(m);
  const filas = [['cobertura', t.cobertura], ['brigadistas', t.brigadistas], ['meta', t.meta], ['plantas cumplen', t.cumplen], ['plantas', t.plantas]];
  const huella = JSON.stringify(filas) + '|' + (lnIdLibro_() || idDestino_());
  if (!siempre && prop_('SIGBE_PANEL') === huella) return null;
  const ss = sigbeRegistro_();
  if (!ss) throw new Error('no se puede abrir el libro de SIGBE');
  const sh = ss.getSheetByName(SIGBE_HOJA_PANEL) || ss.insertSheet(SIGBE_HOJA_PANEL);
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  sh.getRange(1, 1, filas.length + 1, 2).setValues(filas.concat([['actualizado', "'" + ahora]])); // ' = texto tal cual, no fecha
  props_().setProperty('SIGBE_PANEL', huella);
  return { libro: ss, t: t, ahora: ahora };
}

/** Disparador cada hora (lo crea instalarPanel): reescribe la hoja PANEL con la cobertura del momento. */
function actualizarPanel(e) {
  lnTareaODueno_(e);
  let m = sigbeCacheLeer_(sigbeClaveModelo_());
  if (!m) { m = sigbeConstruirModelo_(); sigbeCacheGuardar_(sigbeClaveModelo_(), m, SIGBE_MINUTOS_MODELO); }
  const r = sigbeEscribirPanel_(m, true);
  return lnMostrar_('Hoja PANEL de «' + r.libro.getName() + '» actualizada (' + r.ahora + '): ' + (r.t.cobertura === '' ? 'sin meta (¿falta la pestaña Indicador?)' : r.t.cobertura + ' % de la meta') +
    ' · ' + r.t.brigadistas + ' brigadistas · meta ' + r.t.meta + ' · ' + r.t.cumplen + ' de ' + r.t.plantas + ' plantas cumplen.');
}

/** Desde el editor, una vez: crea el disparador de cada hora, escribe la hoja PANEL y dice qué poner en el Panel. */
function instalarPanel() {
  lnSoloDueno_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'actualizarPanel').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('actualizarPanel').timeBased().everyHours(1).create();
  const txt = actualizarPanel();
  const ss = sigbeRegistro_();
  return lnMostrar_(txt + '\nDisparador: actualizarPanel cada hora (y además cada vez que cambian los números).' +
    '\nEn el proyecto del Panel del Centro de formación → ⚙ Configuración del proyecto → Propiedades de la secuencia de comandos, ponga:' +
    '\n  ID_SIGBE = ' + ss.getId() + '\n  (libro «' + ss.getName() + '»: ' + ss.getUrl() + ')' +
    (lnIdLibro_() ? '' : '\nTodavía no hay libro nuevo: la hoja quedó en el 2.0. Cuando cree el libro nuevo, corra instalarPanel otra vez y cambie ID_SIGBE.'));
}

/**
 * Qué sesiones aplican a una planta, con qué fecha y por qué (misma regla que el libro nuevo):
 * cronograma con fecha → esa fecha; "-" o gris → no aplica; vacío → la fecha más común de la hoja;
 * planta con 1 sesión → la Sesión 2 no aplica; filas con prefijo (AGG:, CEM:, RMX & TQC:) solo para esa línea.
 */
function sigbeInfoPlanta_(crono, planta, sesiones, personas) {
  const cfg = lnPlanta_(planta);
  const bloques = cfg ? crono.bloques.map((b, i) => ({ b: b, i: i })).filter(x => x.b.planta.indexOf(cfg.bloque) !== -1) : [];
  const enCrono = bloques.length > 0;
  const no = mo => ({ a: 0, f: '', i: '', o: '', e: '', mo: mo });
  const s = sesiones.map(ses => {
    const comun = sigbeFechaComun_(personas, ses.colFecha);
    const r = { a: 1, f: comun, i: sigbeIso_(comun), o: comun ? 'hoja' : '', e: '', mo: '' };
    if (!enCrono) { r.mo = cfg ? 'Su bloque no está en el cronograma' : 'La planta no está en la tabla LN_PLANTAS'; return r; }
    if (ses.n > bloques.length) return no('La planta tiene ' + bloques.length + ' sesión por tema');
    const fila = lnFilaModulo_(crono, { modulo: ses.modulo, parte: ses.parte }, cfg.linea);
    if (fila === undefined) { r.mo = 'Módulo sin regla en el cronograma'; return r; }
    if (fila === null) return no('Este módulo no es para la línea ' + cfg.linea);
    const c = fila.celdas[bloques[ses.n - 1].i];
    if (c.tipo === 'noaplica') return no('En el cronograma tiene "-" o está en gris');
    r.e = c.estado;
    if (c.tipo === 'fecha') { r.f = sigbeTexto_(c.fecha); r.i = c.iso; r.o = 'cronograma'; }
    else r.mo = 'El cronograma aún no tiene fecha';
    return r;
  });
  return { sede: sigbeSede_(planta), linea: cfg ? cfg.linea : '', enCrono: enCrono, nSes: bloques.length,
    bloques: bloques.map(x => x.b.nombre + ' · ' + x.b.sesion), s: s };
}

/** Fecha que más se repite en una columna de la hoja para esas personas (dd/MM/yyyy) o ''. */
function sigbeFechaComun_(personas, col) {
  const c = {};
  personas.forEach(p => { const v = p.valores[col - 1]; if (v instanceof Date) { const t = sigbeTexto_(v); c[t] = (c[t] || 0) + 1; } });
  return Object.keys(c).sort((a, b) => c[b] - c[a])[0] || '';
}

/**
 * PARA EL EDITOR: revisa paso a paso lo que hace la app al abrir y dice dónde falla y cuánto tarda.
 * Ejecútala desde el editor (menú Ejecutar → probarApp) y mira el registro de ejecución.
 */
function probarApp() {
  lnSoloDueno_();
  const L = ['SIGBE ' + SIGBE_VERSION + ' · cuenta que ejecuta: ' + cuentaScript_()];
  const paso = (nombre, f) => {
    const t = Date.now();
    try { const r = f(); L.push('✔ ' + nombre + ' (' + ((Date.now() - t) / 1000).toFixed(1) + ' s)' + (r ? ': ' + r : '')); return true; }
    catch (e) { L.push('✖ ' + nombre + ': ' + e.message + (e.stack ? '\n   ' + String(e.stack).split('\n').slice(0, 4).join('\n   ') : '')); return false; }
  };
  paso('Configuración', () => { const s = sigbeEstadoSetup_(); return 'lista=' + s.listo + ' · usuario y clave=' + s.credenciales + (s.destinoError ? ' · ' + s.destinoError : ''); });
  let F = null;
  if (!paso('Archivos', () => { F = sigbeFuentes_(); return 'asistencia en "' + F.asistencia.getName() + '" · datos en "' + F.datos.getName() + '"' + (F.corte ? ' · después del corte' : ' · antes del corte') + (F.avisos.length ? ' · ' + F.avisos.join(' | ') : ''); })) return lnMostrar_(L.join('\n'));
  paso('Lista de asistencia', () => { const h = sigbeLeerHolcim_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM)); return h.personas.length + ' personas · ' + h.sesiones.length + ' sesiones'; });
  paso('Cronograma', () => { const c = sigbeLeerCronograma_(sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA)); return c.bloques.length + ' bloques · ' + c.filas.length + ' temas'; });
  paso('INHOUSE', () => sigbeLeerInhouse_(sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE)).length + ' personas');
  paso('Indicador', () => sigbeLeerIndicador_(sigbeHoja_(F.datos, SIGBE_HOJA_INDICADOR)).length + ' filas');
  paso('Datos completos para la app', () => {
    const m = sigbeConstruirModelo_();
    const fechas = [];
    const buscar = (o, ruta) => { if (o instanceof Date) fechas.push(ruta); else if (o && typeof o === 'object') Object.keys(o).forEach(k => buscar(o[k], ruta + '.' + k)); };
    buscar(m, 'datos');
    if (fechas.length) throw new Error('hay fechas que el navegador no puede recibir: ' + fechas.slice(0, 5).join(', '));
    return m.holcim.length + ' Holcim · ' + m.inhouse.length + ' contratistas · ' + m.crono.length + ' sesiones de cronograma · ' + Math.round(JSON.stringify(m).length / 1024) + ' KB' + (m.avisos.length ? ' · avisos: ' + m.avisos.join(' | ') : '');
  });
  paso('Código de pantallas (App.html)', () => {
    const raw = HtmlService.createTemplateFromFile('App').getRawContent();
    if (raw.indexOf('VERSION_HTML') === -1) throw new Error('App.html no parece el código de pantallas (no tiene VERSION_HTML)');
    const v = (raw.match(/VERSION_HTML = '([^']+)'/) || [])[1];
    return raw.split('\n').length + ' líneas · versión ' + v + (v !== SIGBE_VERSION ? ' ⚠ distinta a SIGBE.gs (' + SIGBE_VERSION + ')' : '') + ' · se envía por getCodigoApp (' + Math.round(getCodigoApp().length / 1024) + ' KB)';
  });
  paso('Página (Index.html)', () => {
    const raw = HtmlService.createTemplateFromFile('Index').getRawContent();
    if (raw.indexOf('sigbe-app-b64') === -1) throw new Error('Index.html no es de esta versión (no tiene el bloque sigbe-app-b64)');
    const h = doGet().getContent();
    const incrustado = h.indexOf('id="sigbe-app-b64" hidden>__SIGBE_APP__<') === -1 && h.indexOf('id="sigbe-app-b64"') !== -1;
    return raw.split('\n').length + ' líneas · código ' + (incrustado ? 'incrustado en la página' : 'no incrustado: la página lo pedirá con getCodigoApp al abrir (es normal)');
  });
  paso('Caché', () => { sigbeCacheGuardar_('sigbe_prueba', { ok: 1 }); return sigbeCacheLeer_('sigbe_prueba') ? 'funciona' : 'no guarda (la app funciona igual, pero más lenta)'; });
  return lnMostrar_(L.join('\n'));
}

// ═════════════════════════════ ASISTENCIA Y BRIGADISTAS (ESCRITURA) ═════════════════════════════

/**
 * Guarda varios cambios de asistencia de una sesión (key = "M8-2|1").
 * cambios: [{ cedula, nombre, valor, anterior }] — "anterior" es lo que mostraba la pantalla.
 */
function guardarAsistenciaLote(token, key, cambios) {
  return sigbeGuardarAsistencia_(token, (cambios || []).map(c => Object.assign({}, c, { key: key })));
}

/** Varias sesiones a la vez (la ficha del brigadista): cada cambio trae su key. Una sola lectura y un solo guardado. */
function guardarAsistenciaVarias(token, cambios) {
  return sigbeGuardarAsistencia_(token, cambios || []);
}

function sigbeGuardarAsistencia_(token, cambios) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirSesion_(token);
    if (!cambios.length) return { exito: true, guardados: 0, conflictos: [], aplicados: [], mensaje: 'No había cambios.' };
    if (!sigbeBloquear_(lock, 20000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const F = sigbeFuentes_();
    sigbeExigirEscritura_(F, 'asistencia');
    const sh = sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM);
    const h = sigbeLeerHolcim_(sh);
    const claves = [];
    cambios.forEach(c => { if (claves.indexOf(c.key) === -1) claves.push(c.key); });
    const sesiones = claves.map(k => h.sesiones.find(x => x.key === k));
    const perdidas = claves.filter((k, i) => !sesiones[i]);
    if (perdidas.length) return { exito: false, mensaje: 'No se encontró la columna de asistencia (' + perdidas.join(', ') + '). ¿Cambió el encabezado?' };
    // ¿La sesión aplica? Se responde con el modelo en caché (ya calculado con el cronograma, igual que en la pantalla):
    // así no se abre el 1.0 ni se lee el cronograma en cada guardado. Si no hay modelo en caché, o es de otra lista
    // (otras sesiones), se lee el cronograma. Quitar una marca siempre se puede.
    const modelo = sigbeCacheLeer_(sigbeClaveModelo_()), keys = h.sesiones.map(s => s.key);
    const modeloSirve = !!(modelo && modelo.plantas && modelo.sesiones && modelo.sesiones.length === keys.length && modelo.sesiones.every((s, i) => s.key === keys[i]));
    let crono = null;
    if (!modeloSirve && cambios.some(c => c.valor === true)) { try { crono = sigbeLeerCronograma_(sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA)); } catch (e) { crono = null; } }
    const info = {};
    const infoSesion = (p, s) => { // { a: aplica, i: fecha yyyy-MM-dd } de esa sesión en la planta de la persona
      if (modeloSirve) { const pl = modelo.plantas[p.planta]; return (pl && pl.s[keys.indexOf(s.key)]) || null; }
      if (!crono) return null;
      if (!info[p.planta]) info[p.planta] = sigbeInfoPlanta_(crono, p.planta, sesiones, h.personas.filter(x => x.planta === p.planta));
      return info[p.planta].s[sesiones.indexOf(s)];
    };
    const aplica = (p, s) => { const x = infoSesion(p, s); return !x || x.a === 1; };
    // Una sesión anterior a la fecha de ingreso a la brigada no le correspondía (igual que en la pantalla)
    const antesDelIngreso = (p, s) => { const ing = sigbeIso_(p.fechaIngreso), x = infoSesion(p, s); return !!(ing && x && x.i && x.i < ing); };

    sigbeRespaldoHoy_(F.asistencia, true);
    const conflictos = [], bitacora = [], aplicados = [], porPlanta = {}, escribir = [];
    let guardados = 0;
    cambios.forEach(c => {
      const s = sesiones[claves.indexOf(c.key)];
      const quien = c.nombre + (claves.length > 1 ? ' · ' + s.clave + ' S' + s.n : '');
      const p = sigbeBuscarPersona_(h.personas, c.cedula, c.nombre, c.fila);
      if (!p) { conflictos.push(quien + ' (ya no está en la lista)'); return; }
      const actual = p.valores[s.colAsis - 1];
      if (actual !== true && actual !== false && actual !== '') { conflictos.push(quien + ' (la celda no es una casilla)'); return; }
      if ((actual === true) !== (c.anterior === true)) { conflictos.push(quien + ' (alguien la cambió mientras tanto)'); return; }
      if (c.valor === true && !aplica(p, s)) { conflictos.push(quien + ' (según el cronograma esa sesión no aplica en ' + p.planta + ')'); return; }
      if (c.valor === true && antesDelIngreso(p, s)) { conflictos.push(quien + ' (ingresó a la brigada el ' + p.fechaIngreso + ', después de esta sesión; si la fecha de ingreso está mal, corrígela primero)'); return; }
      if (c.valor === true && /NO HACIA PARTE|NO APLICA/.test(sigbeNorm_(p.valores[s.colFecha - 1]))) {
        conflictos.push(quien + ' (en la hoja dice "' + String(p.valores[s.colFecha - 1]).trim() + '")'); return;
      }
      escribir.push({ fila: p.fila, col: s.colAsis, v: c.valor === true });
      p.valores[s.colAsis - 1] = c.valor === true;
      guardados++;
      const kp = p.planta + '|' + s.key; // para el aviso por correo: por planta y sesión, con la fecha y los nombres
      if (!porPlanta[kp]) { const xi = infoSesion(p, s); porPlanta[kp] = { sede: sigbeSede_(p.planta), pl: p.planta, s: s, f: xi && xi.f ? xi.f : xi && xi.i ? String(xi.i).split('-').reverse().join('/') : '', si: [], no: [] }; }
      porPlanta[kp][c.valor === true ? 'si' : 'no'].push(p.nombre + (c.en ? ' (vino a ' + String(c.en).replace(/\s+/g, ' ').slice(0, 60) + ')' : ''));
      aplicados.push({ key: c.key, cedula: c.cedula, nombre: c.nombre, fila: p.fila, valor: c.valor === true, anterior: actual === true });
      const en = String(c.en || '').replace(/\s+/g, ' ').trim().slice(0, 80); // invitado de otra planta: dónde asistió
      bitacora.push(['Asistencia', sh.getName(), p.fila, p.cedula, p.nombre, s.clave + ' Sesión ' + s.n + (en ? ' · asistió en ' + en : ''),
        actual === true ? 'Asistió' : 'No', c.valor === true ? 'Asistió' : 'No']);
    });
    sigbeEscribirCeldas_(sh, escribir);
    if (guardados) {
      sigbeTrasGuardar_(F, usuario, bitacora);
      sigbeParcharModelo_(modelo, h, escribir); // el modelo de antes de guardar (si estaba en caché), con las casillas nuevas
      const eventos = [], pls = [];
      const nombres = l => l.slice(0, 30).join(', ') + (l.length > 30 ? ' y ' + (l.length - 30) + ' más' : '');
      Object.keys(porPlanta).forEach(k => {
        const x = porPlanta[k];
        if (pls.indexOf(x.pl) === -1) pls.push(x.pl);
        eventos.push({ sede: x.sede, pl: x.pl,
          texto: 'Asistencia ' + x.s.clave + ' · Sesión ' + x.s.n + (x.s.titulo ? ' «' + x.s.titulo + '»' : '') + (x.f ? ' del ' + x.f : '') + ': ' +
            [x.si.length ? (x.si.length === 1 ? '1 asistió' : x.si.length + ' asistieron') : '', x.no.length ? (x.no.length === 1 ? '1 quitada' : x.no.length + ' quitadas') : ''].filter(Boolean).join(', '),
          det: [x.si.length ? 'Asistieron: ' + nombres(x.si) : '', x.no.length ? 'Se les quitó: ' + nombres(x.no) : ''].filter(Boolean) });
      });
      sigbeNotificar_(usuario, 'Asistencia ' + (claves.length === 1 ? sesiones[0].clave + ' Sesión ' + sesiones[0].n : claves.length + ' sesiones') + (pls.length === 1 ? ' · ' + pls[0] : ''), eventos);
    }
    return {
      exito: true, guardados: guardados, conflictos: conflictos, aplicados: aplicados,
      mensaje: guardados + ' asistencia(s) guardada(s)' + (conflictos.length ? '; ' + conflictos.length + ' no se aplicaron.' : '.'),
    };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ¿Quién tiene esa cédula en la lista Holcim o en INHOUSE? → { n, p } o null. ya: { HOLCIM|INHOUSE: { t } } con tablas
 * ya leídas en esta ejecución (para no leer la misma hoja dos veces).
 */
function sigbeQuienTieneCedula_(F, cedula, ya) {
  const dig = x => String(x || '').replace(/\D/g, '');
  const de = tipo => {
    const t = ya && ya[tipo] && ya[tipo].t;
    if (t) {
      const cC = t.col('CEDULA'), cN = t.col('NOMBRE Y APELLIDO'), cP = t.col('PLANTA');
      return t.filas.map(f => ({ n: String(cN ? f.valores[cN - 1] : '').trim(), p: String(cP ? f.valores[cP - 1] : ''), c: cC ? f.valores[cC - 1] : '' }));
    }
    try {
      return tipo === 'HOLCIM' ? sigbeLeerHolcim_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM)).personas.map(p => ({ n: p.nombre, p: p.planta, c: p.cedula }))
        : sigbeLeerInhouse_(sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE)).map(p => ({ n: p.n, p: p.p, c: p.c }));
    } catch (e) { return []; }
  };
  return de('HOLCIM').concat(de('INHOUSE')).find(p => dig(p.c) === cedula) || null;
}

/** Escribe celdas sueltas juntando las filas seguidas de una misma columna en una sola escritura. */
function sigbeEscribirCeldas_(sh, celdas) {
  const porCol = {};
  celdas.forEach(c => { (porCol[c.col] = porCol[c.col] || []).push(c); });
  Object.keys(porCol).forEach(col => {
    const l = porCol[col].sort((a, b) => a.fila - b.fila);
    for (let i = 0; i < l.length;) {
      let j = i;
      while (j + 1 < l.length && l[j + 1].fila === l[j].fila + 1) j++;
      sh.getRange(l[i].fila, Number(col), j - i + 1, 1).setValues(l.slice(i, j + 1).map(c => [c.v]));
      i = j + 1;
    }
  });
}

/** Agrega un brigadista al final de su planta, copiando formato y desplegables de la fila de arriba. */
function registrarBrigadistaNuevo(token, data) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim']);
    const nombre = String(data.nombre || '').trim().replace(/\s+/g, ' ').toUpperCase();
    const cedula = String(data.cedula || '').replace(/\D/g, '');
    let planta = String(data.planta || '').trim().replace(/\s+/g, ' ');
    if (!nombre || !planta) return { exito: false, mensaje: 'La planta y el nombre son obligatorios.' };
    if (data.plantaNueva) {
      planta = planta.toUpperCase();
      if (!/^[A-Z0-9ÁÉÍÓÚÑÜ][A-Z0-9ÁÉÍÓÚÑÜ .&()\-]{1,39}$/.test(planta) || /^TOTAL/.test(planta)) return { exito: false, mensaje: 'El nombre de la planta nueva puede tener letras, números, espacios y guiones (de 2 a 40), y no puede empezar por TOTAL.' };
    }
    if (cedula.length < 5 || cedula.length > 12) return { exito: false, mensaje: 'La cédula debe tener entre 5 y 12 números.' };
    if (!sigbeBloquear_(lock, 20000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };

    const F = sigbeFuentes_();
    const esHolcim = data.tipo === 'HOLCIM';
    sigbeExigirEscritura_(F, esHolcim ? 'asistencia' : 'datos');
    const ss = esHolcim ? F.asistencia : F.datos;
    const sh = sigbeHoja_(ss, esHolcim ? SIGBE_HOJA_HOLCIM : SIGBE_HOJA_INHOUSE);
    const t = sigbeTabla_(sh, ['PLANTA', 'CEDULA']);
    const colPlanta = t.col('PLANTA');
    const existe = sigbeQuienTieneCedula_(F, cedula, { [esHolcim ? 'HOLCIM' : 'INHOUSE']: { t: t } });
    if (existe) return { exito: false, mensaje: 'La cédula ' + cedula + ' ya está registrada: ' + existe.n + ' (' + existe.p + ').' };

    try { sigbeRespaldoHoy_(ss, true); } catch (e) { /* sigue */ }
    // Última fila de esa planta (sin contar los TOTAL); si la planta no existe (planta nueva), al final de los datos
    let pos = 0;
    t.filas.forEach(f => { if (sigbeNorm_(f.valores[colPlanta - 1]) === sigbeNorm_(planta)) { pos = f.fila; planta = String(f.valores[colPlanta - 1]).trim(); } });
    const plantaNueva = !pos;
    if (!pos) pos = t.filas.length ? t.filas[t.filas.length - 1].fila : t.filaEncabezado;
    sh.insertRowAfter(pos);
    const nueva = pos + 1;
    if (pos > t.filaEncabezado) {
      const modelo = sh.getRange(pos, 1, 1, sh.getMaxColumns());
      const destino = sh.getRange(nueva, 1, 1, sh.getMaxColumns());
      try { modelo.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* tabla con tipos fijos */ }
      try { modelo.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false); } catch (e) { /* idem */ }
    }
    const poner = (encabezado, valor) => {
      const c = t.col(encabezado);
      if (c && valor !== undefined && valor !== '') sh.getRange(nueva, c).setValue(sigbeTxt_(valor));
    };
    poner('PLANTA', planta);
    poner('NOMBRE Y APELLIDO', nombre);
    poner('CEDULA', Number(cedula));
    poner('CERTIFICADO', sigbeNumOTexto_(data.certificado));
    ['grupo', 'clase1', 'empresa', 'fechaIngreso'].forEach(campo => {
      let v = String(data[campo] || '').trim();
      if (!v || (campo === 'empresa' && !esHolcim)) return; // la empresa del contratista va en CONTRATISTA
      if (campo === 'grupo') { v = v.toUpperCase().replace(/\s+/g, '').replace('0', 'O'); if (SIGBE_GRUPOS.indexOf(v) === -1) return; }
      const c = sigbeColCampo_(t, campo, !esHolcim) || sigbeCrearColumna_(sh, t, campo);
      sh.getRange(nueva, c).setValue(sigbeTxt_(SIGBE_CAMPOS[campo].fecha ? sigbeFecha_(v) : v));
    });
    if (esHolcim) {
      poner('ESTADO', data.estado || 'Activo');
    } else {
      const emp = String(data.contratista || '').trim().toUpperCase(), cEmp = t.col('CONTRATISTA') || sigbeColCampo_(t, 'empresa', true);
      if (emp && cEmp) sh.getRange(nueva, cEmp).setValue(sigbeTxt_(emp));
    }
    // Después del corte, la fila nueva toma fechas y "No aplica" del cronograma con la reorganización que se programa
    // aquí (~1 minuto; la lista cambió de tamaño). Hacerlo dentro de cada alta tardaba y alargaba "Traer faltantes".
    sigbeTrasGuardar_(F, usuario, [['Registro de brigadista', sh.getName(), nueva, cedula, nombre, 'Alta en la lista (' + planta + (plantaNueva ? ', planta nueva' : '') + ')', '', 'Alta']], esHolcim);
    return { exito: true, mensaje: nombre + ' quedó registrado en ' + planta + (plantaNueva ? ' (planta nueva)' : '') + '.' };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cambia datos de una persona: grupo, fecha de ingreso, empresa, Clase I, estado, fecha de retiro, certificado
 * y la cédula (solo si está vacía). Si la columna no existe en la hoja, se crea.
 * data: { tipo, cedula, nombre, cambios: {campo: valorNuevo}, anteriores: {campo: valorQueMostrabaLaPantalla} }
 */
function actualizarBrigadista(token, data) {
  const r = actualizarBrigadistasLote(token, [data]);
  if (!r.exito) return r;
  const x = r.resultados[0] || {};
  return { exito: x.exito, mensaje: x.mensaje, rechazos: x.rechazos || [], restrCambios: r.restrCambios };
}

/** Varios a la vez (edición en la tabla). lista: [data como en actualizarBrigadista] */
function actualizarBrigadistasLote(token, lista) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim']);
    if (!lista || !lista.length) return { exito: true, mensaje: 'No había cambios.', resultados: [] };
    if (!sigbeBloquear_(lock, 20000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const F = sigbeFuentes_();
    const hojas = {}; // tipo → { sh, t, personas, inhouse, ss, respaldo }
    const hoja = tipo => {
      if (hojas[tipo]) return hojas[tipo];
      const inhouse = tipo === 'INHOUSE';
      sigbeExigirEscritura_(F, inhouse ? 'datos' : 'asistencia');
      const ss = inhouse ? F.datos : F.asistencia;
      const sh = sigbeHoja_(ss, inhouse ? SIGBE_HOJA_INHOUSE : SIGBE_HOJA_HOLCIM);
      const t = sigbeTabla_(sh, ['PLANTA', 'CEDULA']);
      const cN = t.col('NOMBRE Y APELLIDO'), cC = t.col('CEDULA');
      const personas = t.filas.filter(f => String(f.valores[cN - 1] || '').trim())
        .map(f => ({ fila: f.fila, valores: f.valores, nombre: String(f.valores[cN - 1]).trim(), cedula: sigbeTexto_(f.valores[cC - 1]) }));
      return (hojas[tipo] = { sh: sh, t: t, personas: personas, inhouse: inhouse, ss: ss, respaldo: false });
    };
    // Desplegables de la hoja: se leen una vez por columna (antes, una llamada por cada dato)
    const opcionesDe = (H, c, fila) => {
      const k = 'dv' + c;
      if (!H[k]) { const f0 = H.t.filaEncabezado + 1, n = Math.max(H.sh.getLastRow() - H.t.filaEncabezado, 1); H[k] = { f0: f0, dvs: H.sh.getRange(f0, c, n, 1).getDataValidations() }; }
      const dv = (H[k].dvs[fila - H[k].f0] || [])[0];
      return dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST ? dv.getCriteriaValues()[0].map(String) : null;
    };
    const bitacora = [], resultados = [], celdas = { HOLCIM: [], INHOUSE: [] }, cedulasNuevas = {}, traslados = [];
    const restrCambios = {};
    let total = 0;
    lista.forEach(data => {
      const H = hoja(data.tipo === 'INHOUSE' ? 'INHOUSE' : 'HOLCIM');
      const p = sigbeBuscarPersona_(H.personas, data.cedula, data.nombre, data.fila);
      if (!p) { resultados.push({ exito: false, nombre: data.nombre, mensaje: 'No se encontró a ' + data.nombre + ' en la hoja.', rechazos: [] }); return; }
      const cambios = Object.assign({}, data.cambios || {}), anteriores = data.anteriores || {};
      const escrituras = [], rechazos = [];
      // La restricción médica no va en la lista: se guarda aparte (pestaña de restricciones), como desde su pantalla
      let restr = null;
      if ('restriccion' in cambios || cambios.restriccionGstor) {
        restr = sigbeRestriccion_(usuario, F, p.cedula, cambios.restriccion, cambios.restriccionHasta, !!cambios.restriccionGstor);
        if (!restr.exito) rechazos.push('Restricción médica: ' + restr.mensaje);
        else if (restr.cambio) Object.assign(restrCambios, sigbeRestrCambio_(p.cedula));
      }
      delete cambios.restriccion; delete cambios.restriccionHasta; delete cambios.restriccionGstor;
      // Desvincular pide la fecha de retiro (las observaciones del retiro son opcionales)
      if ('estado' in cambios || 'fechaRetiro' in cambios) {
        const cE = sigbeColCampo_(H.t, 'estado', H.inhouse), cF = sigbeColCampo_(H.t, 'fechaRetiro', H.inhouse);
        const estadoFinal = 'estado' in cambios ? String(cambios.estado || '') : cE ? sigbeTexto_(p.valores[cE - 1]) : '';
        const fechaFinal = 'fechaRetiro' in cambios ? String(cambios.fechaRetiro || '').trim() : cF ? sigbeTexto_(p.valores[cF - 1]) : '';
        if (/desvinculado/i.test(estadoFinal) && !fechaFinal) {
          if ('estado' in cambios) rechazos.push('Estado: para desvincular hace falta la fecha de retiro');
          if ('fechaRetiro' in cambios) rechazos.push('Fecha de retiro: es obligatoria para desvincular');
          delete cambios.estado; delete cambios.fechaRetiro;
        }
      }
      if ('obsRetiro' in cambios) cambios.obsRetiro = String(cambios.obsRetiro || '').replace(/\s+/g, ' ').trim().slice(0, 300);
      Object.keys(cambios).forEach(campo => {
        const def = SIGBE_CAMPOS[campo];
        if (!def) return;
        let nuevo = String(cambios[campo] === undefined || cambios[campo] === null ? '' : cambios[campo]).trim();
        // Se normaliza antes de comparar: "o+" y "O+" o "1.234.567" y "1234567" son el mismo dato (no se reescribe ni se anota)
        if (campo === 'cedula') nuevo = nuevo.replace(/\D/g, '');
        if (campo === 'grupo' && nuevo) nuevo = nuevo.toUpperCase().replace(/\s+/g, '').replace('0', 'O');
        if (campo === 'empresa' && H.inhouse) nuevo = nuevo.toUpperCase();
        const division = campo === 'empresa' && !H.inhouse && SIGBE_PROPIAS.indexOf(nuevo.toUpperCase()) !== -1; // Holcim, Transcem, Geocycle o Fundación Holcim
        if (division) nuevo = nuevo.toUpperCase();
        if (campo === 'planta' || campo === 'otrasPlantas') { // solo plantas que ya están en la lista (o una nueva, a propósito)
          const cP = H.t.col('PLANTA');
          const deTabla = (t, c) => t.filas.map(f => String(f.valores[c - 1] || '').trim()).filter(x => x && !/^TOTAL/i.test(x));
          // Un contratista también puede ir a una planta que solo está en la lista Holcim (como en el registro)
          const deHolcim = () => { try { const t = sigbeTabla_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM), ['PLANTA', 'CEDULA']); return deTabla(t, t.col('PLANTA')); } catch (e) { return []; } };
          const conocidas = H.plantas || (H.plantas = sigbeUnicos_(deTabla(H.t, cP).concat(H.inhouse ? deHolcim() : [])));
          const canon = x => conocidas.find(k => sigbeNorm_(k) === sigbeNorm_(x)) || '';
          if (campo === 'planta') {
            if (!nuevo) { rechazos.push('Planta: no puede quedar vacía'); return; }
            const existe = canon(nuevo), nueva = nuevo.toUpperCase().replace(/\s+/g, ' ');
            if (!existe && !(data.plantaNueva && /^[A-Z0-9ÁÉÍÓÚÑÜ][A-Z0-9ÁÉÍÓÚÑÜ .&()\-]{1,39}$/.test(nueva) && !/^TOTAL/.test(nueva))) {
              rechazos.push('Planta: «' + nuevo + '» no está en la lista; para crearla elige «+ Nueva planta…»'); return;
            }
            nuevo = existe || nueva;
          } else {
            const lista = nuevo.split(/[,;]/).map(x => x.trim()).filter(Boolean), malas = lista.filter(x => !canon(x));
            if (malas.length) { rechazos.push('Otras plantas: no están en la lista: ' + malas.join(', ')); return; }
            const principal = sigbeNorm_('planta' in cambios ? cambios.planta : p.valores[cP - 1]);
            nuevo = sigbeUnicos_(lista.map(canon)).filter(x => sigbeNorm_(x) !== principal).join(', ');
          }
        }
        if (def.fecha && nuevo && !/^\d{4}-\d{2}-\d{2}$/.test(nuevo)) { rechazos.push(def.etiqueta + ': fecha no válida'); return; }
        const nuevoTexto = def.fecha && nuevo ? nuevo.split('-').reverse().join('/') : nuevo;
        let c = sigbeColCampo_(H.t, campo, H.inhouse);
        const actual = c ? sigbeTexto_(p.valores[c - 1]) : '';
        if (nuevoTexto === actual) return;
        // (en la lista Holcim, la app muestra «HOLCIM» cuando la empresa está vacía)
        const antes = anteriores[campo] === undefined ? undefined : sigbeTexto_(anteriores[campo]);
        const mismoAntes = campo === 'empresa' && !H.inhouse ? sigbeNorm_(antes) === sigbeNorm_(actual || 'HOLCIM') : antes === actual;
        if (antes !== undefined && !mismoAntes) {
          rechazos.push(def.etiqueta + ': cambió en la hoja mientras tanto (ahora es "' + actual + '")'); return;
        }
        if (campo === 'cedula') {
          if (actual) { rechazos.push('Cédula: ya tiene una; para corregirla hazlo en la hoja'); return; }
          if (nuevo.length < 5 || nuevo.length > 12) { rechazos.push('Cédula: debe tener entre 5 y 12 números'); return; }
          const otro = sigbeQuienTieneCedula_(F, nuevo, hojas) || (cedulasNuevas[nuevo] ? { n: cedulasNuevas[nuevo] } : null);
          if (otro) { rechazos.push('Cédula: ' + nuevo + ' ya está registrada (' + otro.n + ')'); return; }
          cedulasNuevas[nuevo] = p.nombre;
        }
        if (campo === 'grupo' && nuevo && SIGBE_GRUPOS.indexOf(nuevo) === -1) { rechazos.push('Grupo sanguíneo: "' + nuevo + '" no es válido (' + SIGBE_GRUPOS.join(', ') + ')'); return; }
        if (c) {
          const opciones = opcionesDe(H, c, p.fila);
          if (opciones && nuevo && campo !== 'clase1' && !division && opciones.indexOf(nuevo) === -1) { rechazos.push(def.etiqueta + ': "' + nuevo + '" no está en las opciones de la hoja (' + opciones.join(', ') + ')'); return; }
        } else {
          c = sigbeCrearColumna_(H.sh, H.t, campo); // la columna no existía: se crea al final
        }
        let valor = nuevo;
        if (def.fecha) valor = nuevo ? sigbeFecha_(nuevo) : '';
        else if (campo === 'certificado' || campo === 'cedula') valor = sigbeNumOTexto_(nuevo);
        escrituras.push({ c: c, valor: valor, campo: campo });
        bitacora.push([campo === 'planta' ? 'Traslado de planta' : 'Edición de brigadista', H.sh.getName(), p.fila, p.cedula || nuevo, p.nombre, def.etiqueta, actual, nuevoTexto]);
        if (campo === 'cedula') p.cedula = nuevo;
      });
      if (escrituras.length) {
        if (!H.respaldo) { try { sigbeRespaldoHoy_(H.ss, true); } catch (e) { /* sigue */ } H.respaldo = true; }
        escrituras.forEach(e => { celdas[H.inhouse ? 'INHOUSE' : 'HOLCIM'].push({ fila: p.fila, col: e.c, v: sigbeTxt_(e.valor) }); p.valores[e.c - 1] = e.valor; });
        total += escrituras.length;
        const tr = escrituras.find(e => e.campo === 'planta');
        if (tr) traslados.push({ H: H, cedula: p.cedula, nombre: p.nombre, planta: tr.valor });
      }
      const hechos = escrituras.length + (restr && restr.cambio ? 1 : 0);
      resultados.push({ exito: !!hechos || !rechazos.length, nombre: p.nombre, rechazos: rechazos,
        mensaje: hechos ? hechos + ' dato(s) actualizado(s) de ' + p.nombre + (rechazos.length ? '. No se aplicó: ' + rechazos.join('; ') : '.')
          : (rechazos.length ? 'No se guardó: ' + rechazos.join('; ') : 'No había cambios.') });
      if (restr && restr.cambio) total++;
    });
    Object.keys(celdas).forEach(k => { if (celdas[k].length) sigbeEscribirCeldas_(hojas[k].sh, celdas[k]); });
    // Traslados: después de escribir todo (mover filas cambia los números de fila)
    traslados.forEach(x => { try { sigbeMoverAPlanta_(x.H, x.cedula, x.nombre, x.planta); } catch (e) { console.log('Traslado: ' + e.message); } });
    // Un traslado en la lista Holcim cambia qué sesiones le aplican: el libro nuevo se reorganiza (después del corte,
    // la huella de la reorganización no ve un traslado porque la lista no cambia de tamaño: se borra para que sí corra)
    const trasladoHolcim = traslados.some(x => !x.H.inhouse);
    if (trasladoHolcim) { try { props_().deleteProperty('LIBRO_NUEVO_HUELLA_CRONO_CORTE'); } catch (e) { /* corre con la tarea de cada hora */ } }
    if (bitacora.length) sigbeTrasGuardar_(F, usuario, bitacora, trasladoHolcim);
    const conRechazos = resultados.filter(r => r.rechazos && r.rechazos.length);
    return { exito: true, guardados: total, resultados: resultados, restrCambios: Object.keys(restrCambios).length ? restrCambios : undefined,
      mensaje: total + ' dato(s) guardado(s)' + (conRechazos.length ? '; ' + conRechazos.length + ' persona(s) con datos que no se aplicaron.' : '.') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Traslado: lleva la fila de la persona justo después de la última de su planta nueva (antes del TOTAL de esa planta),
 * para que cada planta siga siendo un grupo seguido en la hoja. Si la planta no tiene a nadie, al final de los datos.
 */
function sigbeMoverAPlanta_(H, cedula, nombre, planta) {
  const sh = H.sh, fe = H.t.filaEncabezado, cP = H.t.col('PLANTA'), cC = H.t.col('CEDULA'), cN = H.t.col('NOMBRE Y APELLIDO');
  const n = sh.getLastRow() - fe;
  if (n < 1) return 0;
  const v = sh.getRange(fe + 1, 1, n, Math.max(cP, cC, cN)).getValues();
  const ced = String(cedula || '').replace(/\D/g, ''), nom = sigbeNorm_(nombre);
  const i = v.findIndex(f => ced ? String(f[cC - 1]).replace(/\D/g, '') === ced : sigbeNorm_(f[cN - 1]) === nom);
  if (i === -1) return 0;
  const fila = fe + 1 + i;
  let ultima = 0;
  v.forEach((f, k) => { if (k !== i && sigbeNorm_(f[cP - 1]) === sigbeNorm_(planta)) ultima = fe + 1 + k; });
  if (!ultima) v.forEach((f, k) => { if (k !== i && f.some(x => x !== '' && x !== null && x !== false)) ultima = fe + 1 + k; });
  if (!ultima || ultima === fila - 1) return fila; // ya está en su sitio
  sh.moveRows(sh.getRange(fila, 1), ultima + 1);
  return ultima < fila ? ultima + 1 : ultima;
}

/** Columna (1-based) de un campo del brigadista en esa tabla, o 0 si no existe. */
function sigbeColCampo_(t, campo, inhouse) {
  const def = SIGBE_CAMPOS[campo];
  const lista = (inhouse && def.buscarInhouse) || def.buscar;
  for (let i = 0; i < lista.length; i++) { const c = t.col(lista[i]); if (c) return c; }
  return 0;
}

/** Crea la columna de un campo al final de la fila de encabezados y la registra en la tabla leída. */
function sigbeCrearColumna_(sh, t, campo) {
  const c = Math.max(sh.getLastColumn(), t.encabezados.length) + 1;
  if (sh.getMaxColumns() < c) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
  sh.getRange(t.filaEncabezado, c).setValue(SIGBE_CAMPOS[campo].titulo).setFontWeight('bold');
  while (t.encabezados.length < c) t.encabezados.push('');
  t.encabezados[c - 1] = sigbeNorm_(SIGBE_CAMPOS[campo].titulo);
  return c;
}

/** Opciones de los formularios tal como las aceptan las hojas. */
function getCatalogos(token) {
  sigbeExigirSesion_(token);
  const F = sigbeFuentes_();
  const sh = sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM);
  const h = sigbeLeerHolcim_(sh);
  const fila = h.filaEncabezado + 1;
  const lista = (hoja, col, porDefecto) => { try { return (col && sigbeListaValidacion_(hoja.getRange(fila, col))) || porDefecto; } catch (e) { return porDefecto; } };
  const shI = sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE);
  const inhouse = sigbeLeerInhouse_(shI, true);
  const colCert = inhouse.length ? inhouse[0].cols.cert : 0;
  let certificados = ['41', '21', 'Pendiente'];
  if (colCert) { try { certificados = sigbeListaValidacion_(shI.getRange(inhouse[0].fila, colCert)) || certificados; } catch (e) { /* por defecto */ } }
  const plantasHolcim = lista(sh, h.cols.planta, sigbeUnicos_(h.personas.map(p => p.planta)));
  return {
    plantasHolcim: plantasHolcim,
    plantasInhouse: sigbeUnicos_(inhouse.map(p => p.p).concat(plantasHolcim)),
    estados: lista(sh, h.cols.estado, ['Activo', 'Desvinculado']),
    certificados: certificados,
    contratistas: sigbeUnicos_(inhouse.map(p => p.k)),
    holcimTieneCertificado: !!h.cols.certificado,
    grupos: SIGBE_GRUPOS,
    clases: SIGBE_CLASE_I,
    propias: SIGBE_PROPIAS.concat(sigbeUnicos_(h.personas.map(p => String(p.empresa || '').toUpperCase())).filter(e => !sigbeEmpresaPropia_(e))), // las 4 primero y las otras de la lista Holcim
    empresas: (() => {
      let ind = [];
      try { ind = sigbeLeerIndicador_(sigbeHoja_(F.datos, SIGBE_HOJA_INDICADOR)).filter(f => !f.tot).map(f => f.emp); } catch (e) { ind = []; }
      return sigbeUnicos_(['HOLCIM'].concat(h.personas.map(p => p.empresa), inhouse.map(p => p.k), ind.map(x => String(x).toUpperCase())));
    })(),
    estadosCrono: (() => { // el desplegable de ESTADO del cronograma, si lo tiene
      try {
        const shC = sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA), c = sigbeLeerCronograma_(shC);
        const b = c.bloques.find(x => x.col.ESTADO !== undefined), f = c.filas[0];
        return (b && f && sigbeListaValidacion_(shC.getRange(f.fila, b.col.ESTADO + 1))) || SIGBE_ESTADOS_CRONO;
      } catch (e) { return SIGBE_ESTADOS_CRONO; }
    })(),
    lineas: SIGBE_LINEAS,
  };
}

// ═════════════════════════════ PROGRAMACIÓN: CRONOGRAMA Y MÓDULOS ═════════════════════════════
// La app escribe en las mismas pestañas del libro (hasta el corte en el 1.0 / 2.0, que el libro nuevo copia;
// después del corte en el libro nuevo). Así el Excel sigue siendo un reflejo fiel y todo lo demás
// (sesiones que aplican, fechas de la lista, cumplimiento) sale de un solo lugar.

const SIGBE_ESTADOS_CRONO = ['Programada', 'Realizada', 'Reprogramada', 'Pendiente Ambipar', 'Cancelada'];
const SIGBE_LINEAS = ['AGG', 'CEM', 'GEO', 'RMX', 'TQC', 'COR'];
const SIGBE_MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
// Dato del formulario → encabezado de la columna dentro del bloque de cada planta (fila 3 del cronograma)
const SIGBE_CAMPOS_CRONO = {
  fecha: { col: 'FECHA HOLCIM', etiqueta: 'Fecha', fecha: true },
  ambipar: { col: 'FECHA AMBIPAR', etiqueta: 'Fecha Ambipar', fecha: true },
  estado: { col: 'ESTADO', etiqueta: 'Estado' },
  obs: { col: 'OBSERVACIONES', etiqueta: 'Observaciones' },
  brig: { col: '# BRIGADISTAS', etiqueta: '# Brigadistas' },
};

/**
 * Cambia sesiones del cronograma. lista: [{ fila, b, ent, pl, ses, cambios: {campo: valor}, anteriores: {campo: valor} }]
 *  fila = fila de la hoja; b = número de bloque (planta y sesión); ent/pl/ses confirman que es la misma celda.
 *  fecha: 'yyyy-MM-dd', '' (sin fecha) o '-' (no aplica en esa planta). ambipar: 'yyyy-MM-dd' o ''.
 */
function guardarCronograma(token, lista) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirSesion_(token), rol = sigbeRol_(usuario);
    if (!lista || !lista.length) return { exito: true, guardados: 0, resultados: [], mensaje: 'No había cambios.' };
    if (!sigbeBloquear_(lock, 20000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const F = sigbeFuentes_();
    sigbeExigirEscritura_(F, 'datos');
    const sh = sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA);
    const crono = sigbeLeerCronograma_(sh);
    const bitacora = [], resultados = [], avisos = [];
    let total = 0, respaldo = false;
    lista.forEach(x => {
      const f = crono.filas.find(r => r.fila === Number(x.fila)), b = crono.bloques[Number(x.b)];
      const donde = (x.ent || '') + ' · ' + (x.pl || '') + ' ' + (x.ses || '');
      if (!f || !b || f.nombre !== x.ent || b.nombre !== x.pl || b.sesion !== x.ses) {
        resultados.push({ exito: false, rechazos: [], mensaje: donde + ': el cronograma cambió mientras tanto. Actualiza los datos (↻) y vuelve a intentarlo.' });
        return;
      }
      const r = f.fila - 1;
      const cols = Object.keys(b.col).map(k => b.col[k]);
      const texto = c => c === undefined ? '' : crono.v[r][c] instanceof Date ? sigbeTexto_(crono.v[r][c]) : String(crono.d[r][c]).trim();
      const actualDe = campo => {
        const c = b.col[SIGBE_CAMPOS_CRONO[campo].col];
        if (campo === 'fecha' && c !== undefined && (texto(c) === '-' || sigbeEsGris_(crono.bg[r][c]))) return '-';
        return texto(c) === '-' && campo !== 'fecha' ? '' : texto(c);
      };
      const escrituras = [], rechazos = [];
      Object.keys(x.cambios || {}).forEach(campo => {
        const def = SIGBE_CAMPOS_CRONO[campo];
        if (!def) return;
        const habilitar = campo === 'fecha' && actualDe('fecha') === '-' && !String(x.cambios.fecha || '').trim(); // quitar el "-" sin poner fecha
        if (campo === 'fecha' && rol === 'proveedor' && !habilitar) { rechazos.push('Fecha (Holcim): la cambia Holcim; Ambipar diligencia la Fecha Ambipar'); return; }
        if (campo === 'ambipar' && rol === 'holcim') { rechazos.push('Fecha Ambipar: la pone Ambipar; Holcim pone la Fecha Holcim'); return; }
        const c = b.col[def.col];
        if (c === undefined) { rechazos.push(def.etiqueta + ': el bloque de ' + b.nombre + ' no tiene esa columna'); return; }
        let nuevo = String(x.cambios[campo] === null || x.cambios[campo] === undefined ? '' : x.cambios[campo]).trim();
        if (def.fecha && nuevo && nuevo !== '-' && !/^\d{4}-\d{2}-\d{2}$/.test(nuevo)) { rechazos.push(def.etiqueta + ': fecha no válida'); return; }
        if (nuevo === '-' && campo !== 'fecha') nuevo = '';
        if (campo === 'brig' && nuevo && !/^\d{1,4}$/.test(nuevo)) { rechazos.push('# Brigadistas: debe ser un número'); return; }
        if (campo === 'obs') nuevo = nuevo.slice(0, 300);
        const nuevoTexto = /^\d{4}-\d{2}-\d{2}$/.test(nuevo) ? nuevo.split('-').reverse().join('/') : nuevo;
        const actual = actualDe(campo);
        if (nuevoTexto === actual) return;
        const ant = (x.anteriores || {})[campo];
        if (ant !== undefined && sigbeNorm_(ant) !== sigbeNorm_(actual)) { rechazos.push(def.etiqueta + ': cambió en la hoja mientras tanto (ahora es "' + (actual || 'vacío') + '")'); return; }
        if (campo === 'estado' && nuevo) {
          const opciones = sigbeListaValidacion_(sh.getRange(f.fila, c + 1));
          if (opciones && opciones.indexOf(nuevo) === -1) { rechazos.push('Estado: "' + nuevo + '" no está en las opciones de la hoja (' + opciones.join(', ') + ')'); return; }
        }
        escrituras.push({ c: c, valor: def.fecha && nuevoTexto && nuevoTexto !== '-' ? sigbeFecha_(nuevo) : nuevo, fecha: def.fecha && nuevoTexto && nuevoTexto !== '-' });
        if (campo === 'fecha' || campo === 'ambipar' || campo === 'estado') avisos.push({ sede: sigbeSede_(b.nombre), pl: b.nombre,
          texto: (f.clave ? f.clave + ' · ' : '') + f.nombre + ' · ' + b.sesion + ': ' + (campo === 'fecha' ? 'Fecha Holcim' : def.etiqueta) + ' ' +
            (actual === '-' ? 'No aplica' : actual || '(vacío)') + ' → ' + (nuevoTexto === '-' ? 'No aplica' : nuevoTexto || '(vacío)') });
        // Mismos textos que usa la revisión de cambios del Excel, para que no los anote como hechos en el Excel
        if (campo === 'fecha') {
          if (nuevo === '-') bitacora.push(['Cronograma', sh.getName(), f.fila, '', '', 'No aplica · ' + donde, actual || '(sin fecha)', 'No aplica']);
          else bitacora.push(['Cronograma', sh.getName(), f.fila, '', '', 'Fecha · ' + donde, actual === '-' ? 'No aplica' : actual || '(sin fecha)', nuevoTexto || '(sin fecha)']);
        } else if (campo === 'estado') bitacora.push(['Cronograma', sh.getName(), f.fila, '', '', 'Estado · ' + donde, actual || '(vacío)', nuevo || '(vacío)']);
        else bitacora.push(['Cronograma', sh.getName(), f.fila, '', '', def.etiqueta + ' · ' + donde, actual, nuevoTexto]);
        // Una sesión que no aplicaba (en gris) y ahora tiene fecha: el bloque vuelve a blanco
        if (campo === 'fecha' && nuevo !== '-' && actual === '-') escrituras.push({ blanco: true });
      });
      if (escrituras.length) {
        if (!respaldo) { try { sigbeRespaldoHoy_(F.datos, true); } catch (e) { /* sigue */ } respaldo = true; }
        escrituras.forEach(e => {
          if (e.blanco) {
            const c0 = Math.min.apply(null, cols), c1 = Math.max.apply(null, cols);
            try { sh.getRange(f.fila, c0 + 1, 1, c1 - c0 + 1).setBackground('#ffffff'); } catch (err) { /* el color no es esencial */ }
            cols.forEach(c => { if (texto(c) === '-' && c !== b.col['FECHA HOLCIM']) { sh.getRange(f.fila, c + 1).setValue(''); } });
            return;
          }
          const celda = sh.getRange(f.fila, e.c + 1);
          celda.setValue(sigbeTxt_(e.valor));
          if (e.fecha) { try { celda.setNumberFormat('dd/mm/yyyy'); } catch (err) { /* columna con formato fijo */ } }
        });
        total += escrituras.filter(e => !e.blanco).length;
      }
      resultados.push({ exito: escrituras.length > 0 || !rechazos.length, rechazos: rechazos,
        mensaje: escrituras.length ? donde + ': guardado' + (rechazos.length ? '. No se aplicó: ' + rechazos.join('; ') : '.') : (rechazos.length ? donde + ': ' + rechazos.join('; ') : donde + ': no había cambios.') });
    });
    if (bitacora.length) sigbeTrasGuardar_(F, usuario, bitacora, true);
    if (avisos.length) sigbeNotificar_(usuario, 'Cambios en el cronograma', avisos);
    const conRechazos = resultados.filter(r => !r.exito || (r.rechazos && r.rechazos.length));
    return { exito: true, guardados: total, resultados: resultados,
      mensaje: total + ' dato(s) del cronograma guardado(s)' + (conRechazos.length ? '; ' + conRechazos.length + ' sesión(es) con algo que no se aplicó.' : '.') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Crea un módulo nuevo: 4 columnas en la lista de asistencia (Sesión 1 y 2 con su casilla, antes del cumplimiento)
 * y su fila en el cronograma con la etiqueta "(M12)", que es la que une las dos cosas.
 * d: { nombre, mes, lineas: ['AGG', …] (vacío = todas) }  o  { fila } para usar un entrenamiento que ya está en
 * el cronograma pero no tiene columnas en la lista (p. ej. "Espacios confinados").
 */
function crearModulo(token, d) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim', 'proveedor']);
    if (!sigbeBloquear_(lock, 30000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const F = sigbeFuentes_();
    sigbeExigirEscritura_(F, 'datos');
    sigbeExigirEscritura_(F, 'asistencia');
    const shC = sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA), shL = sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM);
    const crono = sigbeLeerCronograma_(shC), h = sigbeLeerHolcim_(shL);
    const numeros = h.sesiones.map(s => Number(s.modulo.slice(1))).concat(Object.keys(LN_MODULOS).map(k => Number(k.slice(1))),
      crono.filas.map(f => f.tag ? Number(f.tag.slice(1)) : 0));
    const clave = 'M' + (Math.max.apply(null, numeros.concat([0])) + 1);

    // Qué fila del cronograma
    let existente = null, nombre = '', lineas = [], mes = '';
    if (d.fila) {
      existente = crono.filas.find(f => f.fila === Number(d.fila));
      if (!existente || (d.ent && sigbeNorm_(existente.nombre) !== sigbeNorm_(d.ent))) return { exito: false, mensaje: 'El cronograma cambió desde que abriste la pantalla. Actualiza los datos (↻) y vuelve a intentarlo.' };
      if (existente.clave) return { exito: false, mensaje: '"' + existente.nombre + '" ya es el módulo ' + existente.clave + '.' };
      nombre = existente.nombre;
    } else {
      nombre = String(d.nombre || '').replace(/\s+/g, ' ').trim().toUpperCase().replace(/\(M\d+\)/g, '').trim();
      if (nombre.length < 4) return { exito: false, mensaje: 'Escribe el nombre del entrenamiento.' };
      const igual = crono.filas.find(f => sigbeNorm_(f.nombre) === sigbeNorm_(nombre));
      if (igual) return { exito: false, mensaje: 'Ya hay una fila "' + igual.nombre + '" en el cronograma' + (igual.clave ? ' (módulo ' + igual.clave + ')' : ': elígela en "Usar uno del cronograma"') + '.' };
      lineas = (d.lineas || []).map(sigbeNorm_).filter(x => SIGBE_LINEAS.indexOf(x) !== -1);
      if (lineas.length === SIGBE_LINEAS.length) lineas = [];
      mes = sigbeNorm_(d.mes);
      if (SIGBE_MESES.indexOf(mes) === -1) return { exito: false, mensaje: 'Elige el mes.' };
    }

    // 1) Lista de asistencia: 4 columnas después del último módulo (quedan antes del cumplimiento)
    const avisos = [];
    const ultima = Math.max.apply(null, h.sesiones.map(s => s.colAsis));
    const fe = h.filaEncabezado, c0 = ultima + 1;
    try { sigbeRespaldoHoy_(F.asistencia); } catch (e) { /* sigue */ } // cambia la estructura: respaldo del día sí o sí
    if (F.datos.getId() !== F.asistencia.getId()) { try { sigbeRespaldoHoy_(F.datos); } catch (e) { /* sigue */ } }
    const err = sigbeColumnasSesion_(shL, h, ultima, clave, [1, 2], clave + ': ' + nombre, avisos);
    if (err) return { exito: false, mensaje: err };

    // 2) Cronograma: la fila del módulo con su etiqueta
    let fila;
    try {
      if (existente) {
        const celda = shC.getRange(existente.fila, 2);
        const lineasTexto = String(celda.getValue()).split('\n');
        lineasTexto[0] = lineasTexto[0].replace(/\s+$/, '') + ' (' + clave + ')';
        celda.setValue(lineasTexto.join('\n'));
        fila = existente.fila;
      } else {
        const im = SIGBE_MESES.indexOf(mes);
        const delMes = crono.filas.filter(f => sigbeNorm_(f.mes) === mes);
        const antes = crono.filas.filter(f => SIGBE_MESES.indexOf(sigbeNorm_(f.mes)) !== -1 && SIGBE_MESES.indexOf(sigbeNorm_(f.mes)) < im);
        const tras = delMes.length ? delMes[delMes.length - 1].fila : antes.length ? antes[antes.length - 1].fila : 3;
        shC.insertRowAfter(tras);
        fila = tras + 1;
        const ancho = Math.max(shC.getLastColumn(), 3);
        const valores = [delMes.length ? '' : mes.charAt(0) + mes.slice(1).toLowerCase(), (lineas.length ? lineas.join(' & ') : 'TODOS') + ': ' + nombre + ' (' + clave + ')'];
        for (let c = 2; c < ancho; c++) valores.push('');
        const conModulo = crono.filas.filter(f => f.clave);
        crono.bloques.forEach((b, i) => {
          const cfg = lnPlanta_(b.nombre);
          const otraLinea = lineas.length && cfg && lineas.indexOf(cfg.linea) === -1; // esta planta no es de esas líneas
          // Sesión extra de la planta (creada para uno o pocos temas): en la mayoría de los módulos tiene "-"
          const extra = b.n > 1 && conModulo.filter(f => f.celdas[i].tipo === 'noaplica').length * 2 > conModulo.length;
          if (otraLinea || extra) Object.keys(b.col).forEach(k => { valores[b.col[k]] = '-'; });
        });
        shC.getRange(fila, 1, 1, ancho).setValues([valores]);
        try { shC.getRange(fila, 3, 1, ancho - 2).setBackground('#ffffff'); } catch (e) { /* solo apariencia */ }
      }
    } catch (e) {
      sigbeTrasGuardar_(F, usuario, [['Nuevo módulo', shL.getName(), '', '', '', clave + ': ' + nombre, '', 'Columnas creadas; falló la fila del cronograma']], true);
      return { exito: false, mensaje: 'Se crearon las columnas de ' + clave + ' en la lista, pero no la fila del cronograma (' + e.message + '). Agrégala a mano con el texto "' + nombre + ' (' + clave + ')".' };
    }
    sigbeTrasGuardar_(F, usuario, [['Nuevo módulo', shL.getName() + ' / ' + shC.getName(), fila, '', '', clave + ': ' + nombre + ' (' + (lineas.length ? lineas.join(', ') : existente ? existente.prefijo : 'todas las líneas') + ')', '', 'Creado']], true);
    sigbeNotificar_(usuario, 'Nuevo módulo ' + clave, [{ sede: '', texto: 'Nuevo módulo ' + clave + ': ' + nombre + ' (' + (lineas.length ? 'líneas ' + lineas.join(', ') : existente ? existente.prefijo : 'todas las líneas') + '). Falta ponerle las fechas por planta en el Cronograma.' }]);
    return { exito: true, clave: clave, nombre: nombre, avisos: avisos,
      mensaje: 'Módulo ' + clave + ' creado: "' + nombre + '". Ahora ponle las fechas por planta en el Cronograma.' + (avisos.length ? ' ' + avisos.join(' ') : '') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Inserta en la lista de asistencia, después de la columna `despues`, las columnas de esas sesiones de un módulo
 * ("M7_Sesión_3" + "Asistencia M7_3") con casillas en las filas de personas. Devuelve un error en texto o ''.
 */
function sigbeColumnasSesion_(shL, h, despues, clave, sesiones, titulo, avisos) {
  const fe = h.filaEncabezado, ancho = sesiones.length * 2, c0 = despues + 1;
  try { shL.insertColumnsAfter(despues, ancho); }
  catch (e) { return 'Google no dejó agregar columnas en "' + shL.getName() + '" (' + e.message + '). No se cambió nada.'; }
  try { shL.getRange(1, despues - ancho + 1, fe, ancho).copyTo(shL.getRange(1, c0, fe, ancho), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* solo apariencia */ }
  const enc = [];
  sesiones.forEach(n => { enc.push(clave + '_Sesión_' + n, 'Asistencia ' + clave + '_' + n); });
  shL.getRange(fe, c0, 1, ancho).setValues([enc]);
  if (fe > 1 && titulo) {
    shL.getRange(fe - 1, c0, 1, ancho).setValues([[titulo].concat(Array(ancho - 1).fill(''))]);
    try { shL.getRange(fe - 1, c0, 1, ancho).merge(); } catch (e) { /* ya combinada o en una tabla */ }
  }
  const ultimaFila = shL.getLastRow();
  if (ultimaFila > fe) {
    const personas = {};
    h.personas.forEach(p => { personas[p.fila] = true; });
    const casilla = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    const rango = shL.getRange(fe + 1, c0, ultimaFila - fe, ancho);
    const fondos = rango.getBackgrounds(), valores = [], dvs = [], formatos = [];
    const par = (a, b) => { const f = []; sesiones.forEach(() => f.push(a, b)); return f; };
    for (let r = fe + 1; r <= ultimaFila; r++) {
      const es = !!personas[r];
      if (es) fondos[r - fe - 1] = Array(ancho).fill('#ffffff');
      valores.push(es ? par('', false) : par('', ''));
      dvs.push(es ? par(null, casilla) : par(null, null));
      formatos.push(par('dd/mm/yyyy', 'General'));
    }
    try { rango.setBackgrounds(fondos); } catch (e) { /* solo apariencia */ }
    try { rango.setNumberFormats(formatos); } catch (e) { /* columna con tipo fijo */ }
    try { rango.setDataValidations(dvs); } catch (e) { avisos.push('No se pudieron poner las casillas en la hoja (' + e.message + '); la asistencia igual se puede tomar desde la app.'); }
    try { rango.setValues(valores); } catch (e) { /* quedan vacías: también cuentan como "no asistió" */ }
  }
  return '';
}

/**
 * Otra sesión de un módulo que ya existe en una planta (p. ej. una Sesión 2 o 3 del M7 en Teleport).
 * En el cronograma, cada sesión de una planta es un bloque de columnas (Fecha HOLCIM, Fecha AMBIPAR…): se agrega un
 * bloque "Sesión N" junto a los de esa planta, con "-" en todos los temas menos este. Si la lista de asistencia no tiene
 * columnas para la sesión N de ese módulo, también se agregan. Si la planta ya tiene una sesión en la que este tema
 * "no aplica", no se crea nada: se habilita esa (desde la app, con guardarCronograma).
 * d: { fila, ent, pl, fecha: 'yyyy-MM-dd' | '', ambipar, estado, obs }
 */
function agregarSesion(token, d) {
  const lock = LockService.getScriptLock();
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim', 'proveedor']);
    if (!sigbeBloquear_(lock, 30000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo en unos segundos.' };
    const F = sigbeFuentes_();
    sigbeExigirEscritura_(F, 'datos');
    const shC = sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA);
    const crono = sigbeLeerCronograma_(shC);
    const f = crono.filas.find(x => x.fila === Number(d.fila));
    if (!f || f.nombre !== d.ent) return { exito: false, mensaje: 'El cronograma cambió mientras tanto. Actualiza los datos (↻) y vuelve a intentarlo.' };
    if (!f.clave) return { exito: false, mensaje: '"' + f.nombre + '" no es un módulo de la lista de asistencia: conviértelo primero con "Nuevo módulo".' };
    const propios = crono.bloques.map((b, i) => ({ b: b, i: i })).filter(x => x.b.nombre === d.pl);
    if (!propios.length) return { exito: false, mensaje: 'No se encontró la planta "' + d.pl + '" en el cronograma.' };
    const libre = propios.findIndex(x => f.celdas[x.i].tipo === 'noaplica');
    if (libre !== -1) return { exito: false, habilitar: true, mensaje: 'La planta ya tiene la ' + propios[libre].b.sesion + ' (con "-" en este tema): habilítala en vez de crear otra.' };
    if (d.fecha && sigbeRol_(usuario) === 'proveedor') return { exito: false, mensaje: 'La Fecha Holcim la pone Holcim; tú pones la Fecha Ambipar.' };
    if (d.ambipar && sigbeRol_(usuario) === 'holcim') return { exito: false, mensaje: 'La Fecha Ambipar la pone Ambipar; tú pones la Fecha Holcim.' };
    if (d.fecha && !/^\d{4}-\d{2}-\d{2}$/.test(d.fecha)) return { exito: false, mensaje: 'Fecha no válida.' };
    if (d.ambipar && !/^\d{4}-\d{2}-\d{2}$/.test(d.ambipar)) return { exito: false, mensaje: 'Fecha Ambipar no válida.' };
    const n = propios.length + 1, ultimo = propios[propios.length - 1].b;
    const cols = Object.keys(ultimo.col).map(k => ultimo.col[k]);
    const c0 = Math.min.apply(null, cols), c1 = Math.max.apply(null, cols), ancho = c1 - c0 + 1; // 0-based
    const avisos = [];
    try { sigbeRespaldoHoy_(F.datos); } catch (e) { /* sigue */ } // cambia la estructura: respaldo del día sí o sí

    // 1) Lista de asistencia: columnas de la sesión N del módulo, si no existen
    let columnas = false;
    const shL = sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM);
    const h = sigbeLeerHolcim_(shL);
    const delModulo = h.sesiones.filter(s => s.clave === f.clave);
    if (!delModulo.length) return { exito: false, mensaje: 'La lista de asistencia no tiene columnas del módulo ' + f.clave + '.' };
    const faltan = [];
    for (let k = 1; k <= n; k++) if (!delModulo.some(s => s.n === k)) faltan.push(k);
    if (faltan.length) {
      sigbeExigirEscritura_(F, 'asistencia');
      if (F.asistencia.getId() !== F.datos.getId()) { try { sigbeRespaldoHoy_(F.asistencia); } catch (e) { /* sigue */ } }
      const err = sigbeColumnasSesion_(shL, h, Math.max.apply(null, delModulo.map(s => s.colAsis)), f.clave, faltan, '', avisos);
      if (err) return { exito: false, mensaje: err };
      columnas = true;
    }

    // 2) Cronograma: bloque "Sesión N" a la derecha de las sesiones de la planta, "-" en los demás temas
    try { shC.insertColumnsAfter(c1 + 1, ancho); }
    catch (e) { return { exito: false, mensaje: 'Google no dejó agregar columnas en el cronograma (' + e.message + ').' + (columnas ? ' Las columnas de la lista sí quedaron creadas.' : '') }; }
    const alto = crono.v.length, nueva = c1 + 1; // primera columna nueva (0-based)
    const origen = shC.getRange(1, c0 + 1, alto, ancho), destino = shC.getRange(1, nueva + 1, alto, ancho);
    try { origen.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* solo apariencia */ }
    try { origen.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false); } catch (e) { /* sin desplegables */ }
    const valores = [];
    for (let r = 0; r < alto; r++) {
      const fila = Array(ancho).fill('');
      if (r === 1) fila[0] = 'Sesión ' + n;
      else if (r === 2) for (let k = 0; k < ancho; k++) fila[k] = crono.d[2][c0 + k];
      else if (r > 2 && r + 1 !== f.fila && crono.filas.some(x => x.fila === r + 1)) fila.fill('-');
      valores.push(fila);
    }
    destino.setValues(valores);
    try { shC.getRange(f.fila, nueva + 1, 1, ancho).setBackground('#ffffff'); } catch (e) { /* solo apariencia */ }
    const col = k => ultimo.col[k] === undefined ? -1 : ultimo.col[k] - c0 + nueva;
    const poner = (k, v, fecha) => { const c = col(k); if (c < 0 || v === '' || v === undefined) return; const celda = shC.getRange(f.fila, c + 1); celda.setValue(sigbeTxt_(fecha ? sigbeFecha_(v) : v)); if (fecha) { try { celda.setNumberFormat('dd/mm/yyyy'); } catch (e) { /* formato fijo */ } } };
    poner('FECHA HOLCIM', d.fecha, true);
    poner('FECHA AMBIPAR', d.ambipar, true);
    poner('ESTADO', String(d.estado || '').trim());
    poner('OBSERVACIONES', String(d.obs || '').trim().slice(0, 300));

    const ses = 'Sesión ' + n, donde = f.nombre + ' · ' + d.pl + ' ' + ses;
    const bit = [['Nueva sesión', shC.getName(), f.fila, '', '', f.clave + ' · ' + donde + (columnas ? ' (con columnas nuevas en la lista)' : ''), '', 'Creada']];
    if (d.fecha) bit.push(['Cronograma', shC.getName(), f.fila, '', '', 'Fecha · ' + donde, '(sin fecha)', d.fecha.split('-').reverse().join('/')]);
    sigbeTrasGuardar_(F, usuario, bit, true);
    sigbeNotificar_(usuario, 'Nueva sesión ' + f.clave + ' en ' + d.pl, [{ sede: sigbeSede_(d.pl), pl: d.pl,
      texto: 'Nueva ' + ses + ' de ' + f.clave + ' · ' + f.nombre + ' en ' + d.pl + (d.fecha ? ': Fecha Holcim ' + d.fecha.split('-').reverse().join('/') : ': sin fecha todavía') + (d.estado ? ' · ' + d.estado : '') }]);
    return { exito: true, sesion: n, columnas: columnas, avisos: avisos,
      mensaje: 'Se creó la ' + ses + ' de ' + f.clave + ' en ' + d.pl + '.' + (columnas ? ' La lista de asistencia ya tiene sus columnas.' : '') + (avisos.length ? ' ' + avisos.join(' ') : '') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ═════════════════════════════ BRIGADISTAS QUE FALTAN EN LAS LISTAS ═════════════════════════════
// La pestaña Indicador. cuenta brigadistas por planta y empresa; las listas de la app pueden tener menos.
// getBrigadistasFaltantes busca en TODAS las pestañas (también las ocultas) del 1.0, el 2.0 y el libro nuevo las
// personas con cédula y nombre que no están en las listas, para revisarlas y traerlas con importarBrigadistas.

function getBrigadistasFaltantes(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const F = sigbeFuentes_();
  const h = sigbeLeerHolcim_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM));
  const inh = sigbeLeerInhouse_(sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE));
  const ya = {};
  h.personas.forEach(p => { ya[String(p.cedula).replace(/\D/g, '')] = true; });
  inh.forEach(p => { ya[String(p.c).replace(/\D/g, '')] = true; });
  const libros = [];
  // El 1.0 y el 2.0 originales (también después del corte: sus pestañas ocultas no pasaron al libro nuevo);
  // el libro nuevo solo después del corte (antes es una copia de ellos)
  const cfg = configOrigen_();
  [F.v1 || sigbeAbrir_(cfg.modo === 'configurado' ? cfg.id : ''), F.v2 || sigbeAbrir_(idDestino_()), F.corte ? F.libro : null]
    .forEach(ss => { if (ss && !libros.some(x => x.getId() === ss.getId())) libros.push(ss); });
  const propias = [SIGBE_HOJA_BITACORA, SIGBE_HOJA_INGRESOS, SIGBE_HOJA_RESTRICCIONES, SIGBE_HOJA_EVIDENCIAS].map(sigbeNorm_);
  const candidatos = {}, fuentes = [];
  libros.forEach(ss => {
    ss.getSheets().forEach(sh => {
      const nombre = sh.getName();
      if (propias.indexOf(sigbeNorm_(nombre)) !== -1 || /^Respaldo /i.test(nombre)) return;
      const esLista = (ss.getId() === F.asistencia.getId() && sh.getName() === h.hoja.getName()) || (ss.getId() === F.datos.getId() && sigbeNorm_(nombre).indexOf(sigbeNorm_(SIGBE_HOJA_INHOUSE)) === 0);
      if (esLista) return;
      const nf = Math.min(sh.getLastRow(), 3000), nc = Math.min(sh.getLastColumn(), 60);
      if (nf < 2 || nc < 2) return;
      const v = sh.getRange(1, 1, nf, nc).getValues();
      const r0 = v.slice(0, 10).findIndex(f => f.some(x => sigbeNorm_(x).indexOf('CEDULA') === 0) && f.some(x => /^NOMBRE/.test(sigbeNorm_(x))));
      if (r0 === -1) return;
      const enc = v[r0].map(sigbeNorm_), col = re => enc.findIndex(x => re.test(x));
      const cC = col(/^CEDULA/), cN = col(/^NOMBRE/), cP = col(/^PLANTA|^SEDE/), cE = col(/^EMPRESA|^CONTRATISTA/), cS = col(/^ESTADO/);
      let n = 0;
      const fuente = ss.getName() + ' › ' + nombre + (sh.isSheetHidden() ? ' (oculta)' : ''); // una llamada por hoja, no por persona
      for (let r = r0 + 1; r < v.length; r++) {
        const ced = String(v[r][cC]).replace(/\D/g, ''), nom = String(v[r][cN] || '').replace(/\s+/g, ' ').trim();
        if (ced.length < 5 || ced.length > 12 || !nom || ya[ced]) continue;
        n++;
        const x = candidatos[ced] || (candidatos[ced] = { cedula: ced, nombre: nom.toUpperCase(), planta: '', empresa: '', estado: '', fuentes: [] });
        if (!x.planta && cP >= 0) x.planta = String(v[r][cP] || '').trim();
        if (!x.empresa && cE >= 0) x.empresa = String(v[r][cE] || '').trim().toUpperCase();
        if (!x.estado && cS >= 0) x.estado = String(v[r][cS] || '').trim();
        if (x.fuentes.indexOf(fuente) === -1) x.fuentes.push(fuente);
      }
      if (n) fuentes.push({ fuente: fuente, n: n,
        evacuadores: /EVACUADOR/.test(sigbeNorm_(nombre)), contacto: /CONTACTO/.test(sigbeNorm_(nombre)) });
    });
  });
  const lista = Object.keys(candidatos).map(k => candidatos[k]);
  lista.forEach(x => { x.sede = x.planta ? sigbeSede_(x.planta) : ''; x.desvinculado = /desvinculado|retirado|inactivo/i.test(x.estado); });
  return {
    candidatos: lista.sort((a, b) => a.sede.localeCompare(b.sede, 'es') || a.nombre.localeCompare(b.nombre, 'es')),
    fuentes: fuentes,
    plantasHolcim: sigbeUnicos_(h.personas.map(p => p.planta)),
    plantasInhouse: sigbeUnicos_(inh.map(p => p.p)),
  };
}

/** Trae a las listas las personas elegidas. lista: [{ tipo, planta, nombre, cedula, empresa }] */
function importarBrigadistas(token, lista) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const inicio = Date.now();
  const resultados = (lista || []).slice(0, 200).map(d => {
    if (Date.now() - inicio > 4.5 * 60 * 1000) return { cedula: d.cedula, nombre: d.nombre, exito: false, mensaje: 'No alcanzó el tiempo: vuelve a abrir "Traer faltantes" para traer el resto.' };
    const r = registrarBrigadistaNuevo(token, { tipo: d.tipo === 'INHOUSE' ? 'INHOUSE' : 'HOLCIM', planta: d.planta, nombre: d.nombre, cedula: d.cedula,
      contratista: d.tipo === 'INHOUSE' ? d.empresa : '', empresa: d.tipo === 'INHOUSE' ? '' : d.empresa, estado: 'Activo', fechaIngreso: '' });
    return { cedula: d.cedula, nombre: d.nombre, exito: r.exito, mensaje: r.mensaje };
  });
  const ok = resultados.filter(r => r.exito).length;
  return { exito: true, resultados: resultados, mensaje: ok + ' de ' + resultados.length + ' brigadista(s) agregado(s) a las listas.' };
}

// ═════════════════════════════ BRIGADISTAS POR FILA DEL INDICADOR ═════════════════════════════
// La cobertura cuenta los brigadistas de las LISTAS DE LA APP (lista de asistencia Holcim y contratistas registrados);
// de la pestaña Indicador. solo se toma el personal de cada planta y empresa para la meta del 20 %.
// Cada persona activa va a una fila del Indicador: Holcim → la fila "Holcim…" de su planta; contratistas → la fila de su
// empresa. Devuelve las personas que no encajan en ninguna fila (p. ej. una empresa que el Indicador no tiene).

function sigbeAsignarListas_(filas, holcim, inhouse) {
  filas.forEach(f => { f.lis = 0; f.nom = []; });
  const clave = x => sigbeNorm_(x).replace(/[^A-Z0-9 ]/g, ' ').replace(/\b(SAS|S A S|LTDA|SA|S A)\b/g, '').replace(/\s+/g, ' ').trim();
  // "INVERSIONES MONDOÑEDO" = "Inv. Mondoñedo"; "SICME LTDA" = "Sicme"; "RIORION" = "Riorión"
  const empresaIgual = (a, b) => {
    const x = clave(a), y = clave(b);
    if (!x || !y) return false;
    if (x === y || x.indexOf(y) === 0 || y.indexOf(x) === 0) return true;
    const px = x.split(' '), py = y.split(' ');
    const pal = (u, w) => u.length >= 3 && w.length >= 3 && (u.indexOf(w) === 0 || w.indexOf(u) === 0);
    return pal(px[0], py[0]) && (px.length === 1 || py.length === 1 || pal(px[1] || '', py[1] || ''));
  };
  // Planta del Indicador para una planta de las listas: la única de la sede o la que corresponde a su línea
  const plantaDe = (plantaLista, sede) => {
    const ps = sigbeUnicos_(filas.filter(f => f.sede === sede).map(f => f.p));
    if (ps.length <= 1) return ps[0] || '';
    const n = sigbeNorm_(plantaLista);
    const por = (re, nombre) => re.test(n) ? ps.find(p => sigbeNorm_(p).indexOf(nombre) !== -1) : null;
    return por(/^GEO/, 'GEOCYCLE') || por(/^CEM/, 'CEMENTO') || por(/^RMX/, 'RMX') || ps[0];
  };
  const sinFila = [];
  const asignar = (nombre, plantaLista, empresa, esHolcim) => {
    const sede = sigbeSede_(plantaLista), pl = plantaDe(plantaLista, sede);
    const candidatas = filas.filter(f => f.sede === sede);
    // Geocycle, Transcem y Fundación van a su fila del Indicador; si su sede no la tiene, a la de esa empresa en otra sede
    // (p. ej. alguien de Transcem que está en la lista de una planta RMX cuenta para «Transcem»)
    const propia = sigbeEmpresaPropia_(empresa), deEmpresa = f => sigbeEmpresaPropia_(f.emp) === propia;
    const fila = propia && propia !== 'HOLCIM' ? (candidatas.filter(f => f.p === pl).find(deEmpresa) || candidatas.find(deEmpresa) || filas.find(deEmpresa))
      : esHolcim ? (candidatas.filter(f => f.p === pl).find(f => /HOLCIM|GEOCYCLE/.test(sigbeNorm_(f.emp))) || candidatas.find(f => /HOLCIM/.test(sigbeNorm_(f.emp))))
      : (candidatas.filter(f => f.p === pl).find(f => empresaIgual(f.emp, empresa)) || candidatas.find(f => empresaIgual(f.emp, empresa)));
    if (fila) { fila.lis++; fila.nom.push(nombre); } else sinFila.push({ sede: sede, planta: plantaLista, empresa: empresa || 'HOLCIM', nombre: nombre });
  };
  holcim.filter(p => !/desvinculado/i.test(p.estado)).forEach(p => asignar(p.nombre, p.planta, p.empresa, !p.empresa || sigbeEmpresaPropia_(p.empresa) === 'HOLCIM'));
  inhouse.filter(p => !/desvinculado/i.test(p.e)).forEach(p => asignar(p.n, p.p, p.k, false));
  return sinFila;
}

// ═════════════════════════════ AVISOS POR CORREO ═════════════════════════════
// Cuando alguien crea un módulo o una sesión, pone o cambia una fecha o un estado, o toma asistencia, les llega un correo
// a los usuarios con correo y avisos activos de esa sede (Holcim, Ambipar y el gestor), menos a quien hizo el cambio.
// Usuarios sin sedes = todas. Se envía con la cuenta que ejecuta la app (MailApp): un correo por persona y cambio.

function sigbeCorreoDisponible_() {
  try { return MailApp.getRemainingDailyQuota() > 0; } catch (e) { return false; }
}

// ═════════════════════ CORREOS DE GRUPO (4.26) ═════════════════════
// Cada aviso sale en UN SOLO correo para todos los que deben enterarse, juntos y a la vista: en «Para» Holcim y Ambipar
// de la sede y los gestores (usuarios sin sedes = todas); en «CC» los de «Siempre con copia a». Cada fila dice sede,
// planta, módulo, sesión y fecha. Solo los correos de clave (acceso, cambio de clave) siguen siendo uno por persona.

function sigbePerfilesConCorreo_() {
  const principal = prop_('SIGBE_USUARIO');
  return [sigbePerfil_(principal)].concat(Object.keys(sigbeUsuarios_()).filter(u => u !== principal).map(sigbePerfil_)).filter(d => d && d.correo);
}

/** «Ana Pérez (Holcim)» */
function sigbeQuien_(d) {
  return (d.nombre || d.usuario) + ' (' + (d.rol === 'proveedor' ? d.org || 'Ambipar' : d.rol === 'gestor' ? 'Gestor' : 'Holcim') + ')';
}

/** Para y CC sin direcciones repetidas (si no hay nadie en «Para», los de copia pasan a «Para»). */
function sigbeGrupoLista_(para, cc) {
  const vistos = {};
  const nuevo = d => { const c = String((d && d.correo) || '').trim().toLowerCase(); if (!/@/.test(c) || vistos[c]) return false; vistos[c] = true; return true; };
  let p = (para || []).filter(nuevo), c = (cc || []).filter(nuevo);
  if (!p.length) { p = c; c = []; }
  return { para: p, cc: c, to: p.map(d => d.correo).join(','), ccTxt: c.map(d => d.correo).join(','), n: p.length + c.length, nombres: p.concat(c).map(sigbeQuien_).join(', ') };
}

/** Los de «Siempre con copia a» (perfiles con correo). */
function sigbeCopia_(todos) {
  todos = todos || sigbePerfilesConCorreo_();
  return sigbeJson_(prop_('SIGBE_ALERTAS_COPIA'), []).map(u => todos.find(d => d.usuario === u)).filter(Boolean);
}

/**
 * A quiénes va un correo de grupo. sedes: las del aviso (vacío o con '' = todas). op: { excluir: [usuarios], mas: [perfiles] }.
 * En «Para»: los usuarios con correo y avisos activos de esas sedes (más op.mas); en «CC»: los de copia.
 */
function sigbeGrupoCorreo_(sedes, op) {
  op = op || {};
  sedes = (sedes || []).map(String);
  const todas = !sedes.length || sedes.indexOf('') !== -1, todos = sigbePerfilesConCorreo_(), fuera = (op.excluir || []).map(String);
  const deSede = d => todas || !d.sedes.length || d.sedes.some(x => sedes.indexOf(x) !== -1);
  const g = sigbeGrupoLista_(todos.filter(d => d.avisos && deSede(d) && fuera.indexOf(d.usuario) === -1).concat(op.mas || []), sigbeCopia_(todos));
  g.todos = todos;
  return g;
}

/** Quién responde por una sede: «Holcim: Ana · Ambipar: Coordinación» (o «nadie con correo»). */
function sigbeResponsables_(todos, sede) {
  const de = rol => todos.filter(d => d.avisos && (rol === 'proveedor' ? d.rol === 'proveedor' : d.rol !== 'proveedor') && d.sedes.indexOf(sede) !== -1).map(d => d.nombre || d.usuario);
  const todasSedes = rol => todos.filter(d => d.avisos && d.rol === rol && !d.sedes.length).map(d => d.nombre || d.usuario);
  const h = de('holcim'), a = de('proveedor').concat(todasSedes('proveedor'));
  return { h: h, a: a, texto: 'Holcim: ' + (h.length ? h.join(', ') : 'nadie con correo en esta sede') + ' · Ambipar: ' + (a.length ? a.join(', ') : 'nadie con correo') };
}

function sigbeEscHtml_(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

/**
 * Un correo claro: franja con el título, una frase, tablas cortas y un botón. Devuelve { html, texto }.
 * o: { titulo, intro, bloques: [{ titulo, nota, cab: [...], filas: [[celda]], lista: [...] }], url, boton, grupo, pie }
 * Una celda puede ser texto o { html, txt }.
 */
function sigbeCorreoHtml_(o) {
  const e = sigbeEscHtml_;
  const td = 'padding:8px 10px;border-bottom:1px solid #e5e9f0;font-size:14px;line-height:1.4;vertical-align:top;text-align:left';
  const celda = v => (v && typeof v === 'object' ? v.html : e(v));
  const bloques = (o.bloques || []).map(b => {
    let h = b.titulo ? '<h2 style="font-size:16px;margin:24px 0 4px;color:#0b2e59">' + e(b.titulo) + '</h2>' : '';
    if (b.nota) h += '<p style="margin:0 0 8px;color:#4b5563;font-size:14px;line-height:1.45">' + e(b.nota) + '</p>';
    if (b.filas && b.filas.length) h += '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%;margin:4px 0">' +
      (b.cab ? '<tr>' + b.cab.map(c => '<th style="' + td + ';background:#f1f5f9;color:#334155;font-size:12px;font-weight:700">' + e(c) + '</th>').join('') + '</tr>' : '') +
      b.filas.map(f => '<tr>' + f.map((v, k) => '<td style="' + td + (k === 0 ? ';white-space:nowrap;font-weight:600' : (b.nowrap || []).indexOf(k) !== -1 ? ';white-space:nowrap' : '') + '">' + celda(v) + '</td>').join('') + '</tr>').join('') + '</table>';
    if (b.lista && b.lista.length) h += '<ul style="margin:4px 0 0 18px;padding:0;font-size:14px;line-height:1.5">' + b.lista.map(l => '<li>' + e(l) + '</li>').join('') + '</ul>';
    return h;
  }).join('');
  const html = '<div style="font-family:Segoe UI,Roboto,Helvetica,Arial,sans-serif;color:#1f2937;max-width:820px;margin:0 auto">' +
    '<div style="background:#0b3d91;color:#ffffff;padding:16px 20px;border-radius:10px 10px 0 0">' +
    '<div style="font-size:12px;letter-spacing:.08em;text-transform:uppercase">SIGBE · Brigada de emergencias</div>' +
    '<div style="font-size:20px;font-weight:700;margin-top:4px;line-height:1.3">' + e(o.titulo) + '</div></div>' +
    '<div style="border:1px solid #dbe2ea;border-top:0;border-radius:0 0 10px 10px;padding:18px 20px">' +
    (o.intro ? '<p style="margin:0 0 4px;font-size:15px;line-height:1.5">' + e(o.intro) + '</p>' : '') + bloques +
    (o.url ? '<p style="margin:24px 0 4px"><a href="' + e(o.url) + '" style="display:inline-block;background:#0b5ed7;color:#ffffff;text-decoration:none;font-weight:600;padding:10px 18px;border-radius:6px">' + e(o.boton || 'Abrir SIGBE') + '</a></p>' : '') +
    '<p style="margin:22px 0 0;padding-top:12px;border-top:1px solid #e5e9f0;color:#5b6472;font-size:12px;line-height:1.5">' +
    (o.grupo ? 'Les llegó a todos juntos: ' + e(o.grupo) + '. ' : '') + e(o.pie || '') + '</p></div></div>';
  const plano = v => (v && typeof v === 'object' ? v.txt : v);
  const lineas = [o.titulo, '', o.intro || ''];
  (o.bloques || []).forEach(b => {
    lineas.push('', String(b.titulo || '').toUpperCase());
    if (b.nota) lineas.push(b.nota);
    (b.filas || []).forEach(f => lineas.push('- ' + f.map(plano).filter(v => v !== '' && v !== null && v !== undefined).join(' · ')));
    (b.lista || []).forEach(l => lineas.push('- ' + l));
  });
  if (o.url) lineas.push('', (o.boton || 'Abrir SIGBE') + ': ' + o.url);
  if (o.grupo) lineas.push('', 'Les llegó a todos juntos: ' + o.grupo + '.');
  return { html: html, texto: lineas.join('\n') };
}

/** Envía un correo de grupo. Devuelve cuántas direcciones; lanza error si no hay cupo. */
function sigbeEnviarGrupo_(g, asunto, cuerpo, adjuntos) {
  if (!g.n) return 0;
  let cupo = 0; try { cupo = MailApp.getRemainingDailyQuota(); } catch (e) { cupo = 0; }
  if (cupo < g.n) throw new Error('hoy quedan ' + cupo + ' envíos de correo en la cuenta de la app y este correo necesita ' + g.n);
  const m = { to: g.to, name: 'SIGBE', subject: asunto, body: cuerpo.texto, htmlBody: cuerpo.html };
  if (g.ccTxt) m.cc = g.ccTxt;
  if (adjuntos && adjuntos.length) m.attachments = adjuntos;
  MailApp.sendEmail(m);
  return g.n;
}

function sigbeUrlApp_() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } }

/** eventos: [{ sede: 'Teleport' (o '' = todas las sedes), texto }] */
function sigbeNotificar_(autor, asunto, eventos) {
  if (!eventos || !eventos.length) return 0;
  // No se envía en el momento (tarda y gasta el cupo): se junta y sale un solo resumen por persona unos minutos después
  try {
    const props = propsFrescas_(); // la cola la pueden cambiar otras ejecuciones
    const cola = sigbeJson_(props.getProperty('SIGBE_AVISOS_COLA'), []);
    cola.push({ a: autor, s: asunto, t: Date.now(), e: eventos.slice(0, 60).map(ev => Object.assign({}, ev, { det: (ev.det || []).map(t => String(t).slice(0, 700)) })) });
    const txt = JSON.stringify(cola);
    if (txt.length > 8000) { props.deleteProperty('SIGBE_AVISOS_COLA'); return sigbeEnviarAvisos_(cola); } // muy grande para guardarla: sale ya
    props.setProperty('SIGBE_AVISOS_COLA', txt);
    const prog = Number(props.getProperty('SIGBE_AVISOS_PROG')) || 0;
    if (Date.now() - prog > SIGBE_MINUTOS_AVISOS * 60 * 1000 + 120000) {
      ScriptApp.newTrigger('sigbeAvisosPendientes').timeBased().after(SIGBE_MINUTOS_AVISOS * 60 * 1000).create();
      props.setProperty('SIGBE_AVISOS_PROG', String(Date.now()));
    }
    return 0;
  } catch (e) {
    console.log('Cola de avisos: ' + e.message + ' (se envía ya)');
    return sigbeEnviarAvisos_([{ a: autor, s: asunto, t: Date.now(), e: eventos }]);
  }
}

/** Tarea programada: envía lo que haya en la cola de avisos (también la llama la tarea de cada hora). */
function sigbeAvisosPendientes(e) {
  lnTareaODueno_(e);
  return sigbeEnviarCola_();
}

function sigbeEnviarCola_() {
  try {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sigbeAvisosPendientes').forEach(t => ScriptApp.deleteTrigger(t));
  } catch (e) { /* sin permiso de tareas */ }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { props_().deleteProperty('SIGBE_AVISOS_PROG'); return 0; } // el próximo aviso programa otra tarea
  let cola;
  try {
    const props = propsFrescas_();
    cola = sigbeJson_(props.getProperty('SIGBE_AVISOS_COLA'), []);
    props.deleteProperty('SIGBE_AVISOS_COLA');
    props.deleteProperty('SIGBE_AVISOS_PROG');
  } finally { lock.releaseLock(); }
  return cola.length ? sigbeEnviarAvisos_(cola) : 0;
}

/** Los cambios de la cola en UN correo para todos los de esas sedes (y los de copia), con sede, planta y detalle. */
function sigbeEnviarAvisos_(cola) {
  const autores = [];
  cola.forEach(x => { if (autores.indexOf(x.a) === -1) autores.push(x.a); });
  let g = null;
  try {
    const eventos = [];
    cola.forEach(x => (x.e || []).forEach(ev => eventos.push({ x: x, ev: ev })));
    if (!eventos.length) return 0;
    const sedes = [];
    eventos.forEach(o => { const sd = o.ev.sede || ''; if (sedes.indexOf(sd) === -1) sedes.push(sd); });
    g = sigbeGrupoCorreo_(sedes);
    if (!g.n) return 0;
    const zona = Session.getScriptTimeZone(), hora = t => Utilities.formatDate(new Date(t), zona, 'dd/MM HH:mm');
    const conSede = sedes.filter(Boolean).sort((a, b) => a.localeCompare(b, 'es'));
    const bloques = conSede.concat(sedes.indexOf('') !== -1 ? [''] : []).map(sd => ({
      titulo: sd ? 'Sede ' + sd : 'Todas las sedes',
      cab: ['Cuándo', 'Planta', 'Qué pasó', 'Quién'], nowrap: [1],
      filas: eventos.filter(o => (o.ev.sede || '') === sd).slice(0, 80).map(o => [hora(o.x.t), o.ev.pl || (sd ? '—' : 'Todas'),
        { html: '<b>' + sigbeEscHtml_(o.ev.texto) + '</b>' + (o.ev.det && o.ev.det.length ? '<div style="color:#4b5563;font-size:13px;margin-top:3px">' + o.ev.det.map(sigbeEscHtml_).join('<br>') + '</div>' : ''),
          txt: o.ev.texto + (o.ev.det && o.ev.det.length ? ' (' + o.ev.det.join('; ') + ')' : '') },
        (p => (p ? sigbeQuien_(p) : o.x.a))(sigbePerfil_(o.x.a))]),
    }));
    const asuntos = [];
    cola.forEach(x => { if (asuntos.indexOf(x.s) === -1) asuntos.push(x.s); });
    const titulo = (asuntos.length === 1 ? asuntos[0] : eventos.length + ' cambios en SIGBE') + (conSede.length && conSede.length <= 3 && !(asuntos.length === 1 && conSede.length === 1 && asuntos[0].indexOf(conSede[0]) !== -1) ? ' · ' + conSede.join(', ') : '');
    const cuerpo = sigbeCorreoHtml_({ titulo: titulo, intro: eventos.length === 1 ? 'Esto cambió en SIGBE:' : 'Estos son los cambios de los últimos minutos en SIGBE:', bloques: bloques, url: sigbeUrlApp_(),
      grupo: g.nombres, pie: 'Llega a los usuarios con correo y avisos activos de la sede (Holcim, Ambipar y gestores) y a los de «Siempre con copia a».' });
    sigbeEnviarGrupo_(g, 'SIGBE · ' + titulo, cuerpo);
  } catch (e) {
    console.log('Avisos por correo: ' + e.message);
    sigbeBitacora_(autores[0] || 'SIGBE', [['Aviso por correo', '', '', '', '', cola.length + ' aviso(s)', '', 'No se pudo enviar: ' + e.message]]);
    return 0;
  }
  sigbeBitacora_(autores.length === 1 ? autores[0] : 'SIGBE', [['Aviso por correo', '', '', '', '', cola.map(x => x.s).filter((v, i, a) => a.indexOf(v) === i).slice(0, 5).join('; '), '', '1 correo a ' + g.n + ' persona(s)']]);
  return 1;
}

// ═════════════════════════════ ALERTAS DE PENDIENTES DEL CRONOGRAMA (solo los gestores) ═════════════════════════════
// Un botón en el Cronograma avisa por correo lo que falta en cada sesión, a quien le toca hacerlo:
//   · sin Fecha Holcim → a los usuarios de Holcim de esa sede;
//   · sin Fecha Ambipar → solo a Ambipar;
//   · las dos fechas distintas → a los dos.
// Sale UN SOLO correo para todos: en «Para» los de Holcim y Ambipar a quienes les toca algo y en «CC» los que el gestor
// eligió (SIGBE_ALERTAS_COPIA). Cada grupo del correo dice a quién le toca. Solo sale cuando el gestor pulsa el botón;
// queda en el historial.

const SIGBE_TIPOS_ALERTA = {
  holcim: ['Falta la Fecha Holcim', 'Pon la fecha de la sesión en el Cronograma de SIGBE (Fecha Holcim).'],
  ambipar: ['Falta la Fecha Ambipar', 'Confirma la sesión poniendo la Fecha Ambipar en el Cronograma de SIGBE.'],
  discordancia: ['La Fecha Holcim y la Fecha Ambipar no coinciden', 'Pónganse de acuerdo y corrijan la que corresponda en el Cronograma de SIGBE.'],
};

/** El mes que se mira (yyyy-MM): el que se pidió o, si no, el mes en curso. */
function sigbeMesAlertas_(mes) {
  const m = String(mes || '').match(/^(\d{4})-(\d{2})/);
  return m ? m[1] + '-' + m[2] : sigbeHoy_().slice(0, 7);
}

/**
 * Sesiones de ese mes (yyyy-MM) con algo pendiente, leídas del cronograma en este momento: las que tienen fecha en ese
 * mes y las que no tienen fecha y están en la fila de ese mes. No cuentan las que no aplican ni las realizadas o canceladas.
 */
function sigbePendientesCrono_(mes) {
  const F = sigbeFuentes_();
  const lista = sigbeListaCrono_(sigbeLeerCronograma_(sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA)));
  const nMes = Number(mes.slice(5, 7)), mismoAnio = mes.slice(0, 4) === sigbeHoy_().slice(0, 4);
  const orden = { holcim: 0, ambipar: 1, discordancia: 2 };
  return lista.map(x => {
    if (x.na || /REALIZ|CANCEL/.test(sigbeNorm_(x.e))) return null;
    if (x.i ? x.i.slice(0, 7) !== mes : !(mismoAnio && SIGBE_MESES.indexOf(sigbeNorm_(x.mes)) + 1 === nMes)) return null;
    const amb = /^\d{4}-\d{2}-\d{2}$/.test(x.amb) ? x.amb : sigbeIso_(x.amb);
    const tipo = !x.i ? 'holcim' : !amb ? 'ambipar' : amb !== x.i ? 'discordancia' : '';
    return tipo ? { id: [tipo, x.sede, x.pl, x.ses, x.cl, x.ent].join('|'), tipo: tipo, sede: x.sede, pl: x.pl, ses: x.ses, mes: x.mes, ent: x.ent, cl: x.cl, f: x.f, i: x.i, amb: x.amb, e: x.e } : null;
  }).filter(Boolean).sort((a, b) => orden[a.tipo] - orden[b.tipo] || a.sede.localeCompare(b.sede) || (a.i || '9').localeCompare(b.i || '9') || a.pl.localeCompare(b.pl));
}

/** Quién recibe qué: { items, envios: [{ d: perfil, items }], huerfanos, copia: [perfil], todos } (sin quien envía). quitar: ids de pendientes que no van. */
function sigbePlanAlertas_(yo, mes, tipos, quitar) {
  const sin = Array.isArray(quitar) ? quitar.map(String) : [];
  const items = sigbePendientesCrono_(mes).filter(x => tipos.indexOf(x.tipo) !== -1 && sin.indexOf(x.id) === -1);
  const principal = prop_('SIGBE_USUARIO');
  const todos = [sigbePerfil_(principal)].concat(Object.keys(sigbeUsuarios_()).filter(u => u !== principal).map(sigbePerfil_)).filter(d => d && d.correo);
  const yoP = todos.find(d => d.usuario === yo), mio = String((yoP && yoP.correo) || '').toLowerCase();
  const copia = sigbeJson_(prop_('SIGBE_ALERTAS_COPIA'), []).map(u => todos.find(d => d.usuario === u)).filter(Boolean);
  const reciben = todos.filter(d => d.avisos && d.usuario !== yo && String(d.correo).toLowerCase() !== mio);
  const lado = { holcim: reciben.filter(d => d.rol !== 'proveedor'), ambipar: reciben.filter(d => d.rol === 'proveedor') };
  const deSede = (d, x) => !d.sedes.length || d.sedes.indexOf(x.sede) !== -1;
  const lados = x => (x.tipo === 'discordancia' ? ['holcim', 'ambipar'] : [x.tipo]);
  const envios = [];
  ['holcim', 'ambipar'].forEach(l => lado[l].forEach(d => {
    const suyos = items.filter(x => lados(x).indexOf(l) !== -1 && deSede(d, x));
    if (suyos.length) envios.push({ d: d, lado: l, items: suyos });
  }));
  envios.forEach(e => e.items.forEach(x => { (x.para = x.para || []).push(e.d.usuario); })); // a quién le llega cada pendiente
  // Lo que no le llega a nadie de su lado (una sede sin usuarios de Holcim con correo, o sin nadie de Ambipar): a los de copia
  const huerfanos = items.filter(x => lados(x).some(l => !lado[l].some(d => deSede(d, x))));
  huerfanos.forEach(x => { x.h = true; });
  return { items: items, envios: envios, huerfanos: huerfanos, copia: copia, todos: todos };
}

function sigbeContarAlertas_(items) {
  const n = { holcim: 0, ambipar: 0, discordancia: 0 };
  items.forEach(x => { n[x.tipo]++; });
  return n;
}

function sigbeTiposAlerta_(tipos) {
  const t = (Array.isArray(tipos) ? tipos : []).filter(x => SIGBE_TIPOS_ALERTA[x]);
  return t.length ? t : Object.keys(SIGBE_TIPOS_ALERTA);
}

/** Lo que se enviaría (sin enviar nada): para revisar antes. Solo los gestores. */
function getAlertasPendientes(token, mes, tipos) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo || !yo.admin) throw new Error('Solo un gestor envía las alertas de pendientes.');
  mes = sigbeMesAlertas_(mes);
  const plan = sigbePlanAlertas_(yo.usuario, mes, sigbeTiposAlerta_(tipos));
  const persona = d => ({ usuario: d.usuario, nombre: d.nombre, correo: d.correo, org: d.rol === 'proveedor' ? d.org || 'Ambipar' : 'Holcim', sedes: d.sedes });
  let cupo = -1;
  try { cupo = MailApp.getRemainingDailyQuota(); } catch (e) { /* sin permiso de correo */ }
  return {
    mes: mes, items: plan.items, huerfanos: plan.huerfanos.length,
    envios: plan.envios.map(e => Object.assign(persona(e.d), { lado: e.lado, n: sigbeContarAlertas_(e.items) })),
    copia: plan.copia.map(persona), candidatos: plan.todos.filter(d => d.rol !== 'proveedor').map(persona),
    cupo: cupo, ultimo: prop_('SIGBE_ALERTAS_ULTIMO') || '', recordatorio: sigbeEstadoRecordatorio_(),
    yo: { correo: yo.correo || '', avisos: !!yo.avisos, copia: plan.copia.some(c => c.usuario === yo.usuario) },
  };
}

/** Quiénes van siempre con copia (usuarios con correo). Solo los gestores. */
function guardarCopiaAlertas(token, usuarios) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo || !yo.admin) return { exito: false, mensaje: 'Solo un gestor elige quién va con copia.' };
  const validos = (Array.isArray(usuarios) ? usuarios : []).map(String).filter(u => { const p = sigbePerfil_(u); return p && p.correo; });
  props_().setProperty('SIGBE_ALERTAS_COPIA', JSON.stringify(validos.slice(0, 10)));
  return { exito: true, mensaje: validos.length ? 'Con copia a ' + validos.length + ' persona(s).' : 'Sin copia.' };
}

/**
 * Envía las alertas en UN SOLO correo: en «Para» los de Holcim y Ambipar a quienes les toca algo (menos los que el gestor
 * desmarcó) y en «CC» los de copia. Solo los gestores. quitar: ids de los pendientes que no van (los que desmarcó).
 */
function enviarAlertasPendientes(token, mes, tipos, excluir, quitar) {
  try {
    const yo = sigbePerfil_(sigbeExigirSesion_(token));
    if (!yo || !yo.admin) return { exito: false, mensaje: 'Solo un gestor envía las alertas de pendientes.' };
    mes = sigbeMesAlertas_(mes);
    const plan = sigbePlanAlertas_(yo.usuario, mes, sigbeTiposAlerta_(tipos), quitar);
    if (!plan.items.length) return { exito: false, mensaje: 'No quedó ningún pendiente marcado para enviar.' };
    const fuera = Array.isArray(excluir) ? excluir.map(String) : [];
    const g = sigbeGrupoLista_(plan.envios.filter(e => fuera.indexOf(e.d.usuario) === -1).map(e => e.d), plan.copia);
    if (!g.n) return { exito: true, enviados: 0, mensaje: 'Hay pendientes, pero nadie con correo para avisarles (elige quién va con copia).' };
    const m = sigbeCorreoAlerta_(plan, yo, mes, g);
    sigbeEnviarGrupo_(g, m.asunto, m);
    const n = sigbeContarAlertas_(plan.items);
    const fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const resumen = n.holcim + ' sin Fecha Holcim · ' + n.ambipar + ' sin Fecha Ambipar · ' + n.discordancia + ' con fechas distintas (' + SIGBE_MESES[Number(mes.slice(5, 7)) - 1].toLowerCase() + ' de ' + mes.slice(0, 4) + ')';
    props_().setProperty('SIGBE_ALERTAS_ULTIMO', fecha + ' · 1 correo a ' + g.n + ' persona(s) · ' + resumen);
    sigbeBitacora_(yo.usuario, [['Alertas de pendientes', SIGBE_HOJA_CRONOGRAMA, '', '', '', resumen, '', '1 correo a ' + g.n + ' persona(s): ' + g.nombres]]);
    return { exito: true, enviados: 1, mensaje: 'Se envió 1 correo a ' + g.n + ' persona(s), todas juntas: ' + resumen + '.', ultimo: prop_('SIGBE_ALERTAS_ULTIMO') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

/** Asunto, texto y HTML del correo de alertas: un grupo por tipo de pendiente, cada uno dice a quién le toca. */
function sigbeCorreoAlerta_(plan, yo, mes, g) {
  const nombreMes = SIGBE_MESES[Number(mes.slice(5, 7)) - 1].toLowerCase() + ' de ' + mes.slice(0, 4);
  const toca = { holcim: 'Le toca a Holcim', ambipar: 'Le toca a Ambipar', discordancia: 'Les toca a Holcim y Ambipar' };
  const bloques = Object.keys(SIGBE_TIPOS_ALERTA).map(t => ({ t: t, l: plan.items.filter(x => x.tipo === t) })).filter(b => b.l.length).map(b => {
    const huerf = b.l.filter(x => x.h).length;
    return {
      titulo: SIGBE_TIPOS_ALERTA[b.t][0] + ' (' + b.l.length + ')',
      nota: toca[b.t] + '. ' + SIGBE_TIPOS_ALERTA[b.t][1] + (huerf ? ' Ojo: ' + huerf + ' no tienen a nadie de ese lado con correo en su sede.' : ''),
      cab: ['Sede', 'Planta y sesión', 'Tema', 'Fecha Holcim', 'Fecha Ambipar', 'Estado'], nowrap: [3, 4],
      filas: b.l.slice(0, 150).map(x => [x.sede, x.pl + ' · ' + x.ses, (x.cl ? x.cl + ' · ' : '') + x.ent, x.f || (x.mes ? 'Sin fecha (' + x.mes + ')' : 'Sin fecha'), x.amb || '—', x.e || '—']),
    };
  });
  const c = sigbeCorreoHtml_({ titulo: 'Pendientes del cronograma · ' + nombreMes, intro: 'Estas sesiones necesitan atención en el Cronograma de SIGBE. Cada grupo dice a quién le toca.',
    bloques: bloques, url: sigbeUrlApp_(), boton: 'Abrir el Cronograma en SIGBE', grupo: g.nombres, pie: 'Lo envió ' + (yo.nombre || yo.usuario) + ' desde SIGBE.' });
  c.asunto = 'SIGBE · Pendientes del cronograma de ' + nombreMes + ' (' + plan.items.length + ')';
  return c;
}

// ═════════════════════ RECORDATORIO AUTOMÁTICO: REGISTRAR LA ASISTENCIA (los 5 días siguientes a cada sesión) ═════════════════════
// Cada día a las 7 a. m. (activador diario, solo si un gestor lo encendió en Cronograma → Alertas de pendientes) se buscan
// las sesiones que fueron hace 1 a 5 días, aplican a la planta y no tienen ninguna asistencia registrada. Sale UN SOLO
// correo para todos (el coordinador de planta —Holcim de esa sede—, Ambipar y los gestores en «Para», los de «Siempre con
// copia a» en «CC»), con la sede, la planta, quién responde y, en cada sesión, su enlace directo para tomar la asistencia
// (abre SIGBE en esa lista: ?ir=asistencia&sede=…&ses=…&pl=…). Apenas alguien registra la asistencia, esa sesión sale.
const SIGBE_RECORD_DIAS = 5, SIGBE_RECORD_HORA = 7;

function sigbeIsoMas_(iso, dias) { const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + dias); return d.toISOString().slice(0, 10); }

/** Sesiones de hace 1 a 5 días (SIGBE_RECORD_DIAS) que aplican y no tienen ninguna asistencia: [{ id, key, sede, pl, cl, ses, ent, f, i, dias }]. */
function sigbeSesionesSinRegistro_(m) {
  const hoy = m.hoy || sigbeHoy_(), desde = sigbeIsoMas_(hoy, -SIGBE_RECORD_DIAS), out = [];
  Object.keys(m.plantas || {}).forEach(pl => {
    const info = m.plantas[pl];
    // Quienes van a las sesiones de esa planta: los activos de ahí y los que la tienen en «otras plantas»
    const gente = (m.holcim || []).filter(p => !/desvinculado/i.test(p.e || '') &&
      (p.p === pl || String(p.op || '').split(',').map(x => x.trim()).indexOf(pl) !== -1));
    if (!gente.length) return;
    (m.sesiones || []).forEach((s, i) => {
      const x = (info.s || [])[i];
      if (!x || !x.a || !x.i || x.i >= hoy || x.i < desde || /cancel/i.test(x.e || '')) return;
      if (gente.some(p => String(p.m || '').charAt(i) === '1')) return; // ya tiene asistencia
      out.push({ id: pl + '|' + s.key, key: s.key, sede: info.sede || sigbeSede_(pl), pl: pl, cl: s.clave, ses: 'Sesión ' + s.n, ent: s.titulo, f: x.f, i: x.i,
        dias: Math.round((Date.parse(hoy + 'T12:00:00Z') - Date.parse(x.i + 'T12:00:00Z')) / 86400000) });
    });
  });
  return out.sort((a, b) => (a.i < b.i ? -1 : a.i > b.i ? 1 : a.sede.localeCompare(b.sede) || a.pl.localeCompare(b.pl)));
}


/** El activador diario: solo lo corre la tarea programada (o el dueño desde el editor), no la pantalla. */
function sigbeRecordatoriosAsistencia(e) {
  lnTareaODueno_(e);
  return sigbeRecordatorios_('');
}

/** Envía los recordatorios. Una sola vez por día, salvo que un gestor lo pida a mano (aMano = su usuario). */
function sigbeRecordatorios_(aMano) {
  const pr = propsFrescas_(); // lo último guardado (otra ejecución pudo enviar hoy)
  if (!aMano && pr.getProperty('SIGBE_RECORDATORIOS') !== '1') return { exito: false, mensaje: 'El recordatorio automático está apagado.' };
  const hoy = sigbeHoy_();
  if (!aMano && pr.getProperty('SIGBE_RECORD_HOY') === hoy) return { exito: true, mensaje: 'Hoy ya se envió.' };
  try {
    const m = sigbeCacheLeer_(sigbeClaveModelo_()) || sigbeConstruirModelo_();
    const items = sigbeSesionesSinRegistro_(m);
    const fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    if (!items.length) { props_().setProperty('SIGBE_RECORD_HOY', hoy); props_().setProperty('SIGBE_RECORD_ULTIMO', fecha + ' · nada pendiente, no se envió nada'); return { exito: true, enviados: 0, mensaje: 'No hay sesiones de los últimos ' + SIGBE_RECORD_DIAS + ' días sin asistencia: no se envió nada.' }; }
    const sedes = items.map(x => x.sede).filter((v, i, a) => a.indexOf(v) === i);
    const g = sigbeGrupoCorreo_(sedes); // UN correo para todos los de esas sedes (y los de copia)
    if (!g.n) {
      props_().setProperty('SIGBE_RECORD_ULTIMO', fecha + ' · no se envió: nadie con correo y avisos activos en ' + sedes.join(', '));
      return { exito: false, mensaje: 'No hay a quién enviarlo: nadie con correo y avisos activos en ' + sedes.join(', ') + ' ni personas «con copia».' };
    }
    let cupo = 0; try { cupo = MailApp.getRemainingDailyQuota(); } catch (x) { cupo = 0; }
    if (g.n > cupo) {
      props_().setProperty('SIGBE_RECORD_ULTIMO', fecha + ' · no se envió: hoy quedaban ' + cupo + ' envíos de correo y hacían falta ' + g.n);
      return { exito: false, mensaje: 'Hoy quedan ' + cupo + ' envíos de correo en la cuenta de la app y harían falta ' + g.n + '.' };
    }
    props_().setProperty('SIGBE_RECORD_HOY', hoy); // antes de enviar: si algo falla, no se repite
    const c = sigbeCorreoRecordatorio_(items, g);
    sigbeEnviarGrupo_(g, c.asunto, c);
    const resumen = items.length + ' sesión(es) sin asistencia de los últimos ' + SIGBE_RECORD_DIAS + ' días';
    props_().setProperty('SIGBE_RECORD_ULTIMO', fecha + ' · 1 correo a ' + g.n + ' persona(s) · ' + resumen);
    sigbeBitacora_(aMano ? aMano : 'SIGBE (automático)', [['Recordatorio de asistencia', SIGBE_HOJA_CRONOGRAMA, '', '', '', resumen, '', '1 correo a ' + g.n + ' persona(s): ' + g.nombres]]);
    return { exito: true, enviados: 1, mensaje: 'Se envió 1 correo a ' + g.n + ' persona(s), todas juntas: ' + resumen + '.' };
  } catch (x) {
    return { exito: false, mensaje: x.message };
  }
}

/** Asunto, texto y HTML del recordatorio: un grupo por sede, con la planta y quién responde por esa sede. */
/** Enlace que abre SIGBE directo en la lista de asistencia de esa sesión (en esa sede y planta). '' si no hay URL. */
function sigbeEnlaceAsistencia_(url, sede, key, planta) {
  if (!url || !key) return '';
  return url + (url.indexOf('?') === -1 ? '?' : '&') + 'ir=asistencia&sede=' + encodeURIComponent(sede || '') + '&ses=' + encodeURIComponent(key) + (planta ? '&pl=' + encodeURIComponent(planta) : '');
}

function sigbeCorreoRecordatorio_(items, g, prueba) {
  const n = items.length, ses = n === 1 ? 'sesión' : 'sesiones', url = sigbeUrlApp_();
  const cuando = x => x.dias === 1 ? 'ayer' : 'hace ' + x.dias + ' días';
  const aviso = x => x.ejemplo ? 'Ejemplo' : x.dias >= SIGBE_RECORD_DIAS ? 'Último aviso' : 'Aviso ' + x.dias + ' de ' + SIGBE_RECORD_DIAS;
  const sedes = items.map(x => x.sede).filter((v, i, a) => a.indexOf(v) === i).sort((a, b) => a.localeCompare(b, 'es'));
  const bloques = sedes.map(sd => ({
    titulo: 'Sede ' + sd, nota: 'Responden: ' + sigbeResponsables_(g.todos || [], sd).texto + '.',
    cab: ['Fecha', 'Planta', 'Módulo y sesión', 'Tema', 'Aviso'].concat(url ? ['Enlace'] : []), nowrap: [1, 2, 4, 5],
    filas: items.filter(x => x.sede === sd).map(x => {
      const f = [x.f + ' (' + cuando(x) + ')', x.pl, (x.cl ? x.cl + ' · ' : '') + x.ses, x.ent, aviso(x)];
      const e = sigbeEnlaceAsistencia_(url, x.sede, x.key, x.pl);
      if (e) f.push({ html: '<a href="' + sigbeEscHtml_(e) + '" style="display:inline-block;background:#0b5ed7;color:#ffffff;text-decoration:none;font-weight:600;padding:6px 12px;border-radius:6px;white-space:nowrap">Tomar asistencia</a>', txt: 'Tomar asistencia: ' + e });
      return f;
    }),
  }));
  const c = sigbeCorreoHtml_({ titulo: (prueba ? '[Prueba] ' : '') + 'Falta registrar la asistencia (' + n + ' ' + ses + ')',
    intro: (prueba ? prueba.texto + ' ' : '') + (n === 1 ? 'Esta sesión ya se hizo' : 'Estas sesiones ya se hicieron') + ' y todavía no tiene' + (n === 1 ? '' : 'n') + ' ninguna asistencia en SIGBE. ' +
      (url ? 'Cada una tiene su enlace «Tomar asistencia», que abre SIGBE directo en su lista.' : 'Regístrenla en «Tomar asistencia».'),
    bloques: bloques, url: url, boton: 'Abrir SIGBE', grupo: prueba ? '' : g.nombres,
    pie: 'Aviso automático: sale cada día a las 7 a. m. durante los ' + SIGBE_RECORD_DIAS + ' días siguientes a la sesión, hasta que se registre la asistencia.' });
  c.asunto = (prueba ? '[Prueba] ' : '') + 'SIGBE · Falta registrar la asistencia: ' + n + ' ' + ses + ' (' + sedes.join(', ') + ')';
  return c;
}

/** Para la prueba cuando hoy no hay nada pendiente: las 3 sesiones con fecha pasada más recientes (marcadas como ejemplo). */
function sigbeEjemploRecordatorio_(m) {
  const hoy = m.hoy || sigbeHoy_(), out = [];
  Object.keys(m.plantas || {}).forEach(pl => {
    const info = m.plantas[pl];
    (m.sesiones || []).forEach((s, i) => {
      const x = (info.s || [])[i];
      if (!x || !x.a || !x.i || x.i >= hoy || /cancel/i.test(x.e || '')) return;
      out.push({ id: pl + '|' + s.key, key: s.key, sede: info.sede || sigbeSede_(pl), pl: pl, cl: s.clave, ses: 'Sesión ' + s.n, ent: s.titulo, f: x.f, i: x.i,
        dias: Math.round((Date.parse(hoy + 'T12:00:00Z') - Date.parse(x.i + 'T12:00:00Z')) / 86400000), ejemplo: true });
    });
  });
  return out.sort((a, b) => (a.i < b.i ? 1 : a.i > b.i ? -1 : 0)).slice(0, 3);
}

/**
 * «Probar solo a mí»: el mismo recordatorio (con las sesiones pendientes de hoy o, si no hay, con un ejemplo) solo al correo
 * de quien lo pide, y dice a quiénes les llegaría el envío real. No cuenta como el envío del día. Solo los gestores.
 */
function probarRecordatorio(token) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo || !yo.admin) return { exito: false, mensaje: 'Solo un gestor prueba el recordatorio.' };
  if (!yo.correo) return { exito: false, mensaje: 'Tu usuario no tiene correo en SIGBE: por eso no te llega nada. Agrégalo en Configuración (Usuarios o «Mis correos de SIGBE»).' };
  try {
    const m = sigbeCacheLeer_(sigbeClaveModelo_()) || sigbeConstruirModelo_();
    let items = sigbeSesionesSinRegistro_(m), ejemplo = false;
    if (!items.length) { items = sigbeEjemploRecordatorio_(m); ejemplo = true; }
    if (!items.length) return { exito: false, mensaje: 'No hay sesiones con fecha pasada en el cronograma para armar la prueba.' };
    let cupo = 0; try { cupo = MailApp.getRemainingDailyQuota(); } catch (x) { cupo = 0; }
    if (cupo < 1) return { exito: false, mensaje: 'Hoy ya no quedan envíos de correo en la cuenta de la app (' + cuentaScript_() + ').' };
    const real = ejemplo ? null : sigbeGrupoCorreo_(items.map(x => x.sede).filter((v, i, a) => a.indexOf(v) === i));
    const g = sigbeGrupoLista_([yo], []);
    g.todos = sigbePerfilesConCorreo_();
    const c = sigbeCorreoRecordatorio_(items, g, { texto: 'PRUEBA: solo te llegó a ti. ' + (ejemplo ? 'Hoy no hay sesiones de los últimos ' + SIGBE_RECORD_DIAS + ' días sin asistencia, así que van de ejemplo las más recientes (el envío real hoy no saldría).' : 'En el envío real les llegaría a: ' + (real.n ? real.nombres : 'nadie con correo y avisos activos') + '.') });
    sigbeEnviarGrupo_(g, c.asunto, c);
    sigbeBitacora_(yo.usuario, [['Recordatorio de asistencia', SIGBE_HOJA_CRONOGRAMA, '', '', '', 'Prueba: ' + items.length + ' sesión(es)' + (ejemplo ? ' de ejemplo' : ''), '', 'Solo a ' + yo.correo]]);
    return { exito: true, ejemplo: ejemplo, mensaje: 'Prueba enviada solo a ' + yo.correo + ' (sale de la cuenta ' + cuentaScript_() + ') con ' + items.length + ' sesión(es)' +
      (ejemplo ? ' de ejemplo: hoy no hay sesiones de los últimos ' + SIGBE_RECORD_DIAS + ' días sin asistencia, por eso el envío real no saldría hoy.' : ' pendientes. En el envío real les llegaría a: ' + (real.n ? real.nombres : 'nadie') + '.') +
      ' Si en unos minutos no la ves, revisa Spam y la pestaña Promociones.' };
  } catch (e) {
    return { exito: false, mensaje: 'No salió la prueba: ' + e.message };
  }
}

/** Encender o apagar el recordatorio automático (crea o quita el activador diario). Solo los gestores. */
function configurarRecordatorios(token, activar) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo || !yo.admin) return { exito: false, mensaje: 'Solo un gestor enciende o apaga el recordatorio automático.' };
  try {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sigbeRecordatoriosAsistencia').forEach(t => ScriptApp.deleteTrigger(t));
    if (activar) {
      ScriptApp.newTrigger('sigbeRecordatoriosAsistencia').timeBased().everyDays(1).atHour(SIGBE_RECORD_HORA).inTimezone(Session.getScriptTimeZone()).create();
      props_().setProperty('SIGBE_RECORDATORIOS', '1');
    } else props_().deleteProperty('SIGBE_RECORDATORIOS');
    sigbeBitacora_(yo.usuario, [['Configuración', 'Recordatorio de asistencia', '', '', '', activar ? 'Encendido: cada día a las 7 a. m.' : 'Apagado', '', '']]);
    return { exito: true, mensaje: activar ? 'Recordatorio automático encendido: cada día a las 7 a. m. (entre las 7 y las 8).' : 'Recordatorio automático apagado.' };
  } catch (x) {
    return { exito: false, mensaje: x.message + ' (si dice que no hay permiso, vuelve a autorizar el proyecto desde el editor).' };
  }
}

/** «Enviar ahora» (para probar o ponerse al día): lo mismo que el automático. Solo los gestores. */
function enviarRecordatoriosAhora(token) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo || !yo.admin) return { exito: false, mensaje: 'Solo un gestor envía los recordatorios.' };
  return sigbeRecordatorios_(yo.usuario);
}

/** Lo que muestra la ventana de alertas: si está encendido, la última vez y cuántas sesiones irían hoy. */
function sigbeEstadoRecordatorio_() {
  let pendientes = 0, items = [];
  try { items = sigbeSesionesSinRegistro_(sigbeCacheLeer_(sigbeClaveModelo_()) || sigbeConstruirModelo_()); pendientes = items.length; } catch (x) { pendientes = -1; }
  let activador = false;
  try { activador = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sigbeRecordatoriosAsistencia'); } catch (x) { /* sin permiso */ }
  return { activo: prop_('SIGBE_RECORDATORIOS') === '1', activador: activador, ultimo: prop_('SIGBE_RECORD_ULTIMO') || '', pendientes: pendientes, dias: SIGBE_RECORD_DIAS, hora: SIGBE_RECORD_HORA,
    lista: items.slice(0, 20).map(x => ({ f: x.f, sede: x.sede, pl: x.pl, ses: x.ses, cl: x.cl, dias: x.dias })) };
}

/** Respaldo del día de los archivos en uso (lo llama la tarea de cada hora, fuera del bloqueo de los guardados). */
function sigbeRespaldosDelDia_() {
  const F = sigbeFuentes_();
  sigbeRespaldoHoy_(F.asistencia);
  if (F.datos.getId() !== F.asistencia.getId()) sigbeRespaldoHoy_(F.datos);
}

/** Copia de respaldo del día: se mira en Drive una sola vez por día y archivo (mirar tarda). */
function sigbeRespaldoHoy_(ss, soloSiFalta) {
  try {
    const zona = Session.getScriptTimeZone(), hoy = Utilities.formatDate(new Date(), zona, 'yyyy-MM-dd'), clave = 'SIGBE_RESP_' + ss.getId();
    const ultimo = prop_(clave) || '';
    if (ultimo === hoy) return;
    // Desde un guardado (con el bloqueo tomado, los demás esperan) solo si no hay respaldo de ayer: el diario lo hace la tarea de cada hora
    if (soloSiFalta && ultimo >= Utilities.formatDate(new Date(Date.now() - 86400000), zona, 'yyyy-MM-dd')) return;
    respaldoDelDia_(ss);
    props_().setProperty(clave, hoy);
  } catch (e) { /* sin espacio en Drive: se sigue, queda el historial de versiones */ }
}

/**
 * «Enviarme un correo de prueba» (Configuración, cualquier usuario con sesión): manda un correo al correo de SU usuario en
 * SIGBE y dice a qué dirección fue y desde qué cuenta sale, para saber si los avisos le llegan a la cuenta correcta.
 */
function probarMiCorreo(token) {
  try {
    const u = sigbeExigirSesion_(token), yo = sigbePerfil_(u);
    if (!yo || !yo.correo) return { exito: false, mensaje: 'Tu usuario no tiene correo en SIGBE, así que no te llega ningún aviso. ' + (yo && yo.principal ? 'Ponlo en Usuarios, en tu fila (Editar).' : 'Pídele al gestor que lo ponga en Usuarios.') };
    const cache = CacheService.getScriptCache(), k = 'sigbe_prueba_correo_' + u;
    if (cache.get(k)) return { exito: false, mensaje: 'Ya te enviamos uno hace un momento a ' + yo.correo + '. Espera unos minutos antes de pedir otro.' };
    const desde = cuentaScript_();
    let url = ''; try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { /* sin URL */ }
    const texto = 'Hola' + (yo.nombre ? ', ' + yo.nombre : '') + '. Este es un correo de prueba de SIGBE. Si lo estás leyendo, aquí te llegan los correos de SIGBE: avisos de cambios' +
      (yo.avisos ? '' : ' (los tienes apagados)') + ', alertas de pendientes y recordatorios de asistencia. Tu usuario: ' + u + '. Correo en SIGBE: ' + yo.correo + '. Sale desde la cuenta: ' + desde + '.';
    MailApp.sendEmail({ to: yo.correo, name: 'SIGBE', subject: 'SIGBE · correo de prueba', body: texto + (url ? '\n\nAbrir SIGBE: ' + url : ''),
      htmlBody: '<p>' + texto.replace(/&/g, '&amp;').replace(/</g, '&lt;') + '</p>' + (url ? '<p><a href="' + url + '">Abrir SIGBE</a></p>' : '') });
    cache.put(k, '1', 300);
    return { exito: true, correo: yo.correo, desde: desde,
      mensaje: 'Te enviamos un correo de prueba a <b>' + yo.correo + '</b> (sale desde la cuenta ' + desde + '). Si no te llega en unos minutos, revisa Spam o Correo no deseado; si esa no es tu dirección, ' +
        (yo.principal ? 'corrígela en Usuarios, en tu fila (Editar).' : 'pídele al gestor que la corrija en Usuarios.') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

function probarCorreo() {
  lnSoloDueno_();
  const para = prop_('SIGBE_CORREO') || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: para, name: 'SIGBE', subject: 'SIGBE · prueba de avisos por correo', body: 'Si te llegó este correo, los avisos de SIGBE están funcionando.' });
  return lnMostrar_('Correo de prueba enviado a ' + para + '. Cupo restante hoy: ' + MailApp.getRemainingDailyQuota() + '.');
}

/** Después de guardar: historial, caché nueva y actualización rápida del libro nuevo. */
function sigbeTrasGuardar_(F, usuario, filas, cambioCronograma) {
  sigbeBitacora_(usuario, filas);
  sigbeInvalidar_();
  sigbeProgramarActualizacion_(F, cambioCronograma);
}

/**
 * Programa la actualización del libro nuevo en ~1 minuto (si no hay una pendiente): hasta el corte, para copiar
 * lo guardado; después del corte, solo si cambió el cronograma o los módulos (para reorganizar la lista).
 */
function sigbeProgramarActualizacion_(F, cambioCronograma) {
  if (!lnIdLibro_() || (F.corte && !cambioCronograma)) return false;
  try {
    const props = props_();
    const pendiente = Number(props.getProperty('SIGBE_SYNC_PENDIENTE')) || 0;
    if (Date.now() - pendiente < 10 * 60 * 1000) return true;
    ScriptApp.newTrigger('libroNuevoPendiente').timeBased().after(60 * 1000).create();
    props.setProperty('SIGBE_SYNC_PENDIENTE', String(Date.now()));
    return true;
  } catch (e) {
    return false; // llegará con la tarea de cada hora
  }
}

// ═════════════════════════════ OTRAS PANTALLAS (LECTURA) ═════════════════════════════

/** Pestañas visibles de temario. */
function getListaTemarios(token) {
  sigbeExigirSesion_(token);
  return sigbeFuentes_().datos.getSheets().filter(h => !h.isSheetHidden() && /TEMARIO/i.test(h.getName())).map(h => h.getName());
}

/** Lee un temario: encabezados en la primera fila con 3 o más títulos; agrupa por la primera columna. */
function getTemarioCapacitacion(token, nombreHoja) {
  sigbeExigirSesion_(token);
  const clave = 'sigbe_t_' + sigbeGen_() + '_' + Utilities.base64EncodeWebSafe(String(nombreHoja)).slice(0, 120);
  const c = sigbeCacheLeer_(clave);
  if (c) return c;
  const sh = sigbeFuentes_().datos.getSheetByName(nombreHoja);
  if (!sh || !/TEMARIO/i.test(nombreHoja)) throw new Error('No existe la hoja de temario ' + nombreHoja);
  const v = sh.getDataRange().getDisplayValues(); // una llamada (no getLastRow + getLastColumn + lectura)
  const r0 = v.findIndex(f => f.filter(x => String(x).trim()).length >= 3);
  let res = { encabezado: '', grupos: [] };
  if (r0 !== -1) {
    const enc = v[r0];
    const grupos = [];
    let actual = null;
    for (let r = r0 + 1; r < v.length; r++) {
      const f = v[r];
      if (!f.some(x => String(x).trim())) continue;
      if (f[0] || !actual) { actual = { titulo: f[0], items: [] }; grupos.push(actual); }
      const item = [];
      for (let k = 1; k < f.length; k++) if (String(f[k]).trim() && enc[k]) item.push({ campo: enc[k], valor: f[k] });
      if (item.length) actual.items.push(item);
    }
    res = { encabezado: enc[0], grupos: grupos };
  }
  sigbeCacheGuardar_(clave, res);
  return res;
}

/** Pestañas visibles que no tienen pantalla propia (Seguimiento, Datos de contacto, Evacuadores…). */
function getHojasExtra(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  return sigbeFuentes_().datos.getSheets().filter(h => !h.isSheetHidden() && !sigbeEsHojaPropia_(h.getName())).map(h => h.getName());
}

/** Una pestaña como tabla: { nombre, titulo, encabezados, filas }. Detecta la fila de títulos sola. */
function getHojaExtra(token, nombre) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const clave = 'sigbe_x_' + sigbeGen_() + '_' + Utilities.base64EncodeWebSafe(String(nombre)).slice(0, 120);
  const c = sigbeCacheLeer_(clave);
  if (c) return c;
  const sh = sigbeFuentes_().datos.getSheetByName(nombre);
  if (!sh || sh.isSheetHidden() || sigbeEsHojaPropia_(nombre)) throw new Error('La pestaña "' + nombre + '" no está disponible.');
  const nf = Math.min(Math.max(sh.getLastRow(), 1), 3000), nc = Math.min(Math.max(sh.getLastColumn(), 1), 60);
  const d = sh.getRange(1, 1, nf, nc).getDisplayValues();
  let r0 = 0, mejor = -1;
  for (let r = 0; r < Math.min(6, d.length); r++) {
    const n = d[r].filter(x => String(x).trim()).length;
    if (n > mejor) { mejor = n; r0 = r; }
  }
  const usadas = [];
  for (let k = 0; k < nc; k++) if (d.some((f, r) => r >= r0 && String(f[k]).trim())) usadas.push(k);
  const filas = [];
  for (let r = r0 + 1; r < d.length; r++) {
    const f = usadas.map(k => String(d[r][k]).trim());
    if (f.some(String)) filas.push(f);
  }
  const res = {
    nombre: nombre,
    titulo: d.slice(0, r0).map(f => f.filter(x => String(x).trim()).join(' · ')).filter(String).join(' — '),
    encabezados: usadas.map(k => String(d[r0][k]).replace(/\s+/g, ' ').trim() || 'Columna ' + lnLetra_(k)),
    filas: filas,
  };
  sigbeCacheGuardar_(clave, res);
  return res;
}

function sigbeEsHojaPropia_(nombre) {
  const n = sigbeNorm_(nombre);
  return ['2026 BRIGADISTAS HOLCIM', '2026 BRIGADISTAS INHOUSE', '2026 CRONOGRAMA', 'INDICADOR', sigbeNorm_(SIGBE_HOJA_BITACORA), sigbeNorm_(SIGBE_HOJA_INGRESOS), sigbeNorm_(SIGBE_HOJA_RESTRICCIONES), sigbeNorm_(SIGBE_HOJA_EVIDENCIAS)].some(x => n.indexOf(x) === 0) ||
    n.indexOf('TEMARIO') !== -1 || n === SIGBE_HOJA_PANEL;
}

/** Historial: cambios hechos desde la app y cambios detectados en el Excel (los más recientes primero). */
function getCambios(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const reg = sigbeRegistro_();
  const sh = reg && reg.getSheetByName(SIGBE_HOJA_BITACORA);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(sh.getLastRow() - 1, 3000);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 10).getValues().reverse().map(f => ({
    fecha: sigbeTexto_(f[0], true), iso: f[0] instanceof Date ? Utilities.formatDate(f[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    usuario: String(f[1]), excel: /^EXCEL/i.test(String(f[1])), accion: String(f[2]), hoja: String(f[3]), fila: f[4],
    cedula: sigbeTexto_(f[5]), nombre: String(f[6]), detalle: String(f[7]), antes: sigbeTexto_(f[8]), despues: sigbeTexto_(f[9]),
  }));
}

// ═════════════════════════════ CAMBIOS HECHOS EN EL EXCEL ═════════════════════════════

/**
 * Compara los datos actuales con la foto de la pasada anterior y anota en el historial lo que cambió y no
 * se hizo desde la app. La llama la tarea de cada hora. Devuelve una línea de resumen.
 */
function sigbeVigilar_(yaBloqueado) {
  // Con el bloqueo: así un guardado de la app no queda a medias (hoja cambiada, historial aún sin anotar)
  // y no se confunde con un cambio hecho en el Excel.
  const lock = LockService.getScriptLock();
  if (!yaBloqueado && !lock.tryLock(30000)) return 'ℹ Revisión de cambios en el Excel: el sistema estaba ocupado; se hace en la próxima pasada.';
  try { return sigbeVigilarBloqueado_(); } finally { if (!yaBloqueado) lock.releaseLock(); }
}

function sigbeVigilarBloqueado_() {
  sigbeLimpiarCaches_();
  const m = sigbeConstruirModelo_();
  sigbeInvalidar_();
  sigbeCacheGuardar_(sigbeClaveModelo_(), m, SIGBE_MINUTOS_MODELO);
  const foto = sigbeFoto_(m);
  const props = props_();
  let archivo = null, anterior = null;
  const id = props.getProperty('SIGBE_FOTO_ID');
  if (id) { try { archivo = DriveApp.getFileById(id); if (archivo.isTrashed()) archivo = null; } catch (e) { archivo = null; } }
  if (archivo) { try { anterior = JSON.parse(archivo.getBlob().getDataAsString()); } catch (e) { anterior = null; } }
  // Si el cronograma o INHOUSE no se pudieron leer (o quedaron vacíos de golpe), no se comparan: se conserva lo anterior.
  // Si no, cada contratista saldría como "Baja de la lista" y cada sesión como "No aplica".
  if (anterior) {
    const fallo = (k, prefijo) => m.avisos.some(a => a.indexOf(prefijo) === 0) ||
      (Object.keys(foto[k] || {}).length === 0 && Object.keys(anterior[k] || {}).length > 5);
    if (fallo('i', 'INHOUSE:')) foto.i = anterior.i;
    if (fallo('cr', 'Cronograma:')) foto.cr = anterior.cr;
  }

  let texto;
  if (!anterior) texto = 'Primera foto de los datos guardada: desde la próxima pasada se anotan los cambios hechos en el Excel.';
  else if (anterior.origen !== foto.origen) texto = 'Cambiaron los archivos de origen (por ejemplo, por el corte): no se comparan esta vez.';
  else {
    const cambios = sigbeQuitarHechosPorApp_(sigbeDiferencias_(anterior, foto));
    if (cambios.length) {
      const filas = cambios.slice(0, SIGBE_MAX_CAMBIOS);
      if (cambios.length > SIGBE_MAX_CAMBIOS) filas.push(['Detectado en el Excel', '', '', '', '', 'Hubo ' + cambios.length + ' cambios; se anotaron los primeros ' + SIGBE_MAX_CAMBIOS + '.', '', '']);
      sigbeBitacora_('Excel (detectado)', filas);
    }
    texto = cambios.length + ' cambio(s) hechos directamente en el Excel anotados en el historial.';
  }
  const json = JSON.stringify(foto);
  if (archivo) archivo.setContent(json);
  else props.setProperty('SIGBE_FOTO_ID', carpetaRespaldos_().createFile('SIGBE foto de datos (no borrar).json', json, 'application/json').getId());
  const fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  props.setProperty('SIGBE_VIGILA_ULTIMO', fecha + ' · ' + texto);
  return 'ℹ ' + texto;
}

function sigbeClavePersona_(c, n) {
  return String(c || '').replace(/\D/g, '') + '|' + sigbeNorm_(n);
}

function sigbeFoto_(m) {
  const h = {}, i = {}, cr = {};
  m.holcim.forEach(p => { h[sigbeClavePersona_(p.c, p.n)] = { n: p.n, c: p.c, p: p.p, e: p.e, fi: p.fi, ce: p.ce, m: p.m, em: p.em, gs: p.gs, c1: p.c1, fr: p.fr, or: p.or || '', op: p.op || '' }; });
  m.inhouse.forEach(p => { i[sigbeClavePersona_(p.c, p.n)] = { n: p.n, c: p.c, p: p.p, k: p.k, ce: p.ce, e: p.e, fi: p.fi, gs: p.gs, c1: p.c1, fr: p.fr, or: p.or || '', op: p.op || '' }; });
  m.crono.forEach(x => { if (!x.na) cr[x.pl + '|' + x.ses + '|' + x.ent] = { f: x.f, e: x.e }; });
  return { v: 1, origen: m.fuentes.asistencia.id + '|' + m.fuentes.datos.id, ses: m.sesiones.map(s => s.key), h: h, i: i, cr: cr };
}

/** Diferencias entre dos fotos: filas para el historial [acción, hoja, fila, cédula, nombre, detalle, antes, después]. */
function sigbeDiferencias_(a, b) {
  const out = [];
  const A = 'Detectado en el Excel';
  const personas = (hoja, x, y, campos) => {
    Object.keys(y).forEach(k => {
      const n = y[k], v = x[k];
      if (!v) { out.push([A, hoja, '', n.c, n.n, 'Alta en la lista (' + n.p + ')', '', 'Alta']); return; }
      campos.forEach(([c, etiqueta]) => {
        if (!(c in v)) return; // la foto anterior no tenía ese dato (versión anterior)
        if (String(v[c] || '') !== String(n[c] || '')) out.push([A, hoja, '', n.c, n.n, etiqueta, v[c] || '', n[c] || '']);
      });
    });
    Object.keys(x).forEach(k => { if (!y[k]) out.push([A, hoja, '', x[k].c, x[k].n, 'Baja de la lista (' + x[k].p + ')', 'En la lista', 'Ya no está']); });
  };
  const extra = [['gs', 'Grupo sanguíneo'], ['c1', 'Brigadista Clase I'], ['fr', 'Fecha de retiro'], ['or', 'Observaciones del retiro'], ['op', 'Otras plantas']];
  personas(SIGBE_HOJA_HOLCIM, a.h || {}, b.h || {}, [['e', 'Estado'], ['fi', 'Fecha de ingreso'], ['ce', 'Certificado 0256'], ['p', 'Planta'], ['em', 'Empresa']].concat(extra));
  personas(SIGBE_HOJA_INHOUSE, a.i || {}, b.i || {}, [['k', 'Empresa'], ['ce', 'Certificado 0256'], ['e', 'Estado'], ['p', 'Planta'], ['fi', 'Fecha de ingreso']].concat(extra));
  Object.keys(b.h || {}).forEach(k => {
    const x = (a.h || {})[k], y = b.h[k];
    if (!x) return;
    b.ses.forEach((key, j) => {
      const ja = a.ses.indexOf(key);
      if (ja === -1) return;
      const va = x.m.charAt(ja), vb = y.m.charAt(j);
      if (va && vb && va !== vb) out.push([A, SIGBE_HOJA_HOLCIM, '', y.c, y.n, key.replace('|', ' Sesión '), va === '1' ? 'Asistió' : 'No', vb === '1' ? 'Asistió' : 'No']);
    });
  });
  Object.keys(b.cr || {}).forEach(k => {
    const x = (a.cr || {})[k], y = b.cr[k];
    const [pl, ses, ent] = k.split('|');
    if (!x) { if (y.f) out.push([A, SIGBE_HOJA_CRONOGRAMA, '', '', '', 'Fecha · ' + ent + ' · ' + pl + ' ' + ses, '(sin fecha)', y.f]); return; }
    if (x.f !== y.f) out.push([A, SIGBE_HOJA_CRONOGRAMA, '', '', '', 'Fecha · ' + ent + ' · ' + pl + ' ' + ses, x.f || '(sin fecha)', y.f || '(sin fecha)']);
    if (x.e !== y.e) out.push([A, SIGBE_HOJA_CRONOGRAMA, '', '', '', 'Estado · ' + ent + ' · ' + pl + ' ' + ses, x.e || '(vacío)', y.e || '(vacío)']);
  });
  Object.keys(a.cr || {}).forEach(k => {
    if ((b.cr || {})[k]) return;
    const [pl, ses, ent] = k.split('|');
    out.push([A, SIGBE_HOJA_CRONOGRAMA, '', '', '', 'No aplica · ' + ent + ' · ' + pl + ' ' + ses, a.cr[k].f || '(sin fecha)', 'No aplica']);
  });
  return out;
}

/** Quita de la lista los cambios que ya están en el historial como hechos desde la app (últimas 48 horas). */
function sigbeQuitarHechosPorApp_(cambios) {
  if (!cambios.length) return cambios;
  const reg = sigbeRegistro_();
  const sh = reg && reg.getSheetByName(SIGBE_HOJA_BITACORA);
  if (!sh || sh.getLastRow() < 2) return cambios;
  const n = Math.min(sh.getLastRow() - 1, 1500);
  const limite = Date.now() - 48 * 3600 * 1000;
  const app = {};
  sh.getRange(sh.getLastRow() - n + 1, 1, n, 10).getValues().forEach(f => {
    if (/^EXCEL/i.test(String(f[1])) || !(f[0] instanceof Date) || f[0].getTime() < limite) return;
    const k = String(f[5]).replace(/\D/g, '') + '|' + sigbeNorm_(f[7]) + '|' + sigbeNorm_(sigbeTexto_(f[9]));
    app[k] = (app[k] || 0) + 1;
  });
  return cambios.filter(c => {
    const k = String(c[3]).replace(/\D/g, '') + '|' + sigbeNorm_(c[5]) + '|' + sigbeNorm_(c[7]);
    if (app[k]) { app[k]--; return false; }
    return true;
  });
}

// ═════════════════════════════ ESTADO DEL SISTEMA ═════════════════════════════

function getEstadoSistema(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const props = props_();
  const archivo = (prop, nombre) => {
    const id = idDesdeTexto_(prop_(prop));
    if (!id || /^NINGUNO$/i.test(id)) return { nombre: nombre, configurado: false };
    try { const ss = SpreadsheetApp.openById(id); return { nombre: nombre, configurado: true, ok: true, titulo: ss.getName(), url: ss.getUrl() }; }
    catch (e) { return { nombre: nombre, configurado: true, ok: false, error: e.message }; }
  };
  return {
    version: SIGBE_VERSION,
    corte: props.getProperty('LIBRO_NUEVO_CORTE') || '',
    archivos: [archivo('SIGBE_ID_ORIGEN', '1.0 (original)'), archivo('SIGBE_ID_DESTINO', '2.0 (lista de asistencia)'), archivo('LIBRO_NUEVO_ID', 'Libro nuevo')],
    automatica: sigbeActivadorAutomatico_(),
    ultimaActualizacion: props.getProperty('LIBRO_NUEVO_ULTIMO') || '',
    ultimaRevision: props.getProperty('SIGBE_VIGILA_ULTIMO') || '',
    pendiente: Date.now() - (Number(props.getProperty('SIGBE_SYNC_PENDIENTE')) || 0) < 10 * 60 * 1000,
    respaldos: sigbeRespaldosResumen_(),
    ejecutaComo: cuentaScript_(),
  };
}

/** "Actualizar ahora": trae el 1.0 y el 2.0 al libro nuevo (hasta el corte) y revisa cambios del Excel. */
function actualizarAhora(token) {
  try {
    const usuario = sigbeExigirRol_(token, ['gestor', 'holcim']);
    const lineas = [];
    let error = false;
    if (lnIdLibro_()) {
      const r = lnActualizar_(false);
      lineas.push(r.resumen);
      error = r.error;
    } else lineas.push('Todavía no hay libro nuevo (se crea desde el editor con libroNuevoCrear).');
    try { lineas.push(sigbeVigilar_()); } catch (e) { error = true; lineas.push('✖ Revisión de cambios en el Excel: ' + e.message); }
    sigbeBitacora_(usuario, [['Actualización manual', '', '', '', '', 'Actualizar ahora desde la app', '', error ? 'Con avisos' : 'Correcta']]);
    return { exito: !error, mensaje: error ? 'Terminó con avisos o errores.' : 'Actualización completa.', detalle: lineas.join('\n') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

/** Revisa todo lo que puede fallar y dice qué hacer en cada caso. */
function diagnosticoSistema(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const R = [];
  const add = (estado, titulo, detalle, solucion) => R.push({ estado: estado, titulo: titulo, detalle: detalle || '', solucion: solucion || '' });
  const props = props_();
  const corte = props.getProperty('LIBRO_NUEVO_CORTE');

  if (sigbeGstorConectado_()) {
    try { const j = sigbeGstor_({ accion: 'estado' }); add(j.ok ? 'ok' : 'error', 'Conexión con GSTOR', j.ok ? 'El personal de Holcim entra con su usuario y clave de GSTOR.' : j.error, j.ok ? '' : 'Revisa GSTOR_PUENTE (la llave de prepararPuenteSigbe en GSTOR).'); }
    catch (e) { add('error', 'Conexión con GSTOR', e.message, 'Revisa GSTOR_URL y que GSTOR esté publicado; corre probarGstor en el editor.'); }
  } else add('info', 'Conexión con GSTOR', 'No está conectada: los de Holcim entran con la clave del gestor.', 'Para conectarla: GSTOR_URL y GSTOR_PUENTE (ver README).');
  [['SIGBE_ID_ORIGEN', '1.0 (original)', !corte], ['SIGBE_ID_DESTINO', '2.0 (lista de asistencia)', !corte], ['LIBRO_NUEVO_ID', 'Libro nuevo', true]].forEach(([p, nombre, necesario]) => {
    const id = idDesdeTexto_(prop_(p));
    if (!id || /^NINGUNO$/i.test(id)) { add(necesario ? 'aviso' : 'info', 'Archivo ' + nombre, 'No está configurado (' + p + ').', 'Configúralo en Configuración → Archivos.'); return; }
    try { const f = revisarArchivo_(id, nombre); add('ok', 'Archivo ' + nombre, 'Accesible: "' + f.getName() + '".'); }
    catch (e) { add(necesario ? 'error' : 'aviso', 'Archivo ' + nombre, e.message, 'Comparte el archivo como editor con ' + cuentaScript_() + ' o corrige la URL en Configuración.'); }
  });
  add('info', 'Corte', corte ? 'Hecho el ' + corte + ': la app lee y guarda en el libro nuevo.' : 'Todavía no: la asistencia se lee y guarda en el 2.0 y lo demás en el 1.0; el libro nuevo es un espejo.');

  let F = null;
  try { F = sigbeFuentesAbiertas_(); F.avisos.forEach(a => add('aviso', 'Fuente de datos', a, 'Revisa el acceso al archivo en Configuración.')); }
  catch (e) { add('error', 'Fuente de datos', e.message); }

  if (F) {
    try {
      const h = sigbeLeerHolcim_(sigbeHoja_(F.asistencia, SIGBE_HOJA_HOLCIM));
      const faltan = ['planta', 'estado', 'nombre', 'cedula'].filter(k => !h.cols[k]);
      const m8 = h.sesiones.filter(s => s.modulo === 'M8').length;
      if (faltan.length) add('error', 'Lista de asistencia', 'Faltan columnas: ' + faltan.join(', ') + '.', 'Alguien cambió el texto del encabezado; vuelve a escribirlo igual.');
      else if (!h.sesiones.length) add('error', 'Lista de asistencia', 'No se encontraron columnas "M1_Sesión_1" + "Asistencia…".', 'Revisa la fila de encabezados de la lista de asistencia.');
      else add('ok', 'Lista de asistencia', h.personas.length + ' personas · ' + h.sesiones.length + ' sesiones con casilla (M8 en ' + m8 + ' columnas)' + (h.cols.certificado ? '' : ' · sin columna de certificado') + '.');
      try {
        const crono = sigbeLeerCronograma_(sigbeHoja_(F.datos, SIGBE_HOJA_CRONOGRAMA));
        const plantas = sigbeUnicos_(h.personas.map(p => p.planta));
        const sinRegla = plantas.filter(p => !lnPlanta_(p));
        const sinBloque = plantas.filter(p => { const c = lnPlanta_(p); return c && !crono.bloques.some(b => b.planta.indexOf(c.bloque) !== -1); });
        if (sinRegla.length || sinBloque.length) add('aviso', 'Plantas y cronograma', (sinRegla.length ? 'Sin regla en LN_PLANTAS: ' + sinRegla.join(', ') + '. ' : '') + (sinBloque.length ? 'Sin bloque en el cronograma: ' + sinBloque.join(', ') + '.' : ''),
          'Para esas plantas se ofrecen todas las sesiones. Agrega la planta a LN_PLANTAS (LibroNuevo.gs) o su bloque al cronograma.');
        else add('ok', 'Plantas y cronograma', crono.bloques.length + ' bloques de sesión; todas las plantas de la lista tienen su bloque.');
        const sinFila = sigbeUnicos_(h.sesiones.map(s => s.clave)).filter(cl => { const s = h.sesiones.find(x => x.clave === cl); return lnFilaModulo_(crono, s, 'TODOS') === undefined; });
        if (sinFila.length) add('info', 'Módulos sin regla', sinFila.join(', ') + ': no tienen palabra clave en LN_MODULOS; se ofrecen en todas las plantas.');
      } catch (e) { add('aviso', 'Cronograma', e.message, 'Revisa que la pestaña del cronograma tenga sus 3 filas de encabezado.'); }
    } catch (e) { add('error', 'Lista de asistencia', e.message, 'Revisa que la pestaña exista con su fila de encabezados.'); }
    try { const i = sigbeLeerInhouse_(sigbeHoja_(F.datos, SIGBE_HOJA_INHOUSE)); add('ok', 'Contratistas (INHOUSE)', i.length + ' personas.'); }
    catch (e) { add('aviso', 'Contratistas (INHOUSE)', e.message); }
    try { const i = sigbeLeerIndicador_(sigbeHoja_(F.datos, SIGBE_HOJA_INDICADOR)); add(i.length ? 'ok' : 'aviso', 'Indicador', i.length + ' filas.'); }
    catch (e) { add('aviso', 'Indicador', e.message, 'La pantalla Cobertura necesita la pestaña "Indicador." con PLANTA, EMPRESA, TOTAL PERSONAS y TOTAL BRIGADISTAS.'); }
    const tzs = [F.asistencia, F.datos].map(ss => ss.getSpreadsheetTimeZone());
    if (tzs.some(t => t !== Session.getScriptTimeZone())) add('aviso', 'Zona horaria', 'Proyecto: ' + Session.getScriptTimeZone() + ' · archivos: ' + sigbeUnicos_(tzs).join(', ') + '.', 'Deja America/Bogota en Archivo → Configuración de cada hoja.');
    else add('ok', 'Zona horaria', Session.getScriptTimeZone() + ' en el proyecto y en los archivos.');
  }

  const auto = sigbeActivadorAutomatico_();
  if (auto.desconocido) add('info', 'Tarea automática', 'No se pudo consultar.');
  else if (!auto.activa) add('aviso', 'Tarea automática', 'Apagada: ni el libro nuevo se actualiza ni se anotan los cambios hechos en el Excel.', 'Actívala en Configuración.');
  else add('ok', 'Tarea automática', 'Activa cada ' + auto.cadaHoras + ' hora(s).');
  const ult = props.getProperty('SIGBE_VIGILA_ULTIMO') || '';
  const horas = sigbeHorasDesde_(ult);
  if (!ult) add('aviso', 'Revisión de cambios del Excel', 'Todavía no ha corrido.', 'Usa "Actualizar ahora" en esta pantalla o espera la tarea automática.');
  else if (auto.activa && horas !== null && horas > auto.cadaHoras * 2 + 0.5) add('aviso', 'Revisión de cambios del Excel', 'Última: ' + ult + ' (hace ' + Math.round(horas) + ' h).', 'La tarea pudo fallar (Google avisa por correo). Prueba "Actualizar ahora".');
  else add('ok', 'Revisión de cambios del Excel', ult);
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sincronizar')) add('aviso', 'Activador viejo', 'Existe un activador de la versión 3 ("sincronizar"). Ya no copia nada del 1.0 al 2.0: hace la tarea nueva.', 'Desactiva y vuelve a activar la tarea en Configuración para dejar uno solo.');

  if (props.getProperty('SIGBE_USUARIO') && (props.getProperty('SIGBE_CLAVE_HASH') || props.getProperty('SIGBE_CLAVE_INICIAL'))) add(props.getProperty('SIGBE_CLAVE_INICIAL') ? 'aviso' : 'ok', 'Usuario y clave', 'Configurados (usuario: ' + props.getProperty('SIGBE_USUARIO') + ')' + (props.getProperty('SIGBE_CLAVE_INICIAL') ? '. La clave inicial sigue en texto en las propiedades: se cifra y se borra al primer inicio de sesión.' : '.'), props.getProperty('SIGBE_CLAVE_INICIAL') ? 'Inicia sesión una vez y después cambia la clave en Configuración.' : '');
  else add('error', 'Usuario y clave', 'No están configurados: nadie puede guardar.', 'Pon SIGBE_USUARIO y SIGBE_CLAVE_INICIAL en las Propiedades del script.');
  add('ok', 'Acceso', 'Solo con usuario y clave (gestor, Holcim o Ambipar). Cada ingreso queda en "' + SIGBE_HOJA_INGRESOS + '".');
  add('info', 'La app se ejecuta como', cuentaScript_() + '. Esa cuenta necesita editar los archivos.');
  add('info', 'Versión', 'SIGBE ' + SIGBE_VERSION + '. Si las pantallas muestran otra versión, falta "Implementar → Nueva versión".');
  return { fecha: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'), revisiones: R,
    resumen: { ok: R.filter(r => r.estado === 'ok').length, aviso: R.filter(r => r.estado === 'aviso').length, error: R.filter(r => r.estado === 'error').length } };
}

function sigbeActivadorAutomatico_() {
  try { return { activa: automaticoActivo_(), cadaHoras: cadaHoras_() }; }
  catch (e) { return { activa: false, desconocido: true, cadaHoras: cadaHoras_() }; }
}

function sigbeRespaldosResumen_() {
  try {
    const lista = listarRespaldos_();
    const it = DriveApp.getFoldersByName(CARPETA_RESPALDOS);
    return { carpeta: CARPETA_RESPALDOS, url: it.hasNext() ? it.next().getUrl() : '', ultimos: lista.slice(0, 6) };
  } catch (e) {
    return { carpeta: CARPETA_RESPALDOS, url: '', ultimos: [], error: e.message };
  }
}

/** Horas transcurridas desde una fecha "yyyy-MM-dd HH:mm" (hora del script); null si no se puede leer. */
function sigbeHorasDesde_(txt) {
  const m = String(txt).match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/);
  if (!m) return null;
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm').match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/);
  return (Date.UTC(+ahora[1], +ahora[2] - 1, +ahora[3], +ahora[4], +ahora[5]) - Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5])) / 3600000;
}

// ═════════════════════════════ SESIÓN ═════════════════════════════

function validarLoginAdmin(usuario, clave) {
  const cache = CacheService.getScriptCache();
  const claveIntentos = 'sigbe_intentos_' + sigbeHash_(String(usuario || '').trim().toLowerCase(), 'intentos').slice(0, 20);
  const intentos = Number(cache.get(claveIntentos)) || 0;
  if (intentos >= 5) return { exito: false, mensaje: 'Demasiados intentos con ese usuario. Espera 10 minutos.' };
  const props = props_();
  sigbeConsumirClaveInicial_(props);
  const u = props.getProperty('SIGBE_USUARIO');
  const hash = props.getProperty('SIGBE_CLAVE_HASH');
  if (!u || !hash) return { exito: false, mensaje: 'Falta configurar el usuario y la clave (Propiedades del script SIGBE_USUARIO y SIGBE_CLAVE_INICIAL).' };
  const escrito = String(usuario || '').trim();
  let quien = null;
  const e = escrito.toLowerCase(), lista = sigbeUsuarios_();
  const principal = escrito === u || (e.indexOf('@') !== -1 && e === String(props.getProperty('SIGBE_CORREO') || '').toLowerCase());
  if (principal && sigbeHash_(clave, props.getProperty('SIGBE_SAL')) === hash) quien = u;
  let motivo = '';
  if (!principal) {
    const k = lista[e] ? e : Object.keys(lista).find(x => e.indexOf('@') !== -1 && (lista[x].c || '') === e); // usuario o correo
    const x = k && lista[k];
    let ok = false;
    if (x && sigbeUsaClaveGestor_(x)) {
      // Holcim: si tiene usuario en GSTOR, entra con su clave de GSTOR; si no (o GSTOR no responde), con la del gestor
      const g = x.activo !== false && !x.pend ? sigbeGstorEntrar_(escrito, clave) : null;
      if (g && g.existe) { ok = g.ok; motivo = g.mensaje || ''; if (ok) sigbeDatosDeGstor_(k, g, false); }
      else ok = sigbeHash_(clave, props.getProperty('SIGBE_SAL')) === hash;
    } else if (x) ok = sigbeHash_(clave, x.sal) === x.hash;
    else {
      // No es usuario de SIGBE: si es de GSTOR (personal de Holcim), entra como Holcim con la sede de su planta
      const g = sigbeGstorEntrar_(escrito, clave);
      if (g && g.existe && g.ok) quien = sigbeDatosDeGstor_(String(g.usuario || '').toLowerCase(), g, true);
      else if (g && g.existe) motivo = g.mensaje || '';
    }
    if (x && x.activo !== false && !x.pend && ok) quien = k;
  }
  // Los intentos fallidos se anotan hasta 30 cada 10 minutos (si alguien prueba muchos usuarios, el registro no crece sin fin)
  const fallidos = quien ? 0 : (Number(cache.get('sigbe_fallidos')) || 0) + 1;
  if (!quien) cache.put('sigbe_fallidos', String(fallidos), 600);
  if (quien || fallidos <= 30) sigbeAnotarIngreso_(quien ? ['Ingreso · ' + SIGBE_ROLES[sigbeRol_(quien)], '', quien, '', '', '', '', ''] : ['Intento fallido', '', escrito.slice(0, 40), '', '', '', '', '']);
  if (quien) {
    cache.remove(claveIntentos);
    const token = Utilities.getUuid();
    cache.put('sigbe_sesion_' + token, quien, SIGBE_HORAS_SESION * 3600);
    return { exito: true, token: token, usuario: quien, perfil: sigbePerfil_(quien), mensaje: 'Acceso autorizado' };
  }
  cache.put(claveIntentos, String(intentos + 1), 600);
  return { exito: false, mensaje: /temporal|bloqueado/i.test(motivo) ? motivo : 'Usuario o clave incorrectos' };
}

// ═════════════════════════════ GSTOR ═════════════════════════════
// El personal de Holcim entra con su usuario (la cédula) y su clave de GSTOR: SIGBE no guarda esas claves, le
// pregunta a GSTOR (doPost) con una llave de puente que solo conocen los dos (GSTOR_PUENTE aquí, PUENTE_SIGBE allá;
// en GSTOR se crea con prepararPuenteSigbe). GSTOR_URL es la URL /exec de GSTOR.

function sigbeGstorConectado_() { return !!(prop_('GSTOR_URL') && prop_('GSTOR_PUENTE')); }

function sigbeGstor_(datos) {
  const r = UrlFetchApp.fetch(prop_('GSTOR_URL'), {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(Object.assign({ puente: prop_('GSTOR_PUENTE') }, datos)),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true,
  });
  let j = null;
  try { j = JSON.parse(r.getContentText()); } catch (e) { j = null; }
  if (!j) throw new Error('GSTOR no respondió como se esperaba (código ' + r.getResponseCode() + '). Revisa GSTOR_URL (la URL /exec) y que GSTOR esté publicado en su versión nueva.');
  return j;
}

/** { ok, existe, mensaje, usuario, nombre, correo, planta } o null si GSTOR no está conectado o no responde. */
function sigbeGstorEntrar_(usuario, clave) {
  if (!sigbeGstorConectado_()) return null;
  try {
    const j = sigbeGstor_({ accion: 'entrar', usuario: usuario, clave: clave });
    if (j.ok) return Object.assign({}, j, { ok: !!j.existe, existe: !!j.existe });
    if (/puente|autorizad/i.test(j.error || '')) { console.log('GSTOR: ' + j.error); return null; } // la llave no coincide: como si no estuviera
    return { ok: false, existe: true, mensaje: j.error || '' };   // existe en GSTOR y la clave no sirvió (o está bloqueado o con clave temporal)
  } catch (e) {
    console.log('GSTOR no responde: ' + e.message);
    return null;
  }
}

/**
 * Tras entrar con la clave de GSTOR: marca al usuario como de GSTOR y completa su nombre y correo. Si no estaba en SIGBE
 * (nuevo = true) lo crea como Holcim con la sede de su planta (HC-CALI y HC-PALMIRA → Valle…). Devuelve el usuario o null.
 */
function sigbeDatosDeGstor_(u, g, nuevo) {
  if (!/^[a-z0-9._-]{3,30}$/.test(u) || u === String(prop_('SIGBE_USUARIO') || '').toLowerCase()) return null;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return nuevo ? null : u;
  try {
    const lista = sigbeUsuarios_(), x = lista[u] || {};
    if (lista[u] && !sigbeUsaClaveGestor_(x)) return null; // ese usuario es de Ambipar en SIGBE: no entra con GSTOR
    if (lista[u] && (x.activo === false || x.pend)) return null;
    const correo = String(g.correo || '').trim().toLowerCase();
    const libre = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo) && correo !== String(prop_('SIGBE_CORREO') || '').toLowerCase() &&
      !Object.keys(lista).some(k => k !== u && (lista[k].c || '') === correo);
    const antes = JSON.stringify(x);
    x.gstor = true;
    if (!x.n && g.nombre) x.n = String(g.nombre).trim().slice(0, 60);
    if (!x.c && libre) x.c = correo;
    if (g.planta) x.pl = String(g.planta).trim().slice(0, 60);
    if (!lista[u]) {
      const sede = g.planta ? sigbeSede_(g.planta) : '', conocida = SIGBE_SEDES.some(s => s[0] === sede);
      Object.assign(x, { org: 'Holcim', s: conocida ? [sede] : [], av: conocida && !!x.c, activo: true });
      lista[u] = x;
      props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
      sigbeBitacora_(u, [['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + u + ' (Holcim)', '', 'Entró con GSTOR por primera vez · planta ' +
        (g.planta || 'sin planta') + ' → sede ' + (conocida ? sede : 'ninguna (revisa sus sedes)')]]);
    } else if (JSON.stringify(x) !== antes) {
      lista[u] = x;
      props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    }
    return u;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Personal de GSTOR (solo el gestor): todos los usuarios de GSTOR con su planta, y si ya están en SIGBE con qué sedes.
 * Sirve para asignarles la sede antes de que entren.
 */
function getUsuariosGstor(token) {
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  if (!yo.admin) throw new Error('Solo un gestor ve el personal de GSTOR.');
  if (!sigbeGstorConectado_()) return { conectado: false, lista: [] };
  const j = sigbeGstor_({ accion: 'usuarios' });
  if (!j.ok) throw new Error('GSTOR: ' + (j.error || 'no entregó la lista.'));
  const lista = sigbeUsuarios_(), principal = String(prop_('SIGBE_USUARIO') || '').toLowerCase(), correoGestor = String(prop_('SIGBE_CORREO') || '').toLowerCase();
  return { conectado: true, sedes: SIGBE_SEDES.map(x => x[0]), lista: (j.lista || []).map(g => {
    const u = String(g.usuario || '').toLowerCase(), x = lista[u];
    const sugerida = g.planta ? sigbeSede_(g.planta) : '';
    return { usuario: u, nombre: g.nombre || '', correo: g.correo || '', rol: g.rol || '', activoGstor: !!g.activo, planta: g.planta || '', ultimo: g.ultimo || '',
      sugerida: SIGBE_SEDES.some(s => s[0] === sugerida) ? sugerida : '',
      enSigbe: !!x, deAmbipar: !!x && !sigbeUsaClaveGestor_(x), esGestor: u === principal,
      mismoCorreoGestor: !!g.correo && String(g.correo).toLowerCase() === correoGestor,
      sedes: x ? x.s || [] : null, avisos: x ? x.av !== false : null, activo: x ? x.activo !== false : null };
  }) };
}

/**
 * Guarda las sedes que el gestor le asigna al personal de GSTOR: [{ usuario, sedes, avisos }]. Quien no estaba en SIGBE
 * queda creado como Holcim (entra con su clave de GSTOR) con el nombre, el correo y la planta de GSTOR.
 */
function guardarUsuariosGstor(token, cambios) {
  const lock = LockService.getScriptLock();
  try {
    const yo = sigbePerfil_(sigbeExigirSesion_(token));
    if (!yo.admin) return { exito: false, mensaje: 'Solo un gestor asigna sedes al personal de GSTOR.' };
    if (!sigbeGstorConectado_()) return { exito: false, mensaje: 'GSTOR no está conectado.' };
    const j = sigbeGstor_({ accion: 'usuarios' }); // los datos vienen de GSTOR, no de la pantalla
    if (!j.ok) return { exito: false, mensaje: 'GSTOR: ' + (j.error || 'no entregó la lista.') };
    if (!sigbeBloquear_(lock, 10000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo.' };
    const deGstor = {}; (j.lista || []).forEach(g => { deGstor[String(g.usuario || '').toLowerCase()] = g; });
    const lista = sigbeUsuarios_(), principal = String(prop_('SIGBE_USUARIO') || '').toLowerCase(), correoGestor = String(prop_('SIGBE_CORREO') || '').toLowerCase();
    const validas = SIGBE_SEDES.map(x => x[0]), bit = [], rech = [];
    let creados = 0, cambiados = 0;
    (cambios || []).slice(0, 300).forEach(c => {
      const u = String(c.usuario || '').toLowerCase(), g = deGstor[u];
      if (!g) { rech.push(u + ' (ya no está en GSTOR)'); return; }
      if (u === principal || !/^[a-z0-9._-]{3,30}$/.test(u)) { rech.push(u + ' (no se puede)'); return; }
      const x = lista[u] || {};
      if (lista[u] && !sigbeUsaClaveGestor_(x)) { rech.push(u + ' (en SIGBE es de Ambipar)'); return; }
      const sedes = (c.sedes || []).map(String).filter(sd => validas.indexOf(sd) !== -1);
      const avisos = c.avisos !== false;
      const antes = JSON.stringify(x), nuevo = !lista[u];
      const correo = String(g.correo || '').trim().toLowerCase();
      const libre = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo) && correo !== correoGestor && !Object.keys(lista).some(k => k !== u && (lista[k].c || '') === correo);
      Object.assign(x, { org: 'Holcim', gstor: true, s: sedes, av: avisos });
      if (nuevo) x.activo = true;
      if (!x.n && g.nombre) x.n = String(g.nombre).trim().slice(0, 60);
      if (!x.c && libre) x.c = correo;
      if (g.planta) x.pl = String(g.planta).trim().slice(0, 60);
      if (JSON.stringify(x) === antes) return;
      lista[u] = x;
      if (nuevo) creados++; else cambiados++;
      bit.push(['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + u + ' (Holcim, GSTOR)', nuevo ? '' : 'Sedes: ' + (JSON.parse(antes).s || []).join(', '),
        (nuevo ? 'Agregado desde GSTOR · ' : '') + 'Sedes: ' + (sedes.join(', ') || 'todas') + (avisos ? '' : ' · sin avisos')]);
    });
    if (creados || cambiados) props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    if (bit.length) sigbeBitacora_(yo.usuario, bit);
    return { exito: true, mensaje: (creados ? creados + ' agregado(s) desde GSTOR' : '') + (creados && cambiados ? ' y ' : '') + (cambiados ? cambiados + ' actualizado(s)' : '') +
      (creados || cambiados ? '.' : 'No había cambios.') + (rech.length ? ' No se aplicó: ' + rech.join(', ') + '.' : '') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/** Desde el editor: comprueba la conexión con GSTOR (y autoriza llamar a otra URL la primera vez). */
function probarGstor() {
  lnSoloDueno_();
  if (!sigbeGstorConectado_()) return lnMostrar_('Falta conectar GSTOR: pon las propiedades GSTOR_URL (la URL /exec de GSTOR) y GSTOR_PUENTE (la llave que da prepararPuenteSigbe en GSTOR).');
  const j = sigbeGstor_({ accion: 'estado' });
  return lnMostrar_(j.ok ? 'GSTOR conectado' + (j.activo ? ': el personal de Holcim puede entrar a SIGBE con su usuario y clave de GSTOR.' : ', pero GSTOR todavía no tiene usuarios.')
    : 'GSTOR respondió con un error: ' + j.error);
}

function cerrarSesionApp(token) {
  if (token) CacheService.getScriptCache().remove('sigbe_sesion_' + token);
  return true;
}

/** Si hay una clave inicial en texto (SIGBE_CLAVE_INICIAL), la guarda cifrada y la borra. */
function sigbeConsumirClaveInicial_(props) {
  const inicial = props.getProperty('SIGBE_CLAVE_INICIAL');
  if (!inicial) return;
  sigbeGuardarClave_(props.getProperty('SIGBE_USUARIO') || 'admin', inicial);
  props.deleteProperty('SIGBE_CLAVE_INICIAL');
}

function sigbeGuardarClave_(usuario, clave) {
  if (String(clave || '').length < 8) throw new Error('La clave debe tener al menos 8 caracteres.');
  const sal = Utilities.getUuid();
  props_().setProperties({
    SIGBE_USUARIO: String(usuario || 'admin').trim(),
    SIGBE_SAL: sal,
    SIGBE_CLAVE_HASH: sigbeHash_(clave, sal),
  });
}

function sigbeExigirSesion_(token) {
  const u = sigbeUsuarioSesion_(token);
  if (!u) throw new Error('SESION_REQUERIDA: La sesión no es válida o expiró. Vuelve a iniciar sesión.'); // la pantalla reconoce el prefijo
  return u;
}

function sigbeUsuarioSesion_(token) {
  const u = token ? CacheService.getScriptCache().get('sigbe_sesion_' + token) : null;
  return u && sigbePerfil_(u) ? u : null; // un usuario quitado o desactivado pierde la sesión al instante
}

// ═════════════════════════════ USUARIOS ═════════════════════════════
// El usuario principal es el de la configuración inicial (SIGBE_USUARIO): administra a los demás.
// Los demás (p. ej. uno de Ambipar) van en SIGBE_USUARIOS como JSON { usuario: { n, org, sal, hash, activo } };
// las claves nunca se guardan en texto, solo su huella con sal.
const SIGBE_ORGS = ['Holcim', 'Ambipar']; // Holcim → tipo holcim; Ambipar → tipo proveedor (ver TIPOS DE USUARIO)

function sigbeUsuarios_() {
  try { return JSON.parse(prop_('SIGBE_USUARIOS') || '{}') || {}; } catch (e) { return {}; }
}

function sigbePerfil_(usuario) {
  if (!usuario) return null;
  const principal = prop_('SIGBE_USUARIO');
  if (usuario === principal) return { usuario: principal, nombre: prop_('SIGBE_NOMBRE') || principal, org: prop_('SIGBE_ORG') || 'Holcim', principal: true, admin: true, rol: 'gestor',
    correo: prop_('SIGBE_CORREO') || '', sedes: sigbeJson_(prop_('SIGBE_SEDES_GESTOR'), []), avisos: prop_('SIGBE_AVISOS_GESTOR') !== 'no' };
  const x = sigbeUsuarios_()[usuario];
  if (!x || x.activo === false || x.pend) return null; // con el acceso por enviar todavía no entra ni recibe avisos
  const gestor = sigbeEsGestorNombrado_(x); // Holcim con permisos de gestor (lo nombra el usuario principal)
  return { usuario: usuario, nombre: x.n || usuario, org: x.org || '', principal: false, admin: gestor, gestorNombrado: gestor, rol: gestor ? 'gestor' : x.org === 'Holcim' ? 'holcim' : 'proveedor',
    correo: x.c || '', sedes: x.s || [], avisos: x.av !== false, claveTemporal: !!x.tmp && !sigbeUsaClaveGestor_(x), claveGestor: sigbeUsaClaveGestor_(x) && !x.gstor, claveGstor: !!x.gstor };
}

function sigbeJson_(t, defecto) {
  try { const v = JSON.parse(t || 'null'); return v === null ? defecto : v; } catch (e) { return defecto; }
}

/** Cómo aparece quien hizo el cambio en el historial: "usuario (Organización)". */
function sigbeEtiquetaUsuario_(usuario) {
  const p = sigbePerfil_(usuario);
  return p && p.org ? usuario + ' (' + p.org + ')' : usuario;
}

function getUsuarios(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const yo = sigbePerfil_(sigbeExigirSesion_(token));
  const lista = sigbeUsuarios_();
  return {
    yo: yo, orgs: SIGBE_ORGS, roles: SIGBE_ROLES,
    usuarios: [Object.assign(sigbePerfil_(prop_('SIGBE_USUARIO')), { nombre: prop_('SIGBE_NOMBRE') || '', activo: true })]
      .concat(Object.keys(lista).sort().map(k => ({ usuario: k, nombre: lista[k].n || '', org: lista[k].org || '', activo: lista[k].activo !== false, principal: false,
        rol: sigbeEsGestorNombrado_(lista[k]) ? 'gestor' : lista[k].org === 'Holcim' ? 'holcim' : 'proveedor', gestor: sigbeEsGestorNombrado_(lista[k]), correo: lista[k].c || '', sedes: lista[k].s || [], avisos: lista[k].av !== false, claveTemporal: !!lista[k].tmp && !sigbeUsaClaveGestor_(lista[k]), claveGestor: sigbeUsaClaveGestor_(lista[k]) && !lista[k].gstor, claveGstor: !!lista[k].gstor, planta: lista[k].pl || '', pendiente: !!lista[k].pend }))),
    gstor: sigbeGstorConectado_(),
    correoActivo: sigbeCorreoDisponible_(),
  };
}

/** Crea o edita un usuario (solo el principal). d: { usuario, nombre, org, clave (obligatoria al crear), activo, nuevo } */
function guardarUsuario(token, d) {
  const lock = LockService.getScriptLock();
  try {
    const yo = sigbePerfil_(sigbeExigirSesion_(token));
    if (!yo.admin) return { exito: false, mensaje: 'Solo un gestor administra los usuarios.' };
    if (!sigbeBloquear_(lock, 10000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo.' };
    const org = SIGBE_ORGS.indexOf(d.org) !== -1 ? d.org : 'Ambipar';
    const nombre = String(d.nombre || '').trim().slice(0, 60);
    const correo = String(d.correo || '').trim().toLowerCase();
    if (correo && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) return { exito: false, mensaje: 'El correo no es válido.' };
    const lista0 = sigbeUsuarios_();
    const otroConCorreo = correo && ((correo === String(prop_('SIGBE_CORREO') || '').toLowerCase() && d.usuario !== yo.usuario) ||
      Object.keys(lista0).some(k => k !== String(d.usuario || '').toLowerCase() && (lista0[k].c || '') === correo));
    if (otroConCorreo) return { exito: false, mensaje: 'Ese correo ya lo tiene otro usuario.' };
    const sedes = (d.sedes || []).map(String).filter(String).slice(0, 30);
    const avisos = d.avisos !== false;
    if (yo.principal && d.usuario === yo.usuario) { // el principal cambia aquí su nombre, correo, sedes y avisos
      props_().setProperties({ SIGBE_NOMBRE: nombre, SIGBE_ORG: 'Holcim', SIGBE_CORREO: correo, SIGBE_SEDES_GESTOR: JSON.stringify(sedes), SIGBE_AVISOS_GESTOR: avisos ? 'si' : 'no' });
      sigbeBitacora_(yo.usuario, [['Usuarios', 'Propiedades del script', '', '', '', 'Datos de ' + yo.usuario, '', [nombre, correo, sedes.join(', ') || 'todas las sedes', avisos ? 'recibe avisos' : 'sin avisos'].filter(String).join(' · ')]]);
      return { exito: true, mensaje: 'Datos actualizados.' };
    }
    const u = String(d.usuario || '').trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,30}$/.test(u)) return { exito: false, mensaje: 'El usuario debe tener de 3 a 30 letras, números, punto, guion o guion bajo (sin espacios ni tildes).' };
    if (u === String(prop_('SIGBE_USUARIO') || '').toLowerCase()) return { exito: false, mensaje: 'Ese usuario ya es el principal.' };
    const lista = sigbeUsuarios_();
    if (d.nuevo && lista[u]) return { exito: false, mensaje: 'El usuario "' + u + '" ya existe.' };
    if (!d.nuevo && !lista[u]) return { exito: false, mensaje: 'El usuario "' + u + '" no existe.' };
    const x = lista[u] || {};
    const cambios = [], orgAntes = x.org || '';
    // Gestor nombrado: un Holcim con permisos de gestor. Solo el usuario principal los nombra o los quita.
    const gestorNuevo = org === 'Holcim' && d.gestor === true;
    if (gestorNuevo !== sigbeEsGestorNombrado_(x)) {
      if (!yo.principal) return { exito: false, mensaje: 'Solo ' + prop_('SIGBE_USUARIO') + ' nombra o quita gestores.' };
      if (gestorNuevo) x.gestor = true; else delete x.gestor;
      cambios.push(gestorNuevo ? 'Ahora es gestor' : 'Ya no es gestor');
    }
    const clavePropia = org !== 'Holcim'; // los de Holcim entran con la clave del gestor
    const diferir = !!d.nuevo && d.enviarAcceso === false; // se carga ya; el acceso se envía después con "Enviar acceso"
    if (diferir) { x.pend = true; cambios.push('Usuario creado · acceso por enviar'); }
    else if (d.clave && clavePropia) {
      if (String(d.clave).length < 8) return { exito: false, mensaje: 'La clave debe tener al menos 8 caracteres.' };
      x.sal = Utilities.getUuid(); x.hash = sigbeHash_(d.clave, x.sal);
      x.tmp = true; // clave puesta por el gestor: al entrar se le pide cambiarla
      delete x.pend; // darle clave es enviarle el acceso
      cambios.push(d.nuevo ? 'Usuario creado' : 'Clave restablecida');
    } else if (d.nuevo && clavePropia) return { exito: false, mensaje: 'Ponle una clave inicial (mínimo 8 caracteres).' };
    else if (d.nuevo) cambios.push('Usuario creado (entra con la clave del gestor)');
    if (!clavePropia) delete x.tmp;
    if ((x.n || '') !== nombre) { cambios.push('Nombre: ' + nombre); x.n = nombre; }
    if ((x.org || '') !== org) { cambios.push('Tipo: ' + org); x.org = org; }
    if ((x.c || '') !== correo) { cambios.push('Correo: ' + (correo || '(sin correo)')); x.c = correo; }
    if (JSON.stringify(x.s || []) !== JSON.stringify(sedes)) { cambios.push('Sedes: ' + (sedes.join(', ') || 'todas')); x.s = sedes; }
    if ((x.av !== false) !== avisos) { cambios.push(avisos ? 'Recibe avisos' : 'Sin avisos'); x.av = avisos; }
    const activo = d.activo !== false;
    if ((x.activo !== false) !== activo || d.nuevo) { if (!d.nuevo) cambios.push(activo ? 'Activado' : 'Desactivado'); x.activo = activo; }
    lista[u] = x;
    props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    // La clave temporal le llega al usuario por correo (no se guarda en ningún lado ni queda en el historial)
    let envio = null;
    const pasaAHolcim = !clavePropia && !x.pend && (d.nuevo || orgAntes !== 'Holcim'); // con el acceso por enviar no se manda nada
    if (d.clave && clavePropia) envio = x.c ? sigbeEnviarClave_(u, x, d.clave, !!d.nuevo) : { ok: false, motivo: 'no tiene correo' };
    else if (pasaAHolcim) envio = x.c ? sigbeEnviarClave_(u, x, null, !!d.nuevo) : { ok: false, motivo: 'no tiene correo' };
    if (envio) cambios.push(envio.ok ? (clavePropia ? 'Clave enviada a ' : 'Acceso enviado a ') + x.c : 'Correo NO enviado (' + envio.motivo + ')');
    if (cambios.length) sigbeBitacora_(yo.usuario, [['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + u + ' (' + org + ')', '', cambios.join(' · ')]]);
    let como = '';
    if (!clavePropia && pasaAHolcim) como = (envio && envio.ok ? ' Le llegó un correo a ' + x.c + ' con su usuario.' : ' No se pudo enviar el correo (' + (envio ? envio.motivo : '') + ').') +
      ' Entra con la misma clave del gestor: pásasela tú por un medio privado.';
    else if (envio) como = envio.ok ? ' Le llegó un correo a ' + x.c + ' con la clave temporal; al entrar, la app le pide cambiarla.'
      : ' No se pudo enviar la clave por correo (' + envio.motivo + '): pásasela por un medio privado; al entrar, la app le pide cambiarla.';
    if (clavePropia && orgAntes === 'Holcim' && !d.clave && !x.pend) como += ' Ahora es de Ambipar y ya no entra con la clave del gestor: dale su clave con "Nueva clave".';
    if (x.pend) como += ' El acceso queda por enviar: todavía no puede entrar ni recibe avisos. Cuando quieras, usa "Enviar acceso".';
    return { exito: true, claveEnviada: !!(envio && envio.ok),
      mensaje: (d.nuevo ? 'Usuario "' + u + '" creado.' : d.clave ? 'Clave nueva para "' + u + '".' : cambios.length ? 'Guardado: ' + cambios.join(' · ') : 'No había cambios.') + como };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Envía el acceso a usuarios que se cargaron con "acceso por enviar": a los de Ambipar se les genera una clave temporal
 * (que solo va en el correo); a los de Holcim les llega su usuario (entran con la clave del gestor).
 */
function enviarAcceso(token, usuarios) {
  const lock = LockService.getScriptLock();
  try {
    const yo = sigbePerfil_(sigbeExigirSesion_(token));
    if (!yo.admin) return { exito: false, mensaje: 'Solo un gestor administra los usuarios.' };
    if (!sigbeBloquear_(lock, 10000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo.' };
    const lista = sigbeUsuarios_(), resultados = [], bit = [];
    (usuarios || []).slice(0, 50).forEach(u => {
      const x = lista[u];
      if (!x) { resultados.push({ usuario: u, ok: false, motivo: 'no existe' }); return; }
      if (!x.c) { resultados.push({ usuario: u, ok: false, motivo: 'no tiene correo' }); return; }
      const clave = sigbeUsaClaveGestor_(x) ? null : sigbeClaveAleatoria_();
      const envio = sigbeEnviarClave_(u, x, clave, true);
      if (envio.ok) {
        if (clave) { x.sal = Utilities.getUuid(); x.hash = sigbeHash_(clave, x.sal); x.tmp = true; }
        delete x.pend;
      }
      resultados.push({ usuario: u, ok: envio.ok, motivo: envio.motivo || '' });
      bit.push(['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + u + ' (' + (x.org || '') + ')', 'Acceso por enviar', envio.ok ? 'Acceso enviado a ' + x.c : 'Acceso NO enviado (' + envio.motivo + ')']);
    });
    props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    if (bit.length) sigbeBitacora_(yo.usuario, bit);
    const ok = resultados.filter(r => r.ok).length, mal = resultados.filter(r => !r.ok);
    return { exito: true, resultados: resultados,
      mensaje: ok + ' de ' + resultados.length + ' acceso(s) enviado(s).' + (mal.length ? ' No se envió a: ' + mal.map(r => r.usuario + ' (' + r.motivo + ')').join(', ') + '.' : '') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  } finally {
    lock.releaseLock();
  }
}

/** Clave temporal de 12 letras y números (sin los que se confunden: 0/O, 1/l/I). */
function sigbeClaveAleatoria_() {
  const a = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now());
  return b.slice(0, 12).map(x => a[(x + 256) % a.length]).join('');
}

/** Un usuario de Holcim al que el principal le dio permisos de gestor (usuarios, configuración, personal de GSTOR). */
function sigbeEsGestorNombrado_(x) { return !!x && x.org === 'Holcim' && x.gestor === true; }

/** Los usuarios de Holcim entran con la clave del gestor (no tienen clave propia). */
function sigbeUsaClaveGestor_(x) { return !!x && x.org === 'Holcim'; }

/** Correo con el usuario y la clave temporal; clave = null → entra con la clave del gestor (no se envía). → { ok, motivo } */
function sigbeEnviarClave_(usuario, x, clave, nuevo) {
  try {
    if (MailApp.getRemainingDailyQuota() < 1) return { ok: false, motivo: 'se acabó el cupo diario de correos de Google' };
    let url = '';
    try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { /* sin URL */ }
    const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const hola = 'Hola' + (x.n ? ' ' + x.n : '') + ',';
    const intro = nuevo || !clave ? 'te crearon un usuario en SIGBE (gestión de brigadas).' : 'te asignaron una clave nueva en SIGBE (gestión de brigadas).';
    const gestor = prop_('SIGBE_NOMBRE') || prop_('SIGBE_USUARIO') || 'el gestor';
    const conGstor = !clave && sigbeGstorConectado_();
    const claveGstor = 'la misma de GSTOR. Si no tienes usuario en GSTOR, la del gestor de SIGBE (' + gestor + '): pídesela a él.';
    const claveTxt = clave ? 'Clave temporal: ' + clave : conGstor ? 'Clave: ' + claveGstor : 'Clave: la misma del gestor de SIGBE (' + gestor + '). Pídesela a él.';
    const despues = clave ? 'Al entrar, la app te pide cambiar la clave.' : conGstor ? 'Si cambias tu clave en GSTOR, también cambia para SIGBE.' : 'Los usuarios de Holcim entran con la clave del gestor; si él la cambia, te llega un aviso.';
    MailApp.sendEmail({
      to: x.c, name: 'SIGBE', subject: 'SIGBE · ' + (clave ? (nuevo ? 'Tu usuario y clave temporal' : 'Tu clave temporal') : 'Tu usuario'),
      body: hola + '\n\n' + intro + '\n\nUsuario: ' + usuario + ' (también puedes entrar con este correo)\n' + claveTxt +
        (url ? '\n\nEntrar: ' + url : '') + '\n\n' + despues + ' Si no esperabas este correo, avísale al gestor de SIGBE.',
      htmlBody: '<p>' + esc(hola) + '</p><p>' + esc(intro) + '</p>' +
        '<table style="border-collapse:collapse"><tr><td style="padding:2px 12px 2px 0;color:#555">Usuario</td><td><b>' + esc(usuario) + '</b> <span style="color:#777">(también puedes entrar con este correo)</span></td></tr>' +
        '<tr><td style="padding:2px 12px 2px 0;color:#555">' + (clave ? 'Clave temporal' : 'Clave') + '</td><td>' + (clave ? '<code style="font-size:16px;background:#f1f3f5;padding:2px 6px;border-radius:4px">' + esc(clave) + '</code>'
          : conGstor ? '<b>la misma de GSTOR</b>. Si no tienes usuario en GSTOR, la del gestor de SIGBE (' + esc(gestor) + '): pídesela a él.'
          : '<b>la misma del gestor de SIGBE</b> (' + esc(gestor) + '). Pídesela a él.') + '</td></tr></table>' +
        (url ? '<p><a href="' + esc(url) + '" style="display:inline-block;background:#1971c2;color:#fff;padding:8px 16px;border-radius:6px;text-decoration:none">Entrar a SIGBE</a></p>' : '') +
        '<p style="color:#555">' + esc(despues) + '</p><p style="color:#777;font-size:12px">Si no esperabas este correo, avísale al gestor de SIGBE.</p>',
    });
    return { ok: true };
  } catch (e) {
    console.log('Clave por correo: ' + e.message);
    return { ok: false, motivo: e.message };
  }
}

function quitarUsuario(token, usuario) {
  const lock = LockService.getScriptLock();
  try {
    const yo = sigbePerfil_(sigbeExigirSesion_(token));
    if (!yo.admin) return { exito: false, mensaje: 'Solo un gestor administra los usuarios.' };
    if (!sigbeBloquear_(lock, 10000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo.' };
    const lista = sigbeUsuarios_();
    if (!lista[usuario]) return { exito: false, mensaje: 'Ese usuario no existe.' };
    if (usuario === yo.usuario) return { exito: false, mensaje: 'No puedes eliminar tu propio usuario.' };
    if (sigbeEsGestorNombrado_(lista[usuario]) && !yo.principal) return { exito: false, mensaje: 'A un gestor solo lo quita ' + prop_('SIGBE_USUARIO') + '.' };
    const org = lista[usuario].org || '';
    delete lista[usuario];
    props_().setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    sigbeBitacora_(yo.usuario, [['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + usuario + (org ? ' (' + org + ')' : ''), 'Activo', 'Eliminado']]);
    return { exito: true, mensaje: 'Usuario "' + usuario + '" eliminado: ya no puede entrar.' };
  } finally {
    lock.releaseLock();
  }
}

function sigbeHash_(texto, sal) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(sal || '') + String(texto || '')));
}


// ═════════════════════════════ TIPOS DE USUARIO ═════════════════════════════
//  gestor    → el usuario principal (SIGBE_USUARIO): todo, y es el único que crea o elimina usuarios y cambia la configuración.
//  holcim    → ve y cambia todo, menos usuarios y configuración.
//  proveedor → Ambipar: toma asistencia; en el cronograma pone la Fecha Ambipar, el estado, las observaciones y el # de
//              brigadistas, programa sesiones (y habilita las que tienen "-") y crea módulos. No cambia la Fecha Holcim ni
//              edita brigadistas o el Indicador. Solo ve Dashboard, Tomar asistencia, Avance por planta, Cronograma,
//              Temarios y su clave (no el historial, otras hojas, estado del sistema, configuración ni usuarios).
const SIGBE_ROLES = { gestor: 'Gestor', holcim: 'Holcim', proveedor: 'Ambipar (proveedor)' };

function sigbeRol_(usuario) {
  const p = sigbePerfil_(usuario);
  if (!p) return '';
  if (p.principal || p.gestorNombrado) return 'gestor';
  return p.org === 'Holcim' ? 'holcim' : 'proveedor'; // cualquier otra organización queda con los permisos más limitados
}

/** Exige sesión y que el usuario sea de uno de esos tipos. Devuelve el usuario. */
function sigbeExigirRol_(token, roles) {
  const u = sigbeExigirSesion_(token);
  const rol = sigbeRol_(u);
  if (roles.indexOf(rol) === -1) throw new Error('Tu usuario (' + (SIGBE_ROLES[rol] || rol) + ') no puede hacer este cambio. Pídeselo a un usuario de Holcim.');
  return u;
}

// ═════════════════════════════ REGISTRO DE INGRESOS ═════════════════════════════
// Cada ingreso (y cada intento fallido) queda en la pestaña "Ingresos SIGBE" del libro.
const SIGBE_HOJA_INGRESOS = 'Ingresos SIGBE';

/** Fila en "Ingresos SIGBE": [tipo, cédula, nombre, en las listas, autorizó datos, confidencialidad, versión, navegador]. */
function sigbeAnotarIngreso_(fila) {
  try {
    const ss = sigbeRegistro_();
    let sh = ss.getSheetByName(SIGBE_HOJA_INGRESOS);
    if (!sh) {
      sh = ss.insertSheet(SIGBE_HOJA_INGRESOS);
      sh.getRange(1, 1, 1, 9).setValues([['Fecha', 'Tipo', 'Cédula', 'Nombre o usuario', 'En las listas', 'Autorizó tratamiento de datos', 'Aceptó confidencialidad', 'Versión del texto', 'Navegador']])
        .setFontWeight('bold').setBackground('#1a252f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      try { sh.protect().setDescription('Registro de ingresos a SIGBE (solo la app escribe aquí)').setWarningOnly(true); } catch (e) { /* sin permiso */ }
    }
    sh.appendRow([new Date()].concat(fila.map(sigbeTxt_))); // appendRow: no pisa otra fila escrita al mismo tiempo
  } catch (e) {
    console.log('No se pudo anotar el ingreso: ' + e.message);
  }
}

/** Últimos ingresos (solo administradores). */
function getIngresos(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const reg = sigbeRegistro_();
  const sh = reg && reg.getSheetByName(SIGBE_HOJA_INGRESOS);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(sh.getLastRow() - 1, 3000);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 9).getValues().reverse().map(f => ({
    fecha: sigbeTexto_(f[0], true), iso: f[0] instanceof Date ? Utilities.formatDate(f[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    tipo: String(f[1]), cedula: sigbeTexto_(f[2]), nombre: String(f[3]), listas: String(f[4]), datos: String(f[5]), conf: String(f[6]), version: String(f[7]), navegador: String(f[8]),
  }));
}



/** Qué falta para que la app pueda funcionar. */
function sigbeEstadoSetup_() {
  const props = props_();
  const credenciales = !!(props.getProperty('SIGBE_USUARIO') && (props.getProperty('SIGBE_CLAVE_HASH') || props.getProperty('SIGBE_CLAVE_INICIAL')));
  let datosOk = false, datosError = '';
  const configurado = !!(idDestino_() || lnIdLibro_());
  if (configurado) {
    // Abrir los archivos solo para comprobar el acceso tarda: si abrieron bien hace menos de una hora, no se repite
    // (si después fallan, el error sale al leer los datos)
    const cache = CacheService.getScriptCache();
    if (cache.get('sigbe_fuentes_ok') === '1') datosOk = true;
    else { try { sigbeFuentesAbiertas_(); datosOk = true; cache.put('sigbe_fuentes_ok', '1', 3600); } catch (e) { datosError = e.message; } }
  }
  return {
    listo: credenciales && datosOk,
    credenciales: credenciales,
    destinoConfigurado: configurado,
    destinoAccesible: datosOk,
    destinoError: datosError,
    origen: configOrigen_().modo,
    esPropietario: sigbeEsPropietario_(),
    ejecutaComo: cuentaScript_(),
  };
}

/** True cuando quien abre la app es la misma cuenta que la ejecuta (el dueño del proyecto). */
function sigbeEsPropietario_() {
  try {
    const activo = Session.getActiveUser().getEmail();
    const efectivo = Session.getEffectiveUser().getEmail();
    return !!activo && activo === efectivo;
  } catch (e) { return false; }
}

// ═════════════════════════════ CONFIGURACIÓN ═════════════════════════════

/** Configuración inicial desde la app: solo sin credenciales y solo la cuenta dueña. */
function configuracionInicial(datos) {
  const props = props_();
  if (props.getProperty('SIGBE_USUARIO') && (props.getProperty('SIGBE_CLAVE_HASH') || props.getProperty('SIGBE_CLAVE_INICIAL'))) {
    return { exito: false, mensaje: 'La app ya tiene usuario y clave. Inicia sesión y usa Configuración.' };
  }
  if (!sigbeEsPropietario_()) {
    return { exito: false, mensaje: 'La configuración inicial solo puede hacerla la cuenta dueña del proyecto (' + cuentaScript_() + '), o poniendo SIGBE_USUARIO y SIGBE_CLAVE_INICIAL en las Propiedades del script.' };
  }
  try {
    const usuario = String(datos.usuario || '').trim();
    if (!usuario) return { exito: false, mensaje: 'El usuario es obligatorio.' };
    if (datos.idDestino !== undefined) props.setProperty('SIGBE_ID_DESTINO', idDesdeTexto_(datos.idDestino));
    if (datos.idOrigen !== undefined) props.setProperty('SIGBE_ID_ORIGEN', /^NINGUNO$/i.test(String(datos.idOrigen).trim()) || !String(datos.idOrigen).trim() ? 'NINGUNO' : idDesdeTexto_(datos.idOrigen));
    sigbeGuardarClave_(usuario, datos.clave);
    sigbeLimpiarCaches_();
    return { exito: true, mensaje: 'Configuración guardada. Ya puedes iniciar sesión.' };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

function getConfiguracion(token) {
  sigbeExigirRol_(token, ['gestor', 'holcim']);
  const props = props_();
  const info = id => { if (!id || /^NINGUNO$/i.test(id)) return { id: id || '', nombre: '', url: '' }; try { const ss = SpreadsheetApp.openById(id); return { id: id, nombre: ss.getName(), url: ss.getUrl() }; } catch (e) { return { id: id, nombre: '', url: '', error: 'No se puede abrir con la cuenta ' + cuentaScript_() }; } };
  const cfg = configOrigen_();
  let respaldos = [];
  try { respaldos = listarRespaldos_().slice(0, 40); } catch (e) { respaldos = []; }
  return {
    usuario: props.getProperty('SIGBE_USUARIO') || '',
    origen: Object.assign(info(cfg.modo === 'configurado' ? cfg.id : ''), { modo: cfg.modo }),
    destino: info(idDestino_()),
    libro: info(lnIdLibro_()),
    corte: props.getProperty('LIBRO_NUEVO_CORTE') || '',
    automatica: sigbeActivadorAutomatico_(),
    carpetaRespaldos: CARPETA_RESPALDOS,
    respaldos: respaldos,
    ejecutaComo: cuentaScript_(),
    carpetaDrive: (() => { const id = sigbeIdCarpeta_(prop_('SIGBE_CARPETA_DRIVE')); if (!id) return { id: '', nombre: '', url: '' }; try { const f = DriveApp.getFolderById(id); return { id: id, nombre: f.getName(), url: f.getUrl() }; } catch (e) { return { id: id, nombre: '', url: '', error: 'No se puede abrir con la cuenta ' + cuentaScript_() }; } })(),
    libroCodigos: (() => { const id = sigbeIdLibroCodigos_(); if (!id) return { id: '' }; const r = sigbeCodigos_();
      return r.error ? { id: id, error: r.error } : { id: id, libro: r.libro, hoja: r.hoja, n: r.n, colCed: r.colCed, colCod: r.colCod }; })(),
    plantillaAsistencia: (() => { const id = sigbePlantillaAsistencia_(); if (!id) return { id: '', nombre: '', url: '' }; try { const f = DriveApp.getFileById(id); return { id: id, nombre: f.getName(), url: f.getUrl() }; } catch (e) { return { id: id, nombre: '', url: '', error: 'No se puede abrir con la cuenta ' + cuentaScript_() }; } })(),
  };
}

/** Guarda los archivos. Comprueba que abran antes de guardarlos. */
function guardarConfiguracion(token, cfg) {
  const usuario = sigbeExigirSesion_(token);
  if (!sigbePerfil_(usuario).admin) return { exito: false, mensaje: 'Solo un gestor cambia los archivos y el acceso.' };
  const props = props_();
  const cambios = [];
  let reiniciarEspejo = false;
  try {
    const archivo = (campo, prop, etiqueta, permiteNinguno) => {
      if (cfg[campo] === undefined) return null;
      const t = String(cfg[campo] || '').trim();
      let valor;
      if (!t || /^NINGUNO$/i.test(t)) {
        if (!permiteNinguno) return 'El ' + etiqueta + ' es obligatorio.';
        valor = 'NINGUNO';
      } else {
        valor = idDesdeTexto_(t);
        try { SpreadsheetApp.openById(valor).getName(); } catch (e) { return 'No se pudo abrir el ' + etiqueta + ' con esa URL: ' + e.message; }
      }
      if (valor !== String(props.getProperty(prop) || '')) { props.setProperty(prop, valor); cambios.push(etiqueta + ' → ' + valor); reiniciarEspejo = true; }
      return null;
    };
    const err = archivo('idOrigen', 'SIGBE_ID_ORIGEN', 'archivo 1.0', true) || archivo('idDestino', 'SIGBE_ID_DESTINO', 'archivo 2.0', !!lnIdLibro_()) ||
      (cfg.idLibro !== undefined && String(cfg.idLibro).trim() ? archivo('idLibro', 'LIBRO_NUEVO_ID', 'libro nuevo', false) : null);
    if (err) return { exito: false, mensaje: err };
    if (cfg.plantillaAsistencia !== undefined) { // plantilla de la lista de asistencia de Holcim (para los PDF); vacía = sin plantilla
      const t = String(cfg.plantillaAsistencia || '').trim(), valor = t ? idDesdeTexto_(t) : '';
      if (valor) { try { SpreadsheetApp.openById(valor).getName(); } catch (e) { return { exito: false, mensaje: 'No se pudo abrir la plantilla de la lista de asistencia con esa URL (¿está compartida con ' + cuentaScript_() + '?): ' + e.message }; } }
      if (valor !== sigbePlantillaAsistencia_()) {
        props.setProperty('SIGBE_PLANTILLA_ASISTENCIA', valor); props.deleteProperty('PLANTILLA_ASISTENCIA'); // queda una sola
        cambios.push('plantilla de la lista de asistencia → ' + (valor || 'sin plantilla'));
      }
    }
    if (cfg.libroCodigos !== undefined) { // libro con la pestaña «Personal» (código de empleado por cédula); vacío = las listas salen con la cédula
      const t = String(cfg.libroCodigos || '').trim(), valor = t ? idDesdeTexto_(t) : '';
      if (valor) { try { sigbeLeerCodigos_(valor); } catch (e) { return { exito: false, mensaje: 'El libro del código de empleado no sirve: ' + e.message + '. (¿Está compartido con ' + cuentaScript_() + '?)' }; } }
      if (valor !== sigbeIdLibroCodigos_()) {
        if (valor) props.setProperty('SIGBE_LIBRO_CODIGOS', valor); else props.deleteProperty('SIGBE_LIBRO_CODIGOS');
        props.deleteProperty('PERSONAL'); // queda una sola
        props.setProperty('SIGBE_CODIGOS_GEN', String(Date.now()));
        cambios.push('libro del código de empleado → ' + (valor || 'ninguno'));
      }
    }
    if (cfg.carpetaDrive !== undefined) { // carpeta de Drive donde se guarda todo (Brigadas / sede / módulo); vacía = solo en la app
      const t = String(cfg.carpetaDrive || '').trim(), valor = sigbeIdCarpeta_(t);
      if (t && !valor) return { exito: false, mensaje: 'Eso no parece el enlace de una carpeta de Drive (debe tener /folders/ en la dirección).' };
      if (valor) { try { DriveApp.getFolderById(valor).getName(); } catch (e) { return { exito: false, mensaje: 'No se pudo abrir la carpeta de Drive con ese enlace (¿está compartida con ' + cuentaScript_() + ' como editor?): ' + e.message }; } }
      if (valor !== sigbeIdCarpeta_(props.getProperty('SIGBE_CARPETA_DRIVE'))) {
        if (valor) props.setProperty('SIGBE_CARPETA_DRIVE', valor); else props.deleteProperty('SIGBE_CARPETA_DRIVE');
        cambios.push('carpeta de Drive (Brigadas) → ' + (valor || 'ninguna'));
      }
    }
    if (reiniciarEspejo) {
      Object.keys(props.getProperties()).filter(k => /^LIBRO_NUEVO_(HUELLA|CELDAS)_/.test(k)).forEach(k => props.deleteProperty(k));
    }
    sigbeLimpiarCaches_();
    sigbeInvalidar_();
    if (cambios.length) sigbeBitacora_(usuario, cambios.map(c => ['Configuración', 'Propiedades del script', '', '', '', c, '', '']));
    return { exito: true, mensaje: cambios.length ? 'Guardado: ' + cambios.join(' · ') : 'No había cambios.' };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

/** Activa o desactiva la tarea automática (actualizar el libro nuevo + anotar cambios del Excel). */
function configurarAutomatico(token, activar, cadaHoras) {
  const usuario = sigbeExigirSesion_(token);
  if (!sigbePerfil_(usuario).admin) return { exito: false, mensaje: 'Solo un gestor cambia la tarea automática.' };
  try {
    if (activar) {
      if (!lnIdLibro_()) return { exito: false, mensaje: 'Primero crea el libro nuevo (libroNuevoCrear desde el editor) o pon su URL en Archivos.' };
      const n = activarAutomatico_(cadaHoras);
      sigbeBitacora_(usuario, [['Configuración', 'Activadores', '', '', '', 'Tarea automática cada ' + n + ' h', '', 'Activa']]);
      return { exito: true, mensaje: 'Tarea automática activa cada ' + n + ' hora(s).' };
    }
    desactivarAutomatico_();
    sigbeBitacora_(usuario, [['Configuración', 'Activadores', '', '', '', 'Tarea automática', 'Activa', 'Desactivada']]);
    return { exito: true, mensaje: 'Tarea automática desactivada.' };
  } catch (e) {
    return { exito: false, mensaje: e.message + ' (si dice que no hay permiso: vuelve a autorizar el proyecto desde el editor).' };
  }
}

function cambiarClave(token, claveActual, usuarioNuevo, claveNueva) {
  const lock = LockService.getScriptLock();
  try {
    const yo = sigbeExigirSesion_(token);
    if (!sigbeBloquear_(lock, 10000)) return { exito: false, mensaje: 'El sistema está ocupado, intenta de nuevo.' };
    return sigbeCambiarClave_(token, yo, claveActual, usuarioNuevo, claveNueva);
  } finally {
    lock.releaseLock();
  }
}

function sigbeCambiarClave_(token, yo, claveActual, usuarioNuevo, claveNueva) {
  const props = props_();
  if (yo !== props.getProperty('SIGBE_USUARIO')) { // otro usuario: solo su clave (el nombre de usuario no cambia)
    const lista = sigbeUsuarios_(), x = lista[yo];
    if (x && x.gstor) return { exito: false, mensaje: 'Entras con tu clave de GSTOR: cámbiala en GSTOR.' };
    if (sigbeUsaClaveGestor_(x)) return { exito: false, mensaje: 'Entras con la clave del gestor: solo él la cambia.' };
    if (!x || sigbeHash_(claveActual, x.sal) !== x.hash) return { exito: false, mensaje: 'La clave actual no es correcta.' };
    if (String(claveNueva || '').length < 8) return { exito: false, mensaje: 'La clave debe tener al menos 8 caracteres.' };
    if (claveNueva === claveActual) return { exito: false, mensaje: 'La clave nueva debe ser distinta de la actual.' };
    x.sal = Utilities.getUuid(); x.hash = sigbeHash_(claveNueva, x.sal);
    delete x.tmp; // ya no es la temporal que puso el gestor
    props.setProperty('SIGBE_USUARIOS', JSON.stringify(lista));
    sigbeBitacora_(yo, [['Usuarios', 'Propiedades del script', '', '', '', 'Usuario ' + yo, '', 'Cambió su clave']]);
    CacheService.getScriptCache().remove('sigbe_sesion_' + token);
    return { exito: true, mensaje: 'Clave actualizada. Vuelve a iniciar sesión.' };
  }
  sigbeConsumirClaveInicial_(props);
  if (sigbeHash_(claveActual, props.getProperty('SIGBE_SAL')) !== props.getProperty('SIGBE_CLAVE_HASH')) return { exito: false, mensaje: 'La clave actual no es correcta.' };
  const nuevo = String(usuarioNuevo || '').trim();
  if (nuevo && nuevo !== yo) {
    if (!/^[A-Za-z0-9._-]{3,30}$/.test(nuevo)) return { exito: false, mensaje: 'El usuario debe tener de 3 a 30 letras, números, punto, guion o guion bajo (sin espacios ni tildes).' };
    // Si tomara el nombre de otro usuario, la sesión de ese otro quedaría como gestor
    if (Object.keys(sigbeUsuarios_()).some(k => k.toLowerCase() === nuevo.toLowerCase())) return { exito: false, mensaje: 'Ya existe un usuario "' + nuevo + '". Elige otro nombre.' };
  }
  try {
    const claveCambio = sigbeHash_(claveNueva, props.getProperty('SIGBE_SAL')) !== props.getProperty('SIGBE_CLAVE_HASH');
    sigbeGuardarClave_(usuarioNuevo || props.getProperty('SIGBE_USUARIO'), claveNueva);
    CacheService.getScriptCache().remove('sigbe_sesion_' + token);
    const avisados = claveCambio ? sigbeAvisarClaveGestor_(yo) : 0;
    return { exito: true, mensaje: 'Usuario y clave actualizados. Vuelve a iniciar sesión.' +
      (avisados ? ' Les llegó un aviso por correo (sin la clave) a ' + avisados + ' usuario(s) de Holcim: pásales la nueva.' : '') };
  } catch (e) {
    return { exito: false, mensaje: e.message };
  }
}

/** La clave del gestor cambió: los de Holcim (que entran con ella) reciben un aviso, sin la clave. → cuántos */
function sigbeAvisarClaveGestor_(autor) {
  let n = 0;
  try {
    const lista = sigbeUsuarios_(), gestor = prop_('SIGBE_NOMBRE') || prop_('SIGBE_USUARIO') || 'el gestor';
    Object.keys(lista).filter(k => sigbeUsaClaveGestor_(lista[k]) && !lista[k].gstor && !lista[k].pend && lista[k].activo !== false && lista[k].c).forEach(k => {
      if (MailApp.getRemainingDailyQuota() < 1) return;
      MailApp.sendEmail({ to: lista[k].c, name: 'SIGBE', subject: 'SIGBE · Cambió la clave',
        body: 'Hola' + (lista[k].n ? ' ' + lista[k].n : '') + ',\n\nEl gestor de SIGBE (' + gestor + ') cambió la clave con la que entran los usuarios de Holcim. ' +
          'Pídesela a él. Tu usuario sigue siendo ' + k + ' (o tu correo).' });
      n++;
    });
    if (n) sigbeBitacora_(autor, [['Usuarios', 'Propiedades del script', '', '', '', 'Clave del gestor', '', 'Aviso a ' + n + ' usuario(s) de Holcim (sin la clave)']]);
  } catch (e) { console.log('Aviso de clave: ' + e.message); }
  return n;
}

// ═════════════════════════════ FUENTES, CACHÉ E HISTORIAL ═════════════════════════════

let sigbeFuentesCache_ = null;

/** Olvida los archivos abiertos en esta ejecución (tras cambiar la configuración). */
function sigbeLimpiarCaches_() { sigbeFuentesCache_ = null; sigbePropsMemo_ = null; }

/**
 * Toma el bloqueo para guardar. Mientras se esperaba, otra ejecución pudo cambiar la configuración (por ejemplo, el corte
 * al libro nuevo): se vuelve a leer, para guardar en el archivo correcto.
 */
function sigbeBloquear_(lock, ms) {
  if (!lock.tryLock(ms)) return false;
  sigbePropsMemo_ = null; // una lectura nueva de todas las propiedades
  // Los archivos abiertos se conservan (abrirlos tarda) salvo que haya cambiado el corte
  if (sigbeFuentesCache_ && sigbeFuentesCache_.corte !== !!prop_('LIBRO_NUEVO_CORTE')) sigbeFuentesCache_ = null;
  return true;
}

/** Libro del historial y los ingresos. Si aún no se abrieron las fuentes, abre solo ese libro (abrir cada archivo tarda). */
function sigbeRegistro_() {
  if (sigbeFuentesCache_) return sigbeFuentesCache_.registro;
  return sigbeAbrir_(lnIdLibro_()) || sigbeFuentes_().registro;
}

function sigbeAbrir_(id) {
  if (!id || /^NINGUNO$/i.test(id)) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

/**
 * Archivos que usa la app en esta ejecución:
 *   asistencia → lista "2026 Brigadistas HOLCIM" (2.0 hasta el corte, libro nuevo después)
 *   datos      → INHOUSE, cronograma, Indicador., temario y demás (1.0 hasta el corte, libro nuevo después)
 *   registro   → donde está la "Bitácora SIGBE" (libro nuevo, o 2.0 si aún no existe)
 * Si antes del corte el 2.0 o el 1.0 no abren, se lee la copia del libro nuevo en SOLO LECTURA
 * (guardar ahí se perdería con la siguiente actualización).
 */
function sigbeFuentes_() {
  if (sigbeFuentesCache_) return sigbeFuentesCache_;
  const corte = !!prop_('LIBRO_NUEVO_CORTE');
  // Cada archivo se abre recién cuando se usa (abrir uno tarda casi un segundo): guardar asistencia no abre el 1.0,
  // guardar el cronograma no abre el 2.0, y el libro nuevo solo se abre para el historial o como respaldo de lectura.
  const abiertos = {};
  const abrir = (k, f) => (k in abiertos ? abiertos[k] : (abiertos[k] = f()));
  const cfg = configOrigen_();
  const libro = () => abrir('libro', () => sigbeAbrir_(lnIdLibro_()));
  const v1 = () => (corte ? null : abrir('v1', () => sigbeAbrir_(cfg.modo === 'configurado' ? cfg.id : '')));
  const v2 = () => (corte ? null : abrir('v2', () => sigbeAbrir_(idDestino_())));
  const avisos = [], soloLectura = {};
  const delLibro = () => { const l = libro(); if (!l) throw new Error('No se puede abrir el libro nuevo (LIBRO_NUEVO_ID).'); return l; };
  const asistencia = () => abrir('asistencia', () => {
    if (corte) return delLibro();
    if (v2()) return v2();
    if (libro()) { soloLectura.asistencia = true; avisos.push('El 2.0 no se puede abrir: se muestra la copia del libro nuevo y no se puede guardar asistencia.'); return libro(); }
    throw new Error('No se puede abrir el 2.0 (lista de asistencia). Revisa su URL en Configuración y que la cuenta ' + cuentaScript_() + ' tenga acceso.');
  });
  const datos = () => abrir('datos', () => {
    if (corte) return delLibro();
    if (v1()) return v1();
    if (libro()) { soloLectura.datos = true; if (cfg.modo === 'configurado') avisos.push('El 1.0 no se puede abrir: se muestra la copia del libro nuevo y no se pueden guardar contratistas.'); return libro(); }
    if (v2()) { avisos.push('No hay 1.0 ni libro nuevo: el cronograma y lo demás se leen del 2.0 (puede estar desactualizado).'); return v2(); }
    throw new Error('No se puede abrir el 1.0 (archivo original). Revisa su URL en Configuración.');
  });
  const F = { corte: corte, avisos: avisos, soloLectura: soloLectura };
  Object.defineProperty(F, 'v1', { get: v1 });
  Object.defineProperty(F, 'v2', { get: v2 });
  Object.defineProperty(F, 'asistencia', { get: asistencia });
  Object.defineProperty(F, 'datos', { get: datos });
  Object.defineProperty(F, 'libro', { get: libro });
  Object.defineProperty(F, 'registro', { get: () => libro() || v2() || v1() || asistencia() });
  return (sigbeFuentesCache_ = F);
}

/** Abre los dos archivos de trabajo (para los avisos de acceso o para comprobar que se pueden abrir). */
function sigbeFuentesAbiertas_() {
  const F = sigbeFuentes_();
  if (!F.asistencia || !F.datos) throw new Error('No se pudieron abrir los archivos.');
  return F;
}

function sigbeExigirEscritura_(F, que) {
  if (!F[que]) throw new Error('No se pudo abrir el archivo.'); // abre el archivo (y deja dicho si quedó de solo lectura)
  if (F.soloLectura[que]) {
    throw new Error(que === 'asistencia'
      ? 'Ahora mismo el 2.0 no se puede abrir: la app muestra una copia y no puede guardar asistencia. Revisa el acceso al 2.0 en Estado del sistema.'
      : 'Ahora mismo el 1.0 no se puede abrir: la app muestra una copia y no puede guardar contratistas. Revisa el acceso al 1.0 en Estado del sistema.');
  }
}

/** Generación de los datos: cambia con cada guardado y con la tarea automática (invalida la caché). */
function sigbeGen_() { return prop_('SIGBE_GEN') || '0'; }
function sigbeInvalidar_() { try { props_().setProperty('SIGBE_GEN', String(Date.now())); } catch (e) { /* sin propiedades */ } }

/** CacheService guarda hasta 100 KB por valor: el JSON se parte en trozos. */
function sigbeCacheGuardar_(clave, obj, minutos) {
  try {
    const txt = JSON.stringify(obj);
    const trozo = 40000, n = Math.ceil(txt.length / trozo) || 1, o = {};
    for (let i = 0; i < n; i++) o[clave + '_' + i] = txt.substr(i * trozo, trozo);
    o[clave + '_n'] = String(n);
    CacheService.getScriptCache().putAll(o, Math.min(minutos || SIGBE_MINUTOS_CACHE, 360) * 60);
  } catch (e) { /* demasiado grande o sin caché: se leerá de las hojas */ }
}

function sigbeCacheLeer_(clave) {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get(clave + '_n'));
    if (!n) return null;
    const claves = [];
    for (let i = 0; i < n; i++) claves.push(clave + '_' + i);
    const todo = c.getAll(claves);
    let txt = '';
    for (let i = 0; i < n; i++) { if (todo[claves[i]] === undefined || todo[claves[i]] === null) return null; txt += todo[claves[i]]; }
    return JSON.parse(txt);
  } catch (e) { return null; }
}

/** Agrega filas a la "Bitácora SIGBE" (la crea si no existe). */
function sigbeBitacora_(usuario, filas) {
  try {
    const ss = sigbeRegistro_();
    let sh = ss.getSheetByName(SIGBE_HOJA_BITACORA);
    if (!sh) {
      sh = ss.insertSheet(SIGBE_HOJA_BITACORA);
      sh.getRange(1, 1, 1, 10).setValues([['Fecha', 'Usuario', 'Acción', 'Hoja', 'Fila', 'Cédula', 'Nombre', 'Detalle', 'Antes', 'Después']])
        .setFontWeight('bold').setBackground('#1a252f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      try { sh.protect().setDescription('Historial de la app SIGBE (solo la app escribe aquí)').setWarningOnly(true); } catch (e) { /* sin permiso */ }
    }
    const ahora = new Date();
    const quien = /^EXCEL/i.test(String(usuario)) ? usuario : sigbeEtiquetaUsuario_(usuario);
    const datos = filas.map(f => [ahora, sigbeTxt_(quien)].concat(f.map(sigbeTxt_)));
    if (datos.length === 1) sh.appendRow(datos[0]); // una fila (inicios, avisos, configuración): appendRow no pisa otra escrita al mismo tiempo
    else sh.getRange(sh.getLastRow() + 1, 1, datos.length, 10).setValues(datos);
  } catch (e) {
    console.log('No se pudo escribir el historial: ' + e.message);
  }
}

// ═════════════════════════════ LECTURA DE HOJAS ═════════════════════════════

function sigbeHoja_(ss, nombre) {
  const exacta = ss.getSheetByName(nombre);
  if (exacta) return exacta;
  const corto = sigbeNorm_(nombre).slice(0, 31);
  const h = ss.getSheets().find(x => sigbeNorm_(x.getName()).indexOf(corto) === 0);
  if (!h) throw new Error('No existe la hoja "' + nombre + '" en "' + ss.getName() + '".');
  return h;
}

/**
 * Ubica la fila de encabezados (la primera, dentro de las 10 primeras, que tiene todos los títulos
 * pedidos) y devuelve las filas de datos con su número real de fila.
 */
function sigbeTabla_(sh, requeridos) {
  const v = sh.getDataRange().getValues();
  const r0 = v.slice(0, 10).findIndex(f => requeridos.every(req => f.some(x => sigbeNorm_(x) === sigbeNorm_(req))));
  if (r0 === -1) throw new Error('No se encontraron los encabezados (' + requeridos.join(', ') + ') en "' + sh.getName() + '".');
  const enc = v[r0].map(sigbeNorm_);
  const filas = [];
  for (let r = r0 + 1; r < v.length; r++) {
    if (v[r].some(x => x !== '' && x !== false && x !== null)) filas.push({ fila: r + 1, valores: v[r] });
  }
  return {
    filaEncabezado: r0 + 1,
    encabezados: enc,
    titulosArriba: r0 > 0 ? v[r0 - 1] : [],
    filas: filas,
    /** Columna (1-based) cuyo encabezado es igual al texto o, si no hay, empieza por él. */
    col: texto => {
      const k = sigbeNorm_(texto);
      let i = enc.indexOf(k);
      if (i === -1) i = enc.findIndex(e => e.indexOf(k) === 0);
      return i === -1 ? 0 : i + 1;
    },
  };
}

/**
 * Lista de asistencia. Sesiones = columnas "M1_Sesión_1", "M8-2-Sesión_1"… seguidas de una "Asistencia…".
 * key = "M8-2|1" (módulo + parte + número de sesión): cada parte de M8 es una sesión distinta.
 */
function sigbeLeerHolcim_(sh) {
  const t = sigbeTabla_(sh, ['PLANTA', 'CEDULA']);
  const cols = {
    planta: t.col('PLANTA'), estado: t.col('ESTADO'), nombre: t.col('NOMBRE Y APELLIDO'), cedula: t.col('CEDULA'),
    certificado: t.col('CERTIFICADO'), fechaIngreso: t.col('FECHA DE INGRESO'), empresa: t.col('EMPRESA'),
    grupo: sigbeColCampo_(t, 'grupo'), clase1: sigbeColCampo_(t, 'clase1'), fechaRetiro: sigbeColCampo_(t, 'fechaRetiro'),
    obsRetiro: sigbeColCampo_(t, 'obsRetiro'), otras: sigbeColCampo_(t, 'otrasPlantas'),
  };
  const titulos = {};
  const sesiones = [];
  t.encabezados.forEach((e, i) => {
    const tm = String(t.titulosArriba[i] || '').match(/^\s*M(\d+)\s*:\s*([\s\S]*)$/);
    if (tm) titulos[tm[1]] = tm[2].replace(/\s+/g, ' ').trim();
    const m = e.match(/^M(\d+)(?:-(\d+))?[-_ ]*SESION[-_ ]*(\d+)$/);
    if (!m || String(t.encabezados[i + 1] || '').indexOf('ASISTENCIA') !== 0) return;
    const clave = 'M' + m[1] + (m[2] ? '-' + m[2] : '');
    sesiones.push({ key: clave + '|' + m[3], clave: clave, modulo: 'M' + m[1], parte: m[2] ? Number(m[2]) : 0, n: Number(m[3]), colFecha: i + 1, colAsis: i + 2 });
  });
  sesiones.forEach(s => { s.titulo = titulos[s.modulo.slice(1)] || ''; });

  const personas = [];
  t.filas.forEach(f => {
    const v = f.valores;
    const planta = String(v[cols.planta - 1] || '').trim();
    const nombre = String(cols.nombre ? v[cols.nombre - 1] || '' : '').trim();
    if (!nombre || !planta || sigbeNorm_(planta).indexOf('TOTAL') === 0) return;
    personas.push({
      fila: f.fila, valores: v, planta: planta, nombre: nombre,
      estado: cols.estado ? String(v[cols.estado - 1] || '').trim() : '',
      cedula: sigbeTexto_(v[cols.cedula - 1]),
      certificado: cols.certificado ? sigbeTexto_(v[cols.certificado - 1]) : '',
      fechaIngreso: cols.fechaIngreso ? sigbeTexto_(v[cols.fechaIngreso - 1]) : '',
      empresa: cols.empresa ? sigbeTexto_(v[cols.empresa - 1]) : '',
      grupo: cols.grupo ? sigbeTexto_(v[cols.grupo - 1]) : '',
      clase1: cols.clase1 ? sigbeTexto_(v[cols.clase1 - 1]) : '',
      fechaRetiro: cols.fechaRetiro ? sigbeTexto_(v[cols.fechaRetiro - 1]) : '',
      obsRetiro: cols.obsRetiro ? String(v[cols.obsRetiro - 1] || '').trim() : '',
      otras: cols.otras ? String(v[cols.otras - 1] || '').trim() : '',
    });
  });
  return { hoja: sh, filaEncabezado: t.filaEncabezado, cols: cols, sesiones: sesiones, personas: personas };
}

/** Contratistas. completo = true devuelve también fila, valores y columnas (para escribir). */
function sigbeLeerInhouse_(sh, completo) {
  const t = sigbeTabla_(sh, ['PLANTA', 'CEDULA']);
  const c = { planta: t.col('PLANTA'), contratista: t.col('CONTRATISTA') || t.col('EMPRESA'),
    nombre: t.col('NOMBRE Y APELLIDO'), cedula: t.col('CEDULA'), cert: t.col('CERTIFICADO'), estado: t.col('ESTADO'),
    fi: sigbeColCampo_(t, 'fechaIngreso'), gs: sigbeColCampo_(t, 'grupo'), c1: sigbeColCampo_(t, 'clase1'), fr: sigbeColCampo_(t, 'fechaRetiro'),
    or: sigbeColCampo_(t, 'obsRetiro', true), op: sigbeColCampo_(t, 'otrasPlantas', true) };
  const txt = (v, col) => col ? sigbeTexto_(v[col - 1]) : '';
  return t.filas
    .filter(f => c.nombre && String(f.valores[c.nombre - 1] || '').trim() && sigbeNorm_(f.valores[c.planta - 1]).indexOf('TOTAL') !== 0)
    .map(f => {
      const v = f.valores;
      const p = {
        r: f.fila, p: String(v[c.planta - 1] || '').trim(), k: c.contratista ? String(v[c.contratista - 1] || '').trim() : '',
        n: String(v[c.nombre - 1]).trim(), c: sigbeTexto_(v[c.cedula - 1]), ce: c.cert ? sigbeTexto_(v[c.cert - 1]) : '',
        e: c.estado ? String(v[c.estado - 1] || '').trim() : '',
        fi: txt(v, c.fi), gs: txt(v, c.gs), c1: txt(v, c.c1), fr: txt(v, c.fr), or: c.or ? String(v[c.or - 1] || '').trim() : '',
        op: c.op ? String(v[c.op - 1] || '').trim() : '',
      };
      if (completo) Object.assign(p, { fila: f.fila, valores: v, cols: c, nombre: p.n, cedula: p.c, planta: p.p });
      return p;
    });
}

/** Pestaña "Indicador." (o "Indicador"): acepta los encabezados nuevos y los anteriores. */
function sigbeLeerIndicador_(sh) {
  const t = sigbeTabla_(sh, ['PLANTA', 'EMPRESA']);
  const col = (...ks) => { for (let i = 0; i < ks.length; i++) { const x = t.col(ks[i]); if (x) return x; } return 0; };
  const c = { planta: col('PLANTA'), empresa: col('EMPRESA'), personas: col('TOTAL PERSONAS', 'TOTAL TRABAJADORES'),
    brig: col('TOTAL BRIGADISTAS', 'BRIGADISTAS ACTUALES'), meta: col('META', 'BRIGADISTAS REQUERIDOS'), brecha: col('BRECHA', 'GAP') };
  if (!c.personas || !c.brig) throw new Error('No se encontraron las columnas TOTAL PERSONAS y TOTAL BRIGADISTAS en "' + sh.getName() + '".');
  let planta = '';
  const filas = [];
  t.filas.forEach(f => {
    const v = f.valores;
    planta = String(v[c.planta - 1] || '').trim() || planta;
    const empresa = String(v[c.empresa - 1] || '').trim();
    if (!empresa || !planta) return;
    const per = sigbeNum_(v[c.personas - 1]), bri = sigbeNum_(v[c.brig - 1]);
    const meta = c.meta ? sigbeNum_(v[c.meta - 1]) : per * 0.2;
    filas.push({ p: planta, sede: sigbeSede_(planta), emp: empresa, tot: sigbeNorm_(empresa) === 'TOTAL' ? 1 : 0,
      per: per, bri: bri, meta: Math.round(meta * 10) / 10, bre: Math.round((c.brecha ? sigbeNum_(v[c.brecha - 1]) : meta - bri) * 10) / 10 });
  });
  return filas;
}

/**
 * "2026 Seguimiento": una fila por sesión dictada con la cantidad de asistentes. Sirve para comparar
 * con las marcas de la lista de asistencia. cl = módulo según el tema ('M8' para las de la 0256).
 */
function sigbeLeerSeguimiento_(sh) {
  const t = sigbeTabla_(sh, ['MODULO', 'CAPACITACION']);
  const c = { cap: t.col('CAPACITACION'), pl: t.col('PLANTAS') || t.col('PLANTA'), f: t.col('FECHA EJECUCION') || t.col('FECHA'),
    ah: t.col('ASISTENCIA HOLCIM'), ac: t.col('ASISTENCIA CONTRATISTAS'), tot: t.col('TOTAL BRIGADISTAS'), ej: t.col('EJECUCION'), inf: t.col('REVISION INFORME') || t.col('ENVIO INFORME') };
  const claves = { M1: ['PRIMER AUXILIO'], M2: ['PLANES DE PREVENCION', 'PLAN DE EMERGENCIA'], M3: ['SUSTANCIAS PELIGROSAS', 'MATPEL'], M4: ['ELECTRICO'],
    M5: ['ALTURAS', 'CONFINADOS'], M6: ['VEHICULAR'], M7: ['SISMO'], M8: ['0256', 'CONTRAINCENDIOS'], M9: ['ACUATICO'], M10: ['MINERIA'], M11: ['HARINA'] };
  return t.filas.map(f => {
    const v = f.valores, cap = String(v[c.cap - 1] || '').trim();
    if (!cap) return null;
    const n = sigbeNorm_(cap);
    const fecha = c.f ? v[c.f - 1] : '';
    return {
      cap: cap, pl: c.pl ? String(v[c.pl - 1] || '').trim() : '', f: sigbeTexto_(fecha),
      i: fecha instanceof Date ? Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      ah: c.ah ? sigbeNum_(v[c.ah - 1]) : 0, ac: c.ac ? sigbeNum_(v[c.ac - 1]) : 0, tot: c.tot ? sigbeNum_(v[c.tot - 1]) : 0,
      ej: c.ej ? String(v[c.ej - 1] || '').trim() : '', inf: c.inf ? String(v[c.inf - 1] || '').trim() : '',
      cl: Object.keys(claves).find(k => claves[k].some(x => n.indexOf(x) !== -1)) || '',
    };
  }).filter(Boolean);
}

/**
 * Cronograma: fila 1 = planta, fila 2 = sesión, fila 3 = campos (Fecha HOLCIM, Fecha AMBIPAR, # Brigadistas,
 * Estado, Observaciones). Devuelve { bloques, filas } con la forma que usan lnPlanta_/lnFilaModulo_.
 */
function sigbeLeerCronograma_(sh) {
  const nf = Math.min(Math.max(sh.getLastRow(), 4), SIGBE_FILAS_CRONOGRAMA);
  const rango = sh.getRange(1, 1, nf, Math.max(sh.getLastColumn(), 3));
  const v = rango.getValues(), d = rango.getDisplayValues(), bg = rango.getBackgrounds();
  const tz = Session.getScriptTimeZone();
  const bloques = [];
  let planta = '', b = null, n = 0;
  for (let c = 2; c < d[0].length; c++) {
    if (String(d[0][c]).trim()) { planta = String(d[0][c]).trim(); n = 0; }
    if (String(d[0][c]).trim() || String(d[1][c]).trim()) {
      n++;
      b = { planta: sigbeNorm_(planta), nombre: planta, sede: sigbeSede_(planta), n: n, sesion: (String(d[1][c]).trim() || 'Sesión ' + n).replace(/\s+/g, ' '), col: {} };
      bloques.push(b);
    }
    const k = sigbeNorm_(d[2][c]);
    if (b && k && b.col[k] === undefined) b.col[k] = c;
  }
  bloques.forEach(x => { x.cf = x.col['FECHA HOLCIM'] === undefined ? -1 : x.col['FECHA HOLCIM']; });
  const filas = [];
  let mes = '', k0256 = 0;
  for (let r = 3; r < d.length; r++) {
    if (String(d[r][0]).trim()) mes = String(d[r][0]).trim();
    const linea1 = String(d[r][1] || '').split('\n')[0].trim();
    if (!linea1) continue;
    const m = linea1.match(/^([^:]{1,20}):\s*(.*)$/);
    const pref = m ? sigbeNorm_(m[1]) : 'TODOS';
    const texto = sigbeNorm_(linea1);
    const tag = lnEtiquetaModulo_(texto); // módulos creados desde la app: "NOMBRE (M12)"
    let clave = tag;
    if (!clave && texto.indexOf('0256') !== -1) clave = 'M8-' + (++k0256);
    else if (!clave) Object.keys(LN_MODULOS).some(x => x !== 'M8' && texto.indexOf(LN_MODULOS[x]) !== -1 && (clave = x));
    filas.push({
      fila: r + 1, mes: mes, nombre: (m ? m[2] : linea1).replace(/\s*\(M\d+\)\s*/i, ' ').trim(), prefijo: m ? m[1].trim() : 'TODOS', texto: texto, clave: clave, tag: tag,
      lineas: pref === 'TODOS' ? null : pref.split(/\s*(?:&|,|\/|\bY\b)\s*/).filter(String),
      celdas: bloques.map(x => {
        const extra = campo => { const c = x.col[campo]; if (c === undefined) return ''; if (v[r][c] instanceof Date) return sigbeTexto_(v[r][c]); const t = String(d[r][c]).trim(); return t === '-' ? '' : t; };
        const base = { estado: extra('ESTADO'), ambipar: extra('FECHA AMBIPAR'), obs: extra('OBSERVACIONES'), brig: extra('# BRIGADISTAS') };
        if (x.cf < 0) return Object.assign(base, { tipo: 'vacio' });
        const txt = String(d[r][x.cf]).trim(), val = v[r][x.cf];
        if (txt === '-' || sigbeEsGris_(bg[r][x.cf])) return Object.assign(base, { tipo: 'noaplica', estado: '' });
        if (val instanceof Date) return Object.assign(base, { tipo: 'fecha', fecha: val, iso: Utilities.formatDate(val, tz, 'yyyy-MM-dd') });
        return Object.assign(base, { tipo: 'vacio' });
      }),
    });
  }
  return { bloques: bloques, filas: filas, v: v, d: d, bg: bg };
}

function sigbeBuscarPersona_(personas, cedula, nombre, fila) {
  const dig = x => String(x || '').replace(/\D/g, '');
  const ced = dig(cedula), mismoNombre = p => sigbeNorm_(p.nombre) === sigbeNorm_(nombre);
  // Sin cédula solo se busca entre quienes tampoco tienen cédula (antes podía caer en otra persona del mismo nombre en otra planta)
  const candidatos = personas.filter(p => ced ? dig(p.cedula) === ced : !dig(p.cedula) && mismoNombre(p));
  const porNombre = candidatos.filter(mismoNombre);
  if (porNombre.length > 1 && fila) return porNombre.find(p => p.fila === Number(fila)) || null; // homónimos: la fila que vio la pantalla
  if (porNombre.length) return ced || porNombre.length === 1 ? porNombre[0] : null;
  return ced && candidatos.length === 1 ? candidatos[0] : null; // misma cédula aunque el nombre se haya corregido
}

/** Un texto que empieza con = o + Google lo guardaría como fórmula: se guarda como texto. */
function sigbeTxt_(v) {
  return typeof v === 'string' && /^[=+]/.test(v) ? "'" + v : v;
}

/** Fondo gris (como las celdas "-" del cronograma): tonos entre #505050 y #d0d0d0 con r≈g≈b. */
function sigbeEsGris_(color) {
  const m = String(color || '').match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
  if (!m) return false;
  const r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
  return Math.abs(r - g) < 14 && Math.abs(g - b) < 14 && r >= 0x50 && r <= 0xd0;
}

// ═════════════════════════════ UTILIDADES ═════════════════════════════

/** Sede a la que pertenece un nombre de planta de cualquier hoja ("AGG - MONDOÑEDO" → "Mondoñedo"). */
function sigbeSede_(planta) {
  const n = sigbeNorm_(planta);
  const s = SIGBE_SEDES.find(x => x[1].some(k => n.indexOf(k) !== -1));
  return s ? s[0] : String(planta || '').trim();
}

function sigbeListaValidacion_(celda) {
  const dv = celda.getDataValidation();
  if (!dv || dv.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return null;
  return dv.getCriteriaValues()[0].map(String);
}

function sigbeUnicos_(lista) {
  return lista.map(x => String(x || '').trim()).filter((x, i, a) => x && a.indexOf(x) === i).sort();
}

function sigbeNorm_(x) {
  return String(x === null || x === undefined ? '' : x)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ').trim().toUpperCase();
}

function sigbeNum_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v || '').replace('%', '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function sigbeNumOTexto_(v) {
  const s = String(v === undefined ? '' : v).trim();
  return /^\d+$/.test(s) ? Number(s) : s;
}

function sigbeTexto_(v, conHora) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), conHora ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy');
  if (typeof v === 'number') return String(Math.round(v * 100) / 100);
  return v === null || v === undefined ? '' : String(v).trim();
}

function sigbeHoy_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/** "dd/MM/yyyy" → "yyyy-MM-dd" (para ordenar y comparar). */
function sigbeIso_(txt) {
  const m = String(txt).match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return m ? m[3] + '-' + m[2] + '-' + m[1] : '';
}

/** "2026-10-19" (del formulario) → fecha real de la hoja. */
function sigbeFecha_(s) {
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : s;
}
