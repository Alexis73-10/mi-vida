/**
 * App "Mi vida": una sola app para el celular con todos los registros (finanzas, proyectos, documentos y más).
 *
 * No guarda datos propios. Muestra el resumen de cada hoja y, para registrar, dibuja las preguntas del
 * formulario de Google de cada módulo y las envía a ese mismo formulario.
 *
 * Versión plantilla: no trae datos de nadie. Las hojas y el formulario los crea la función instalar() de Codigo.gs.
 * Todo lo de este archivo empieza por "app" para no chocar con los nombres de Codigo.gs.
 */

const APP_MODULOS = [
  {
    // La hoja de finanzas es la hoja donde está pegado este código; el formulario lo crea instalar().
    id: 'finanzas', nombre: 'Finanzas', icono: '💰',
    resumen: 'appResumenFinanzas_'
  },
  {
    // Hoja creada por la app la primera vez (Proyectos y Eventos). Los gastos de proyectos van en
    // Finanzas > Movimientos, columna K "Proyecto"; los eventos, además, en su Google Calendar.
    id: 'proyectos', nombre: 'Proyectos', icono: '📁', especial: true,
    resumen: 'appResumenProyectos_'
  }
];

/** Id de la hoja de finanzas (la guarda instalar() de Codigo.gs). */
function appFinId_() {
  const id = PropertiesService.getScriptProperties().getProperty('LIBRO_ID');
  if (id) return id;
  const activa = SpreadsheetApp.getActive();
  if (activa) return activa.getId();
  throw new Error('Falta instalar: abre Apps Script y ejecuta la función "instalar".');
}
function appFin_() { return SpreadsheetApp.openById(appFinId_()); }

/** Cuentas (banco, billetera, efectivo…) tal como están en la pestaña Cuentas de la hoja. */
function appCuentas_() { return cuentas_(); }

const APP_COL_PROYECTO = 11; // K en Movimientos
const APP_COL_FACTURA = 12;  // L en Movimientos
const APP_AVISO_DIAS = 5;    // días antes de un vencimiento para avisar
const APP_ZONA = 'America/Bogota';
const APP_PRES_CERCA = 0.8;  // alerta de presupuesto al 80 % del tope

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Mi vida')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setFaviconUrl('https://ssl.gstatic.com/docs/spreadsheets/favicon3.ico')
    // Permite abrirla dentro de la página instalable (PWA) que la carga en pantalla completa.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function appModulo_(id) {
  const m = APP_MODULOS.filter(function (x) { return x.id === id; })[0];
  if (!m) throw new Error('No existe el módulo ' + id);
  if (m.id === 'finanzas') {
    m.hojaId = appFinId_();
    m.formId = PropertiesService.getScriptProperties().getProperty('FORM_ID');
    if (!m.formId) throw new Error('Falta instalar: ejecuta la función "instalar" en Apps Script.');
  }
  return m;
}

/* ───────────── Pantalla de inicio y resúmenes ───────────── */

/**
 * Datos de la pantalla de inicio: cada módulo con su resumen, los vencimientos y el presupuesto.
 * Si una parte falla, sale con su error y las demás siguen.
 */
function appInicio() {
  const mods = APP_MODULOS.map(function (x) {
    const m = x.id === 'finanzas' ? Object.assign(x, { hojaId: appFinId_() }) : x;
    let resumen;
    try { resumen = globalThis[m.resumen](m); } catch (e) { resumen = { error: String(e.message || e) }; }
    return { id: m.id, nombre: m.nombre, icono: m.icono, resumen: resumen, especial: !!m.especial,
             hojaUrl: 'https://docs.google.com/spreadsheets/d/' + (m.hojaId || appHojaProyectosId_()) + '/edit' };
  });
  const r = { mods: mods, avisoDias: APP_AVISO_DIAS };
  try { r.venc = appVencimientos_(); } catch (e) { r.venc = { error: String(e.message || e) }; }
  try { r.pres = appPresupuesto_(); } catch (e) { r.pres = { error: String(e.message || e) }; }
  r.regs = appRegDefs_();
  r.gemini = !!appGeminiClave_();
  try { r.rapido = appDatosRapido_(); } catch (e) { r.rapido = { error: String(e.message || e) }; }
  try { r.correo = appCorreo(); } catch (e) { r.correo = { error: String(e.message || e) }; }
  try { appAsegurarActivador_(); appFacturasPendientes_(); } catch (e) { /* no impide abrir la app */ }
  return r;
}

/** Lee pares "etiqueta | valor" de un rango y los agrupa en bloques separados por filas vacías. */
function appBloques_(valores) {
  const bloques = [];
  let actual = null;
  valores.forEach(function (f) {
    const a = String(f[0] || '').trim(), b = String(f[1] || '').trim();
    if (!a && !b) { actual = null; return; }
    if (!actual) { actual = { titulo: '', filas: [] }; bloques.push(actual); }
    if (!b && !actual.filas.length && !actual.titulo) { actual.titulo = a; return; }
    actual.filas.push([a, b, String(f[2] || '').trim()]);
  });
  return bloques.filter(function (x) { return x.titulo || x.filas.length; });
}

function appResumenFinanzas_(m) {
  const libro = SpreadsheetApp.openById(m.hojaId);
  const res = libro.getSheetByName('Resumen').getRange('A2:C40').getDisplayValues();
  const mov = libro.getSheetByName('Movimientos');
  const n = mov.getLastRow();
  let ultimos = [];
  if (n > 1) {
    const desde = Math.max(2, n - 7);
    ultimos = mov.getRange(desde, 1, n - desde + 1, 7).getDisplayValues()
      .filter(function (f) { return f[0] || f[6]; })
      .reverse()
      .map(function (f) { return { fecha: f[0], tipo: f[1], cuenta: f[2], destino: f[3], cat: f[4], desc: f[5], valor: f[6] }; });
  }
  return { bloques: appBloques_(res), ultimos: ultimos };
}

/* ───────────── Formularios ───────────── */

/** Describe el formulario del módulo por secciones, con los saltos entre secciones. */
function appFormulario(id, refrescar) {
  const m = appModulo_(id);
  const cache = CacheService.getUserCache();
  const clave = 'form_' + id;
  if (!refrescar) {
    const c = cache.get(clave);
    if (c) return JSON.parse(c);
  }
  const form = FormApp.openById(m.formId);
  const IT = FormApp.ItemType, NAV = FormApp.PageNavigationType;
  const items = form.getItems();

  // Índice de sección de cada salto de página.
  const paginaDe = {};
  let p = 0;
  items.forEach(function (it) { if (it.getType() === IT.PAGE_BREAK) paginaDe[it.getId()] = ++p; });

  function nav_(tipo, destino) {
    if (tipo === NAV.SUBMIT) return { tipo: 'enviar' };
    if (tipo === NAV.GO_TO_PAGE && destino) return { tipo: 'ir', pagina: paginaDe[destino.getId()] };
    if (tipo === NAV.RESTART) return { tipo: 'ir', pagina: 0 };
    return { tipo: 'seguir' };
  }

  const paginas = [{ titulo: form.getTitle(), ayuda: form.getDescription(), preguntas: [], fin: { tipo: 'seguir' } }];
  items.forEach(function (it) {
    const t = it.getType();
    const base = { id: it.getId(), titulo: it.getTitle(), ayuda: it.getHelpText() };
    const pag = paginas[paginas.length - 1];
    if (t === IT.PAGE_BREAK) {
      const pb = it.asPageBreakItem();
      // El salto de página define a dónde va la sección anterior al terminarla.
      pag.fin = nav_(pb.getPageNavigationType(), pb.getGoToPage());
      paginas.push({ titulo: base.titulo, ayuda: base.ayuda, preguntas: [], fin: { tipo: 'seguir' } });
      return;
    }
    let q = null;
    if (t === IT.TEXT) q = { tipo: 'texto', obligatoria: it.asTextItem().isRequired() };
    else if (t === IT.PARAGRAPH_TEXT) q = { tipo: 'parrafo', obligatoria: it.asParagraphTextItem().isRequired() };
    else if (t === IT.DATE) q = { tipo: 'fecha', obligatoria: it.asDateItem().isRequired() };
    else if (t === IT.DATETIME) q = { tipo: 'fechahora', obligatoria: it.asDateTimeItem().isRequired() };
    else if (t === IT.TIME) q = { tipo: 'hora', obligatoria: it.asTimeItem().isRequired() };
    else if (t === IT.SCALE) {
      const s = it.asScaleItem();
      q = { tipo: 'escala', obligatoria: s.isRequired(), min: s.getLowerBound(), max: s.getUpperBound() };
    } else if (t === IT.MULTIPLE_CHOICE || t === IT.LIST) {
      const c = t === IT.LIST ? it.asListItem() : it.asMultipleChoiceItem();
      q = { tipo: t === IT.LIST ? 'lista' : 'opcion', obligatoria: c.isRequired(),
            otra: t === IT.MULTIPLE_CHOICE && c.hasOtherOption(),
            opciones: c.getChoices().map(function (ch) {
              let nv = null;
              try { nv = nav_(ch.getPageNavigationType(), ch.getGotoPage()); } catch (e) { nv = null; }
              return { valor: ch.getValue(), nav: nv };
            }) };
      q.salta = q.opciones.some(function (o) { return o.nav && o.nav.tipo !== 'seguir'; });
    } else if (t === IT.CHECKBOX) {
      const c = it.asCheckboxItem();
      q = { tipo: 'casillas', obligatoria: c.isRequired(), otra: c.hasOtherOption(),
            opciones: c.getChoices().map(function (ch) { return { valor: ch.getValue() }; }) };
    } else if (t === IT.SECTION_HEADER) q = { tipo: 'titulo' };
    else if (t === IT.FILE_UPLOAD) q = { tipo: 'archivo' };
    else q = { tipo: 'otro' };
    pag.preguntas.push(Object.assign(base, q));
  });

  const res = { modulo: id, nombre: m.nombre, paginas: paginas, url: form.getPublishedUrl() };
  try { cache.put(clave, JSON.stringify(res), 600); } catch (e) { /* demasiado grande para la caché */ }
  return res;
}

/**
 * Envía las respuestas al formulario del módulo, como si se llenara en Google Forms.
 * respuestas: [{id, valor}] solo de las secciones que se recorrieron.
 */
function appEnviar(id, respuestas, foto) {
  const m = appModulo_(id);
  const form = FormApp.openById(m.formId);
  const IT = FormApp.ItemType;
  const resp = form.createResponse();
  let n = 0;
  respuestas.forEach(function (r) {
    const v = r.valor;
    if (v === null || v === undefined || v === '' || (Array.isArray(v) && !v.length)) return;
    const it = form.getItemById(r.id);
    if (!it) return;
    const t = it.getType();
    let ir = null;
    if (t === IT.TEXT) ir = it.asTextItem().createResponse(String(v));
    else if (t === IT.PARAGRAPH_TEXT) ir = it.asParagraphTextItem().createResponse(String(v));
    else if (t === IT.MULTIPLE_CHOICE) ir = it.asMultipleChoiceItem().createResponse(String(v));
    else if (t === IT.LIST) ir = it.asListItem().createResponse(String(v));
    else if (t === IT.CHECKBOX) ir = it.asCheckboxItem().createResponse(v.map(String));
    else if (t === IT.SCALE) ir = it.asScaleItem().createResponse(parseInt(v, 10));
    else if (t === IT.DATE) ir = it.asDateItem().createResponse(appFecha_(v));
    else if (t === IT.DATETIME) ir = it.asDateTimeItem().createResponse(new Date(v));
    else if (t === IT.TIME) { const h = String(v).split(':'); ir = it.asTimeItem().createResponse(+h[0], +h[1]); }
    if (ir) { resp.withItemResponse(ir); n++; }
  });
  if (!n) throw new Error('No hay respuestas para guardar.');
  const enviada = resp.submit();
  const res = { ok: true };
  if (foto && foto.base64 && id === 'finanzas') {
    const url = appGuardarFoto_(foto);
    res.factura = appEnlazarFactura_(enviada.getTimestamp(), url) ? 'enlazada' : 'pendiente';
  }
  return res;
}

/** "aaaa-mm-dd" -> fecha a mediodía (evita que el cambio de zona horaria la mueva de día). */
function appFecha_(s) {
  const p = String(s).split('-');
  return new Date(+p[0], +p[1] - 1, +p[2], 12);
}

/* ───────────── Proyectos ───────────── */

/** Abre (o crea la primera vez) la hoja "Mi vida - Proyectos". */
function appHojaProyectos_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('APP_PROYECTOS_ID');
  if (id) return SpreadsheetApp.openById(id);
  const libro = SpreadsheetApp.create('Mi vida - Proyectos');
  const p = libro.getSheets()[0].setName('Proyectos');
  p.getRange(1, 1, 1, 4).setValues([['Proyecto', 'Estado', 'Descripción', 'Creado el']]).setFontWeight('bold');
  p.setFrozenRows(1);
  const e = libro.insertSheet('Eventos');
  e.getRange(1, 1, 1, 8).setValues([['Fecha', 'Hora inicio', 'Hora fin', 'Evento', 'Proyecto', 'Notas',
                                      'Id en Google Calendar', 'Creado el']]).setFontWeight('bold');
  e.setFrozenRows(1);
  props.setProperty('APP_PROYECTOS_ID', libro.getId());
  return libro;
}

function appHojaProyectosId_() { return appHojaProyectos_().getId(); }

function appListaProyectos_(libro) {
  const sh = libro.getSheetByName('Proyectos');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(function (f) { return f[0]; })
    .map(function (f) { return { nombre: String(f[0]), estado: String(f[1] || 'Activo'), desc: String(f[2] || '') }; });
}

/** Gastos con proyecto en Finanzas > Movimientos: { proyecto: {total, filas[]} }. */
function appGastosPorProyecto_() {
  const sh = appFin_().getSheetByName('Movimientos');
  const n = sh.getLastRow();
  const res = {};
  if (n < 2) return res;
  const v = sh.getRange(2, 1, n - 1, APP_COL_PROYECTO).getValues();
  const d = sh.getRange(2, 1, n - 1, 7).getDisplayValues();
  v.forEach(function (f, i) {
    const p = String(f[APP_COL_PROYECTO - 1] || '');
    if (!p) return;
    const r = res[p] || (res[p] = { total: 0, filas: [] });
    const val = typeof f[6] === 'number' ? f[6] : 0;
    r.total += f[1] === 'Ingreso' ? -val : val;
    r.filas.push({ fecha: d[i][0], tipo: d[i][1], cuenta: d[i][2], desc: d[i][5] || d[i][4], valor: d[i][6] });
  });
  return res;
}

function appEventos_(libro) {
  const sh = libro.getSheetByName('Eventos');
  if (sh.getLastRow() < 2) return [];
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(function (f) { return f[0] instanceof Date && f[0] >= hoy; })
    .sort(function (a, b) { return a[0] - b[0]; })
    .map(function (f) {
      return { fecha: Utilities.formatDate(f[0], 'America/Bogota', 'dd/MM/yyyy'),
               inicio: appHora_(f[1]), fin: appHora_(f[2]), titulo: String(f[3]), proyecto: String(f[4] || ''),
               notas: String(f[5] || '') };
    });
}

function appHora_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'America/Bogota', 'HH:mm');
  return String(v || '');
}

function appResumenProyectos_() {
  const libro = appHojaProyectos_();
  const gastos = appGastosPorProyecto_();
  const eventos = appEventos_(libro);
  const proyectos = appListaProyectos_(libro).map(function (p) {
    const g = gastos[p.nombre] || { total: 0, filas: [] };
    return Object.assign(p, { total: g.total, gastos: g.filas.slice(-10).reverse(),
      eventos: eventos.filter(function (e) { return e.proyecto === p.nombre; }) });
  });
  return { proyectos: proyectos, eventos: eventos.slice(0, 10), cuentas: appCuentas_(),
           categorias: appCategoriasGasto_() };
}

function appCategoriasGasto_() {
  try {
    return appFin_().getSheetByName('Categorías').getDataRange().getValues().slice(1)
      .filter(function (f) { return f[0] && f[1] === 'Gasto'; }).map(function (f) { return String(f[0]); });
  } catch (e) { return ['Otros gastos']; }
}

function appNuevoProyecto(nombre, desc) {
  nombre = String(nombre || '').trim();
  if (!nombre) throw new Error('Escribe el nombre del proyecto.');
  const libro = appHojaProyectos_();
  if (appListaProyectos_(libro).some(function (p) { return p.nombre.toLowerCase() === nombre.toLowerCase(); })) {
    throw new Error('Ya existe un proyecto con ese nombre.');
  }
  libro.getSheetByName('Proyectos').appendRow([nombre, 'Activo', desc || '', new Date()]);
  return { ok: true };
}

function appCambiarEstadoProyecto(nombre, estado) {
  const sh = appHojaProyectos_().getSheetByName('Proyectos');
  const col = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < col.length; i++) {
    if (String(col[i][0]) === nombre) { sh.getRange(i + 1, 2).setValue(estado); return { ok: true }; }
  }
  throw new Error('No encontré el proyecto.');
}

/** Crea el evento en el calendario principal de Google y lo anota en la pestaña Eventos. */
function appNuevoEvento(ev) {
  if (!ev.titulo || !ev.fecha) throw new Error('Falta el nombre o la fecha del evento.');
  const f = String(ev.fecha).split('-').map(Number);
  const cal = CalendarApp.getDefaultCalendar();
  const desc = (ev.proyecto ? 'Proyecto: ' + ev.proyecto + '\n' : '') + (ev.notas || '');
  let evento;
  if (ev.inicio) {
    const hi = ev.inicio.split(':').map(Number);
    const ini = new Date(f[0], f[1] - 1, f[2], hi[0], hi[1]);
    let fin;
    if (ev.fin) { const hf = ev.fin.split(':').map(Number); fin = new Date(f[0], f[1] - 1, f[2], hf[0], hf[1]); }
    if (!fin || fin <= ini) fin = new Date(ini.getTime() + 3600000);
    evento = cal.createEvent(ev.titulo, ini, fin, { description: desc });
  } else {
    evento = cal.createAllDayEvent(ev.titulo, new Date(f[0], f[1] - 1, f[2]), { description: desc });
  }
  if (ev.aviso) evento.addPopupReminder(parseInt(ev.aviso, 10));
  appHojaProyectos_().getSheetByName('Eventos').appendRow([
    new Date(f[0], f[1] - 1, f[2], 12), ev.inicio || 'Todo el día', ev.fin || '', ev.titulo, ev.proyecto || '',
    ev.notas || '', evento.getId(), new Date()]);
  return { ok: true };
}

/**
 * Gasto de un proyecto: queda en Finanzas > Movimientos (una sola vez) con el proyecto en la columna K.
 * g: {proyecto, valor, cuenta, categoria, desc, fecha}
 */
function appGastoProyecto(g) {
  if (!g.proyecto) throw new Error('Escoge el proyecto.');
  return appMovimiento(g);
}

/**
 * Registra un movimiento directo en Finanzas > Movimientos (H = "App"). Lo usan el gasto rápido, "Ya lo pagué"
 * y los gastos de proyectos. g: {tipo: Gasto|Ingreso|Pago de deuda, valor, cuenta, categoria, desc, fecha, proyecto, foto}
 */
function appMovimiento(g) {
  const valor = Number(String(g.valor || '').replace(/[^0-9]/g, ''));
  if (!valor) throw new Error('Escribe el valor.');
  if (appCuentas_().indexOf(g.cuenta) === -1) throw new Error('Escoge la cuenta.');
  const fecha = g.fecha ? appFecha_(g.fecha) : appFecha_(Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd'));
  const tipo = g.tipo === 'Ingreso' || g.tipo === 'Pago de deuda' ? g.tipo : 'Gasto';
  if (tipo === 'Pago de deuda' && !g.categoria) throw new Error('Falta la deuda.');
  const fila = [fecha, tipo, g.cuenta, '', g.categoria || (tipo === 'Ingreso' ? 'Otros ingresos' : 'Otros gastos'),
                g.desc || (g.proyecto ? 'Proyecto ' + g.proyecto : ''), valor, 'App', new Date()];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = appFin_().getSheetByName('Movimientos');
    if (sh.getMaxColumns() < APP_COL_PROYECTO) sh.insertColumnsAfter(sh.getMaxColumns(), APP_COL_PROYECTO - sh.getMaxColumns());
    const cab = sh.getRange(1, APP_COL_PROYECTO);
    if (!cab.getValue()) cab.setValue('Proyecto').setFontWeight('bold');
    const colA = sh.getRange('A1:A' + sh.getMaxRows()).getValues();
    let n = colA.length;
    while (n > 1 && colA[n - 1][0] === '') n--;
    if (n + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
    sh.getRange(n + 1, 1, 1, fila.length).setValues([fila]);
    if (g.proyecto) sh.getRange(n + 1, APP_COL_PROYECTO).setValue(g.proyecto);
    if (g.foto && g.foto.base64) appPonerFactura_(sh, n + 1, appGuardarFoto_(g.foto));
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/* ───────────── Fechas ───────────── */

function appHoy_() {
  const p = Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM-dd').split('-');
  return new Date(+p[0], +p[1] - 1, +p[2]);
}
function appDiasHasta_(f) { return Math.round((f.getTime() - appHoy_().getTime()) / 86400000); }
function appFmt_(d) { return Utilities.formatDate(d, APP_ZONA, 'dd/MM/yyyy'); }
function appNum_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v || '').replace(/[^0-9,]/g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}
function appFechaDe_(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
}
/** Índice de la primera columna cuyo encabezado cumple la expresión, o -1. */
function appCol_(cab, re) {
  for (let i = 0; i < cab.length; i++) if (re.test(String(cab[i]))) return i;
  return -1;
}

/* ───────────── Vencimientos ───────────── */

/**
 * Próximos pagos y vencimientos (30 días): pagos frecuentes, cuotas de deudas, débitos automáticos
 * y registros con fecha. Un pago del mes que ya está en Movimientos no sale.
 */
function appVencimientos_() {
  const hoy = appHoy_();
  const y = hoy.getFullYear(), m = hoy.getMonth();
  const fin = appFin_();
  const items = [];

  // Descripciones de lo registrado este mes, para saber qué ya se pagó.
  const mov = fin.getSheetByName('Movimientos');
  const n = mov.getLastRow();
  const pagado = [];
  if (n > 1) {
    mov.getRange(2, 1, n - 1, 6).getValues().forEach(function (f) {
      if (f[0] instanceof Date && f[0].getFullYear() === y && f[0].getMonth() === m) {
        pagado.push((String(f[4]) + ' | ' + String(f[5])).toLowerCase());
      }
    });
  }
  const yaPagado = function (txt) {
    txt = txt.toLowerCase();
    return pagado.some(function (p) { return p.indexOf(txt) > -1; });
  };
  const fechaDelMes = function (dia, mes) {
    const ultimo = new Date(y, mes + 1, 0).getDate();
    return new Date(y, mes, Math.min(dia, ultimo));
  };

  /** Agrega un pago mensual. auto = débito automático (se registra solo, nunca queda "vencido"). */
  function mensual(o) {
    if (!o.dia) return;
    if (o.desde && o.desde > fechaDelMes(o.dia, m + 1)) return;
    if (o.hasta && o.hasta < hoy) return;
    let f = fechaDelMes(o.dia, m);
    if (yaPagado(o.marca) || (o.auto && f < hoy) || appSaltado_(o.saltar, f)) f = fechaDelMes(o.dia, m + 1);
    if (appSaltado_(o.saltar, f)) f = fechaDelMes(o.dia, m + 2);
    const pagar = o.pagar ? Object.assign({ mes: appMesClave_(f) }, o.pagar) : null;
    items.push({ titulo: o.titulo, fecha: appFmt_(f), dias: appDiasHasta_(f), valor: o.valor || 0,
                 cuenta: o.cuenta || '', tipo: o.tipo, auto: !!o.auto, pagar: pagar });
  }

  // Pagos frecuentes (arriendo, servicios). Día: columna con "Día" o, si no hay, "y el N" en las notas.
  const frec = fin.getSheetByName('Pagos frecuentes');
  if (frec) {
    const v = frec.getDataRange().getValues();
    const cab = v[0], cDia = appCol_(cab, /d[ií]a/i), cNota = appCol_(cab, /nota/i), cFuera = appCol_(cab, /pagados por fuera/i);
    v.slice(1).forEach(function (f, i) {
      if (!f[0]) return;
      let dia = cDia > -1 ? parseInt(f[cDia], 10) : 0;
      if (!dia && cNota > -1) { const mm = String(f[cNota]).match(/y el (\d{1,2})/i); if (mm) dia = +mm[1]; }
      // "Meses pagados por fuera": meses ya pagados que no deben descontar saldo (p. ej. antes de empezar el registro).
      mensual({ titulo: String(f[0]), dia: dia, valor: appNum_(f[1]), marca: String(f[0]), tipo: 'Pago frecuente',
                saltar: cFuera > -1 ? String(f[cFuera] || '') : '',
                pagar: { tipo: 'Gasto', categoria: String(f[2] || 'Otros gastos'), desc: String(f[0]), valor: appNum_(f[1]), frecFila: i + 2 } });
    });
  }

  // Cuotas de deudas.
  const deu = fin.getSheetByName('Deudas');
  if (deu) {
    const v = deu.getDataRange().getValues();
    const cab = v[0], cDia = appCol_(cab, /d[ií]a/i), cCuota = appCol_(cab, /cuota/i), cFalta = appCol_(cab, /falta/i);
    v.slice(1).forEach(function (f) {
      if (!f[0] || f[0] === 'Total' || cDia < 0) return;
      if (cFalta > -1 && f[cFalta] !== '' && appNum_(f[cFalta]) <= 0) return;
      mensual({ titulo: 'Cuota ' + f[0], dia: parseInt(f[cDia], 10), valor: cCuota > -1 ? appNum_(f[cCuota]) : 0,
                marca: String(f[0]), tipo: 'Deuda',
                pagar: { tipo: 'Pago de deuda', categoria: String(f[0]), desc: 'Cuota', valor: cCuota > -1 ? appNum_(f[cCuota]) : 0 } });
    });
  }

  // Débitos automáticos de Finanzas: A concepto, B valor, C día, D cuenta, F desde, G hasta.
  const fij = fin.getSheetByName('Gastos fijos');
  if (fij) {
    fij.getDataRange().getValues().slice(1).forEach(function (f) {
      if (!f[0]) return;
      mensual({ titulo: String(f[0]), dia: parseInt(f[2], 10), valor: appNum_(f[1]), cuenta: String(f[3] || ''),
                desde: appFechaDe_(f[5]), hasta: appFechaDe_(f[6]), saltar: f[8], marca: 'Fijo: ' + f[0], tipo: 'Débito automático', auto: true });
    });
  }

  // Documentos, garantías, estudios, préstamos y pendientes (hoja "Mi vida - Registros").
  try { Array.prototype.push.apply(items, appRegVencimientos_()); } catch (e) { /* no tapa lo demás */ }

  items.sort(function (a, b) { return a.dias - b.dias; });
  const proximos = items.filter(function (i) { return i.dias <= Math.max(30, i.aviso || 0) || (i.moto && i.dias <= 45); });

  // Débitos automáticos de los próximos días que no alcanzan con el saldo de la cuenta.
  const saldos = appSaldos_(fin);
  const porCuenta = {};
  items.forEach(function (i) {
    if (i.auto && i.cuenta && i.dias >= 0 && i.dias <= APP_AVISO_DIAS) porCuenta[i.cuenta] = (porCuenta[i.cuenta] || 0) + i.valor;
  });
  const saldoBajo = Object.keys(porCuenta).filter(function (c) { return c in saldos && saldos[c] < porCuenta[c]; })
    .map(function (c) { return { cuenta: c, saldo: saldos[c], necesita: porCuenta[c] }; });

  return { items: proximos, saldoBajo: saldoBajo };
}

/** Saldo actual de cada cuenta, leído de Resumen (filas con el nombre de la cuenta). */
function appSaldos_(fin) {
  const res = {};
  fin.getSheetByName('Resumen').getRange('A1:B30').getValues().forEach(function (f) {
    if (appCuentas_().indexOf(String(f[0])) > -1 && f[1] !== '') res[String(f[0])] = appNum_(f[1]);
  });
  return res;
}

/* ───────────── Presupuesto ───────────── */

/** Abre (o crea) la pestaña Presupuesto en Finanzas y agrega las categorías de gasto que falten. */
function appHojaPresupuesto_() {
  const fin = appFin_();
  let sh = fin.getSheetByName('Presupuesto');
  if (!sh) {
    sh = fin.insertSheet('Presupuesto');
    sh.getRange(1, 1, 1, 4).setValues([['Categoría', 'Tope mensual (COP)', 'Gastado este mes', '% usado']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 220); sh.setColumnWidths(2, 3, 150);
    sh.getRange('B2:C200').setNumberFormat('$#,##0');
    sh.getRange('D2:D200').setNumberFormat('0%');
    sh.getRange('B2:B200').setBackground('#e8f0fe');
  }
  const cats = appCategoriasGasto_();
  const n = sh.getLastRow();
  const ya = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (f) { return String(f[0]); }) : [];
  const faltan = cats.filter(function (c) { return ya.indexOf(c) === -1; });
  if (faltan.length) {
    const desde = n + 1;
    sh.getRange(desde, 1, faltan.length, 1).setValues(faltan.map(function (c) { return [c]; }));
    const fC = [], fD = [];
    for (let r = desde; r < desde + faltan.length; r++) {
      fC.push(['=IF(A' + r + '="","",SUMIFS(Movimientos!G:G,Movimientos!B:B,"Gasto",Movimientos!E:E,A' + r +
               ',Movimientos!A:A,">="&(EOMONTH(TODAY(),-1)+1),Movimientos!A:A,"<"&(EOMONTH(TODAY(),0)+1)))']);
      fD.push(['=IF(N(B' + r + ')=0,"",C' + r + '/B' + r + ')']);
    }
    sh.getRange(desde, 3, faltan.length, 1).setFormulas(fC);
    sh.getRange(desde, 4, faltan.length, 1).setFormulas(fD);
  }
  return sh;
}

/** Presupuesto del mes: por categoría con tope, cuánto va gastado y si está cerca o pasado. */
function appPresupuesto_() {
  const sh = appHojaPresupuesto_();
  const n = sh.getLastRow();
  const topes = {};
  const orden = [];
  if (n > 1) sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (f) {
    if (!f[0]) return;
    orden.push(String(f[0]));
    topes[String(f[0])] = appNum_(f[1]);
  });
  // Gastado del mes, calculado aquí para no depender del recálculo de la hoja.
  const hoy = appHoy_();
  const mov = appFin_().getSheetByName('Movimientos');
  const gastado = {};
  if (mov.getLastRow() > 1) {
    mov.getRange(2, 1, mov.getLastRow() - 1, 7).getValues().forEach(function (f) {
      if (f[1] !== 'Gasto' || !(f[0] instanceof Date)) return;
      if (f[0].getFullYear() !== hoy.getFullYear() || f[0].getMonth() !== hoy.getMonth()) return;
      gastado[f[4]] = (gastado[f[4]] || 0) + appNum_(f[6]);
    });
  }
  const filas = orden.map(function (c) {
    const tope = topes[c] || 0, g = gastado[c] || 0, pct = tope ? g / tope : 0;
    return { cat: c, tope: tope, gastado: g, pct: pct,
             estado: !tope ? '' : pct >= 1 ? 'pasado' : pct >= APP_PRES_CERCA ? 'cerca' : 'bien' };
  });
  const conTope = filas.filter(function (f) { return f.tope; });
  return { filas: filas, conTope: conTope.length,
           alertas: conTope.filter(function (f) { return f.estado !== 'bien'; }),
           totalTope: conTope.reduce(function (a, f) { return a + f.tope; }, 0),
           totalGastado: conTope.reduce(function (a, f) { return a + f.gastado; }, 0),
           hojaUrl: 'https://docs.google.com/spreadsheets/d/' + appFinId_() + '/edit#gid=' + sh.getSheetId() };
}

/** Guarda los topes que se escriben en la app. topes: {categoría: valor} (vacío o 0 = sin tope). */
function appGuardarTopes(topes) {
  const sh = appHojaPresupuesto_();
  const n = sh.getLastRow();
  if (n < 2) return { ok: true };
  const cats = sh.getRange(2, 1, n - 1, 2).getValues();
  const nuevos = cats.map(function (f) {
    const c = String(f[0]);
    if (!(c in topes)) return [f[1]];
    const v = appNum_(topes[c]);
    return [v || ''];
  });
  sh.getRange(2, 2, nuevos.length, 1).setValues(nuevos);
  return { ok: true };
}

/* ───────────── Avisos diarios por correo ───────────── */

/** Crea el activador diario de avisos si no existe (configurar() de Codigo.gs puede borrarlo). */
function appAsegurarActivador_() {
  const hay = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'appAvisosDiarios'; });
  if (!hay) ScriptApp.newTrigger('appAvisosDiarios').timeBased().everyDays(1).atHour(7).inTimezone(APP_ZONA).create();
}

/**
 * Todos los días a las 7 a. m.: correo si hay pagos que vencen en los próximos días, débitos que no alcanzan
 * con el saldo, o categorías cerca o pasadas del tope.
 * Los avisos de presupuesto se mandan una vez por categoría y nivel en el mes.
 */
function appAvisosDiarios() {
  const lineas = [];
  // Primero el correo, para que lo que encuentre salga hoy mismo en la app.
  let correo = null;
  try { correo = appCorreoRevisar(); } catch (e) { lineas.push('• No pude revisar tu correo: ' + (e.message || e)); }
  try { appSincronizarCalendario(); } catch (e) { lineas.push('• No pude actualizar el calendario de vencimientos: ' + (e.message || e)); }
  const v = appVencimientos_();
  v.items.filter(function (i) { return !i.moto && i.dias <= (i.aviso || APP_AVISO_DIAS) && (!i.auto || i.dias >= 0); })
    .forEach(function (i) {
      const cuando = i.dias < 0 ? 'venció hace ' + (-i.dias) + ' días' : i.dias === 0 ? 'vence hoy' :
                     i.dias === 1 ? 'vence mañana' : 'vence en ' + i.dias + ' días';
      lineas.push('• ' + i.titulo + (i.valor ? ' (' + appPesos_(i.valor) + ')' : '') + ': ' + cuando + ', ' + i.fecha +
                  (i.auto ? '. Se debita solo de ' + i.cuenta + '.' : '.'));
    });
  v.saldoBajo.forEach(function (s) {
    lineas.push('• Ojo: en ' + s.cuenta + ' hay ' + appPesos_(s.saldo) + ' y los débitos automáticos de los próximos días suman ' +
                appPesos_(s.necesita) + '.');
  });

  const props = PropertiesService.getScriptProperties();
  const mes = Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM');
  const enviados = JSON.parse(props.getProperty('APP_PRES_AVISADOS') || '{}');
  if (enviados.mes !== mes) { enviados.mes = mes; enviados.ya = {}; }
  appPresupuesto_().alertas.forEach(function (a) {
    const clave = a.cat + '|' + a.estado;
    if (enviados.ya[clave]) return;
    enviados.ya[clave] = true;
    lineas.push('• Presupuesto de ' + a.cat + ': llevas ' + appPesos_(a.gastado) + ' de ' + appPesos_(a.tope) +
                ' (' + Math.round(a.pct * 100) + ' %)' + (a.estado === 'pasado' ? '. Ya te pasaste del tope.' : '.'));
  });
  props.setProperty('APP_PRES_AVISADOS', JSON.stringify(enviados));
  if (correo && correo.items && correo.items.length) {
    lineas.push('• En tu correo hay ' + correo.items.length + ' cosas por pasar al calendario o a Pendientes: ' +
                correo.items.slice(0, 5).map(function (i) { return i.titulo; }).join('; ') + '.');
  }

  if (!lineas.length) return;
  const url = ScriptApp.getService().getUrl();
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'Mi vida: ' + lineas.length + (lineas.length === 1 ? ' aviso' : ' avisos') + ' para hoy',
    body: lineas.join('\n') + (url ? '\n\nAbrir la app: ' + url : '')
  });
}

function appPesos_(n) { return '$' + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/* ───────────── Fotos de facturas ───────────── */

/** Guarda la foto en la carpeta "Mi vida - Facturas" de Drive y devuelve su enlace. */
function appGuardarFoto_(foto) {
  const props = PropertiesService.getScriptProperties();
  let carpeta = null;
  const id = props.getProperty('APP_FACTURAS_ID');
  if (id) { try { carpeta = DriveApp.getFolderById(id); } catch (e) { carpeta = null; } }
  if (!carpeta) {
    carpeta = DriveApp.createFolder('Mi vida - Facturas');
    props.setProperty('APP_FACTURAS_ID', carpeta.getId());
  }
  const nombre = Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM-dd HHmm') + ' ' +
                 String(foto.nombre || 'factura').replace(/[\\/:*?"<>|]/g, '').slice(0, 60);
  const blob = Utilities.newBlob(Utilities.base64Decode(foto.base64), foto.tipo || 'image/jpeg', nombre);
  return carpeta.createFile(blob).getUrl();
}

function appPonerFactura_(sh, fila, url) {
  const cab = sh.getRange(1, APP_COL_FACTURA);
  if (!cab.getValue()) cab.setValue('Factura').setFontWeight('bold');
  sh.getRange(fila, APP_COL_FACTURA).setFormula('=HYPERLINK("' + url + '","Ver factura")');
}

/**
 * Busca en Movimientos la fila que escribió alEnviarFinanzas para ese envío (H = "Formulario",
 * I = hora del envío) y le pone el enlace. Espera hasta ~25 s; si no aparece, queda pendiente.
 */
function appEnlazarFactura_(ts, url) {
  for (let i = 0; i < 10; i++) {
    Utilities.sleep(2500);
    if (appBuscarYEnlazar_(ts.getTime(), url)) return true;
  }
  const props = PropertiesService.getScriptProperties();
  const pend = JSON.parse(props.getProperty('APP_FACTURAS_PEND') || '[]');
  pend.push({ ts: ts.getTime(), url: url });
  props.setProperty('APP_FACTURAS_PEND', JSON.stringify(pend));
  return false;
}

function appBuscarYEnlazar_(tsMs, url) {
  const sh = appFin_().getSheetByName('Movimientos');
  const n = sh.getLastRow();
  if (n < 2) return false;
  const desde = Math.max(2, n - 40);
  const v = sh.getRange(desde, 8, n - desde + 1, 2).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i][0] === 'Formulario' && v[i][1] instanceof Date && Math.abs(v[i][1].getTime() - tsMs) < 3000) {
      appPonerFactura_(sh, desde + i, url);
      return true;
    }
  }
  return false;
}

/** Reintenta enlazar las fotos que quedaron pendientes. */
function appFacturasPendientes_() {
  const props = PropertiesService.getScriptProperties();
  const pend = JSON.parse(props.getProperty('APP_FACTURAS_PEND') || '[]');
  if (!pend.length) return;
  const quedan = pend.filter(function (p) {
    return !appBuscarYEnlazar_(p.ts, p.url) && Date.now() - p.ts < 7 * 86400000;
  });
  props.setProperty('APP_FACTURAS_PEND', JSON.stringify(quedan));
}

/* ───────────── Registros: documentos, garantías, estudios y préstamos ───────────── */

/**
 * Cada registro es una pestaña de la hoja "Mi vida - Registros", que la app crea la primera vez.
 * Los campos de tipo "archivo" guardan la foto o el PDF en Drive ("Mi vida - Documentos") y dejan el enlace.
 * Para agregar un registro nuevo basta con una entrada aquí: la app dibuja su lista y su formulario.
 */
const APP_REGISTROS = [
  {
    id: 'documentos', nombre: 'Documentos', icono: '🪪', hoja: 'Documentos', titulo: 'doc',
    ayuda: 'Licencia, tarjeta de propiedad, SOAT, pólizas, contratos… con su fecha de vencimiento.',
    campos: [
      { k: 'doc', l: 'Documento', t: 'texto', req: true, ej: 'Ej.: Licencia de conducción' },
      { k: 'tipo', l: 'Tipo', t: 'opcion', ops: ['Licencia', 'Tarjeta de propiedad', 'SOAT', 'Póliza', 'Contrato', 'Identificación', 'Otro'] },
      { k: 'num', l: 'Número o entidad', t: 'texto', ej: 'Opcional' },
      { k: 'vence', l: 'Vence el', t: 'fecha', ayuda: 'Déjala vacía si no vence.' },
      { k: 'aviso', l: 'Avisarme cuántos días antes', t: 'numero', def: 30 },
      { k: 'archivo', l: 'Foto o PDF', t: 'archivo' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  },
  {
    id: 'garantias', nombre: 'Garantías', icono: '🧾', hoja: 'Garantías', titulo: 'prod',
    ayuda: 'Lo que compras, con su factura y hasta cuándo tiene garantía.',
    campos: [
      { k: 'prod', l: 'Producto', t: 'texto', req: true, ej: 'Ej.: Audífonos' },
      { k: 'tienda', l: 'Tienda', t: 'texto' },
      { k: 'compra', l: 'Fecha de compra', t: 'fecha', req: true, def: 'hoy' },
      { k: 'valor', l: 'Valor', t: 'pesos' },
      { k: 'meses', l: 'Meses de garantía', t: 'numero', req: true, def: 12 },
      { k: 'vence', l: 'Garantía hasta', t: 'calculado' },
      { k: 'archivo', l: 'Foto de la factura', t: 'archivo' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  },
  {
    id: 'estudios', nombre: 'Estudios', icono: '📚', hoja: 'Estudios', titulo: 'tarea',
    ayuda: 'Tareas y entregas de tus cursos, con fecha y estado.',
    estado: { k: 'estado', fin: 'Entregado' },
    campos: [
      { k: 'tarea', l: 'Tarea o entrega', t: 'texto', req: true, ej: 'Ej.: Taller 2' },
      { k: 'curso', l: 'Curso o materia', t: 'texto' },
      { k: 'entrega', l: 'Fecha de entrega', t: 'fecha' },
      { k: 'estado', l: 'Estado', t: 'opcion', ops: ['Pendiente', 'En curso', 'Entregado'], def: 'Pendiente' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  },
  {
    id: 'prestamos', nombre: 'Préstamos', icono: '🤝', hoja: 'Préstamos', titulo: 'que',
    ayuda: 'Lo que prestaste o te prestaron (plata, herramientas, cosas), a quién y desde cuándo.',
    estado: { k: 'estado', fin: 'Devuelto' },
    campos: [
      { k: 'que', l: '¿Qué?', t: 'texto', req: true, ej: 'Ej.: Taladro' },
      { k: 'sentido', l: '¿Quién prestó?', t: 'opcion', ops: ['Yo presté', 'Me prestaron'], req: true },
      { k: 'persona', l: 'Persona', t: 'texto', req: true },
      { k: 'desde', l: 'Desde', t: 'fecha', def: 'hoy' },
      { k: 'devolver', l: 'Devolver antes de', t: 'fecha', ayuda: 'Opcional.' },
      { k: 'valor', l: 'Valor (si es plata)', t: 'pesos' },
      { k: 'estado', l: 'Estado', t: 'opcion', ops: ['Pendiente', 'Devuelto'], def: 'Pendiente' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  },
  {
    id: 'metas', nombre: 'Metas de ahorro', icono: '🐷', hoja: 'Metas', titulo: 'meta',
    ayuda: 'Para qué estás ahorrando y cuánto llevas. Toca una meta para abonarle.',
    campos: [
      { k: 'meta', l: 'Meta', t: 'texto', req: true, ej: 'Ej.: Viaje de vacaciones' },
      { k: 'objetivo', l: 'Cuánto necesitas', t: 'pesos', req: true },
      { k: 'ahorrado', l: 'Cuánto llevas', t: 'pesos', def: 0 },
      { k: 'fecha', l: 'Para cuándo', t: 'fecha', ayuda: 'Opcional.' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  },
  {
    id: 'pendientes', nombre: 'Pendientes', icono: '✅', hoja: 'Pendientes', titulo: 'tarea',
    ayuda: 'Tareas con fecha límite, incluidas las que salen de tu correo.',
    estado: { k: 'estado', fin: 'Hecho' },
    campos: [
      { k: 'tarea', l: 'Pendiente', t: 'texto', req: true, ej: 'Ej.: Pagar la matrícula' },
      { k: 'limite', l: 'Fecha límite', t: 'fecha' },
      { k: 'estado', l: 'Estado', t: 'opcion', ops: ['Pendiente', 'Hecho'], def: 'Pendiente' },
      { k: 'origen', l: 'De dónde salió', t: 'texto' },
      { k: 'notas', l: 'Notas', t: 'area' }
    ]
  }
];

function appRegDef_(id) {
  const d = APP_REGISTROS.filter(function (x) { return x.id === id; })[0];
  if (!d) throw new Error('No existe el registro ' + id);
  return d;
}

/** Abre (o crea la primera vez) la hoja "Mi vida - Registros" y se asegura de que tenga todas las pestañas. */
function appHojaRegistros_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('APP_REGISTROS_ID');
  let libro = null;
  if (id) { try { libro = SpreadsheetApp.openById(id); } catch (e) { libro = null; } }
  let nueva = false;
  if (!libro) { libro = SpreadsheetApp.create('Mi vida - Registros'); nueva = true; props.setProperty('APP_REGISTROS_ID', libro.getId()); }
  APP_REGISTROS.forEach(function (d, i) {
    if (libro.getSheetByName(d.hoja)) return;
    const sh = nueva && i === 0 ? libro.getSheets()[0].setName(d.hoja) : libro.insertSheet(d.hoja);
    const cab = d.campos.map(function (c) { return c.l; }).concat(['Creado el']);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  return libro;
}

/** Filas de un registro como objetos { fila, k: valor mostrado, _fechas }. */
function appRegFilas_(libro, d) {
  const sh = libro.getSheetByName(d.hoja);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const nc = d.campos.length;
  const v = sh.getRange(2, 1, n - 1, nc).getValues();
  const t = sh.getRange(2, 1, n - 1, nc).getDisplayValues();
  const out = [];
  v.forEach(function (f, i) {
    if (!f[0]) return;
    const o = { fila: i + 2, _f: {} };
    d.campos.forEach(function (c, j) {
      o[c.k] = t[i][j];
      if (f[j] instanceof Date) o._f[c.k] = new Date(f[j].getFullYear(), f[j].getMonth(), f[j].getDate());
    });
    out.push(o);
  });
  return out;
}

/** Fecha que vence y días de aviso de una fila, según el registro. null si no aplica. */
function appRegVence_(d, o) {
  const st = d.estado && o[d.estado.k] === d.estado.fin;
  if (st) return null;
  if (d.id === 'documentos') return o._f.vence ? { f: o._f.vence, aviso: parseInt(o.aviso, 10) || 30, t: 'Vence: ' + o.doc } : null;
  if (d.id === 'garantias') return o._f.vence ? { f: o._f.vence, aviso: 15, t: 'Garantía: ' + o.prod, hasta: -3 } : null;
  if (d.id === 'estudios') return o._f.entrega ? { f: o._f.entrega, aviso: 3, t: 'Entrega: ' + o.tarea + (o.curso ? ' (' + o.curso + ')' : '') } : null;
  if (d.id === 'pendientes') return o._f.limite ? { f: o._f.limite, aviso: 2, t: o.tarea } : null;
  if (d.id === 'prestamos') return o._f.devolver ? { f: o._f.devolver, aviso: 3,
    t: (o.sentido === 'Me prestaron' ? 'Devolver ' + o.que + ' a ' : 'Te deben devolver ' + o.que + ': ') + o.persona } : null;
  return null;
}

/** Vencimientos de los registros, en el mismo formato de appVencimientos_. */
function appRegVencimientos_() {
  const libro = appHojaRegistros_();
  const items = [];
  APP_REGISTROS.forEach(function (d) {
    appRegFilas_(libro, d).forEach(function (o) {
      const v = appRegVence_(d, o);
      if (!v) return;
      const dias = appDiasHasta_(v.f);
      if (v.hasta != null && dias < v.hasta) return;
      if (dias > Math.max(30, v.aviso)) return;
      items.push({ titulo: v.t, fecha: appFmt_(v.f), dias: dias, valor: 0, cuenta: '', tipo: d.nombre, aviso: v.aviso,
                   reg: d.id, fila: o.fila });
    });
  });
  return items;
}

/** Lista de un registro para la app (más recientes primero; los terminados al final). */
function appRegLista(id) {
  const d = appRegDef_(id);
  const libro = appHojaRegistros_();
  const filas = appRegFilas_(libro, d).map(function (o) {
    const v = appRegVence_(d, o);
    o.dias = v ? appDiasHasta_(v.f) : null;
    o.aviso = o.aviso; o.terminado = !!(d.estado && o[d.estado.k] === d.estado.fin);
    delete o._f;
    return o;
  });
  filas.sort(function (a, b) {
    if (a.terminado !== b.terminado) return a.terminado ? 1 : -1;
    if (a.dias != null && b.dias != null) return a.dias - b.dias;
    if (a.dias != null) return -1;
    if (b.dias != null) return 1;
    return b.fila - a.fila;
  });
  return { filas: filas, hojaUrl: libro.getUrl() + '#gid=' + libro.getSheetByName(d.hoja).getSheetId() };
}

/** Definiciones para la app (sin funciones). */
function appRegDefs_() {
  return APP_REGISTROS.map(function (d) {
    return { id: d.id, nombre: d.nombre, icono: d.icono, ayuda: d.ayuda, titulo: d.titulo, campos: d.campos, estado: d.estado || null };
  });
}

/** Guarda una fila nueva o cambia una existente (datos.fila). foto = { base64, tipo, nombre } opcional. */
function appRegGuardar(id, datos, foto) {
  const d = appRegDef_(id);
  const libro = appHojaRegistros_();
  const sh = libro.getSheetByName(d.hoja);
  const fila = [];
  d.campos.forEach(function (c) {
    let v = datos[c.k];
    v = v == null ? '' : String(v).trim();
    if (c.req && !v && c.t !== 'calculado') throw new Error('Falta: ' + c.l);
    if (c.t === 'fecha') v = v ? appFecha_(v) : '';
    else if (c.t === 'numero' || c.t === 'pesos') {
      if (v && !/^[0-9.]+$/.test(v)) throw new Error('Escribe solo números en: ' + c.l);
      v = v ? Number(v.replace(/\./g, '')) : '';
    }
    fila.push(v);
  });
  // Garantía: fecha de compra + meses.
  if (d.id === 'garantias') {
    const iC = appRegIdx_(d, 'compra'), iM = appRegIdx_(d, 'meses'), iV = appRegIdx_(d, 'vence');
    const c = fila[iC];
    fila[iV] = c ? new Date(c.getFullYear(), c.getMonth() + (Number(fila[iM]) || 0), c.getDate(), 12) : '';
  }
  const iA = appRegIdx_(d, 'archivo');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let r = Number(datos.fila) || 0;
    if (iA > -1) {
      if (foto && foto.base64) fila[iA] = '=HYPERLINK("' + appGuardarDoc_(foto, fila[0]) + '";"Ver archivo")';
      else if (r) fila[iA] = sh.getRange(r, iA + 1).getFormula() || sh.getRange(r, iA + 1).getValue();
    }
    if (r) {
      if (r < 2 || r > sh.getLastRow()) throw new Error('Ese registro ya no existe.');
      sh.getRange(r, 1, 1, fila.length).setValues([fila]);
    } else {
      r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, fila.length + 1).setValues([fila.concat([new Date()])]);
    }
    d.campos.forEach(function (c, j) {
      if (c.t === 'fecha' || c.t === 'calculado') sh.getRange(r, j + 1).setNumberFormat('dd/mm/yyyy');
      if (c.t === 'pesos') sh.getRange(r, j + 1).setNumberFormat('$#,##0');
    });
  } finally { lock.releaseLock(); }
  return true;
}

function appRegIdx_(d, k) {
  for (let i = 0; i < d.campos.length; i++) if (d.campos[i].k === k) return i;
  return -1;
}

/** Cambia el estado (Entregado, Devuelto…) de una fila. */
function appRegEstado(id, fila, estado) {
  const d = appRegDef_(id);
  const i = d.estado ? appRegIdx_(d, d.estado.k) : -1;
  if (i < 0) throw new Error('Este registro no tiene estado.');
  appHojaRegistros_().getSheetByName(d.hoja).getRange(Number(fila), i + 1).setValue(estado);
  return true;
}

/** Guarda un documento en la carpeta "Mi vida - Documentos" de Drive y devuelve su enlace. */
function appGuardarDoc_(foto, titulo) {
  const props = PropertiesService.getScriptProperties();
  let carpeta = null;
  const id = props.getProperty('APP_DOCUMENTOS_ID');
  if (id) { try { carpeta = DriveApp.getFolderById(id); } catch (e) { carpeta = null; } }
  if (!carpeta) { carpeta = DriveApp.createFolder('Mi vida - Documentos'); props.setProperty('APP_DOCUMENTOS_ID', carpeta.getId()); }
  const ext = (String(foto.nombre || '').match(/\.[a-z0-9]+$/i) || ['.jpg'])[0];
  const nombre = String(titulo || 'documento').replace(/[\\/:*?"<>|]/g, '').slice(0, 60) + ' ' +
                 Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM-dd') + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(foto.base64), foto.tipo || 'image/jpeg', nombre);
  return carpeta.createFile(blob).getUrl();
}

/* ───────────── Suscripciones y pagos fijos ───────────── */

/** Todo lo que se paga cada mes, leído de donde ya está: Gastos fijos y Pagos frecuentes. */
function appSuscripciones() {
  const fin = appFin_();
  const hoy = appHoy_();
  const lista = [];
  const vigente = function (desde, hasta) { return !(hasta && hasta < hoy); };
  const mesHoy = appMesClave_(hoy);
  const fij = fin.getSheetByName('Gastos fijos');
  if (fij) fij.getDataRange().getValues().slice(1).forEach(function (f, i) {
    if (!f[0] || !vigente(appFechaDe_(f[5]), appFechaDe_(f[6]))) return;
    lista.push({ nombre: String(f[0]), valor: appNum_(f[1]), dia: String(f[2] || ''), cuenta: String(f[3] || ''),
                 cat: String(f[4] || ''), tipo: 'Débito automático', origen: 'Finanzas', fila: i + 2, auto: true,
                 saltado: String(f[8] || '').indexOf(mesHoy) > -1 });
  });
  const frec = fin.getSheetByName('Pagos frecuentes');
  if (frec) {
    const v = frec.getDataRange().getValues();
    const cDia = appCol_(v[0], /d[ií]a/i);
    v.slice(1).forEach(function (f) {
      if (!f[0]) return;
      lista.push({ nombre: String(f[0]), valor: appNum_(f[1]), dia: cDia > -1 ? String(f[cDia] || '') : '', cuenta: '',
                   cat: '', tipo: 'Lo pagas tú', origen: 'Finanzas' });
    });
  }
  const total = lista.reduce(function (s, x) { return s + (x.saltado ? 0 : x.valor); }, 0);
  return { lista: lista, total: total, cuentas: appCuentas_(), categorias: appCategoriasGasto_(),
           hojaUrl: fin.getUrl() + '#gid=' + (fij ? fij.getSheetId() : 0) };
}

/**
 * Agrega una suscripción a Finanzas > Gastos fijos. Desde ahí el script de finanzas la registra sola cada mes,
 * así que no hay que anotarla en ningún otro lado.
 */
function appNuevaSuscripcion(s) {
  const nombre = String(s.nombre || '').trim();
  const valor = Number(String(s.valor || '').replace(/\./g, ''));
  const dia = parseInt(s.dia, 10);
  if (!nombre) throw new Error('Escribe el nombre.');
  if (!valor) throw new Error('Escribe el valor mensual.');
  if (!(dia >= 1 && dia <= 31)) throw new Error('El día de cobro va de 1 a 31.');
  if (appCuentas_().indexOf(s.cuenta) < 0) throw new Error('Escoge la cuenta.');
  const sh = appFin_().getSheetByName('Gastos fijos');
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 8).setValues([[nombre, valor, dia, s.cuenta, s.categoria || 'Suscripciones',
    appHoy_(), '', 'Agregado desde la app.']]);
  sh.getRange(r, 2).setNumberFormat('$#,##0');
  sh.getRange(r, 6).setNumberFormat('dd/mm/yyyy');
  return true;
}

/* ───────────── Buscador ───────────── */

/** Busca un texto en todas las secciones. Devuelve hasta 40 resultados { sec, icono, texto, detalle, ir }. */
function appBuscar(q) {
  q = String(q || '').trim().toLowerCase();
  if (q.length < 2) return [];
  const norm = function (s) { return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); };
  const nq = norm(q);
  const res = [];
  const add = function (o) { if (res.length < 40) res.push(o); };
  const tiene = function (arr) { return arr.some(function (x) { return norm(x).indexOf(nq) > -1; }); };

  let libroReg = null;
  try { libroReg = appHojaRegistros_(); } catch (e) {}
  if (libroReg) APP_REGISTROS.forEach(function (d) {
    try {
      appRegFilas_(libroReg, d).forEach(function (o) {
        const vals = d.campos.map(function (c) { return o[c.k]; });
        if (tiene(vals)) add({ sec: d.nombre, icono: d.icono, texto: o[d.titulo],
          detalle: d.campos.slice(1, 4).map(function (c) { return o[c.k]; }).filter(String).join(' · '), ir: d.id, fila: o.fila });
      });
    } catch (e) { /* sigue con lo demás */ }
  });
  try {
    appSuscripciones().lista.forEach(function (s) {
      if (tiene([s.nombre, s.cat, s.cuenta])) add({ sec: 'Pagos fijos', icono: '🔁', texto: s.nombre,
        detalle: appPesos_(s.valor) + (s.dia ? ' · día ' + s.dia : ''), ir: 'suscripciones' });
    });
  } catch (e) {}
  try {
    const p = appResumenProyectos_();
    p.proyectos.forEach(function (x) { if (tiene([x.nombre, x.desc])) add({ sec: 'Proyectos', icono: '📁', texto: x.nombre, detalle: x.estado, ir: 'proyectos' }); });
    appEventos_(appHojaProyectos_()).forEach(function (e) {
      if (tiene([e.titulo, e.proyecto, e.notas])) add({ sec: 'Eventos', icono: '📅', texto: e.titulo, detalle: e.fecha + (e.proyecto ? ' · ' + e.proyecto : ''), ir: 'proyectos' });
    });
  } catch (e) {}
  try {
    const sh = appFin_().getSheetByName('Movimientos');
    const n = sh.getLastRow();
    if (n > 1) {
      const v = sh.getRange(2, 1, n - 1, APP_COL_PROYECTO).getDisplayValues();
      for (let i = v.length - 1; i >= 0 && res.length < 40; i--) {
        const f = v[i];
        if (f[0] && tiene([f[4], f[5], f[2], f[APP_COL_PROYECTO - 1]]))
          add({ sec: 'Finanzas', icono: '💰', texto: f[5] || f[4], detalle: f[0] + ' · ' + f[1] + ' · ' + f[6] + ' · ' + f[2], ir: 'finanzas' });
      }
    }
  } catch (e) {}
  return res;
}

/* ───────────── Correo: resumen diario de Gmail con Gemini ───────────── */

/**
 * Lee los correos de la bandeja Principal (sin spam ni promociones) de las últimas 24 horas y le pide a Gemini
 * que saque eventos, tareas y fechas límite. Lo encontrado queda en la pestaña "Correo" de "Mi vida - Registros",
 * donde la app lo muestra para pasarlo al calendario o a Pendientes.
 *
 * La clave de Gemini se guarda en Propiedades del script con el nombre GEMINI_API_KEY (la pega el dueño de la cuenta en Configuración del proyecto > Propiedades del script).
 * Corre dentro de appAvisosDiarios, así que no necesita un activador propio.
 */
const APP_CORREO_CAB = ['Revisado el', 'Tipo', 'Título', 'Fecha', 'Hora', 'De', 'Asunto', 'Enlace', 'Estado'];

function appHojaCorreo_() {
  const libro = appHojaRegistros_();
  let sh = libro.getSheetByName('Correo');
  if (!sh) {
    sh = libro.insertSheet('Correo');
    sh.getRange(1, 1, 1, APP_CORREO_CAB.length).setValues([APP_CORREO_CAB]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function appGeminiClave_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
}

/**
 * Llama a Gemini y devuelve el JSON que responde.
 * El plan gratis falla seguido con 503 (modelo saturado) o 429 (cupo del modelo), sobre todo en el Flash más
 * nuevo. Por eso prueba varios modelos en orden (primero el último que funcionó, luego los "lite", que son más
 * rápidos y menos saturados) y pide pensar lo mínimo para que responda en pocos segundos.
 */
function appGemini_(prompt, extra) {
  const clave = appGeminiClave_();
  if (!clave) throw new Error('Falta la clave de Gemini. Pégala en Propiedades del script (GEMINI_API_KEY).');
  const props = PropertiesService.getScriptProperties();
  const base = 'https://generativelanguage.googleapis.com/v1beta/';
  const partes = [{ text: prompt }].concat(extra || []);
  const cuerpo = function (pensar) {
    const gc = { responseMimeType: 'application/json', temperature: 0.2 };
    if (pensar) gc.thinkingConfig = pensar;
    return JSON.stringify({ contents: [{ role: 'user', parts: partes }], generationConfig: gc });
  };
  const llamar = function (modelo, pensar) {
    try {
      const r = UrlFetchApp.fetch(base + 'models/' + modelo + ':generateContent', {
        method: 'post', contentType: 'application/json', payload: cuerpo(pensar), muteHttpExceptions: true,
        headers: { 'x-goog-api-key': clave }
      });
      let json = {};
      try { json = JSON.parse(r.getContentText() || '{}'); } catch (e) { /* respuesta no JSON */ }
      return { code: r.getResponseCode(), json: json };
    } catch (e) { return { code: 0, json: { error: { message: String(e.message || e) } } }; }
  };
  /** Un modelo: primero pidiendo pensar poco; si el modelo no acepta esa opción (400), sin ella. */
  const probar = function (modelo) {
    let r = llamar(modelo, { thinkingLevel: 'minimal' });
    if (r.code === 400 && !/api key|api_key/i.test(JSON.stringify(r.json))) r = llamar(modelo, { thinkingBudget: 0 });
    if (r.code === 400 && !/api key|api_key/i.test(JSON.stringify(r.json))) r = llamar(modelo, null);
    return r;
  };

  const guardado = props.getProperty('APP_GEMINI_MODELO');
  let orden = [guardado, 'gemini-flash-lite-latest', 'gemini-flash-latest'];
  let listados = false;
  const inicio = Date.now();
  let ultimo = null;
  for (let k = 0; k < orden.length; k++) {
    const modelo = orden[k];
    if (!modelo || orden.indexOf(modelo) < k) continue;
    if (Date.now() - inicio > 45000) break; // no dejar la app "pensando" indefinidamente
    const r = probar(modelo);
    ultimo = r;
    if (r.code !== 200 && modelo === guardado) props.deleteProperty('APP_GEMINI_MODELO');
    if (r.code === 200) {
      if (modelo !== guardado) props.setProperty('APP_GEMINI_MODELO', modelo);
      const p = (((r.json.candidates || [])[0] || {}).content || {}).parts || [];
      const txt = p.filter(function (x) { return x.text && !x.thought; }).map(function (x) { return x.text; }).join('');
      try { return JSON.parse(txt.replace(/^```(json)?|```$/g, '').trim() || '{}'); }
      catch (e) { throw new Error('Gemini respondió algo que no entendí. Intenta otra vez.'); }
    }
    if (r.code === 400 && /api key|api_key/i.test(JSON.stringify(r.json))) throw new Error('Gemini rechazó la clave. Revisa que esté bien copiada en GEMINI_API_KEY.');
    if (r.code === 403) throw new Error('Gemini rechazó la clave (403). Revisa que esté bien copiada en GEMINI_API_KEY.');
    // 404 (ya no existe), 429 (cupo de ese modelo), 500/503 (saturado), 0 (sin conexión): probar el siguiente.
    if (!listados) {
      listados = true;
      try {
        const l = JSON.parse(UrlFetchApp.fetch(base + 'models?pageSize=200', { headers: { 'x-goog-api-key': clave }, muteHttpExceptions: true }).getContentText() || '{}');
        const ms = (l.models || []).filter(function (m) {
          return /flash/.test(m.name) && !/image|tts|audio|live|embedding|exp|preview/.test(m.name) &&
                 (m.supportedGenerationMethods || []).indexOf('generateContent') > -1;
        }).map(function (m) { return m.name.replace('models/', ''); });
        // Primero los lite (más rápidos), del más nuevo al más viejo; luego los Flash normales.
        const lite = ms.filter(function (m) { return /lite/.test(m); }).sort().reverse();
        const flash = ms.filter(function (m) { return !/lite/.test(m); }).sort().reverse();
        orden = orden.concat(lite.slice(0, 3), flash.slice(0, 3));
      } catch (e) { /* sin lista: se queda con los alias */ }
    }
  }
  if (ultimo && ultimo.code === 429) throw new Error('Se acabó el uso gratis de Gemini por ahora. Vuelve a intentar en un rato o mañana; mientras tanto llena los datos a mano.');
  throw new Error('Gemini está saturado en este momento (error ' + (ultimo ? ultimo.code : '?') + '). Intenta en unos minutos; mientras tanto puedes llenar los datos a mano.');
}

/** Para probar desde el editor: muestra en el registro qué modelo respondió. */
function appProbarGemini() {
  const t = Date.now();
  const r = appGemini_('Responde solo {"ok": true}');
  Logger.log(JSON.stringify(r) + ' · modelo ' + PropertiesService.getScriptProperties().getProperty('APP_GEMINI_MODELO') + ' · ' + (Date.now() - t) + ' ms');
}

/** Revisa el correo de las últimas horas. Devuelve lo mismo que appCorreo(). */
function appCorreoRevisar() {
  if (!appGeminiClave_()) return appCorreo();
  const props = PropertiesService.getScriptProperties();
  const ultima = Number(props.getProperty('APP_CORREO_ULTIMA') || 0);
  const desde = ultima ? Math.max(ultima, Date.now() - 3 * 86400000) : Date.now() - 86400000;
  const hilos = GmailApp.search('category:primary -in:spam -in:trash -in:chats after:' + Math.floor(desde / 1000), 0, 40);
  const correos = [];
  hilos.forEach(function (h) {
    h.getMessages().forEach(function (m) {
      if (m.getDate().getTime() < desde) return;
      correos.push({ id: h.getId(), de: m.getFrom(), asunto: m.getSubject(),
        fecha: Utilities.formatDate(m.getDate(), APP_ZONA, 'yyyy-MM-dd HH:mm'),
        texto: m.getPlainBody().replace(/\s+/g, ' ').slice(0, 1500) });
    });
  });
  let resumen = 'Sin correos nuevos en la bandeja Principal.';
  const sh = appHojaCorreo_();
  if (correos.length) {
    const hoy = Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM-dd (EEEE)');
    const prompt =
      'Eres el asistente personal del dueño de esta cuenta, en Colombia. Hoy es ' + hoy + '. Lee estos correos de su bandeja principal ' +
      'y responde SOLO un JSON así: {"resumen": "3 a 6 frases en español, tuteo, de lo importante", "items": [{"tipo": ' +
      '"evento" | "tarea" | "fecha_limite", "titulo": "corto y claro", "fecha": "AAAA-MM-DD o vacío", "hora": "HH:MM o vacío", ' +
      '"correo": número del correo}]}. Incluye solo cosas que pidan una acción o tengan fecha: reuniones, citas, entregas, ' +
      'pagos, vencimientos, trámites. No incluyas publicidad, boletines ni notificaciones sin acción. Si no hay nada, items vacío.\n\n' +
      correos.map(function (c, i) { return '#' + i + ' | De: ' + c.de + ' | ' + c.fecha + ' | Asunto: ' + c.asunto + '\n' + c.texto; }).join('\n\n');
    const r = appGemini_(prompt);
    resumen = String(r.resumen || resumen);
    const filas = (r.items || []).map(function (it) {
      const c = correos[Number(it.correo)] || {};
      const f = /^\d{4}-\d{2}-\d{2}$/.test(it.fecha || '') ? appFecha_(it.fecha) : '';
      return [new Date(), { evento: 'Evento', tarea: 'Tarea', fecha_limite: 'Fecha límite' }[it.tipo] || 'Tarea',
              String(it.titulo || c.asunto || ''), f, /^\d{1,2}:\d{2}$/.test(it.hora || '') ? it.hora : '',
              c.de || '', c.asunto || '', c.id ? 'https://mail.google.com/mail/u/0/#all/' + c.id : '', 'Nuevo'];
    }).filter(function (f) { return f[2]; });
    if (filas.length) {
      sh.getRange(sh.getLastRow() + 1, 1, filas.length, APP_CORREO_CAB.length).setValues(filas);
      sh.getRange(2, 4, sh.getLastRow() - 1, 1).setNumberFormat('dd/mm/yyyy');
    }
  }
  props.setProperty('APP_CORREO_ULTIMA', String(Date.now()));
  props.setProperty('APP_CORREO_RESUMEN', JSON.stringify({ texto: resumen.slice(0, 3000), cuando: Utilities.formatDate(new Date(), APP_ZONA, 'dd/MM/yyyy HH:mm'), correos: correos.length }));
  return appCorreo();
}

/** Lo que muestra la tarjeta de correo: resumen y lo encontrado que sigue sin atender. */
function appCorreo() {
  if (!appGeminiClave_()) return { sinClave: true };
  const res = JSON.parse(PropertiesService.getScriptProperties().getProperty('APP_CORREO_RESUMEN') || 'null');
  const sh = appHojaCorreo_();
  const n = sh.getLastRow();
  const items = [];
  if (n > 1) {
    const v = sh.getRange(2, 1, n - 1, APP_CORREO_CAB.length).getValues();
    v.forEach(function (f, i) {
      if (f[8] !== 'Nuevo') return;
      items.push({ fila: i + 2, tipo: f[1], titulo: String(f[2]), fecha: f[3] instanceof Date ? Utilities.formatDate(f[3], APP_ZONA, 'yyyy-MM-dd') : '',
                   hora: String(f[4] || ''), de: String(f[5]).replace(/<.*>/, '').trim(), asunto: String(f[6]), enlace: String(f[7]) });
    });
  }
  return { resumen: res, items: items.reverse().slice(0, 15) };
}

/** Pasa un hallazgo del correo al calendario o a Pendientes, o lo descarta. */
function appCorreoAccion(fila, accion) {
  const sh = appHojaCorreo_();
  const f = sh.getRange(Number(fila), 1, 1, APP_CORREO_CAB.length).getValues()[0];
  if (f[8] !== 'Nuevo') return appCorreo();
  const fecha = f[3] instanceof Date ? Utilities.formatDate(f[3], APP_ZONA, 'yyyy-MM-dd') : '';
  if (accion === 'calendario') {
    if (!fecha) throw new Error('No tiene fecha. Pásalo a Pendientes.');
    appNuevoEvento({ titulo: String(f[2]), proyecto: '', fecha: fecha, inicio: String(f[4] || ''), fin: '', aviso: '',
                     notas: 'Del correo: ' + f[6] + (f[7] ? '\n' + f[7] : '') });
  } else if (accion === 'pendiente') {
    appRegGuardar('pendientes', { tarea: String(f[2]), limite: fecha, estado: 'Pendiente', origen: 'Correo: ' + f[6], notas: String(f[7] || '') });
  }
  sh.getRange(Number(fila), 9).setValue(accion === 'calendario' ? 'En calendario' : accion === 'pendiente' ? 'En pendientes' : 'Descartado');
  return appCorreo();
}

/* ───────────── Saltar un mes de un pago automático ───────────── */

function appMesClave_(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }
function appSaltado_(lista, f) { return !!lista && String(lista).indexOf(appMesClave_(f)) > -1; }

/**
 * Marca (o desmarca) el mes actual como "sin cobro" en la columna I "Meses sin cobro" de Gastos fijos
 * . registrarGastosFijos de Codigo.gs no registra ese mes. Si el cobro del mes ya se había
 * registrado en Movimientos, se borra esa fila (solo la que creó el script de gastos fijos).
 */
function appSaltarMes(origen, fila, saltar) {
  const esMoto = false;
  const sh = appFin_().getSheetByName('Gastos fijos');
  fila = Number(fila);
  if (fila < 2 || fila > sh.getLastRow()) throw new Error('Ese pago ya no existe en la hoja.');
  const concepto = String(sh.getRange(fila, 1).getValue());
  const mes = appMesClave_(appHoy_());
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!sh.getRange(1, 9).getValue()) sh.getRange(1, 9).setValue('Meses sin cobro').setFontWeight('bold');
    const celda = sh.getRange(fila, 9);
    let meses = String(celda.getValue() || '').split(/[,\s]+/).filter(String);
    meses = meses.filter(function (x) { return x !== mes; });
    if (saltar) meses.push(mes);
    celda.setNumberFormat('@').setValue(meses.sort().join(', '));
    if (saltar) {
      // Borra el cobro de este mes si el script ya lo había registrado.
      const mov = appFin_().getSheetByName('Movimientos');
      const n = mov.getLastRow();
      if (n > 1) {
        const desc = 'Fijo: ' + (esMoto ? 'Moto ' : '') + concepto;
        const v = mov.getRange(2, 1, n - 1, 8).getValues();
        for (let i = v.length - 1; i >= 0; i--) {
          const f = v[i];
          if (f[0] instanceof Date && appMesClave_(f[0]) === mes && String(f[5]) === desc &&
              String(f[7]) === (esMoto ? 'Gastos fijos moto' : 'Gastos fijos')) mov.deleteRow(i + 2);
        }
      }
    }
  } finally { lock.releaseLock(); }
  return appSuscripciones();
}

/* ───────────── Gasto rápido, Gemini y más (mejoras de uso) ───────────── */

/** Datos para el formulario rápido: cuentas, categorías y las más usadas en los últimos 90 días. */
function appDatosRapido_() {
  const fin = appFin_();
  const cats = fin.getSheetByName('Categorías').getDataRange().getValues().slice(1).filter(function (f) { return f[0]; });
  const catGasto = cats.filter(function (f) { return f[1] === 'Gasto'; }).map(function (f) { return String(f[0]); });
  const catIngreso = cats.filter(function (f) { return f[1] === 'Ingreso'; }).map(function (f) { return String(f[0]); });
  const mov = fin.getSheetByName('Movimientos');
  const n = mov.getLastRow();
  const cuenta = { Gasto: {}, Ingreso: {} };
  const limite = new Date(Date.now() - 90 * 86400000);
  if (n > 1) {
    mov.getRange(Math.max(2, n - 400), 1, Math.min(n - 1, 400), 5).getValues().forEach(function (f) {
      if (f[0] instanceof Date && f[0] >= limite && cuenta[f[1]] && f[4]) cuenta[f[1]][f[4]] = (cuenta[f[1]][f[4]] || 0) + 1;
    });
  }
  const top = function (obj, lista) {
    const r = Object.keys(obj).filter(function (c) { return lista.indexOf(c) > -1; })
      .sort(function (a, b) { return obj[b] - obj[a]; }).slice(0, 6);
    lista.forEach(function (c) { if (r.length < 6 && r.indexOf(c) < 0) r.push(c); });
    return r;
  };
  let proyectos = [];
  try { proyectos = appListaProyectos_(appHojaProyectos_()).filter(function (p) { return p.estado !== 'Terminado'; }).map(function (p) { return p.nombre; }); } catch (e) {}
  return { cuentas: appCuentas_(), catGasto: catGasto, catIngreso: catIngreso,
           frecGasto: top(cuenta.Gasto, catGasto), frecIngreso: top(cuenta.Ingreso, catIngreso), proyectos: proyectos };
}

/** Entiende un gasto escrito o dictado ("almuerzo 15 mil en efectivo") y devuelve los campos para confirmar. */
function appInterpretarGasto(texto) {
  texto = String(texto || '').trim();
  if (!texto) throw new Error('Escribe qué gastaste o recibiste.');
  const d = appDatosRapido_();
  const hoy = Utilities.formatDate(new Date(), APP_ZONA, 'yyyy-MM-dd (EEEE)');
  const r = appGemini_('Hoy es ' + hoy + ' en Colombia. Convierte este registro de plata en JSON: "' + texto.replace(/"/g, "'") + '".\n' +
    'Responde SOLO {"tipo": "Gasto" o "Ingreso", "valor": número entero en pesos colombianos (15 mil = 15000, una luca = 1000), ' +
    '"cuenta": una de ' + JSON.stringify(d.cuentas) + ' o "" si no se dice, "categoria": una de ' +
    JSON.stringify(d.catGasto.concat(d.catIngreso)) + ' la más parecida, "desc": descripción corta, "fecha": "AAAA-MM-DD" (hoy si no se dice)}.');
  return appLimpiarSugerencia_(r, d);
}

/** Lee la foto o PDF de una factura y sugiere valor, fecha, categoría y descripción. */
function appLeerFactura(foto) {
  if (!foto || !foto.base64) throw new Error('Primero toma o escoge la foto de la factura.');
  const d = appDatosRapido_();
  const r = appGemini_('Es una factura o recibo de Colombia. Responde SOLO {"tipo": "Gasto", "valor": total pagado como número entero en pesos, ' +
    '"categoria": una de ' + JSON.stringify(d.catGasto) + ' la más parecida, "desc": tienda y qué se compró en pocas palabras, ' +
    '"fecha": "AAAA-MM-DD" de la factura o ""}.', [{ inline_data: { mime_type: foto.tipo || 'image/jpeg', data: foto.base64 } }]);
  return appLimpiarSugerencia_(r, d);
}

function appLimpiarSugerencia_(r, d) {
  const tipo = r.tipo === 'Ingreso' ? 'Ingreso' : 'Gasto';
  const lista = tipo === 'Ingreso' ? d.catIngreso : d.catGasto;
  return { tipo: tipo, valor: Math.round(Number(r.valor) || 0), cuenta: d.cuentas.indexOf(r.cuenta) > -1 ? r.cuenta : '',
           categoria: lista.indexOf(r.categoria) > -1 ? r.categoria : '', desc: String(r.desc || '').slice(0, 80),
           fecha: /^\d{4}-\d{2}-\d{2}$/.test(r.fecha || '') ? r.fecha : '' };
}

/** Gastos por categoría de este mes y del mes pasado (para el gráfico de Finanzas). */
function appGraficoMes() {
  const hoy = appHoy_();
  const y = hoy.getFullYear(), m = hoy.getMonth();
  const ini = new Date(y, m - 1, 1), finAnt = new Date(y, m, 1);
  const mismoDiaAnt = new Date(y, m - 1, Math.min(hoy.getDate(), new Date(y, m, 0).getDate()) + 1);
  const mov = appFin_().getSheetByName('Movimientos');
  const n = mov.getLastRow();
  const cats = {};
  let tA = 0, tP = 0, tPHoy = 0;
  if (n > 1) mov.getRange(2, 1, n - 1, 7).getValues().forEach(function (f) {
    if (!(f[0] instanceof Date) || f[1] !== 'Gasto' || f[0] < ini) return;
    const v = typeof f[6] === 'number' ? f[6] : appNum_(f[6]);
    const c = cats[f[4]] || (cats[f[4]] = { cat: String(f[4] || 'Sin categoría'), actual: 0, anterior: 0 });
    if (f[0] >= finAnt) { c.actual += v; tA += v; }
    else { c.anterior += v; tP += v; if (f[0] < mismoDiaAnt) tPHoy += v; }
  });
  const lista = Object.keys(cats).map(function (k) { return cats[k]; })
    .sort(function (a, b) { return (b.actual - a.actual) || (b.anterior - a.anterior); });
  const nombre = function (d) { return ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'][d.getMonth()]; };
  return { cats: lista.slice(0, 10), total: tA, anterior: tP, anteriorAHoy: tPHoy, mes: nombre(hoy), mesAnt: nombre(ini) };
}

/** Borra una fila de un registro. titulo debe coincidir, para no borrar otra fila si la hoja cambió. */
function appRegBorrar(id, fila, titulo) {
  const d = appRegDef_(id);
  const sh = appHojaRegistros_().getSheetByName(d.hoja);
  fila = Number(fila);
  if (fila < 2 || fila > sh.getLastRow() || String(sh.getRange(fila, 1).getDisplayValue()) !== String(titulo)) {
    throw new Error('La hoja cambió. Actualiza e intenta de nuevo.');
  }
  sh.deleteRow(fila);
  return true;
}

/** Suma un abono a una meta de ahorro. */
function appMetaAbonar(fila, valor, titulo) {
  const d = appRegDef_('metas');
  const sh = appHojaRegistros_().getSheetByName(d.hoja);
  fila = Number(fila);
  const v = Number(String(valor || '').replace(/[^0-9]/g, ''));
  if (!v) throw new Error('Escribe cuánto abonas.');
  if (fila < 2 || String(sh.getRange(fila, 1).getDisplayValue()) !== String(titulo)) throw new Error('La hoja cambió. Actualiza e intenta de nuevo.');
  const c = sh.getRange(fila, appRegIdx_(d, 'ahorrado') + 1);
  c.setValue((Number(c.getValue()) || 0) + v).setNumberFormat('$#,##0');
  return true;
}

/**
 * Pasa los vencimientos a un calendario propio, "Mi vida - Vencimientos", con recordatorios en el celular
 * a las 9 a. m. unos días antes y el día anterior. Quita los que ya se pagaron o cambiaron.
 * Corre todos los días dentro de appAvisosDiarios.
 */
function appSincronizarCalendario() {
  const props = PropertiesService.getScriptProperties();
  let cal = null;
  const id = props.getProperty('APP_CAL_ID');
  if (id) cal = CalendarApp.getCalendarById(id);
  if (!cal) {
    cal = CalendarApp.createCalendar('Mi vida - Vencimientos',
      { summary: 'Lo crea la app Mi vida. Pagos, documentos, entregas y préstamos con fecha.' });
    props.setProperty('APP_CAL_ID', cal.getId());
    props.deleteProperty('APP_CAL_MAPA');
  }
  const mapa = JSON.parse(props.getProperty('APP_CAL_MAPA') || '{}');
  const nuevo = {};
  const items = appVencimientos_().items.filter(function (i) { return !i.auto && i.dias >= 0; });
  items.forEach(function (i) {
    const clave = i.titulo + '|' + i.fecha;
    if (mapa[clave]) { nuevo[clave] = mapa[clave]; return; }
    const p = i.fecha.split('/');
    const ev = cal.createAllDayEvent((i.valor ? i.titulo + ' (' + appPesos_(i.valor) + ')' : i.titulo), new Date(+p[2], +p[1] - 1, +p[0]),
      { description: i.tipo + ' · Mi vida' });
    ev.removeAllReminders();
    const dias = Math.max(1, i.aviso || APP_AVISO_DIAS);
    if (dias > 1) ev.addPopupReminder(Math.min(40320, dias * 1440 - 540));
    ev.addPopupReminder(900);
    nuevo[clave] = ev.getId();
  });
  const hoy = appHoy_();
  Object.keys(mapa).forEach(function (clave) {
    if (nuevo[clave]) return;
    try {
      const ev = cal.getEventById(mapa[clave]);
      if (ev && ev.getAllDayStartDate() >= hoy) ev.deleteEvent();
    } catch (e) { /* ya no existe */ }
  });
  props.setProperty('APP_CAL_MAPA', JSON.stringify(nuevo));
  return Object.keys(nuevo).length;
}

/**
 * Marca un pago frecuente (arriendo, servicios) como ya pagado en un mes sin crear movimiento, para lo que se pagó
 * por fuera del registro (p. ej. antes de empezar a usar la hoja). Escribe el mes (aaaa-mm) en la columna
 * "Meses pagados por fuera" de Pagos frecuentes; la crea si no existe.
 */
function appPagadoPorFuera(fila, mes) {
  fila = Number(fila);
  mes = String(mes || '');
  if (!/^\d{4}-\d{2}$/.test(mes)) throw new Error('Mes no válido.');
  const sh = appFin_().getSheetByName('Pagos frecuentes');
  if (!sh || fila < 2 || fila > sh.getLastRow()) throw new Error('Ese pago ya no existe en la hoja.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    let c = appCol_(cab, /pagados por fuera/i) + 1;
    if (!c) {
      c = sh.getLastColumn() + 1;
      if (c > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
      sh.getRange(1, c).setValue('Meses pagados por fuera').setFontWeight('bold');
    }
    const celda = sh.getRange(fila, c);
    const meses = String(celda.getValue() || '').split(/[,\s]+/).filter(function (x) { return x && x !== mes; });
    meses.push(mes);
    celda.setNumberFormat('@').setValue(meses.sort().join(', '));
  } finally { lock.releaseLock(); }
  return true;
}
