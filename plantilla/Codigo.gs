/**
 * Mi vida (plantilla) — finanzas personales con formulario y registro automático.
 *
 * Esta versión no trae datos de nadie: la función instalar() crea en esta hoja todas las pestañas
 * (Movimientos, Cuentas, Resumen, Por mes, Categorías, Gastos fijos, Pagos frecuentes, Deudas y Guía)
 * y el formulario "Finanzas - Registro".
 *
 * Cómo instalarlo (una sola vez):
 * 1. En una hoja de cálculo nueva y vacía: Extensiones > Apps Script.
 * 2. Pegue este archivo en Código.gs y cree los archivos App.gs e Index.html con su contenido. Guarde.
 * 3. (Opcional) Cambie abajo los nombres de CUENTAS_INICIALES por los de sus cuentas.
 * 4. Arriba, escoja la función "instalar" y presione Ejecutar. Acepte los permisos.
 */

// Sus cuentas de plata. Cámbielas ANTES de ejecutar instalar (después se cambian en la pestaña Cuentas).
const CUENTAS_INICIALES = ['Banco', 'Billetera digital', 'Efectivo'];
const HOJA_MOV = 'Movimientos';
const ZONA = 'America/Bogota'; // zona horaria de las fechas

// Títulos de las preguntas del formulario de finanzas. El código los usa para leer las respuestas.
const T = {
  tipo: '¿Qué vas a registrar?',
  g_valor: 'Valor del gasto', g_cuenta: '¿De qué cuenta salió la plata?', g_cat: 'Categoría del gasto',
  g_desc: '¿En qué se gastó?', g_fecha: 'Fecha del gasto',
  i_valor: 'Valor del ingreso', i_cuenta: '¿A qué cuenta entró la plata?', i_cat: 'Tipo de ingreso',
  i_desc: 'Descripción del ingreso', i_fecha: 'Fecha del ingreso',
  t_valor: 'Valor que se movió', t_desde: '¿De qué cuenta sale?', t_hacia: '¿A qué cuenta llega?',
  t_desc: 'Nota', t_fecha: 'Fecha del movimiento',
  f_pago: '¿Qué pago hizo?', f_cuenta: '¿De qué cuenta pagó?', f_valor: 'Valor pagado',
  f_fecha: 'Fecha del pago',
  d_deuda: '¿Qué deuda pagó?', d_cuenta: '¿De qué cuenta salió el pago?', d_valor: 'Valor del abono',
  d_desc: 'Nota del pago', d_fecha: 'Fecha del abono'
};
const OPC = { gasto: 'Un gasto', frec: 'Un pago frecuente (arriendo, servicios...)', ingreso: 'Un ingreso',
              deuda: 'Un pago de deuda', mov: 'Un movimiento entre mis cuentas' };
const HOJA_FREC = 'Pagos frecuentes';
const HOJA_DEUDAS = 'Deudas';

/* ───────────── Instalación ───────────── */

function instalar() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('LIBRO_ID', SpreadsheetApp.getActive().getId());
  crearHojas_();

  let form;
  const formId = props.getProperty('FORM_ID');
  if (formId) {
    form = FormApp.openById(formId);
  } else {
    form = crearFormulario_();
    props.setProperty('FORM_ID', form.getId());
  }
  agregarSeccionFrecuentes_(form);
  agregarSeccionDeudas_(form);
  actualizarListas();

  // Solo borra los activadores de este archivo; los de la app (funciones app...) se dejan.
  const PROPIOS = ['alEnviarFinanzas', 'registrarGastosFijos'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (PROPIOS.indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('alEnviarFinanzas').forForm(form).onFormSubmit().create();
  ScriptApp.newTrigger('registrarGastosFijos').timeBased().everyDays(1).atHour(6).inTimezone(ZONA).create();

  escribirEnlaces_(form);
  registrarGastosFijos();

  try { appAsegurarActivador_(); } catch (e) { /* App.gs todavía no está pegado */ }
  const msg = 'Listo, quedó instalado.\n\nAhora publique la app: Implementar > Nueva implementación > Aplicación web.\n\n' +
              'Formulario de finanzas (por si lo quiere usar aparte):\n' + form.getPublishedUrl();
  Logger.log(msg);
}

/** Nombre viejo de instalar(), por si alguien lo busca. */
function configurar() { instalar(); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Finanzas')
    .addItem('Actualizar listas del formulario (categorías, pagos y deudas)', 'actualizarListas')
    .addItem('Registrar gastos fijos pendientes', 'registrarGastosFijos')
    .addItem('Instalar o reparar', 'instalar')
    .addToUi();
}

function crearFormulario_() {
  const form = FormApp.create('Finanzas - Registro');
  form.setDescription('Anote cada gasto, ingreso o movimiento entre sus cuentas.');
  form.setConfirmationMessage('Listo, quedó registrado.');
  form.setShowLinkToRespondAgain(true);

  const tipo = form.addMultipleChoiceItem().setTitle(T.tipo).setRequired(true);

  const pGasto = form.addPageBreakItem().setTitle('Gasto');
  pregValor_(form, T.g_valor);
  form.addMultipleChoiceItem().setTitle(T.g_cuenta).setChoiceValues(cuentas_()).setRequired(true);
  form.addListItem().setTitle(T.g_cat).setChoiceValues(['Otros gastos']).setRequired(true);
  form.addTextItem().setTitle(T.g_desc).setHelpText('Opcional. Ej.: almuerzo, arriendo de diciembre.');
  form.addDateItem().setTitle(T.g_fecha).setHelpText('Déjela vacía si fue hoy.');

  // setGoToPage en un salto de página decide a dónde va la sección ANTERIOR al terminar.
  const pIngreso = form.addPageBreakItem().setTitle('Ingreso')
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  pregValor_(form, T.i_valor);
  form.addMultipleChoiceItem().setTitle(T.i_cuenta).setChoiceValues(cuentas_()).setRequired(true);
  form.addListItem().setTitle(T.i_cat).setChoiceValues(['Otros ingresos']).setRequired(true);
  form.addTextItem().setTitle(T.i_desc).setHelpText('Opcional. Ej.: pago quincena, venta de casco.');
  form.addDateItem().setTitle(T.i_fecha).setHelpText('Déjela vacía si fue hoy.');

  const pMov = form.addPageBreakItem().setTitle('Movimiento entre cuentas')
    .setHelpText('Retiros del cajero, recargas, consignaciones o pasar plata de una cuenta a otra.')
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  pregValor_(form, T.t_valor);
  form.addMultipleChoiceItem().setTitle(T.t_desde).setChoiceValues(cuentas_()).setRequired(true);
  form.addMultipleChoiceItem().setTitle(T.t_hacia).setChoiceValues(cuentas_()).setRequired(true);
  form.addTextItem().setTitle(T.t_desc).setHelpText('Opcional. Ej.: retiro en cajero.');
  form.addDateItem().setTitle(T.t_fecha).setHelpText('Déjela vacía si fue hoy.');

  tipo.setChoices([
    tipo.createChoice(OPC.gasto, pGasto),
    tipo.createChoice(OPC.ingreso, pIngreso),
    tipo.createChoice(OPC.mov, pMov)
  ]);
  return form;
}

/** Agrega (una sola vez) la sección de pagos frecuentes: escoge el pago de la lista y la cuenta. */
function agregarSeccionFrecuentes_(form) {
  const items = form.getItems();
  if (items.some(function (it) { return it.getTitle() === T.f_pago; })) return;

  const pFrec = form.addPageBreakItem().setTitle('Pago frecuente')
    .setHelpText('Los pagos de la lista salen de la pestaña Pagos frecuentes de la hoja.')
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  form.addListItem().setTitle(T.f_pago).setChoiceValues(['Otro pago']).setRequired(true);
  form.addMultipleChoiceItem().setTitle(T.f_cuenta).setChoiceValues(cuentas_()).setRequired(true);
  const v = FormApp.createTextValidation()
    .setHelpText('Solo números, sin signo $. Ej.: 85000 o 85.000')
    .requireTextMatchesPattern('^[0-9.]+$')
    .build();
  form.addTextItem().setTitle(T.f_valor)
    .setHelpText('Déjelo vacío si pagó el valor de siempre (el arriendo, por ejemplo). Para servicios escriba lo que pagó.')
    .setValidation(v);
  form.addDateItem().setTitle(T.f_fecha).setHelpText('Déjela vacía si fue hoy.');

  const tipo = items.filter(function (it) { return it.getTitle() === T.tipo; })[0].asMultipleChoiceItem();
  const porValor = {};
  tipo.getChoices().forEach(function (c) { porValor[c.getValue()] = c.getGotoPage(); });
  tipo.setChoices([
    tipo.createChoice(OPC.gasto, porValor[OPC.gasto]),
    tipo.createChoice(OPC.frec, pFrec),
    tipo.createChoice(OPC.ingreso, porValor[OPC.ingreso]),
    tipo.createChoice(OPC.mov, porValor[OPC.mov])
  ]);
}

/** Agrega (una sola vez) la sección de pagos de deudas. Van aparte de los gastos. */
function agregarSeccionDeudas_(form) {
  const items = form.getItems();
  if (items.some(function (it) { return it.getTitle() === T.d_deuda; })) return;

  const pDeuda = form.addPageBreakItem().setTitle('Pago de deuda')
    .setHelpText('Abonos a préstamos, tarjetas o plata que le debe a alguien. Las deudas salen de la pestaña Deudas.')
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  form.addListItem().setTitle(T.d_deuda).setChoiceValues(['Otra deuda']).setRequired(true);
  form.addMultipleChoiceItem().setTitle(T.d_cuenta).setChoiceValues(cuentas_()).setRequired(true);
  pregValor_(form, T.d_valor);
  form.addTextItem().setTitle(T.d_desc).setHelpText('Opcional.');
  form.addDateItem().setTitle(T.d_fecha).setHelpText('Déjela vacía si fue hoy.');

  const tipo = items.filter(function (it) { return it.getTitle() === T.tipo; })[0].asMultipleChoiceItem();
  const porValor = {};
  tipo.getChoices().forEach(function (c) { porValor[c.getValue()] = c.getGotoPage(); });
  porValor[OPC.deuda] = pDeuda;
  tipo.setChoices([OPC.gasto, OPC.frec, OPC.deuda, OPC.ingreso, OPC.mov]
    .filter(function (o) { return porValor[o]; })
    .map(function (o) { return tipo.createChoice(o, porValor[o]); }));
}

/** Nombres de la pestaña Deudas. */
function deudas_() {
  const sh = libro_().getSheetByName(HOJA_DEUDAS);
  if (!sh) return [];
  return sh.getRange('A2:A20').getValues().map(function (f) { return String(f[0]); })
           .filter(function (n) { return n && n !== 'Total'; });
}

/** Lee la pestaña Pagos frecuentes: { nombre: {valor, categoria} }. */
function pagosFrecuentes_() {
  const sh = libro_().getSheetByName(HOJA_FREC);
  const res = {};
  if (!sh) return res;
  sh.getDataRange().getValues().slice(1).forEach(function (f) {
    if (f[0]) res[String(f[0])] = { valor: numero_(f[1]), categoria: f[2] || 'Otros gastos' };
  });
  return res;
}

function pregValor_(form, titulo) {
  const v = FormApp.createTextValidation()
    .setHelpText('Solo números, sin signo $. Ej.: 25000 o 25.000')
    .requireTextMatchesPattern('^[0-9.]+$')
    .build();
  form.addTextItem().setTitle(titulo).setHelpText('En pesos. Ej.: 25000').setValidation(v).setRequired(true);
}

/** Pasa las cuentas, categorías, pagos frecuentes y deudas de la hoja a las listas del formulario. */
function actualizarListas() {
  const form = FormApp.openById(PropertiesService.getScriptProperties().getProperty('FORM_ID'));
  const filas = libro_().getSheetByName('Categorías').getDataRange().getValues().slice(1);
  const gastos = filas.filter(function (f) { return f[0] && f[1] === 'Gasto'; })
                      .map(function (f) { return String(f[0]); });
  const ingresos = filas.filter(function (f) { return f[0] && f[1] === 'Ingreso'; })
                        .map(function (f) { return String(f[0]); });
  const frecuentes = Object.keys(pagosFrecuentes_());
  const titulosCuenta = [T.g_cuenta, T.i_cuenta, T.t_desde, T.t_hacia, T.f_cuenta, T.d_cuenta];
  const cuentas = cuentas_();
  form.getItems(FormApp.ItemType.MULTIPLE_CHOICE).forEach(function (it) {
    if (titulosCuenta.indexOf(it.getTitle()) > -1 && cuentas.length) it.asMultipleChoiceItem().setChoiceValues(cuentas);
  });
  form.getItems(FormApp.ItemType.LIST).forEach(function (it) {
    if (it.getTitle() === T.f_pago && frecuentes.length) it.asListItem().setChoiceValues(frecuentes);
    if (it.getTitle() === T.d_deuda) it.asListItem().setChoiceValues(deudas_().concat(['Otra deuda']));
    if (it.getTitle() === T.g_cat && gastos.length) it.asListItem().setChoiceValues(gastos);
    if (it.getTitle() === T.i_cat && ingresos.length) it.asListItem().setChoiceValues(ingresos);
  });
}

function escribirEnlaces_(form) {
  const sh = libro_().getSheetByName('Guía');
  const col = sh.getRange('A1:A40').getValues();
  for (let i = 0; i < col.length; i++) {
    if (col[i][0] === 'Formulario para el celular') sh.getRange(i + 1, 2).setValue(form.getPublishedUrl());
    if (col[i][0] === 'Editar el formulario') sh.getRange(i + 1, 2).setValue(form.getEditUrl());
  }
}

/* ───────────── Al enviar los formularios ───────────── */

function alEnviarFinanzas(e) {
  const r = respuestas_(e.response);
  const ts = e.response.getTimestamp();
  let fila;
  if (r[T.tipo] === OPC.gasto) {
    fila = [fecha_(r[T.g_fecha], ts), 'Gasto', r[T.g_cuenta], '', r[T.g_cat], r[T.g_desc] || '', numero_(r[T.g_valor])];
  } else if (r[T.tipo] === OPC.frec) {
    const pago = pagosFrecuentes_()[r[T.f_pago]] || { valor: 0, categoria: 'Otros gastos' };
    const valor = numero_(r[T.f_valor]) || pago.valor;
    fila = [fecha_(r[T.f_fecha], ts), 'Gasto', r[T.f_cuenta], '', pago.categoria,
            r[T.f_pago] + (valor ? '' : ' (FALTA EL VALOR)'), valor];
  } else if (r[T.tipo] === OPC.deuda) {
    fila = [fecha_(r[T.d_fecha], ts), 'Pago de deuda', r[T.d_cuenta], '', r[T.d_deuda], r[T.d_desc] || '',
            numero_(r[T.d_valor])];
  } else if (r[T.tipo] === OPC.ingreso) {
    fila = [fecha_(r[T.i_fecha], ts), 'Ingreso', r[T.i_cuenta], '', r[T.i_cat], r[T.i_desc] || '', numero_(r[T.i_valor])];
  } else if (r[T.tipo] === OPC.mov) {
    fila = [fecha_(r[T.t_fecha], ts), 'Transferencia', r[T.t_desde], r[T.t_hacia], 'Movimiento entre cuentas',
            r[T.t_desc] || '', numero_(r[T.t_valor])];
  } else {
    return;
  }
  agregar_(fila.concat(['Formulario', ts]));
}

/* ───────────── Gastos fijos (todos los días a las 6 a. m.) ───────────── */

function registrarGastosFijos() {
  const libro = libro_();
  const hoy = fecha_(null, new Date());
  const inicio = aFecha_(libro.getSheetByName('Cuentas').getRange('C2').getValue());
  const fijos = [];

  libro.getSheetByName('Gastos fijos').getDataRange().getValues().slice(1).forEach(function (f) {
    if (!f[0] || !f[1]) return;
    fijos.push({ concepto: String(f[0]), valor: numero_(f[1]), dia: parseInt(f[2], 10) || 1,
                 cuenta: f[3] || 'Sin indicar', cat: f[4] || 'Otros gastos',
                 desde: aFecha_(f[5]), hasta: aFecha_(f[6]), saltar: String(f[8] || ''), origen: 'Gastos fijos' });
  });

  const mov = libro.getSheetByName(HOJA_MOV).getDataRange().getValues().slice(1);
  const ya = {};
  mov.forEach(function (f) {
    if (f[0] instanceof Date) ya[f[5] + '|' + f[0].getFullYear() + '-' + f[0].getMonth()] = true;
  });

  const y = hoy.getFullYear(), m = hoy.getMonth();
  const ultimoDia = new Date(y, m + 1, 0).getDate();
  fijos.forEach(function (g) {
    const cobro = new Date(y, m, Math.min(g.dia, ultimoDia), 12);
    if (hoy < cobro) return;
    if (inicio && cobro < inicio) return;
    if (g.desde && cobro.getTime() < g.desde.getTime()) return;
    if (g.hasta && cobro.getTime() > g.hasta.getTime() + 86399999) return;
    // Columna I "Meses sin cobro" (p. ej. "2027-03, 2027-04"): meses gratis o en pausa. La llena el botón
    // "Saltar este mes" de la app Mi vida.
    if (g.saltar.indexOf(y + '-' + ('0' + (m + 1)).slice(-2)) > -1) return;
    const desc = 'Fijo: ' + g.concepto;
    const clave = desc + '|' + y + '-' + m;
    if (ya[clave]) return;
    agregar_([cobro, 'Gasto', g.cuenta, '', g.cat, desc, g.valor, g.origen, new Date()]);
    ya[clave] = true;
  });
}

/* ───────────── Pestañas de la hoja (las crea instalar) ───────────── */

/** Cuentas de la pestaña Cuentas (columna A hasta la fila "Total"). Si aún no existe, las iniciales. */
function cuentas_() {
  const sh = libro_().getSheetByName('Cuentas');
  if (!sh || sh.getLastRow() < 2) return CUENTAS_INICIALES.slice();
  const res = [];
  const col = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) {
    const n = String(col[i][0]).trim();
    if (!n || n === 'Total') break;
    res.push(n);
  }
  return res.length ? res : CUENTAS_INICIALES.slice();
}

const CATEGORIAS_INICIALES = [
  ['Mercado y comida', 'Gasto', ''],
  ['Restaurantes y domicilios', 'Gasto', ''],
  ['Arriendo y servicios', 'Gasto', ''],
  ['Celular e internet', 'Gasto', ''],
  ['Transporte', 'Gasto', 'Bus, taxi, apps, gasolina.'],
  ['Salud', 'Gasto', ''],
  ['Ropa y cuidado personal', 'Gasto', ''],
  ['Educación', 'Gasto', ''],
  ['Entretenimiento y salidas', 'Gasto', ''],
  ['Suscripciones', 'Gasto', ''],
  ['Regalos', 'Gasto', ''],
  ['Comisiones bancarias', 'Gasto', 'Cuota de manejo, 4x1000, retiros.'],
  ['Otros gastos', 'Gasto', ''],
  ['Salario', 'Ingreso', ''],
  ['Trabajos extra', 'Ingreso', ''],
  ['Ventas', 'Ingreso', ''],
  ['Reembolsos y devoluciones', 'Ingreso', ''],
  ['Préstamos recibidos', 'Ingreso', ''],
  ['Otros ingresos', 'Ingreso', ''],
  ['Movimiento entre cuentas', 'Transferencia', 'Retiros del cajero, recargas, consignaciones.']
];

function cabecera_(sh, titulos, ancho) {
  sh.getRange(1, 1, 1, titulos.length).setValues([titulos]).setFontWeight('bold').setBackground('#ccfbf1').setWrap(true);
  sh.setFrozenRows(1);
  if (ancho) sh.setColumnWidths(1, titulos.length, ancho);
}

/** Crea las pestañas que falten. No toca las que ya existen (se puede ejecutar varias veces). */
function crearHojas_() {
  const libro = libro_();
  const hay = function (n) { return !!libro.getSheetByName(n); };
  const nueva = function (n) { return libro.insertSheet(n, libro.getSheets().length); };
  libro.setSpreadsheetTimeZone(ZONA);
  libro.setSpreadsheetLocale('es_CO'); // pesos colombianos: punto de miles y coma decimal
  const cuentas = CUENTAS_INICIALES;
  const nc = cuentas.length;
  const filaTotal = nc + 2;

  if (!hay(HOJA_MOV)) {
    const sh = nueva(HOJA_MOV);
    cabecera_(sh, ['Fecha', 'Tipo', 'Cuenta (de donde sale o a donde entra)', 'Cuenta destino (solo movimientos entre cuentas)',
                   'Categoría', 'Descripción', 'Valor (COP)', 'Registrado desde', 'Registrado el', 'Mes', 'Proyecto', 'Factura'], 140);
    // J es automática: no escriba en esa columna.
    sh.getRange('J1').setFormula('={"Mes";ARRAYFORMULA(IF(LEN(A2:A),EOMONTH(A2:A,-1)+1,))}');
    sh.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
    sh.getRange('G2:G').setNumberFormat('$#,##0');
    sh.getRange('I2:I').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange('J2:J').setNumberFormat('mmmm yyyy');
    sh.setColumnWidth(6, 220);
    sh.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Gasto', 'Ingreso', 'Transferencia', 'Pago de deuda'], true).setAllowInvalid(true).build());
  }

  if (!hay('Cuentas')) {
    const sh = nueva('Cuentas');
    cabecera_(sh, ['Cuenta', 'Saldo inicial (COP)', 'Fecha del saldo inicial', 'Ingresos', 'Gastos', 'Pagos de deudas',
                   'Recibido de otras cuentas', 'Enviado a otras cuentas', 'Saldo actual'], 130);
    const hoy = fecha_(null, new Date());
    const filas = cuentas.map(function (c, i) {
      const r = i + 2;
      const s = function (tipo, col) {
        return '=SUMIFS(Movimientos!$G:$G,Movimientos!$B:$B,"' + tipo + '",Movimientos!$' + col + ':$' + col + ',$A' + r +
               ',Movimientos!$A:$A,">="&$C' + r + ')';
      };
      return [c, 0, hoy, s('Ingreso', 'C'), s('Gasto', 'C'), s('Pago de deuda', 'C'), s('Transferencia', 'D'),
              s('Transferencia', 'C'), '=B' + r + '+D' + r + '-E' + r + '-F' + r + '+G' + r + '-H' + r];
    });
    sh.getRange(2, 1, nc, 9).setValues(filas);
    const tot = ['Total', '=SUM(B2:B' + (nc + 1) + ')', ''];
    ['D', 'E', 'F', 'G', 'H', 'I'].forEach(function (c) { tot.push('=SUM(' + c + '2:' + c + (nc + 1) + ')'); });
    sh.getRange(filaTotal, 1, 1, 9).setValues([tot]).setFontWeight('bold');
    sh.getRange(2, 2, nc, 2).setBackground('#fff3b0'); // lo que llena la persona
    sh.getRange('B2:B' + filaTotal).setNumberFormat('$#,##0');
    sh.getRange('D2:I' + filaTotal).setNumberFormat('$#,##0');
    sh.getRange('C2:C' + (nc + 1)).setNumberFormat('dd/mm/yyyy');
    sh.getRange(filaTotal + 2, 1).setValue('Escriba en lo amarillo cuánta plata tiene hoy en cada cuenta. ' +
      'Puede cambiar el nombre de una cuenta aquí; luego use el menú Finanzas > Actualizar listas del formulario.');
  }

  if (!hay('Resumen')) {
    const sh = libro.insertSheet('Resumen', 0);
    const v = [['Mi vida - Finanzas', ''], ['', ''], ['Cuenta', 'Saldo actual (COP)']];
    cuentas.forEach(function (c, i) { v.push(['=Cuentas!A' + (i + 2), '=Cuentas!I' + (i + 2)]); });
    v.push(['Total', '=Cuentas!I' + filaTotal], ['', '']);
    const rMes = v.length + 1;
    const suma = function (tipo) { return '=SUMIFS(Movimientos!$G:$G,Movimientos!$B:$B,"' + tipo + '",Movimientos!$J:$J,$B$' + rMes + ')'; };
    v.push(['Este mes', '=EOMONTH(TODAY(),-1)+1'], ['Ingresos', suma('Ingreso')], ['Gastos', suma('Gasto')],
           ['Pagos de deudas', suma('Pago de deuda')],
           ['Ahorro (ingresos menos gastos y deudas)', '=B' + (rMes + 1) + '-B' + (rMes + 2) + '-B' + (rMes + 3)],
           ['Registros sin cuenta (revisar en Movimientos)', '=COUNTIFS(Movimientos!$C$2:$C,"Sin indicar")'],
           ['Último registro', '=IF(COUNT(Movimientos!$A$2:$A)=0,"Todavía no hay",MAX(Movimientos!$A$2:$A))'], ['', '']);
    const rCat = v.length + 1;
    sh.getRange(1, 1, v.length, 2).setValues(v);
    sh.getRange(rCat, 1, 1, 3).setValues([['Gastos del mes por categoría', 'Valor (COP)', '% del gasto del mes']]).setFontWeight('bold');
    sh.getRange(rCat + 1, 1).setFormula('=IFERROR(QUERY(Movimientos!$A$2:$J,"select E, sum(G) where B = \'Gasto\' and year(A) = "&YEAR($B$' + rMes +
      ')&" and month(A) = "&(MONTH($B$' + rMes + ')-1)&" group by E order by sum(G) desc label sum(G) \'\'",0),"Sin gastos este mes")');
    sh.getRange(rCat + 1, 3).setFormula('=ARRAYFORMULA(IF(LEN(B' + (rCat + 1) + ':B' + (rCat + 25) + ')*($B$' + (rMes + 2) +
      '>0),B' + (rCat + 1) + ':B' + (rCat + 25) + '/$B$' + (rMes + 2) + ',))');
    sh.getRange('A1').setFontSize(16).setFontWeight('bold');
    sh.getRange('A3:B3').setFontWeight('bold');
    sh.getRange('B4:B' + (rMes + 3)).setNumberFormat('$#,##0');
    sh.getRange('B' + rMes).setNumberFormat('mmmm yyyy');
    sh.getRange('B' + (rMes + 4)).setNumberFormat('$#,##0');
    sh.getRange('B' + (rMes + 5)).setNumberFormat('0');
    sh.getRange('B' + (rMes + 6)).setNumberFormat('dd/mm/yyyy');
    sh.getRange('B' + (rCat + 1) + ':B' + (rCat + 25)).setNumberFormat('$#,##0');
    sh.getRange('C' + (rCat + 1) + ':C' + (rCat + 25)).setNumberFormat('0%');
    sh.setColumnWidth(1, 300); sh.setColumnWidths(2, 2, 160);
  }

  if (!hay('Por mes')) {
    const sh = nueva('Por mes');
    cabecera_(sh, ['Mes', 'Ingresos', 'Gastos', 'Pagos de deudas', 'Ahorro (ingresos menos gastos y deudas)'], 150);
    const h = new Date();
    const filas = [];
    for (let i = 0; i < 36; i++) {
      const r = i + 2;
      const s = function (tipo) { return '=SUMIFS(Movimientos!$G:$G,Movimientos!$B:$B,"' + tipo + '",Movimientos!$J:$J,$A' + r + ')'; };
      filas.push([i ? '=EDATE(A' + (r - 1) + ',1)' : '=DATE(' + h.getFullYear() + ',' + (h.getMonth() + 1) + ',1)',
                  s('Ingreso'), s('Gasto'), s('Pago de deuda'), '=B' + r + '-C' + r + '-D' + r]);
    }
    sh.getRange(2, 1, filas.length, 5).setValues(filas);
    sh.getRange('A2:A37').setNumberFormat('mmmm yyyy');
    sh.getRange('B2:E37').setNumberFormat('$#,##0');
  }

  if (!hay('Categorías')) {
    const sh = nueva('Categorías');
    cabecera_(sh, ['Categoría', 'Tipo', 'Notas'], 200);
    sh.getRange(2, 1, CATEGORIAS_INICIALES.length, 3).setValues(CATEGORIAS_INICIALES);
  }

  if (!hay('Gastos fijos')) {
    const sh = nueva('Gastos fijos');
    cabecera_(sh, ['Concepto', 'Valor mensual (COP)', 'Día de cobro', 'Cuenta', 'Categoría', 'Desde', 'Hasta (vacío = sigue)',
                   'Notas', 'Meses sin cobro'], 130);
    sh.getRange('B2:B').setNumberFormat('$#,##0');
    sh.getRange('F2:G').setNumberFormat('dd/mm/yyyy');
    sh.getRange('I2:I').setNumberFormat('@');
  }

  if (!hay(HOJA_FREC)) {
    const sh = nueva(HOJA_FREC);
    cabecera_(sh, ['Pago', 'Valor de siempre (COP, vacío si cambia)', 'Categoría', 'Notas', 'Día límite de pago',
                   'Meses pagados por fuera'], 150);
    sh.getRange('B2:B').setNumberFormat('$#,##0');
    sh.getRange('F2:F').setNumberFormat('@');
  }

  if (!hay(HOJA_DEUDAS)) {
    const sh = nueva(HOJA_DEUDAS);
    cabecera_(sh, ['Deuda', 'Le debo a', 'Saldo de la deuda al empezar (COP)', 'Pagado desde entonces', 'Lo que falta por pagar',
                   'Cuota mensual (COP)', 'Notas', 'Día de pago'], 140);
    const f = [];
    for (let r = 2; r <= 20; r++) {
      f.push(['=IF($A' + r + '="","",SUMIFS(Movimientos!$G:$G,Movimientos!$B:$B,"Pago de deuda",Movimientos!$E:$E,$A' + r + '))',
              '=IF($A' + r + '="","",$C' + r + '-$D' + r + ')']);
    }
    sh.getRange(2, 4, f.length, 2).setFormulas(f);
    sh.getRange('C2:F20').setNumberFormat('$#,##0');
  }

  if (!hay('Guía')) {
    const sh = nueva('Guía');
    sh.getRange(1, 1, 14, 2).setValues([
      ['Cómo usar esta hoja', ''],
      ['La app', 'Lo normal es registrar todo desde la app Mi vida en el celular. Esta hoja es donde queda guardado.'],
      ['Cuentas', 'Escriba en lo amarillo cuánta plata tiene en cada cuenta el día que empieza. Lo anotado antes de esa fecha no cuenta en el saldo.'],
      ['Movimientos', 'Cada gasto, ingreso o movimiento queda en una fila. Para corregir algo, edite o borre la fila. No escriba en la columna J (es automática).'],
      ['Movimientos entre cuentas', 'Retiros del cajero, recargas o pasar plata de una cuenta a otra. No cuentan como gasto ni ingreso.'],
      ['Resumen y Por mes', 'Saldo de cada cuenta, lo que entró y salió este mes, en qué se fue la plata y el ahorro de cada mes.'],
      ['Gastos fijos', 'Cobros automáticos (suscripciones, seguros). La hoja los registra sola cada mes a las 6 a. m. el día de cobro.'],
      ['Pagos frecuentes', 'Lo que paga a mano cada mes (arriendo, servicios). La app le avisa cuando se acerca el día límite.'],
      ['Deudas', 'Anote cada deuda con lo que debe hoy. Los abonos bajan el saldo de la cuenta pero no cuentan como gasto.'],
      ['Categorías', 'Puede agregar o cambiar categorías aquí. Luego use el menú Finanzas > Actualizar listas del formulario.'],
      ['', ''],
      ['Formulario para el celular', ''],
      ['Editar el formulario', ''],
      ['', '']
    ]);
    sh.getRange('A1').setFontSize(14).setFontWeight('bold');
    sh.getRange('A2:A13').setFontWeight('bold');
    sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 640);
    sh.getRange('B2:B13').setWrap(true);
  }

  // Quita la pestaña vacía que trae toda hoja nueva ("Hoja 1" / "Sheet1").
  libro.getSheets().forEach(function (s) {
    if (/^(Hoja|Sheet)\s?1$/i.test(s.getName()) && s.getLastRow() === 0 && libro.getSheets().length > 1) libro.deleteSheet(s);
  });
  libro.setActiveSheet(libro.getSheetByName('Cuentas'));
}

/* ───────────── Utilidades ───────────── */

function libro_() {
  const id = PropertiesService.getScriptProperties().getProperty('LIBRO_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}

function agregar_(fila) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = libro_().getSheetByName(HOJA_MOV);
    const colA = sh.getRange('A1:A' + sh.getMaxRows()).getValues();
    let n = colA.length;
    while (n > 1 && colA[n - 1][0] === '') n--;
    if (n + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
    sh.getRange(n + 1, 1, 1, fila.length).setValues([fila]);
  } finally {
    lock.releaseLock();
  }
}

function respuestas_(formResponse) {
  const r = {};
  formResponse.getItemResponses().forEach(function (ir) { r[ir.getItem().getTitle()] = ir.getResponse(); });
  return r;
}

/** "25.000", "$25.000", 25000 -> 25000. Puntos de miles, coma decimal. */
function numero_(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '').replace(/[^0-9.,]/g, '').replace(/\./g, '').replace(',', '.');
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/** Fecha del formulario ("aaaa-mm-dd") o, si está vacía, el día de "respaldo" en Bogotá. Queda a mediodía. */
function fecha_(v, respaldo) {
  let s = v ? String(v) : Utilities.formatDate(respaldo, ZONA, 'yyyy-MM-dd');
  const p = s.split('-');
  if (p.length !== 3) p.splice(0, p.length, ...Utilities.formatDate(respaldo, ZONA, 'yyyy-MM-dd').split('-'));
  return new Date(+p[0], +p[1] - 1, +p[2], 12);
}

function aFecha_(v) {
  if (v instanceof Date) return v;
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
}
