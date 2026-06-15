/**
 * SISTEMA DE GESTIÓN Y CONTABILIDAD — TOPDRINKS
 * ---------------------------------------------
 * Planilla única de Google Sheets con:
 *  - Catálogo de productos y combos
 *  - Carga de compras, ventas y gastos
 *  - Control de stock y ganancia por venta con costeo FIFO real (por lotes)
 *  - Seguimiento de saldos de Caja y Banco
 *
 * INSTALACIÓN: ver README.md (en resumen: pegar este archivo en
 * Extensiones > Apps Script de una planilla en blanco y ejecutar
 * la función "configurarPlanilla").
 */

// ============================================================
// CONSTANTES
// ============================================================

const NOMBRE_NEGOCIO = 'TopDrinks';

const HOJAS = {
  INFO: 'Info',
  PRODUCTOS: 'Productos',
  COMBOS: 'Combos',
  COMPRAS: 'Compras',
  VENTAS: 'Ventas',
  GASTOS: 'Gastos',
  CAJA: 'Caja y Banco',
  STOCK: 'Stock',
  RESUMEN: 'Resumen',
  LISTAS: '_Listas'
};

const COLORES = {
  input: '#FFF2CC',     // amarillo: columnas que carga el usuario
  autoHead: '#D9D9D9',  // gris: encabezado de columnas automáticas
  autoCol: '#F3F3F3',   // gris claro: cuerpo de columnas automáticas
  error: '#F4CCCC',     // rojo claro: filas con aviso
  titulo: '#D9EAD3'     // verde claro: títulos de bloques
};

const FILAS_MAX = 5000; // filas con validaciones/formato preparadas

// Índices de columnas (1 = A)
const COL_PRODUCTOS = { CODIGO: 1, NOMBRE: 2, TIPO: 3, PRECIO: 4, STOCK: 5, ULT_COSTO: 6, VALOR: 7, ACTIVO: 8 };
const COL_COMBOS = { COMBO: 1, NOMBRE_COMBO: 2, COMPONENTE: 3, NOMBRE_COMP: 4, CANTIDAD: 5 };
const COL_COMPRAS = { FECHA: 1, CODIGO: 2, NOMBRE: 3, CANTIDAD: 4, COSTO: 5, TOTAL: 6, MEDIO: 7, RESTANTE: 8, OBS: 9 };
const COL_VENTAS = { FECHA: 1, CODIGO: 2, NOMBRE: 3, CANTIDAD: 4, PRECIO: 5, DESCUENTO: 6, TOTAL: 7, MEDIO: 8, COSTO: 9, GANANCIA: 10, AVISO: 11, OBS: 12 };
const COL_GASTOS = { FECHA: 1, CONCEPTO: 2, CATEGORIA: 3, MONTO: 4, MEDIO: 5, OBS: 6 };

const MOVIMIENTOS_CAJA = [
  'Transferencia Caja a Banco',
  'Transferencia Banco a Caja',
  'Retiro del dueño (Caja)',
  'Retiro del dueño (Banco)',
  'Aporte del dueño (Caja)',
  'Aporte del dueño (Banco)'
];

const CATEGORIAS_GASTOS = ['Impuestos', 'Servicios', 'Alquiler', 'Sueldos', 'Limpieza', 'Mantenimiento', 'Arqueo de caja y banco', 'Otros'];
const DESCUENTOS = [0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.50];

const EPS = 1e-9;

// ============================================================
// MENÚ Y TRIGGERS
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(NOMBRE_NEGOCIO)
    .addItem('Recalcular todo', 'recalcularTodo')
    .addItem('Reaplicar formato y validaciones', 'configurarPlanilla')
    .addSeparator()
    .addItem('Ayuda', 'mostrarAyuda')
    .addToUi();
}

/**
 * Trigger INSTALABLE de edición (lo crea configurarPlanilla).
 * 1) Autocompleta el precio de venta al elegir un código.
 * 2) Si la fila editada quedó completa, recalcula todo automáticamente.
 */
function alEditar(e) {
  try {
    if (!e || !e.range) return;
    const rango = e.range;
    const hoja = rango.getSheet();
    const nombre = hoja.getName();

    if (nombre === HOJAS.PRODUCTOS) {
      refrescarListas_(hoja.getParent());
      return;
    }

    // Editar Gastos o la hoja Caja y Banco no requiere recalcular el FIFO:
    // solo se actualizan los saldos y el resumen.
    if (nombre === HOJAS.GASTOS || nombre === HOJAS.CAJA) {
      const lockSR = LockService.getScriptLock();
      if (!lockSR.tryLock(30000)) return;
      try {
        actualizarSaldosYResumen_(hoja.getParent());
      } finally {
        lockSR.releaseLock();
      }
      return;
    }

    if (nombre === HOJAS.VENTAS) {
      autocompletarNombre_(hoja, rango, COL_VENTAS.CODIGO, COL_VENTAS.NOMBRE);
      autocompletarPrecio_(hoja, rango);
    } else if (nombre === HOJAS.COMPRAS) {
      autocompletarNombre_(hoja, rango, COL_COMPRAS.CODIGO, COL_COMPRAS.NOMBRE);
    } else if (nombre === HOJAS.COMBOS) {
      autocompletarNombre_(hoja, rango, COL_COMBOS.COMBO, COL_COMBOS.NOMBRE_COMBO);
      autocompletarNombre_(hoja, rango, COL_COMBOS.COMPONENTE, COL_COMBOS.NOMBRE_COMP);
    } else {
      return;
    }

    if (rango.getLastRow() < 2) return;
    if (!hayFilaCompleta_(hoja, nombre, rango)) return;

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return;
    try {
      ejecutarRecalculo_(false);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    try {
      SpreadsheetApp.getActive().toast('Error al recalcular: ' + err.message, NOMBRE_NEGOCIO, 8);
    } catch (ignorar) {}
  }
}

/** Punto de entrada del menú: recálculo con mensajes en pantalla. */
function recalcularTodo() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    SpreadsheetApp.getActive().toast('Hay otro recálculo en curso. Probá de nuevo en unos segundos.', NOMBRE_NEGOCIO, 8);
    return;
  }
  try {
    ejecutarRecalculo_(true);
  } finally {
    lock.releaseLock();
  }
}

function mostrarAyuda() {
  const texto =
    'CÓMO SE USA\n\n' +
    '1. Cargá tus productos y combos en las hojas "Productos" y "Combos".\n' +
    '2. Cada compra de mercadería va en una fila de "Compras".\n' +
    '3. Cada venta va en una fila de "Ventas" (una fila por producto o combo).\n' +
    '4. Los gastos que no son mercadería van en "Gastos".\n' +
    '5. Transferencias entre Caja y Banco, retiros y aportes: hoja "Caja y Banco".\n\n' +
    'COLORES\n' +
    '- Amarillo: lo cargás vos.\n' +
    '- Gris: se calcula solo, no lo toques.\n' +
    '- Fila roja: hay un aviso en esa fila (mirá la columna "Aviso").\n\n' +
    'El stock y las ganancias se recalculan solos al completar una fila.\n' +
    'Si algo no se actualizó, usá el menú ' + NOMBRE_NEGOCIO + ' > Recalcular todo.';
  SpreadsheetApp.getUi().alert('Ayuda — ' + NOMBRE_NEGOCIO, texto, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ============================================================
// SETUP DE LA PLANILLA (idempotente: se puede volver a ejecutar
// sin perder datos; solo reaplica estructura, formato y fórmulas)
// ============================================================

function configurarPlanilla() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetLocale('es_AR');

  configurarProductos_(ss);
  configurarCombos_(ss);
  configurarCompras_(ss);
  configurarVentas_(ss);
  configurarGastos_(ss);
  configurarCaja_(ss);
  configurarStock_(ss);
  configurarResumen_(ss);
  configurarInfo_(ss);
  configurarListas_(ss);
  aplicarValidaciones_(ss);
  eliminarHojaPorDefecto_(ss);
  ordenarHojas_(ss);
  instalarTrigger_();
  actualizarSaldosYResumen_(ss); // deja Caja y Resumen con valores (no fórmulas) desde el arranque

  ss.toast('Planilla configurada. Empezá cargando tus productos en la hoja "Productos".', NOMBRE_NEGOCIO, 10);
}

function obtenerHoja_(ss, nombre) {
  let hoja = ss.getSheetByName(nombre);
  if (!hoja) hoja = ss.insertSheet(nombre);
  // Las hojas nuevas traen 1000 filas; el formato y las validaciones llegan hasta FILAS_MAX
  const filasNecesarias = FILAS_MAX + 20;
  if (hoja.getMaxRows() < filasNecesarias) {
    hoja.insertRowsAfter(hoja.getMaxRows(), filasNecesarias - hoja.getMaxRows());
  }
  return hoja;
}

/**
 * Escribe encabezados en una fila, pinta fondos según tipo de columna,
 * pone bordes negros y congela hasta esa fila.
 * colsInput / colsAuto: números de columna (1 = A).
 */
function aplicarEncabezados_(hoja, filaEncabezado, encabezados, colsInput, colsAuto) {
  const n = encabezados.length;
  const rango = hoja.getRange(filaEncabezado, 1, 1, n);
  rango.setValues([encabezados]);
  rango.setBorder(true, true, true, true, true, true);
  rango.setWrap(true);
  rango.setHorizontalAlignment('center');
  colsInput.forEach(function (c) {
    hoja.getRange(filaEncabezado, c).setBackground(COLORES.input);
  });
  colsAuto.forEach(function (c) {
    hoja.getRange(filaEncabezado, c).setBackground(COLORES.autoHead);
    hoja.getRange(filaEncabezado + 1, c, FILAS_MAX, 1).setBackground(COLORES.autoCol);
  });
  hoja.setFrozenRows(filaEncabezado);
}

/** Quita protecciones viejas y protege (solo con aviso) los rangos automáticos. */
function protegerRangos_(hoja, rangosA1) {
  hoja.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) { p.remove(); });
  rangosA1.forEach(function (a1) {
    hoja.getRange(a1).protect()
      .setDescription('Columna automática — no editar')
      .setWarningOnly(true);
  });
}

// Nota: las columnas automáticas "Nombre" y "Total" de Ventas, Compras y Combos
// NO usan fórmulas (daban #ERROR! de análisis según la configuración regional).
// Las completa el script con valores: al instante al elegir el código (ver alEditar)
// y en cada recálculo (ver escribirResultados_).

function configurarProductos_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.PRODUCTOS);
  aplicarEncabezados_(hoja, 1,
    ['Código', 'Nombre', 'Tipo', 'Precio de venta', 'Stock actual', 'Último costo', 'Valor del stock (costo)', 'Activo'],
    [1, 2, 3, 4, 8], [5, 6, 7]);
  hoja.getRange('D2:D' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.getRange('F2:G' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['E2:G' + FILAS_MAX]);

  // Fila roja si un producto quedó con stock negativo
  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($C2="Producto",$E2<>"",$E2<0)')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A2:H' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarCombos_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.COMBOS);
  aplicarEncabezados_(hoja, 1,
    ['Código del combo', 'Nombre del combo', 'Código del componente', 'Nombre del componente', 'Cantidad por combo'],
    [1, 3, 5], [2, 4]);
  hoja.getRange('B2:B' + FILAS_MAX).clearContent(); // limpia fórmulas viejas (ahora las llena el script)
  hoja.getRange('D2:D' + FILAS_MAX).clearContent();
  protegerRangos_(hoja, ['B2:B' + FILAS_MAX, 'D2:D' + FILAS_MAX]);
}

function configurarCompras_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.COMPRAS);
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Código', 'Nombre', 'Cantidad', 'Costo unitario', 'Total', 'Medio de pago', 'Restante del lote', 'Observaciones'],
    [1, 2, 4, 5, 7, 9], [3, 6, 8]);
  hoja.getRange('C2:C' + FILAS_MAX).clearContent(); // limpia fórmulas viejas (ahora las llena el script)
  hoja.getRange('F2:F' + FILAS_MAX).clearContent();
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('E2:F' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['C2:C' + FILAS_MAX, 'F2:F' + FILAS_MAX, 'H2:H' + FILAS_MAX]);
}

function configurarVentas_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.VENTAS);
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Código', 'Nombre', 'Cantidad', 'Precio unitario', 'Descuento', 'Total', 'Medio de pago', 'Costo (FIFO)', 'Ganancia', 'Aviso', 'Observaciones'],
    [1, 2, 4, 5, 6, 8, 12], [3, 7, 9, 10, 11]);
  hoja.getRange('C2:C' + FILAS_MAX).clearContent(); // limpia fórmulas viejas (ahora las llena el script)
  hoja.getRange('G2:G' + FILAS_MAX).clearContent();
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('E2:E' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.getRange('F2:F' + FILAS_MAX).setNumberFormat('0%');
  hoja.getRange('G2:G' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.getRange('I2:J' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['C2:C' + FILAS_MAX, 'G2:G' + FILAS_MAX, 'I2:K' + FILAS_MAX]);

  // Fila roja cuando hay aviso
  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$K2<>""')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A2:L' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarGastos_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.GASTOS);
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Concepto', 'Categoría', 'Monto', 'Medio de pago', 'Observaciones'],
    [1, 2, 3, 4, 5, 6], []);
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('D2:D' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, []);
}

function configurarCaja_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.CAJA);

  // Limpia el bloque de saldos anterior (antes tenía "Saldo inicial", ya no se usa:
  // la plata inicial se carga como aportes de los socios en la tabla de movimientos)
  hoja.getRange('A1:B8').clearContent();
  hoja.getRange('A1:B8').setBackground(null);

  hoja.getRange('A1').setValue('SALDOS').setBackground(COLORES.titulo);
  hoja.getRange('A1:B1').setBorder(true, true, true, true, true, true);

  hoja.getRange('A2').setValue('Saldo actual Caja');
  hoja.getRange('A3').setValue('Saldo actual Banco');
  hoja.getRange('A4').setValue('Total disponible');
  // Los saldos (B2:B4) los calcula y escribe el script (sin fórmulas).
  hoja.getRange('B2:B4').setBackground(COLORES.autoCol);
  hoja.getRange('B2:B4').setNumberFormat('#,##0.00');
  hoja.getRange('A2:B4').setBorder(true, true, true, true, true, true);

  hoja.getRange('A9').setValue('MOVIMIENTOS (aportes de los socios, transferencias entre Caja y Banco y retiros)').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 10, ['Fecha', 'Tipo', 'Monto', 'Observaciones'], [1, 2, 3, 4], []);
  hoja.getRange('A11:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('C11:C' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.setColumnWidth(1, 160);
  hoja.setColumnWidth(2, 260);
  protegerRangos_(hoja, ['B2:B4']);
}

function configurarStock_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.STOCK);
  hoja.getRange('A1').setValue('Hoja automática: se actualiza sola al cargar datos. Para forzar, menú ' + NOMBRE_NEGOCIO + ' > Recalcular todo.');
  hoja.getRange('A1').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 2,
    ['Código', 'Nombre', 'Comprado', 'Vendido', 'Stock actual', 'Último costo', 'Valor del stock (costo)', 'Aviso'],
    [], [1, 2, 3, 4, 5, 6, 7, 8]);
  hoja.getRange('F3:G' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['A1:H' + FILAS_MAX]);

  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$H3<>""')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A3:H' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarResumen_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.RESUMEN);

  hoja.getRange('A1').setValue('RESUMEN GENERAL').setBackground(COLORES.titulo);
  const etiquetas = [
    ['Ventas totales'], ['Costo de la mercadería vendida'], ['Ganancia bruta'],
    ['Gastos'], ['Resultado neto'], ['Saldo Caja'], ['Saldo Banco'], ['Valor del stock (al costo)']
  ];
  hoja.getRange('A2:A9').setValues(etiquetas);
  // Los valores (B2:B9) los calcula y escribe el script (sin fórmulas).
  hoja.getRange('B2:B9').setNumberFormat('#,##0.00').setBackground(COLORES.autoCol);
  hoja.getRange('A1:B9').setBorder(true, true, true, true, true, true);

  hoja.getRange('A11').setValue('POR MES').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 12,
    ['Mes', 'Ventas', 'Costo', 'Ganancia bruta', 'Gastos', 'Resultado neto'],
    [], [1, 2, 3, 4, 5, 6]);
  hoja.setFrozenRows(0);

  // Las 24 filas de meses (fechas y valores) las llena el script en cada recálculo.
  const filasMes = 24;
  hoja.getRange('A13:A' + (12 + filasMes)).setNumberFormat('mmmm yyyy');
  hoja.getRange('B13:F' + (12 + filasMes)).setNumberFormat('#,##0.00');
  hoja.getRange('A12:F' + (12 + filasMes)).setBorder(true, true, true, true, true, true);
  hoja.setColumnWidth(1, 220);
  protegerRangos_(hoja, ['B2:B9', 'A13:F' + (12 + filasMes)]);
}

function configurarInfo_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.INFO);
  hoja.clear(); // hoja informativa: no tiene datos del usuario, se regenera entera
  hoja.getRange(1, 1, 60, 6).breakApart(); // deshace combinaciones de corridas anteriores

  // Columnas: A margen, B sangría, C etiqueta/columna1, D descripción/columna2
  hoja.setColumnWidth(1, 24);
  hoja.setColumnWidth(2, 24);
  hoja.setColumnWidth(3, 240);
  hoja.setColumnWidth(4, 700);

  let r = 1;
  function titulo(t) {
    hoja.getRange(r, 2, 1, 3).merge().setValue(t).setBackground(COLORES.titulo)
      .setBorder(true, true, true, true, true, true).setVerticalAlignment('middle');
    r++;
  }
  function seccion(t) {
    hoja.getRange(r, 2, 1, 3).merge().setValue(t).setBackground(COLORES.input)
      .setBorder(true, true, true, true, true, true).setVerticalAlignment('middle');
    r++;
  }
  function prosa(t) {
    hoja.getRange(r, 3, 1, 2).merge().setValue(t).setWrap(true).setVerticalAlignment('middle');
    r++;
  }
  function fila2(a, b) { // tabla de dos columnas (C y D)
    hoja.getRange(r, 3).setValue(a).setWrap(true).setVerticalAlignment('top');
    hoja.getRange(r, 4).setValue(b).setWrap(true).setVerticalAlignment('middle');
    r++;
  }
  function colorFila(color, nombre, signif) { // celda pintada del color + su significado
    hoja.getRange(r, 3).setValue(nombre).setBackground(color)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    hoja.getRange(r, 4).setValue(signif).setWrap(true).setVerticalAlignment('middle');
    r++;
  }
  function tablaBordes(desde, conCabecera) {
    hoja.getRange(desde, 3, r - desde, 2).setBorder(true, true, true, true, true, true);
    if (conCabecera) hoja.getRange(desde, 3, r - desde, 1).setBackground(COLORES.autoCol);
  }
  function espacio() { r++; }

  titulo('TOPDRINKS — INFO DE USO DIARIO');
  espacio();

  seccion('1)  REGLAS CRÍTICAS — seguilas para que el sistema no se rompa');
  prosa('•  No toques las columnas ni las hojas GRISES: se calculan solas (Nombre, Total, Costo, Ganancia, Stock, Resumen y los saldos).');
  prosa('•  Cargá siempre por CÓDIGO, nunca por nombre. El nombre aparece solo, como confirmación.');
  prosa('•  Un código = un producto, para siempre. No lo reuses ni lo cambies. Para dar de baja un producto: poné Activo = No.');
  prosa('•  En Ventas y Compras, una fila por cada producto (o combo).');
  prosa('•  ¿Te equivocaste? Corregí o borrá la fila: el sistema rehace todo solo.');
  prosa('•  ¿Algo no se actualizó? Menú TopDrinks > Recalcular todo.');
  prosa('•  En Stock y Resumen podés FILTRAR, pero NO ordenar (el recálculo reescribe el orden).');
  espacio();

  seccion('2)  QUÉ HACÉS EN CADA HOJA');
  let ini = r;
  fila2('Productos', 'El catálogo: código, nombre, tipo (Producto/Combo) y precio de venta. (Activo = No para dar de baja.)');
  fila2('Combos', 'Qué lleva cada combo (componente + cantidad). El PRECIO del combo va en Productos, no acá.');
  fila2('Compras', 'Cada compra de mercadería: fecha, código, cantidad, costo unitario y medio (Caja/Banco). Sube el stock.');
  fila2('Ventas', 'Cada venta: fecha, código, cantidad, precio (sale solo), descuento opcional y medio. Devolución = cantidad negativa.');
  fila2('Gastos', 'Lo que NO es mercadería (servicios, impuestos…). Faltante de arqueo → categoría "Arqueo de caja y banco".');
  fila2('Caja y Banco', 'Aportes de los socios, transferencias Caja↔Banco y retiros. Los saldos se calculan solos.');
  fila2('Stock', 'Solo lectura: cuánto te queda de cada producto y su valuación al costo.');
  fila2('Resumen', 'Solo lectura: ventas, costo, ganancia, gastos y resultado, en total y por mes.');
  tablaBordes(ini, true);
  espacio();

  seccion('3)  CÓDIGOS (NOMENCLATURA)');
  prosa('•  Formato: CATEGORÍA - MARCA - TAMAÑO. Siempre MAYÚSCULAS, sin espacios ni tildes ni ñ, separado con guiones.');
  ini = r;
  fila2('FER-BRA-750', 'Fernet Branca 750 ml  (categoría FER, marca BRA, tamaño 750).');
  fila2('VOD-SMI-700', 'Vodka Smirnoff 700 ml.');
  fila2('GAS-COC-1750', 'Coca-Cola 1,75 L  (gaseosa).');
  fila2('GIN-MER-700  /  GIN-MERROSA-700', 'Mismo gin, distinto sabor: el sabor se pega a la marca en el medio. El tamaño ya lo separa el 3er bloque.');
  fila2('C-FERCOCA', 'Combo: el código siempre empieza con "C-".');
  tablaBordes(ini, true);
  prosa('•  Otros rubros (no solo bebidas): creá una categoría nueva de 3 letras (CIG cigarrillos, SNK snacks, ALM almacén…). Todo funciona igual.');
  espacio();

  seccion('4)  COLORES Y AVISOS');
  ini = r;
  colorFila(COLORES.input, 'Amarillo', 'Lo cargás vos.');
  colorFila(COLORES.autoHead, 'Gris', 'Automático: lo calcula el sistema, no lo toques.');
  colorFila(COLORES.error, 'Rojo', 'Revisar: hay un problema en esa fila (mirá la columna "Aviso").');
  tablaBordes(ini, false);
  prosa('•  El detalle de todos los avisos aparece al correr TopDrinks > Recalcular todo.');

  hoja.setFrozenRows(1);
}

function configurarListas_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.LISTAS);
  hoja.getRange('A1:J1').setValues([[
    'Códigos comprables', 'Códigos vendibles', 'Códigos de combo', 'Categorías de gastos',
    'Descuentos', 'Medios (ventas/gastos)', 'Medios (compras)', 'Tipos de movimiento',
    'Tipo de producto', 'Sí/No'
  ]]);
  // Columnas A, B, C (códigos para los desplegables): las llena el script con valores
  // (refrescarListas_), no con fórmulas, para evitar errores según la configuración regional.
  hoja.getRange(2, 4, CATEGORIAS_GASTOS.length, 1).setValues(CATEGORIAS_GASTOS.map(function (c) { return [c]; }));
  hoja.getRange(2, 5, DESCUENTOS.length, 1).setValues(DESCUENTOS.map(function (d) { return [d]; })).setNumberFormat('0%');
  hoja.getRange('F2:F3').setValues([['Caja'], ['Banco']]);
  hoja.getRange('G2:G4').setValues([['Caja'], ['Banco'], ['Stock inicial']]);
  hoja.getRange(2, 8, MOVIMIENTOS_CAJA.length, 1).setValues(MOVIMIENTOS_CAJA.map(function (m) { return [m]; }));
  hoja.getRange('I2:I3').setValues([['Producto'], ['Combo']]);
  hoja.getRange('J2:J3').setValues([['Sí'], ['No']]);
  refrescarListas_(ss);
  hoja.hideSheet();
}

/**
 * Llena las columnas A/B/C de _Listas (códigos comprables, vendibles y combos)
 * leyendo la hoja Productos. Se ejecuta en el setup, al editar Productos y en cada
 * recálculo, así los desplegables de códigos siempre están al día.
 */
function refrescarListas_(ss) {
  const listas = ss.getSheetByName(HOJAS.LISTAS);
  const prod = ss.getSheetByName(HOJAS.PRODUCTOS);
  if (!listas) return;
  listas.getRange(2, 1, FILAS_MAX, 3).clearContent();
  if (!prod || prod.getLastRow() < 2) return;

  const filas = prod.getRange(2, 1, prod.getLastRow() - 1, 8).getValues();
  const comprables = [], vendibles = [], combos = [];
  filas.forEach(function (f) {
    const codigo = (f[0] === null || f[0] === undefined) ? '' : String(f[0]).trim();
    if (!codigo) return;
    const tipo = String(f[2]).trim();
    const activo = String(f[7]).trim();
    const estaActivo = activo !== 'No'; // vacío o "Sí" cuentan como activo; solo "No" lo desactiva
    if (estaActivo && tipo === 'Producto') comprables.push(codigo);
    if (estaActivo) vendibles.push(codigo);
    if (tipo === 'Combo') combos.push(codigo);
  });
  comprables.sort(); vendibles.sort(); combos.sort();

  if (comprables.length) listas.getRange(2, 1, comprables.length, 1).setValues(comprables.map(function (c) { return [c]; }));
  if (vendibles.length) listas.getRange(2, 2, vendibles.length, 1).setValues(vendibles.map(function (c) { return [c]; }));
  if (combos.length) listas.getRange(2, 3, combos.length, 1).setValues(combos.map(function (c) { return [c]; }));
}

function aplicarValidaciones_(ss) {
  const listas = ss.getSheetByName(HOJAS.LISTAS);
  const max = FILAS_MAX;

  function reglaRango(colListas, ultimaFila) {
    return SpreadsheetApp.newDataValidation()
      .requireValueInRange(listas.getRange(colListas + '2:' + colListas + (ultimaFila || 1000)), true)
      .setAllowInvalid(true)
      .build();
  }
  const reglaFecha = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true)
    .setHelpText('Ingresá una fecha (ej. 15/6/2026).').build();
  const reglaPositivo = SpreadsheetApp.newDataValidation().requireNumberGreaterThan(0).setAllowInvalid(true)
    .setHelpText('Ingresá un número mayor a 0.').build();
  const reglaNoNegativo = SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(true)
    .setHelpText('Ingresá un número (0 o más).').build();

  // Productos
  const prod = ss.getSheetByName(HOJAS.PRODUCTOS);
  prod.getRange('C2:C' + max).setDataValidation(reglaRango('I', 3));
  prod.getRange('D2:D' + max).setDataValidation(reglaPositivo);
  prod.getRange('H2:H' + max).setDataValidation(reglaRango('J', 3));

  // Combos
  const combos = ss.getSheetByName(HOJAS.COMBOS);
  combos.getRange('A2:A' + max).setDataValidation(reglaRango('C'));
  combos.getRange('C2:C' + max).setDataValidation(reglaRango('A'));
  combos.getRange('E2:E' + max).setDataValidation(reglaPositivo);

  // Compras
  const compras = ss.getSheetByName(HOJAS.COMPRAS);
  compras.getRange('A2:A' + max).setDataValidation(reglaFecha);
  compras.getRange('B2:B' + max).setDataValidation(reglaRango('A'));
  compras.getRange('D2:D' + max).setDataValidation(reglaPositivo);
  compras.getRange('E2:E' + max).setDataValidation(reglaNoNegativo);
  compras.getRange('G2:G' + max).setDataValidation(reglaRango('G', 4));

  // Ventas
  const ventas = ss.getSheetByName(HOJAS.VENTAS);
  ventas.getRange('A2:A' + max).setDataValidation(reglaFecha);
  ventas.getRange('B2:B' + max).setDataValidation(reglaRango('B'));
  ventas.getRange('E2:E' + max).setDataValidation(reglaNoNegativo);
  ventas.getRange('F2:F' + max).setDataValidation(reglaRango('E', 1 + DESCUENTOS.length));
  ventas.getRange('H2:H' + max).setDataValidation(reglaRango('F', 3));

  // Gastos
  const gastos = ss.getSheetByName(HOJAS.GASTOS);
  gastos.getRange('A2:A' + max).setDataValidation(reglaFecha);
  gastos.getRange('C2:C' + max).setDataValidation(reglaRango('D', 30));
  gastos.getRange('D2:D' + max).setDataValidation(reglaPositivo);
  gastos.getRange('E2:E' + max).setDataValidation(reglaRango('F', 3));

  // Caja y Banco (movimientos)
  const caja = ss.getSheetByName(HOJAS.CAJA);
  caja.getRange('A11:A' + max).setDataValidation(reglaFecha);
  caja.getRange('B11:B' + max).setDataValidation(reglaRango('H', 1 + MOVIMIENTOS_CAJA.length));
  caja.getRange('C11:C' + max).setDataValidation(reglaPositivo);
}

function eliminarHojaPorDefecto_(ss) {
  ['Hoja 1', 'Sheet1', 'Hoja1'].forEach(function (nombre) {
    const hoja = ss.getSheetByName(nombre);
    if (hoja && hoja.getLastRow() === 0 && hoja.getLastColumn() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(hoja);
    }
  });
}

function ordenarHojas_(ss) {
  const orden = [HOJAS.INFO, HOJAS.RESUMEN, HOJAS.VENTAS, HOJAS.COMPRAS, HOJAS.STOCK, HOJAS.GASTOS, HOJAS.CAJA, HOJAS.PRODUCTOS, HOJAS.COMBOS, HOJAS.LISTAS];
  let posicion = 1;
  orden.forEach(function (nombre) {
    const hoja = ss.getSheetByName(nombre);
    if (hoja && !hoja.isSheetHidden()) {
      ss.setActiveSheet(hoja);
      ss.moveActiveSheet(posicion);
      posicion++;
    }
  });
  ss.setActiveSheet(ss.getSheetByName(HOJAS.PRODUCTOS));
}

function instalarTrigger_() {
  const ya = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'alEditar';
  });
  if (!ya) {
    ScriptApp.newTrigger('alEditar')
      .forSpreadsheet(SpreadsheetApp.getActive())
      .onEdit()
      .create();
  }
}

// ============================================================
// SOPORTE DEL TRIGGER DE EDICIÓN
// ============================================================

/** Al elegir un código, escribe el nombre del producto en la columna de Nombre (al instante). */
function autocompletarNombre_(hoja, rango, colCodigo, colNombre) {
  if (rango.getColumn() > colCodigo || rango.getLastColumn() < colCodigo) return;
  const filaInicial = Math.max(rango.getRow(), 2);
  const numFilas = rango.getLastRow() - filaInicial + 1;
  if (numFilas <= 0) return;

  const codigos = hoja.getRange(filaInicial, colCodigo, numFilas, 1).getValues();
  const catalogo = leerCatalogo_();
  const nombres = codigos.map(function (row) {
    const c = normalizarCodigo_(row[0]);
    if (!c) return [''];
    const item = catalogo.get(c);
    return [item ? item.nombre : '(código inexistente)'];
  });
  hoja.getRange(filaInicial, colNombre, numFilas, 1).setValues(nombres);
}

/** Si se eligió un código en Ventas y el precio está vacío, lo completa con el precio de lista. */
function autocompletarPrecio_(hoja, rango) {
  if (rango.getColumn() > COL_VENTAS.CODIGO || rango.getLastColumn() < COL_VENTAS.CODIGO) return;
  const filaInicial = Math.max(rango.getRow(), 2);
  const numFilas = rango.getLastRow() - filaInicial + 1;
  if (numFilas <= 0) return;

  const codigos = hoja.getRange(filaInicial, COL_VENTAS.CODIGO, numFilas, 1).getValues();
  const precios = hoja.getRange(filaInicial, COL_VENTAS.PRECIO, numFilas, 1).getValues();
  const catalogo = leerCatalogo_();

  let cambio = false;
  for (let i = 0; i < numFilas; i++) {
    const codigo = normalizarCodigo_(codigos[i][0]);
    const vacio = precios[i][0] === '' || precios[i][0] === null;
    const item = catalogo.get(codigo);
    if (codigo && vacio && item && item.precio !== null) {
      precios[i][0] = item.precio;
      cambio = true;
    }
  }
  if (cambio) hoja.getRange(filaInicial, COL_VENTAS.PRECIO, numFilas, 1).setValues(precios);
}

/** Map código -> {nombre, precio} desde la hoja Productos (gana la primera aparición). */
function leerCatalogo_() {
  const hoja = SpreadsheetApp.getActive().getSheetByName(HOJAS.PRODUCTOS);
  const mapa = new Map();
  if (!hoja || hoja.getLastRow() < 2) return mapa;
  const filas = hoja.getRange(2, 1, hoja.getLastRow() - 1, 4).getValues();
  filas.forEach(function (f) {
    const codigo = normalizarCodigo_(f[0]);
    if (codigo && !mapa.has(codigo)) {
      mapa.set(codigo, {
        nombre: (f[1] === null || f[1] === undefined) ? '' : String(f[1]),
        precio: esNumero_(f[3]) ? f[3] : null
      });
    }
  });
  return mapa;
}

/** Devuelve true si alguna de las filas tocadas por la edición está completa para procesar. */
function hayFilaCompleta_(hoja, nombre, rango) {
  const filaInicial = Math.max(rango.getRow(), 2);
  const numFilas = rango.getLastRow() - filaInicial + 1;
  if (numFilas <= 0) return false;

  let numCols, esCompleta;
  if (nombre === HOJAS.VENTAS) {
    numCols = COL_VENTAS.MEDIO;
    esCompleta = function (f) {
      return esFechaValida_(f[COL_VENTAS.FECHA - 1]) &&
        normalizarCodigo_(f[COL_VENTAS.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_VENTAS.CANTIDAD - 1]) && f[COL_VENTAS.CANTIDAD - 1] !== 0 &&
        esNumero_(f[COL_VENTAS.PRECIO - 1]) &&
        f[COL_VENTAS.MEDIO - 1] !== '';
    };
  } else if (nombre === HOJAS.COMPRAS) {
    numCols = COL_COMPRAS.MEDIO;
    esCompleta = function (f) {
      return esFechaValida_(f[COL_COMPRAS.FECHA - 1]) &&
        normalizarCodigo_(f[COL_COMPRAS.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_COMPRAS.CANTIDAD - 1]) && f[COL_COMPRAS.CANTIDAD - 1] > 0 &&
        esNumero_(f[COL_COMPRAS.COSTO - 1]) &&
        f[COL_COMPRAS.MEDIO - 1] !== '';
    };
  } else if (nombre === HOJAS.COMBOS) {
    numCols = COL_COMBOS.CANTIDAD;
    esCompleta = function (f) {
      return normalizarCodigo_(f[COL_COMBOS.COMBO - 1]) !== '' &&
        normalizarCodigo_(f[COL_COMBOS.COMPONENTE - 1]) !== '' &&
        esNumero_(f[COL_COMBOS.CANTIDAD - 1]) && f[COL_COMBOS.CANTIDAD - 1] > 0;
    };
  } else {
    return false;
  }

  const filas = hoja.getRange(filaInicial, 1, numFilas, numCols).getValues();
  return filas.some(esCompleta);
}

// ============================================================
// RECÁLCULO (lectura, motor FIFO, escritura)
// ============================================================

function ejecutarRecalculo_(interactivo) {
  const ss = SpreadsheetApp.getActive();

  const productosFilas = leerTabla_(ss, HOJAS.PRODUCTOS, 8);
  const combosFilas = leerTabla_(ss, HOJAS.COMBOS, 5);
  const comprasFilas = leerTabla_(ss, HOJAS.COMPRAS, 9);
  const ventasFilas = leerTabla_(ss, HOJAS.VENTAS, 12);

  const r = motorFIFO_(productosFilas, combosFilas, comprasFilas, ventasFilas);

  escribirResultados_(ss, r, productosFilas, comprasFilas, ventasFilas);
  refrescarListas_(ss);
  actualizarSaldosYResumen_(ss);
  SpreadsheetApp.flush();

  const totalAvisos = r.errores.length;
  if (totalAvisos > 0) {
    const detalle = r.errores.slice(0, 15).map(function (e2) {
      return '• ' + e2.hoja + ', fila ' + e2.fila + ': ' + e2.mensaje;
    }).join('\n');
    const extra = totalAvisos > 15 ? '\n…y ' + (totalAvisos - 15) + ' avisos más.' : '';
    if (interactivo) {
      SpreadsheetApp.getUi().alert(
        'Recálculo completo, con avisos',
        'Se recalculó todo, pero hay ' + totalAvisos + ' cosa(s) para revisar:\n\n' + detalle + extra,
        SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      ss.toast('Stock y ganancias actualizados. Hay ' + totalAvisos + ' aviso(s) para revisar (filas en rojo).', NOMBRE_NEGOCIO, 8);
    }
  } else {
    ss.toast('Stock y ganancias actualizados.', NOMBRE_NEGOCIO, 5);
  }
}

function leerTabla_(ss, nombre, numCols) {
  const hoja = ss.getSheetByName(nombre);
  if (!hoja) throw new Error('No existe la hoja "' + nombre + '". Ejecutá "Reaplicar formato y validaciones" desde el menú.');
  const ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return [];
  return hoja.getRange(2, 1, ultimaFila - 1, numCols).getValues();
}

/**
 * Lee Ventas, Compras, Gastos, los movimientos de Caja y la valuación de Stock,
 * calcula los saldos de Caja/Banco y el Resumen (general y por mes), y los escribe
 * como VALORES (sin fórmulas). Se llama en cada recálculo y al editar Gastos o
 * la hoja Caja y Banco.
 */
function actualizarSaldosYResumen_(ss) {
  const ventasFilas = leerTabla_(ss, HOJAS.VENTAS, 12);
  const comprasFilas = leerTabla_(ss, HOJAS.COMPRAS, 9);
  const gastosFilas = leerTabla_(ss, HOJAS.GASTOS, 6);

  const caja = ss.getSheetByName(HOJAS.CAJA);
  let movimientosFilas = [];
  if (caja && caja.getLastRow() >= 11) {
    movimientosFilas = caja.getRange(11, 1, caja.getLastRow() - 10, 4).getValues();
  }

  const stock = ss.getSheetByName(HOJAS.STOCK);
  let valorStock = 0;
  if (stock && stock.getLastRow() >= 3) {
    stock.getRange(3, 7, stock.getLastRow() - 2, 1).getValues().forEach(function (v) {
      if (esNumero_(v[0])) valorStock += v[0];
    });
  }

  const r = calcularCajaYResumen_(ventasFilas, comprasFilas, gastosFilas, movimientosFilas, valorStock, new Date());

  if (caja) {
    caja.getRange(2, 2, 3, 1).setValues([[r.saldoCaja], [r.saldoBanco], [r.totalDisponible]]);
  }

  const resu = ss.getSheetByName(HOJAS.RESUMEN);
  if (resu) {
    resu.getRange(2, 2, 8, 1).setValues([
      [r.resumen.ventas], [r.resumen.costo], [r.resumen.gananciaBruta], [r.resumen.gastos],
      [r.resumen.resultadoNeto], [r.saldoCaja], [r.saldoBanco], [r.resumen.valorStock]
    ]);
    resu.getRange(13, 1, r.meses.length, 1).setValues(r.meses.map(function (m) { return [m.fecha]; }));
    resu.getRange(13, 2, r.meses.length, 5).setValues(r.meses.map(function (m) {
      return [m.ventas, m.costo, m.ganancia, m.gastos, m.neto];
    }));
  }
}

/**
 * Cálculo puro (sin Google Sheets) de saldos de Caja/Banco y del Resumen.
 * Recibe las filas crudas de Ventas, Compras, Gastos y movimientos de Caja, la
 * valuación total del stock y la fecha de hoy. Devuelve saldos, totales y los
 * últimos 24 meses (terminando en el mes actual).
 */
function calcularCajaYResumen_(ventasFilas, comprasFilas, gastosFilas, movimientosFilas, valorStock, hoy) {
  function num(v) { return esNumero_(v) ? v : 0; }

  const baseY = hoy.getFullYear(), baseM = hoy.getMonth();
  const meses = [];
  const idxPorClave = {};
  for (let i = 0; i < 24; i++) {
    const d = new Date(baseY, baseM - i, 1); // i=0 es el mes actual (arriba), hacia atrás
    idxPorClave[d.getFullYear() * 12 + d.getMonth()] = i;
    meses.push({ fecha: d, ventas: 0, costo: 0, ganancia: 0, gastos: 0, neto: 0 });
  }
  function mesDe(fecha) {
    if (!esFechaValida_(fecha)) return -1;
    const clave = fecha.getFullYear() * 12 + fecha.getMonth();
    return (clave in idxPorClave) ? idxPorClave[clave] : -1;
  }

  let ventasTotal = 0, costoTotal = 0, gananciaTotal = 0, gastosTotal = 0;
  let cajaVentas = 0, bancoVentas = 0, cajaCompras = 0, bancoCompras = 0, cajaGastos = 0, bancoGastos = 0;
  let cajaMov = 0, bancoMov = 0;

  ventasFilas.forEach(function (f) {
    const total = num(f[COL_VENTAS.TOTAL - 1]);
    const costo = num(f[COL_VENTAS.COSTO - 1]);
    const ganancia = num(f[COL_VENTAS.GANANCIA - 1]);
    const medio = f[COL_VENTAS.MEDIO - 1];
    ventasTotal += total; costoTotal += costo; gananciaTotal += ganancia;
    if (medio === 'Caja') cajaVentas += total;
    else if (medio === 'Banco') bancoVentas += total;
    const m = mesDe(f[COL_VENTAS.FECHA - 1]);
    if (m >= 0) { meses[m].ventas += total; meses[m].costo += costo; meses[m].ganancia += ganancia; }
  });

  comprasFilas.forEach(function (f) {
    const total = num(f[COL_COMPRAS.TOTAL - 1]);
    const medio = f[COL_COMPRAS.MEDIO - 1];
    if (medio === 'Caja') cajaCompras += total;
    else if (medio === 'Banco') bancoCompras += total;
  });

  gastosFilas.forEach(function (f) {
    const monto = num(f[COL_GASTOS.MONTO - 1]);
    const medio = f[COL_GASTOS.MEDIO - 1];
    gastosTotal += monto;
    if (medio === 'Caja') cajaGastos += monto;
    else if (medio === 'Banco') bancoGastos += monto;
    const m = mesDe(f[COL_GASTOS.FECHA - 1]);
    if (m >= 0) meses[m].gastos += monto;
  });

  movimientosFilas.forEach(function (f) {
    const tipo = f[1];          // A=fecha, B=tipo, C=monto, D=observaciones
    const monto = num(f[2]);
    if (tipo === 'Transferencia Caja a Banco') { cajaMov -= monto; bancoMov += monto; }
    else if (tipo === 'Transferencia Banco a Caja') { cajaMov += monto; bancoMov -= monto; }
    else if (tipo === 'Retiro del dueño (Caja)') cajaMov -= monto;
    else if (tipo === 'Retiro del dueño (Banco)') bancoMov -= monto;
    else if (tipo === 'Aporte del dueño (Caja)') cajaMov += monto;
    else if (tipo === 'Aporte del dueño (Banco)') bancoMov += monto;
  });

  const saldoCaja = cajaVentas - cajaCompras - cajaGastos + cajaMov;
  const saldoBanco = bancoVentas - bancoCompras - bancoGastos + bancoMov;
  meses.forEach(function (m) { m.neto = m.ganancia - m.gastos; });

  return {
    saldoCaja: redondear2_(saldoCaja),
    saldoBanco: redondear2_(saldoBanco),
    totalDisponible: redondear2_(saldoCaja + saldoBanco),
    resumen: {
      ventas: redondear2_(ventasTotal),
      costo: redondear2_(costoTotal),
      gananciaBruta: redondear2_(gananciaTotal),
      gastos: redondear2_(gastosTotal),
      resultadoNeto: redondear2_(gananciaTotal - gastosTotal),
      valorStock: redondear2_(num(valorStock))
    },
    meses: meses
  };
}

function escribirResultados_(ss, r, productosFilas, comprasFilas, ventasFilas) {
  // --- Ventas: Nombre, Total, Costo (FIFO), Ganancia, Aviso + notas con el desglose ---
  const hojaVentas = ss.getSheetByName(HOJAS.VENTAS);
  hojaVentas.getRange(2, COL_VENTAS.NOMBRE, FILAS_MAX, 1).clearContent();
  hojaVentas.getRange(2, COL_VENTAS.TOTAL, FILAS_MAX, 1).clearContent();
  hojaVentas.getRange(2, COL_VENTAS.COSTO, FILAS_MAX, 3).clearContent();
  hojaVentas.getRange(2, COL_VENTAS.COSTO, FILAS_MAX, 1).clearNote();
  if (r.ventasOut.length > 0) {
    const n = r.ventasOut.length;
    hojaVentas.getRange(2, COL_VENTAS.NOMBRE, n, 1).setValues(r.ventasOut.map(function (v) { return [v.nombre]; }));
    hojaVentas.getRange(2, COL_VENTAS.TOTAL, n, 1).setValues(r.ventasOut.map(function (v) { return [v.total]; }));
    hojaVentas.getRange(2, COL_VENTAS.COSTO, n, 3).setValues(r.ventasOut.map(function (v) { return [v.costo, v.ganancia, v.aviso]; }));
    hojaVentas.getRange(2, COL_VENTAS.COSTO, n, 1).setNotes(r.ventasOut.map(function (v) { return [v.nota]; }));
    // Red de seguridad: completar precios que quedaron vacíos con el precio de lista
    r.ventasOut.forEach(function (v, i) {
      if (v.precioCompletado !== null) {
        hojaVentas.getRange(2 + i, COL_VENTAS.PRECIO).setValue(v.precioCompletado);
      }
    });
  }

  // --- Compras: Nombre, Total, Restante del lote ---
  const hojaCompras = ss.getSheetByName(HOJAS.COMPRAS);
  hojaCompras.getRange(2, COL_COMPRAS.NOMBRE, FILAS_MAX, 1).clearContent();
  hojaCompras.getRange(2, COL_COMPRAS.TOTAL, FILAS_MAX, 1).clearContent();
  hojaCompras.getRange(2, COL_COMPRAS.RESTANTE, FILAS_MAX, 1).clearContent();
  if (r.comprasOut.length > 0) {
    const n = r.comprasOut.length;
    hojaCompras.getRange(2, COL_COMPRAS.NOMBRE, n, 1).setValues(r.comprasOut.map(function (c) { return [c.nombre]; }));
    hojaCompras.getRange(2, COL_COMPRAS.TOTAL, n, 1).setValues(r.comprasOut.map(function (c) { return [c.total]; }));
    hojaCompras.getRange(2, COL_COMPRAS.RESTANTE, n, 1).setValues(r.comprasOut.map(function (c) { return [c.restante]; }));
  }

  // --- Combos: nombres del combo y del componente ---
  const hojaCombos = ss.getSheetByName(HOJAS.COMBOS);
  hojaCombos.getRange(2, COL_COMBOS.NOMBRE_COMBO, FILAS_MAX, 1).clearContent();
  hojaCombos.getRange(2, COL_COMBOS.NOMBRE_COMP, FILAS_MAX, 1).clearContent();
  if (r.combosOut.length > 0) {
    const n = r.combosOut.length;
    hojaCombos.getRange(2, COL_COMBOS.NOMBRE_COMBO, n, 1).setValues(r.combosOut.map(function (c) { return [c.nombreCombo]; }));
    hojaCombos.getRange(2, COL_COMBOS.NOMBRE_COMP, n, 1).setValues(r.combosOut.map(function (c) { return [c.nombreComp]; }));
  }

  // --- Hoja Stock ---
  const hojaStock = ss.getSheetByName(HOJAS.STOCK);
  hojaStock.getRange(3, 1, FILAS_MAX, 8).clearContent();
  if (r.stockOut.length > 0) {
    hojaStock.getRange(3, 1, r.stockOut.length, 8).setValues(r.stockOut.map(function (s) {
      return [s.codigo, s.nombre, s.comprado, s.vendido, s.stock, s.ultimoCosto, s.valuacion, s.aviso];
    }));
  }
  const zona = ss.getSpreadsheetTimeZone();
  hojaStock.getRange('A1').setValue(
    'Última actualización: ' + Utilities.formatDate(new Date(), zona, 'dd/MM/yyyy HH:mm') +
    ' — se actualiza sola al cargar datos; para forzar: menú ' + NOMBRE_NEGOCIO + ' > Recalcular todo.');

  // --- Productos: stock, último costo, valor del stock ---
  const hojaProductos = ss.getSheetByName(HOJAS.PRODUCTOS);
  hojaProductos.getRange(2, COL_PRODUCTOS.STOCK, FILAS_MAX, 3).clearContent();
  if (productosFilas.length > 0) {
    const matrizProd = productosFilas.map(function (f) {
      const codigo = normalizarCodigo_(f[0]);
      const auto = r.productosAuto.get(codigo);
      if (!auto) return ['', '', ''];
      return [auto.stock, auto.ultimoCosto, auto.valuacion];
    });
    hojaProductos.getRange(2, COL_PRODUCTOS.STOCK, matrizProd.length, 3).setValues(matrizProd);
  }
}

// ============================================================
// MOTOR FIFO (lógica pura, sin Google Sheets — testeable aparte)
// ============================================================

function normalizarCodigo_(v) {
  if (v === null || v === undefined) return '';
  return String(v).trim().toUpperCase();
}

function esFechaValida_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
}

function esNumero_(v) {
  return typeof v === 'number' && isFinite(v);
}

function filaVacia_(fila) {
  return fila.every(function (c) { return c === '' || c === null || c === undefined; });
}

function claveFecha_(d) {
  return d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate();
}

function redondear2_(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function formatearCantidad_(n) {
  const r = Math.round(n * 100) / 100;
  return (r % 1 === 0) ? String(r) : r.toFixed(2);
}

/** Indexa el catálogo. Devuelve Map código -> {nombre, tipo, precio, fila}. */
function indexarProductos_(productosFilas, errores) {
  const mapa = new Map();
  productosFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const codigo = normalizarCodigo_(f[0]);
    if (!codigo) {
      errores.push({ hoja: HOJAS.PRODUCTOS, fila: fila, mensaje: 'la fila tiene datos pero le falta el código' });
      return;
    }
    if (mapa.has(codigo)) {
      errores.push({ hoja: HOJAS.PRODUCTOS, fila: fila, mensaje: 'el código "' + codigo + '" está repetido (vale la primera fila)' });
      return;
    }
    const tipo = String(f[2]).trim() === 'Combo' ? 'Combo' : 'Producto';
    mapa.set(codigo, {
      nombre: f[1] === null || f[1] === undefined ? '' : String(f[1]),
      tipo: tipo,
      precio: esNumero_(f[3]) ? f[3] : null,
      fila: fila
    });
  });
  return mapa;
}

/** Indexa la composición de combos. Devuelve Map códigoCombo -> [{codigo, cantidad}]. */
function indexarCombos_(combosFilas, productos, errores) {
  const mapa = new Map();
  combosFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const combo = normalizarCodigo_(f[0]);
    const componente = normalizarCodigo_(f[2]);
    const cantidad = f[4];
    const errs = [];

    const prodCombo = productos.get(combo);
    if (!combo) errs.push('falta el código del combo');
    else if (!prodCombo) errs.push('el combo "' + combo + '" no existe en Productos');
    else if (prodCombo.tipo !== 'Combo') errs.push('"' + combo + '" no es de tipo Combo en Productos');

    const prodComp = productos.get(componente);
    if (!componente) errs.push('falta el código del componente');
    else if (!prodComp) errs.push('el componente "' + componente + '" no existe en Productos');
    else if (prodComp.tipo === 'Combo') errs.push('un combo no puede contener otro combo ("' + componente + '")');

    if (!esNumero_(cantidad) || cantidad <= 0) errs.push('la cantidad por combo debe ser un número mayor a 0');

    if (errs.length > 0) {
      errores.push({ hoja: HOJAS.COMBOS, fila: fila, mensaje: errs.join('; ') });
      return;
    }
    if (!mapa.has(combo)) mapa.set(combo, []);
    mapa.get(combo).push({ codigo: componente, cantidad: cantidad });
  });
  return mapa;
}

/**
 * Convierte una venta en demandas de productos concretos.
 * Producto simple -> [{codigo, cantidad}]; combo -> sus componentes multiplicados.
 * Si el combo no tiene composición devuelve null.
 */
function explotarDemanda_(codigo, cantidad, productos, combos) {
  const prod = productos.get(codigo);
  if (!prod) return null;
  if (prod.tipo !== 'Combo') return [{ codigo: codigo, cantidad: cantidad }];
  const composicion = combos.get(codigo);
  if (!composicion || composicion.length === 0) return null;
  return composicion.map(function (c) {
    return { codigo: c.codigo, cantidad: cantidad * c.cantidad };
  });
}

/**
 * Motor de recálculo completo. Recibe las filas crudas de las 4 hojas
 * (tal como las devuelve getValues, sin encabezado) y devuelve:
 *  - ventasOut:   [{nombre, total, costo, ganancia, aviso, nota, precioCompletado}] (uno por fila de Ventas)
 *  - comprasOut:  [{nombre, total, restante}] (uno por fila de Compras)
 *  - combosOut:   [{nombreCombo, nombreComp}] (uno por fila de Combos)
 *  - stockOut:    [{codigo, nombre, comprado, vendido, stock, ultimoCosto, valuacion, aviso}]
 *  - productosAuto: Map código -> {stock, ultimoCosto, valuacion} ('' en combos)
 *  - errores:     [{hoja, fila, mensaje}]
 */
function motorFIFO_(productosFilas, combosFilas, comprasFilas, ventasFilas) {
  const errores = [];
  const productos = indexarProductos_(productosFilas, errores);
  const combos = indexarCombos_(combosFilas, productos, errores);

  const ventasOut = ventasFilas.map(function () {
    return { nombre: '', total: '', costo: '', ganancia: '', aviso: '', nota: '', precioCompletado: null };
  });
  const comprasOut = comprasFilas.map(function () { return { nombre: '', total: '', restante: '' }; });

  // Nombres del combo y del componente (columnas automáticas de la hoja Combos)
  const combosOut = combosFilas.map(function (f) {
    if (filaVacia_(f)) return { nombreCombo: '', nombreComp: '' };
    const cCombo = normalizarCodigo_(f[COL_COMBOS.COMBO - 1]);
    const cComp = normalizarCodigo_(f[COL_COMBOS.COMPONENTE - 1]);
    const pCombo = productos.get(cCombo);
    const pComp = productos.get(cComp);
    return {
      nombreCombo: cCombo ? (pCombo ? pCombo.nombre : '(código inexistente)') : '',
      nombreComp: cComp ? (pComp ? pComp.nombre : '(código inexistente)') : ''
    };
  });

  // ---- Validación de compras y ventas; armado de la línea de tiempo ----
  const eventos = [];

  comprasFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const fecha = f[COL_COMPRAS.FECHA - 1];
    const codigo = normalizarCodigo_(f[COL_COMPRAS.CODIGO - 1]);
    const cantidad = f[COL_COMPRAS.CANTIDAD - 1];
    const costo = f[COL_COMPRAS.COSTO - 1];
    const medio = f[COL_COMPRAS.MEDIO - 1];
    const errs = [];

    if (!esFechaValida_(fecha)) errs.push('la fecha está vacía o no es una fecha');
    const prod = productos.get(codigo);
    comprasOut[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    comprasOut[i].total = (esNumero_(cantidad) && esNumero_(costo)) ? redondear2_(cantidad * costo) : '';
    if (!codigo) errs.push('falta el código del producto');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    else if (prod.tipo === 'Combo') errs.push('los combos no se compran (comprá sus componentes)');
    if (!esNumero_(cantidad) || cantidad <= 0) errs.push('la cantidad debe ser un número mayor a 0');
    if (!esNumero_(costo) || costo < 0) errs.push('el costo unitario debe ser un número (0 o más)');

    if (errs.length > 0) {
      errores.push({ hoja: HOJAS.COMPRAS, fila: fila, mensaje: errs.join('; ') + ' — la fila NO se contó' });
      return;
    }
    if (medio === '' || medio === null) {
      errores.push({ hoja: HOJAS.COMPRAS, fila: fila, mensaje: 'falta el medio de pago (la compra se contó para el stock, pero no descuenta de Caja/Banco)' });
    }
    eventos.push({ clave: claveFecha_(fecha), prioridad: 0, fila: fila, tipo: 'compra', codigo: codigo, cantidad: cantidad, costo: costo, indice: i });
  });

  ventasFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const fecha = f[COL_VENTAS.FECHA - 1];
    const codigo = normalizarCodigo_(f[COL_VENTAS.CODIGO - 1]);
    const cantidad = f[COL_VENTAS.CANTIDAD - 1];
    let precio = f[COL_VENTAS.PRECIO - 1];
    let descuento = f[COL_VENTAS.DESCUENTO - 1];
    const medio = f[COL_VENTAS.MEDIO - 1];
    const errs = [];
    const avisos = [];

    if (!esFechaValida_(fecha)) errs.push('la fecha está vacía o no es una fecha');
    const prod = productos.get(codigo);
    ventasOut[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    if (!codigo) errs.push('falta el código');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    if (!esNumero_(cantidad) || cantidad === 0) errs.push('la cantidad debe ser un número distinto de 0');

    let precioCompletado = null;
    if (precio === '' || precio === null) {
      if (prod && prod.precio !== null) {
        precio = prod.precio;
        precioCompletado = prod.precio;
      } else {
        errs.push('falta el precio y el producto no tiene precio de lista en Productos');
      }
    } else if (!esNumero_(precio) || precio < 0) {
      errs.push('el precio debe ser un número (0 o más)');
    }

    if (descuento === '' || descuento === null) descuento = 0;
    else if (!esNumero_(descuento) || descuento < 0 || descuento >= 1) {
      avisos.push('Descuento inválido: se tomó 0%');
      descuento = 0;
    }

    if (esNumero_(cantidad) && esNumero_(precio)) {
      ventasOut[i].total = redondear2_(cantidad * precio * (1 - descuento));
    }

    if (medio === '' || medio === null) avisos.push('Falta el medio de pago (no suma a Caja/Banco)');

    if (errs.length > 0) {
      ventasOut[i].aviso = errs.join('; ');
      errores.push({ hoja: HOJAS.VENTAS, fila: fila, mensaje: errs.join('; ') + ' — la fila NO se contó' });
      return;
    }
    eventos.push({
      clave: claveFecha_(fecha), prioridad: 1, fila: fila, tipo: 'venta', codigo: codigo,
      cantidad: cantidad, precio: precio, descuento: descuento, indice: i,
      avisosPrevios: avisos, precioCompletado: precioCompletado
    });
  });

  // Orden: fecha, compras antes que ventas del mismo día, y orden de fila como desempate
  eventos.sort(function (a, b) {
    return (a.clave - b.clave) || (a.prioridad - b.prioridad) || (a.fila - b.fila);
  });

  // ---- Estado FIFO ----
  const lotes = new Map();            // código -> {arr: [{cantidad, costo, indiceCompra}], inicio}
  const comprado = new Map();         // unidades compradas por producto
  const vendido = new Map();          // unidades vendidas (netas de devoluciones)
  const stockNum = new Map();         // stock corriente (puede ser negativo)
  const ultimoCostoCompra = new Map();
  const ultimoCostoSalida = new Map();// costo unitario FIFO de la última salida (para devoluciones)
  const deficit = new Map();          // unidades vendidas sin stock, pendientes de "absorber"

  function colaDe(codigo) {
    if (!lotes.has(codigo)) lotes.set(codigo, { arr: [], inicio: 0 });
    return lotes.get(codigo);
  }
  function sumar(mapa, codigo, n) {
    mapa.set(codigo, (mapa.get(codigo) || 0) + n);
  }

  eventos.forEach(function (ev) {
    if (ev.tipo === 'compra') {
      const cola = colaDe(ev.codigo);
      const lote = { cantidad: ev.cantidad, costo: ev.costo, indiceCompra: ev.indice };
      // Si se vendió "de más" antes de esta compra, el nuevo lote absorbe ese faltante
      // (esas unidades ya se costearon al último costo conocido en su momento).
      const falta = deficit.get(ev.codigo) || 0;
      if (falta > EPS) {
        const absorbe = Math.min(falta, lote.cantidad);
        lote.cantidad -= absorbe;
        deficit.set(ev.codigo, falta - absorbe);
      }
      cola.arr.push(lote);
      sumar(comprado, ev.codigo, ev.cantidad);
      sumar(stockNum, ev.codigo, ev.cantidad);
      ultimoCostoCompra.set(ev.codigo, ev.costo);
      return;
    }

    // ---- Venta ----
    const salida = ventasOut[ev.indice];
    const avisos = ev.avisosPrevios.slice();
    const notas = [];
    salida.precioCompletado = ev.precioCompletado;

    const demandas = explotarDemanda_(ev.codigo, ev.cantidad, productos, combos);
    if (demandas === null) {
      salida.aviso = 'El combo "' + ev.codigo + '" no tiene composición cargada en la hoja Combos';
      errores.push({ hoja: HOJAS.VENTAS, fila: ev.fila, mensaje: salida.aviso + ' — la fila NO se contó' });
      return;
    }

    let costoFila = 0;

    demandas.forEach(function (d) {
      const cola = colaDe(d.codigo);

      if (d.cantidad > 0) {
        // Consumo FIFO
        let pendiente = d.cantidad;
        let costoDemanda = 0;
        while (pendiente > EPS && cola.inicio < cola.arr.length) {
          const lote = cola.arr[cola.inicio];
          if (lote.cantidad <= EPS) { cola.inicio++; continue; }
          const usa = Math.min(pendiente, lote.cantidad);
          lote.cantidad -= usa;
          pendiente -= usa;
          costoDemanda += usa * lote.costo;
          notas.push(formatearCantidad_(usa) + ' un. de ' + d.codigo + ' a $' + lote.costo.toFixed(2) +
            (lote.indiceCompra !== null ? ' (compra fila ' + (lote.indiceCompra + 2) + ')' : ' (devolución reingresada)'));
          if (lote.cantidad <= EPS) cola.inicio++;
        }
        if (pendiente > EPS) {
          const costoUlt = ultimoCostoCompra.has(d.codigo) ? ultimoCostoCompra.get(d.codigo) : 0;
          costoDemanda += pendiente * costoUlt;
          sumar(deficit, d.codigo, pendiente);
          avisos.push('STOCK INSUFICIENTE: faltaron ' + formatearCantidad_(pendiente) + ' un. de ' + d.codigo +
            (costoUlt > 0 ? ' (se costearon al último costo conocido $' + costoUlt.toFixed(2) + ')' : ' (sin costo conocido: se costearon a $0)'));
          notas.push(formatearCantidad_(pendiente) + ' un. de ' + d.codigo + ' SIN STOCK, a $' + costoUlt.toFixed(2));
        }
        sumar(vendido, d.codigo, d.cantidad);
        sumar(stockNum, d.codigo, -d.cantidad);
        ultimoCostoSalida.set(d.codigo, costoDemanda / d.cantidad);
        costoFila += costoDemanda;
      } else {
        // Devolución: reingresa al frente de la cola al costo de la última salida
        const unidades = -d.cantidad;
        let base;
        if (ultimoCostoSalida.has(d.codigo)) base = ultimoCostoSalida.get(d.codigo);
        else if (ultimoCostoCompra.has(d.codigo)) base = ultimoCostoCompra.get(d.codigo);
        else base = 0;
        cola.arr.splice(cola.inicio, 0, { cantidad: unidades, costo: base, indiceCompra: null });
        sumar(vendido, d.codigo, d.cantidad);     // resta (cantidad negativa)
        sumar(stockNum, d.codigo, unidades);
        costoFila += -unidades * base;
        notas.push('Devolución: reingresan ' + formatearCantidad_(unidades) + ' un. de ' + d.codigo + ' a $' + base.toFixed(2));
      }
    });

    const total = ev.cantidad * ev.precio * (1 - ev.descuento);
    salida.total = redondear2_(total);
    salida.costo = redondear2_(costoFila);
    salida.ganancia = redondear2_(total - costoFila);
    salida.aviso = avisos.join(' | ');
    salida.nota = notas.length > 0 ? 'Desglose FIFO:\n' + notas.join('\n') : '';
    avisos.forEach(function (a) {
      if (a.indexOf('STOCK INSUFICIENTE') === 0) {
        errores.push({ hoja: HOJAS.VENTAS, fila: ev.fila, mensaje: a });
      }
    });
  });

  // ---- Restante por lote de compra ----
  lotes.forEach(function (cola) {
    cola.arr.forEach(function (lote) {
      if (lote.indiceCompra !== null) {
        comprasOut[lote.indiceCompra].restante = redondear2_(lote.cantidad);
      }
    });
  });

  // ---- Stock y datos automáticos de Productos ----
  const stockOut = [];
  const productosAuto = new Map();
  productos.forEach(function (prod, codigo) {
    if (prod.tipo === 'Combo') {
      productosAuto.set(codigo, { stock: '', ultimoCosto: '', valuacion: '' });
      return;
    }
    const cola = lotes.get(codigo);
    let valuacion = 0;
    if (cola) {
      for (let k = cola.inicio; k < cola.arr.length; k++) {
        valuacion += cola.arr[k].cantidad * cola.arr[k].costo;
      }
    }
    const stock = redondear2_(stockNum.get(codigo) || 0);
    const datos = {
      codigo: codigo,
      nombre: prod.nombre,
      comprado: redondear2_(comprado.get(codigo) || 0),
      vendido: redondear2_(vendido.get(codigo) || 0),
      stock: stock,
      ultimoCosto: ultimoCostoCompra.has(codigo) ? redondear2_(ultimoCostoCompra.get(codigo)) : '',
      valuacion: redondear2_(valuacion),
      aviso: stock < -EPS ? 'STOCK NEGATIVO' : ''
    };
    stockOut.push(datos);
    productosAuto.set(codigo, { stock: datos.stock, ultimoCosto: datos.ultimoCosto, valuacion: datos.valuacion });
  });

  return {
    ventasOut: ventasOut,
    comprasOut: comprasOut,
    combosOut: combosOut,
    stockOut: stockOut,
    productosAuto: productosAuto,
    errores: errores
  };
}
