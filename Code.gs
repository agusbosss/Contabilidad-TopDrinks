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
  ENVIOS: 'Envíos',
  COMPRAS: 'Compras',
  VENTAS: 'Ventas',
  CONSUMO: 'Consumo barra',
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
const COL_ENVIOS = { CODIGO: 1, NOMBRE: 2, COSTO: 3 };
const COL_COMPRAS = { FECHA: 1, CODIGO: 2, NOMBRE: 3, CANTIDAD: 4, COSTO: 5, TOTAL: 6, ESTADO: 7, PROVEEDOR: 8, MEDIO: 9, RESTANTE: 10, AVISO: 11, OBS: 12 };
const COL_VENTAS = { FECHA: 1, CODIGO: 2, NOMBRE: 3, CANTIDAD: 4, PRECIO: 5, DESCUENTO: 6, ESTADO: 7, CLIENTE: 8, TOTAL: 9, MEDIO: 10, COSTO: 11, GANANCIA: 12, AVISO: 13, OBS: 14 };
const COL_CONSUMO = { FECHA: 1, CODIGO: 2, NOMBRE: 3, CANTIDAD: 4, COSTO: 5, OBS: 6 };
const COL_GASTOS = { FECHA: 1, CONCEPTO: 2, CATEGORIA: 3, MONTO: 4, MEDIO: 5, OBS: 6 };
const NUM_COL_VENTAS = 14;
const NUM_COL_COMPRAS = 12;

const MOVIMIENTOS_CAJA = [
  'Transferencia Caja a Banco',
  'Transferencia Banco a Caja',
  'Retiro del dueño (Caja)',
  'Retiro del dueño (Banco)',
  'Aporte del dueño (Caja)',
  'Aporte del dueño (Banco)'
];

const CATEGORIAS_GASTOS = ['Impuestos', 'Servicios', 'Alquiler', 'Sueldos', 'Limpieza', 'Mantenimiento', 'Insumos', 'Arqueo de caja y banco', 'Otros'];
const DESCUENTOS = [0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.50];
const TIPOS_PRODUCTO = ['Producto', 'Combo', 'Vaso', 'Envío'];
const ESTADOS_VENTA = ['Pagado', 'Fiado'];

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
    } else if (nombre === HOJAS.CONSUMO) {
      autocompletarNombre_(hoja, rango, COL_CONSUMO.CODIGO, COL_CONSUMO.NOMBRE);
    } else if (nombre === HOJAS.ENVIOS) {
      autocompletarNombre_(hoja, rango, COL_ENVIOS.CODIGO, COL_ENVIOS.NOMBRE);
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
  configurarEnvios_(ss);
  configurarCompras_(ss);
  configurarVentas_(ss);
  configurarConsumo_(ss);
  configurarGastos_(ss);
  configurarCaja_(ss);
  configurarStock_(ss);
  configurarResumen_(ss);
  configurarInfo_(ss);
  configurarListas_(ss);
  aplicarValidaciones_(ss);
  eliminarHojaSiExiste_(ss, 'Pendientes de cobrar'); // hoja vieja: ahora el pendiente va como total en Resumen/Caja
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
  // Resetea el fondo del cuerpo de todas las columnas (evita que quede gris viejo de
  // un layout anterior en columnas que ahora son de carga manual). Luego se pintan las automáticas.
  hoja.getRange(filaEncabezado + 1, 1, FILAS_MAX, n).setBackground(null);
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
  // Cols: A Fecha, B Código, C Nombre*, D Cantidad, E Costo unit, F Total*, G Estado,
  //       H Proveedor, I Medio, J Restante del lote*, K Aviso*, L Observaciones
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Código', 'Nombre', 'Cantidad', 'Costo unitario', 'Total', 'Estado', 'Proveedor', 'Medio de pago', 'Restante del lote', 'Aviso', 'Observaciones'],
    [1, 2, 4, 5, 7, 8, 9, 12], [3, 6, 10, 11]);
  hoja.getRange('C2:C' + FILAS_MAX).clearContent(); // las automáticas las llena el script
  hoja.getRange('F2:F' + FILAS_MAX).clearContent();
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('E2:F' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['C2:C' + FILAS_MAX, 'F2:F' + FILAS_MAX, 'J2:K' + FILAS_MAX]);

  // Fila roja cuando hay aviso (incluye compras fiadas pendientes de pagar)
  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$K2<>""')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A2:L' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarVentas_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.VENTAS);
  // Cols: A Fecha, B Código, C Nombre*, D Cantidad, E Precio, F Descuento, G Estado,
  //       H Cliente, I Total*, J Medio, K Costo*, L Ganancia*, M Aviso*, N Observaciones
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Código', 'Nombre', 'Cantidad', 'Precio unitario', 'Descuento', 'Estado', 'Cliente', 'Total', 'Medio de pago', 'Costo (FIFO)', 'Ganancia', 'Aviso', 'Observaciones'],
    [1, 2, 4, 5, 6, 7, 8, 10, 14], [3, 9, 11, 12, 13]);
  hoja.getRange('C2:C' + FILAS_MAX).clearContent(); // limpia fórmulas viejas (ahora las llena el script)
  hoja.getRange('I2:I' + FILAS_MAX).clearContent();
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('E2:E' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.getRange('F2:F' + FILAS_MAX).setNumberFormat('0%');
  hoja.getRange('I2:I' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.getRange('K2:L' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['C2:C' + FILAS_MAX, 'I2:I' + FILAS_MAX, 'K2:M' + FILAS_MAX]);

  // Fila roja cuando hay aviso (incluye fiados pendientes de cobrar)
  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$M2<>""')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A2:N' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarEnvios_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.ENVIOS);
  aplicarEncabezados_(hoja, 1,
    ['Código del envío', 'Nombre', 'Costo del envío'],
    [1, 3], [2]);
  hoja.getRange('B2:B' + FILAS_MAX).clearContent(); // nombre lo llena el script
  hoja.getRange('C2:C' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.setColumnWidth(2, 220);
  protegerRangos_(hoja, ['B2:B' + FILAS_MAX]);
}

function configurarConsumo_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.CONSUMO);
  aplicarEncabezados_(hoja, 1,
    ['Fecha', 'Código', 'Nombre', 'Cantidad', 'Costo (FIFO)', 'Observaciones'],
    [1, 2, 4, 6], [3, 5]);
  hoja.getRange('C2:C' + FILAS_MAX).clearContent();
  hoja.getRange('E2:E' + FILAS_MAX).clearContent();
  hoja.getRange('A2:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('E2:E' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.setColumnWidth(6, 280);
  protegerRangos_(hoja, ['C2:C' + FILAS_MAX, 'E2:E' + FILAS_MAX]);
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

  // Info aparte (no afecta el saldo): pendientes de fiado
  hoja.getRange('A6').setValue('Pendiente de cobrar (fiado)');
  hoja.getRange('A7').setValue('Pendiente de pagar (fiado)');
  hoja.getRange('B6:B7').setBackground(COLORES.autoCol);
  hoja.getRange('B6:B7').setNumberFormat('#,##0.00');
  hoja.getRange('A6:B7').setBorder(true, true, true, true, true, true);

  hoja.getRange('A9').setValue('MOVIMIENTOS (aportes de los socios, transferencias entre Caja y Banco y retiros)').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 10, ['Fecha', 'Tipo', 'Monto', 'Observaciones'], [1, 2, 3, 4], []);
  hoja.getRange('A11:A' + FILAS_MAX).setNumberFormat('dd/mm/yyyy');
  hoja.getRange('C11:C' + FILAS_MAX).setNumberFormat('#,##0.00');
  hoja.setColumnWidth(1, 200);
  hoja.setColumnWidth(2, 260);
  protegerRangos_(hoja, ['B2:B4', 'B6:B7']);
}

function configurarStock_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.STOCK);
  hoja.getRange('A1').setValue('Hoja automática: se actualiza sola al cargar datos. Para forzar, menú ' + NOMBRE_NEGOCIO + ' > Recalcular todo.');
  hoja.getRange('A1').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 2,
    ['Código', 'Nombre', 'Comprado', 'Vendido', 'Consumido (barra)', 'Stock actual', 'Último costo', 'Valor del stock (costo)', 'Aviso'],
    [], [1, 2, 3, 4, 5, 6, 7, 8, 9]);
  hoja.getRange('G3:H' + FILAS_MAX).setNumberFormat('#,##0.00');
  protegerRangos_(hoja, ['A1:I' + FILAS_MAX]);

  const regla = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$I3<>""')
    .setBackground(COLORES.error)
    .setRanges([hoja.getRange('A3:I' + FILAS_MAX)])
    .build();
  hoja.setConditionalFormatRules([regla]);
}

function configurarResumen_(ss) {
  const hoja = obtenerHoja_(ss, HOJAS.RESUMEN);
  // Limpia todo el área (contenido, formato y bordes) para no dejar restos de un
  // layout anterior (ej. el bloque "POR MES" se corrió una fila al agregar Pendiente).
  hoja.getRange(1, 1, 60, 6).clear();

  hoja.getRange('A1').setValue('RESUMEN GENERAL').setBackground(COLORES.titulo);
  const etiquetas = [
    ['Ventas totales'], ['Costo de la mercadería vendida'], ['Ganancia bruta'],
    ['Gastos'], ['Resultado neto'], ['Saldo Caja'], ['Saldo Banco'],
    ['Valor del stock (al costo)'], ['Pendiente de cobrar (fiado)'], ['Pendiente de pagar (fiado)']
  ];
  hoja.getRange('A2:A11').setValues(etiquetas);
  // Los valores (B2:B11) los calcula y escribe el script (sin fórmulas).
  hoja.getRange('B2:B11').setNumberFormat('#,##0.00').setBackground(COLORES.autoCol);
  hoja.getRange('A1:B11').setBorder(true, true, true, true, true, true);

  hoja.getRange('A13').setValue('POR MES').setBackground(COLORES.titulo);
  aplicarEncabezados_(hoja, 14,
    ['Mes', 'Ventas', 'Costo', 'Ganancia bruta', 'Gastos', 'Resultado neto'],
    [], [1, 2, 3, 4, 5, 6]);
  hoja.setFrozenRows(0);

  // Las 24 filas de meses (fechas y valores) las llena el script en cada recálculo.
  const filasMes = 24;
  hoja.getRange('A15:A' + (14 + filasMes)).setNumberFormat('mmmm yyyy');
  hoja.getRange('B15:F' + (14 + filasMes)).setNumberFormat('#,##0.00');
  hoja.getRange('A14:F' + (14 + filasMes)).setBorder(true, true, true, true, true, true);
  hoja.setColumnWidth(1, 220);
  protegerRangos_(hoja, ['B2:B11', 'A15:F' + (14 + filasMes)]);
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
  fila2('Productos', 'El catálogo: código, nombre, tipo (Producto / Combo / Vaso / Envío) y precio de venta. (Activo = No para dar de baja.)');
  fila2('Combos', 'Qué lleva cada combo (componente + cantidad). El PRECIO del combo va en Productos, no acá.');
  fila2('Envíos', 'El COSTO de cada envío. El precio (lo que cobrás) va en Productos como un producto tipo Envío.');
  fila2('Compras', 'Cada compra: fecha, código, cantidad, costo unitario, Estado (Pagado/Fiado), proveedor y medio. Sube el stock.');
  fila2('Ventas', 'Cada venta (incluye combos, vasos y envíos): fecha, código, cantidad, precio, descuento, Estado y medio. Devolución = cantidad negativa.');
  fila2('Consumo barra', 'Al cierre, las bebidas usadas para armar vasos: fecha, código y cantidad. Descuenta stock y costea los vasos.');
  fila2('Gastos', 'Lo que NO es mercadería (servicios, impuestos, insumos…). Faltante de arqueo → categoría "Arqueo de caja y banco".');
  fila2('Caja y Banco', 'Aportes, transferencias y retiros. Los saldos se calculan solos. También muestra el total pendiente de cobrar y de pagar.');
  fila2('Stock', 'Solo lectura: comprado, vendido, consumido en barra, lo que queda y su valuación al costo.');
  fila2('Resumen', 'Solo lectura: ventas, costo, ganancia, gastos, resultado, pendiente de cobrar y de pagar, en total y por mes.');
  tablaBordes(ini, true);
  espacio();

  seccion('2b)  VENTAS Y COMPRAS ESPECIALES');
  ini = r;
  fila2('Venta fiada', 'En la venta, Estado = Fiado: descuenta stock pero NO carga ganancia ni suma a caja; queda en rojo. Al cobrar, ponés Estado = Pagado y el medio.');
  fila2('Compra fiada', 'En la compra, Estado = Fiado: sube el stock pero NO baja Caja/Banco; queda en rojo. Al pagarla, ponés Estado = Pagado y el medio.');
  fila2('Vaso preparado', 'Cargás la venta del vaso (sin costo en el momento). El costo sale del "Consumo barra" del cierre, repartido entre los vasos.');
  fila2('Envío', 'Lo cargás como una venta más, con el código del envío. Suma su precio y su costo (de la hoja Envíos).');
  fila2('Devolución', 'Una fila en Ventas con cantidad negativa (ej. -1).');
  tablaBordes(ini, true);
  espacio();

  seccion('3)  CÓDIGOS (NOMENCLATURA)');
  prosa('•  Formato: CATEGORÍA - MARCA - TAMAÑO. Siempre MAYÚSCULAS, sin espacios ni tildes ni ñ, separado con guiones.');
  ini = r;
  fila2('FER-BRA-750', 'Fernet Branca 750 ml  (categoría FER, marca BRA, tamaño 750).');
  fila2('VOD-SMI-700', 'Vodka Smirnoff 700 ml.');
  fila2('GAS-COC-1750', 'Coca-Cola 1,75 L  (gaseosa).');
  fila2('GIN-MER-700  /  GIN-MERROSA-700', 'Mismo gin, distinto sabor: el sabor se pega a la marca en el medio. El tamaño ya lo separa el 3er bloque.');
  fila2('C-FERCOCA', 'Combo. Sugerencia: que empiece con "C-".');
  fila2('VAS-FERCOCA', 'Vaso preparado. Sugerencia: que empiece con "VAS-".');
  fila2('ENV-CABA', 'Envío. Sugerencia: que empiece con "ENV-".');
  tablaBordes(ini, true);
  prosa('•  Otros rubros (no solo bebidas): creá una categoría nueva de 3 letras (CIG cigarrillos, SNK snacks, ALM almacén…). Todo funciona igual.');
  prosa('•  Es solo una recomendación: el sistema acepta cualquier código (basta que sea único y no vacío); lo que define un combo es el Tipo, no el prefijo "C-".');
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
  hoja.getRange('A1:L1').setValues([[
    'Códigos comprables', 'Códigos vendibles', 'Códigos de combo', 'Categorías de gastos',
    'Descuentos', 'Medios (ventas/gastos)', 'Medios (compras)', 'Tipos de movimiento',
    'Tipo de producto', 'Sí/No', 'Códigos de envío', 'Estado venta'
  ]]);
  // Columnas A, B, C, K (códigos para los desplegables): las llena el script con valores
  // (refrescarListas_), no con fórmulas, para evitar errores según la configuración regional.
  hoja.getRange(2, 4, CATEGORIAS_GASTOS.length, 1).setValues(CATEGORIAS_GASTOS.map(function (c) { return [c]; }));
  hoja.getRange(2, 5, DESCUENTOS.length, 1).setValues(DESCUENTOS.map(function (d) { return [d]; })).setNumberFormat('0%');
  hoja.getRange('F2:F3').setValues([['Caja'], ['Banco']]);
  hoja.getRange('G2:G4').setValues([['Caja'], ['Banco'], ['Stock inicial']]);
  hoja.getRange(2, 8, MOVIMIENTOS_CAJA.length, 1).setValues(MOVIMIENTOS_CAJA.map(function (m) { return [m]; }));
  hoja.getRange(2, 9, TIPOS_PRODUCTO.length, 1).setValues(TIPOS_PRODUCTO.map(function (t) { return [t]; }));
  hoja.getRange('J2:J3').setValues([['Sí'], ['No']]);
  hoja.getRange(2, 12, ESTADOS_VENTA.length, 1).setValues(ESTADOS_VENTA.map(function (e) { return [e]; }));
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
  listas.getRange(2, 11, FILAS_MAX, 1).clearContent(); // K: códigos de envío
  if (!prod || prod.getLastRow() < 2) return;

  const filas = prod.getRange(2, 1, prod.getLastRow() - 1, 8).getValues();
  const comprables = [], vendibles = [], combos = [], envios = [];
  filas.forEach(function (f) {
    const codigo = (f[0] === null || f[0] === undefined) ? '' : String(f[0]).trim();
    if (!codigo) return;
    const tipo = String(f[2]).trim();
    const activo = String(f[7]).trim();
    const estaActivo = activo !== 'No'; // vacío o "Sí" cuentan como activo; solo "No" lo desactiva
    if (estaActivo && tipo === 'Producto') comprables.push(codigo); // comprables y componentes de combos / consumo barra
    if (estaActivo) vendibles.push(codigo);                         // todo lo vendible (incluye Combo, Vaso, Envío)
    if (tipo === 'Combo') combos.push(codigo);
    if (tipo === 'Envío') envios.push(codigo);
  });
  comprables.sort(); vendibles.sort(); combos.sort(); envios.sort();

  if (comprables.length) listas.getRange(2, 1, comprables.length, 1).setValues(comprables.map(function (c) { return [c]; }));
  if (vendibles.length) listas.getRange(2, 2, vendibles.length, 1).setValues(vendibles.map(function (c) { return [c]; }));
  if (combos.length) listas.getRange(2, 3, combos.length, 1).setValues(combos.map(function (c) { return [c]; }));
  if (envios.length) listas.getRange(2, 11, envios.length, 1).setValues(envios.map(function (c) { return [c]; }));
}

function aplicarValidaciones_(ss) {
  const listas = ss.getSheetByName(HOJAS.LISTAS);
  const max = FILAS_MAX;

  // Limpia validaciones viejas (al cambiar de layout, columnas que antes tenían un
  // desplegable pueden conservarlo aunque ya no corresponda). Se reaplican abajo.
  [HOJAS.PRODUCTOS, HOJAS.COMBOS, HOJAS.ENVIOS, HOJAS.COMPRAS, HOJAS.VENTAS,
   HOJAS.CONSUMO, HOJAS.GASTOS, HOJAS.CAJA].forEach(function (nombre) {
    const h = ss.getSheetByName(nombre);
    if (h) h.getRange(2, 1, max, h.getMaxColumns()).clearDataValidations();
  });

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
  prod.getRange('C2:C' + max).setDataValidation(reglaRango('I', 1 + TIPOS_PRODUCTO.length));
  prod.getRange('D2:D' + max).setDataValidation(reglaPositivo);
  prod.getRange('H2:H' + max).setDataValidation(reglaRango('J', 3));

  // Combos
  const combos = ss.getSheetByName(HOJAS.COMBOS);
  combos.getRange('A2:A' + max).setDataValidation(reglaRango('C'));
  combos.getRange('C2:C' + max).setDataValidation(reglaRango('A'));
  combos.getRange('E2:E' + max).setDataValidation(reglaPositivo);

  // Envíos (config): código = tipo Envío; costo positivo
  const envios = ss.getSheetByName(HOJAS.ENVIOS);
  envios.getRange('A2:A' + max).setDataValidation(reglaRango('K'));
  envios.getRange('C2:C' + max).setDataValidation(reglaNoNegativo);

  // Compras
  const compras = ss.getSheetByName(HOJAS.COMPRAS);
  compras.getRange('A2:A' + max).setDataValidation(reglaFecha);
  compras.getRange('B2:B' + max).setDataValidation(reglaRango('A'));
  compras.getRange('D2:D' + max).setDataValidation(reglaPositivo);
  compras.getRange('E2:E' + max).setDataValidation(reglaNoNegativo);
  compras.getRange('G2:G' + max).setDataValidation(reglaRango('L', 1 + ESTADOS_VENTA.length)); // Estado
  compras.getRange('I2:I' + max).setDataValidation(reglaRango('G', 4)); // Medio de pago

  // Ventas
  const ventas = ss.getSheetByName(HOJAS.VENTAS);
  ventas.getRange('A2:A' + max).setDataValidation(reglaFecha);
  ventas.getRange('B2:B' + max).setDataValidation(reglaRango('B'));
  ventas.getRange('E2:E' + max).setDataValidation(reglaNoNegativo);
  ventas.getRange('F2:F' + max).setDataValidation(reglaRango('E', 1 + DESCUENTOS.length));
  ventas.getRange('G2:G' + max).setDataValidation(reglaRango('L', 1 + ESTADOS_VENTA.length));
  ventas.getRange('J2:J' + max).setDataValidation(reglaRango('F', 3));

  // Consumo barra: código = comprable (producto del stock); cantidad positiva
  const consumo = ss.getSheetByName(HOJAS.CONSUMO);
  consumo.getRange('A2:A' + max).setDataValidation(reglaFecha);
  consumo.getRange('B2:B' + max).setDataValidation(reglaRango('A'));
  consumo.getRange('D2:D' + max).setDataValidation(reglaPositivo);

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

function eliminarHojaSiExiste_(ss, nombre) {
  const hoja = ss.getSheetByName(nombre);
  if (hoja && ss.getSheets().length > 1) ss.deleteSheet(hoja);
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
  const orden = [HOJAS.INFO, HOJAS.RESUMEN, HOJAS.VENTAS, HOJAS.COMPRAS, HOJAS.CONSUMO, HOJAS.STOCK, HOJAS.GASTOS, HOJAS.CAJA, HOJAS.PRODUCTOS, HOJAS.COMBOS, HOJAS.ENVIOS, HOJAS.LISTAS];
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
    // No exigimos medio de pago: las ventas fiadas se cargan sin medio.
    numCols = COL_VENTAS.PRECIO;
    esCompleta = function (f) {
      return esFechaValida_(f[COL_VENTAS.FECHA - 1]) &&
        normalizarCodigo_(f[COL_VENTAS.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_VENTAS.CANTIDAD - 1]) && f[COL_VENTAS.CANTIDAD - 1] !== 0 &&
        esNumero_(f[COL_VENTAS.PRECIO - 1]);
    };
  } else if (nombre === HOJAS.CONSUMO) {
    numCols = COL_CONSUMO.CANTIDAD;
    esCompleta = function (f) {
      return esFechaValida_(f[COL_CONSUMO.FECHA - 1]) &&
        normalizarCodigo_(f[COL_CONSUMO.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_CONSUMO.CANTIDAD - 1]) && f[COL_CONSUMO.CANTIDAD - 1] > 0;
    };
  } else if (nombre === HOJAS.ENVIOS) {
    numCols = COL_ENVIOS.COSTO;
    esCompleta = function (f) {
      return normalizarCodigo_(f[COL_ENVIOS.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_ENVIOS.COSTO - 1]);
    };
  } else if (nombre === HOJAS.COMPRAS) {
    // No exigimos medio de pago: las compras fiadas se cargan sin medio.
    numCols = COL_COMPRAS.COSTO;
    esCompleta = function (f) {
      return esFechaValida_(f[COL_COMPRAS.FECHA - 1]) &&
        normalizarCodigo_(f[COL_COMPRAS.CODIGO - 1]) !== '' &&
        esNumero_(f[COL_COMPRAS.CANTIDAD - 1]) && f[COL_COMPRAS.CANTIDAD - 1] > 0 &&
        esNumero_(f[COL_COMPRAS.COSTO - 1]);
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
  const enviosFilas = leerTabla_(ss, HOJAS.ENVIOS, 3);
  const comprasFilas = leerTabla_(ss, HOJAS.COMPRAS, NUM_COL_COMPRAS);
  const ventasFilas = leerTabla_(ss, HOJAS.VENTAS, NUM_COL_VENTAS);
  const consumoFilas = leerTabla_(ss, HOJAS.CONSUMO, 6);

  const r = motorFIFO_(productosFilas, combosFilas, comprasFilas, ventasFilas, consumoFilas, enviosFilas);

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
  const ventasFilas = leerTabla_(ss, HOJAS.VENTAS, NUM_COL_VENTAS);
  const comprasFilas = leerTabla_(ss, HOJAS.COMPRAS, NUM_COL_COMPRAS);
  const gastosFilas = leerTabla_(ss, HOJAS.GASTOS, 6);

  const caja = ss.getSheetByName(HOJAS.CAJA);
  let movimientosFilas = [];
  if (caja && caja.getLastRow() >= 11) {
    movimientosFilas = caja.getRange(11, 1, caja.getLastRow() - 10, 4).getValues();
  }

  const stock = ss.getSheetByName(HOJAS.STOCK);
  let valorStock = 0;
  if (stock && stock.getLastRow() >= 3) {
    // Columna 8 = "Valor del stock (costo)" = stock × costo (la 7 es el costo unitario).
    stock.getRange(3, 8, stock.getLastRow() - 2, 1).getValues().forEach(function (v) {
      if (esNumero_(v[0])) valorStock += v[0];
    });
  }

  const r = calcularCajaYResumen_(ventasFilas, comprasFilas, gastosFilas, movimientosFilas, valorStock, new Date());

  if (caja) {
    caja.getRange(2, 2, 3, 1).setValues([[r.saldoCaja], [r.saldoBanco], [r.totalDisponible]]);
    caja.getRange(6, 2, 2, 1).setValues([[r.resumen.pendienteCobrar], [r.resumen.pendientePagar]]);
  }

  const resu = ss.getSheetByName(HOJAS.RESUMEN);
  if (resu) {
    resu.getRange(2, 2, 10, 1).setValues([
      [r.resumen.ventas], [r.resumen.costo], [r.resumen.gananciaBruta], [r.resumen.gastos],
      [r.resumen.resultadoNeto], [r.saldoCaja], [r.saldoBanco], [r.resumen.valorStock],
      [r.resumen.pendienteCobrar], [r.resumen.pendientePagar]
    ]);
    resu.getRange(15, 1, r.meses.length, 1).setValues(r.meses.map(function (m) { return [m.fecha]; }));
    resu.getRange(15, 2, r.meses.length, 5).setValues(r.meses.map(function (m) {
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
  let pendienteCobrar = 0, pendientePagar = 0;
  let cajaVentas = 0, bancoVentas = 0, cajaCompras = 0, bancoCompras = 0, cajaGastos = 0, bancoGastos = 0;
  let cajaMov = 0, bancoMov = 0;

  ventasFilas.forEach(function (f) {
    const estado = String(f[COL_VENTAS.ESTADO - 1]).trim();
    const total = num(f[COL_VENTAS.TOTAL - 1]);
    // Fiado: no se reconoce hasta que se cobra (no suma a ventas/ganancia/caja).
    if (estado === 'Fiado') { pendienteCobrar += total; return; }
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
    const estado = String(f[COL_COMPRAS.ESTADO - 1]).trim();
    const total = num(f[COL_COMPRAS.TOTAL - 1]);
    // Fiado: la compra sube el stock pero no descuenta Caja/Banco hasta pagarla.
    if (estado === 'Fiado') { pendientePagar += total; return; }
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
      valorStock: redondear2_(num(valorStock)),
      pendienteCobrar: redondear2_(pendienteCobrar),
      pendientePagar: redondear2_(pendientePagar)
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
  hojaCompras.getRange(2, COL_COMPRAS.AVISO, FILAS_MAX, 1).clearContent();
  if (r.comprasOut.length > 0) {
    const n = r.comprasOut.length;
    hojaCompras.getRange(2, COL_COMPRAS.NOMBRE, n, 1).setValues(r.comprasOut.map(function (c) { return [c.nombre]; }));
    hojaCompras.getRange(2, COL_COMPRAS.TOTAL, n, 1).setValues(r.comprasOut.map(function (c) { return [c.total]; }));
    hojaCompras.getRange(2, COL_COMPRAS.RESTANTE, n, 1).setValues(r.comprasOut.map(function (c) { return [c.restante]; }));
    hojaCompras.getRange(2, COL_COMPRAS.AVISO, n, 1).setValues(r.comprasOut.map(function (c) { return [c.aviso]; }));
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

  // --- Envíos: nombre del envío ---
  const hojaEnvios = ss.getSheetByName(HOJAS.ENVIOS);
  if (hojaEnvios) {
    hojaEnvios.getRange(2, COL_ENVIOS.NOMBRE, FILAS_MAX, 1).clearContent();
    if (r.enviosOut && r.enviosOut.length > 0) {
      hojaEnvios.getRange(2, COL_ENVIOS.NOMBRE, r.enviosOut.length, 1).setValues(r.enviosOut.map(function (e) { return [e.nombre]; }));
    }
  }

  // --- Consumo barra: nombre y costo (FIFO) ---
  const hojaConsumo = ss.getSheetByName(HOJAS.CONSUMO);
  if (hojaConsumo) {
    hojaConsumo.getRange(2, COL_CONSUMO.NOMBRE, FILAS_MAX, 1).clearContent();
    hojaConsumo.getRange(2, COL_CONSUMO.COSTO, FILAS_MAX, 1).clearContent();
    if (r.consumoOut && r.consumoOut.length > 0) {
      hojaConsumo.getRange(2, COL_CONSUMO.NOMBRE, r.consumoOut.length, 1).setValues(r.consumoOut.map(function (c) { return [c.nombre]; }));
      hojaConsumo.getRange(2, COL_CONSUMO.COSTO, r.consumoOut.length, 1).setValues(r.consumoOut.map(function (c) { return [c.costo]; }));
    }
  }

  // --- Hoja Stock ---
  const hojaStock = ss.getSheetByName(HOJAS.STOCK);
  hojaStock.getRange(3, 1, FILAS_MAX, 9).clearContent();
  if (r.stockOut.length > 0) {
    hojaStock.getRange(3, 1, r.stockOut.length, 9).setValues(r.stockOut.map(function (s) {
      return [s.codigo, s.nombre, s.comprado, s.vendido, s.consumido, s.stock, s.ultimoCosto, s.valuacion, s.aviso];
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
    const tipoRaw = String(f[2]).trim();
    const tipo = (TIPOS_PRODUCTO.indexOf(tipoRaw) !== -1) ? tipoRaw : 'Producto';
    mapa.set(codigo, {
      nombre: f[1] === null || f[1] === undefined ? '' : String(f[1]),
      tipo: tipo,
      precio: esNumero_(f[3]) ? f[3] : null,
      fila: fila
    });
  });
  return mapa;
}

/** Indexa los costos de envío. Devuelve {mapa: Map códigoEnvío -> costo, out: [{nombre}]}. */
function indexarEnvios_(enviosFilas, productos, errores) {
  const mapa = new Map();
  const out = enviosFilas.map(function () { return { nombre: '' }; });
  enviosFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const codigo = normalizarCodigo_(f[COL_ENVIOS.CODIGO - 1]);
    const costo = f[COL_ENVIOS.COSTO - 1];
    const prod = productos.get(codigo);
    out[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    const errs = [];
    if (!codigo) errs.push('falta el código del envío');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    else if (prod.tipo !== 'Envío') errs.push('"' + codigo + '" no es de tipo Envío en Productos');
    if (!esNumero_(costo) || costo < 0) errs.push('el costo del envío debe ser un número (0 o más)');
    if (errs.length > 0) {
      errores.push({ hoja: HOJAS.ENVIOS, fila: fila, mensaje: errs.join('; ') });
      return;
    }
    mapa.set(codigo, costo);
  });
  return { mapa: mapa, out: out };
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
 * Motor de recálculo completo. Recibe las filas crudas de las hojas (tal como las
 * devuelve getValues, sin encabezado) y devuelve qué escribir en cada hoja:
 *  - ventasOut:   [{nombre, total, costo, ganancia, aviso, nota, precioCompletado}] (uno por fila de Ventas)
 *  - comprasOut:  [{nombre, total, restante, aviso}] (uno por fila de Compras)
 *  - combosOut:   [{nombreCombo, nombreComp}] (uno por fila de Combos)
 *  - consumoOut:  [{nombre, costo}] (uno por fila de Consumo barra)
 *  - enviosOut:   [{nombre}] (uno por fila de Envíos)
 *  - stockOut:    [{codigo, nombre, comprado, vendido, consumido, stock, ultimoCosto, valuacion, aviso}]
 *  - productosAuto: Map código -> {stock, ultimoCosto, valuacion} ('' en combos/vasos/envíos)
 *  - errores:     [{hoja, fila, mensaje}]
 *
 * Tipos de producto: Producto (stock propio FIFO), Combo (FIFO de componentes),
 * Vaso (costo repartido por cierre desde Consumo barra) y Envío (costo de la hoja Envíos).
 * Las ventas fiadas (Estado=Fiado) descuentan stock pero no cargan costo/ganancia ni
 * suman a Caja/Resumen hasta que se marcan Pagado. Las compras fiadas suben el stock
 * pero no descuentan Caja/Banco hasta marcarse Pagado (el total queda "pendiente de pagar").
 */
function motorFIFO_(productosFilas, combosFilas, comprasFilas, ventasFilas, consumoFilas, enviosFilas) {
  consumoFilas = consumoFilas || [];
  enviosFilas = enviosFilas || [];
  const errores = [];
  const productos = indexarProductos_(productosFilas, errores);
  const combos = indexarCombos_(combosFilas, productos, errores);
  const env = indexarEnvios_(enviosFilas, productos, errores);
  const enviosCosto = env.mapa;
  const enviosOut = env.out;

  const ventasOut = ventasFilas.map(function () {
    return { nombre: '', total: '', costo: '', ganancia: '', aviso: '', nota: '', precioCompletado: null };
  });
  const comprasOut = comprasFilas.map(function () { return { nombre: '', total: '', restante: '', aviso: '' }; });
  const consumoOut = consumoFilas.map(function () { return { nombre: '', costo: '' }; });
  const ventaInfos = []; // ventas válidas (para gating de fiado)
  const vasoVentas = []; // ventas de vasos (el costo se asigna por cierre)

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
    const estado = String(f[COL_COMPRAS.ESTADO - 1]).trim() === 'Fiado' ? 'Fiado' : 'Pagado';
    const medio = f[COL_COMPRAS.MEDIO - 1];
    // Fila apenas empezada (ej. solo una fecha, sin código ni cantidad): no es error, se ignora.
    if (codigo === '' && !esNumero_(cantidad)) return;
    const errs = [];

    if (!esFechaValida_(fecha)) errs.push('la fecha está vacía o no es una fecha');
    const prod = productos.get(codigo);
    comprasOut[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    comprasOut[i].total = (esNumero_(cantidad) && esNumero_(costo)) ? redondear2_(cantidad * costo) : '';
    if (!codigo) errs.push('falta el código del producto');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    else if (prod.tipo !== 'Producto') errs.push('solo se compran productos (los combos, vasos y envíos no se compran)');
    if (!esNumero_(cantidad) || cantidad <= 0) errs.push('la cantidad debe ser un número mayor a 0');
    if (!esNumero_(costo) || costo < 0) errs.push('el costo unitario debe ser un número (0 o más)');

    if (errs.length > 0) {
      comprasOut[i].aviso = errs.join('; ');
      errores.push({ hoja: HOJAS.COMPRAS, fila: fila, mensaje: errs.join('; ') + ' — la fila NO se contó' });
      return;
    }
    // La compra SIEMPRE sube el stock (entra al timeline). Lo que cambia con el fiado es la caja.
    if (estado === 'Fiado') {
      comprasOut[i].aviso = 'FIADO: pendiente de pagar';
    } else if (medio === '' || medio === null) {
      errores.push({ hoja: HOJAS.COMPRAS, fila: fila, mensaje: 'falta el medio de pago (la compra se contó para el stock, pero no descuenta de Caja/Banco)' });
    }
    eventos.push({ clave: claveFecha_(fecha), prioridad: 0, fila: fila, tipo: 'compra', codigo: codigo, cantidad: cantidad, costo: costo, indice: i });
  });

  // Consumo de barra (bebidas usadas para armar vasos): es una SALIDA de stock (FIFO)
  consumoFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const fecha = f[COL_CONSUMO.FECHA - 1];
    const codigo = normalizarCodigo_(f[COL_CONSUMO.CODIGO - 1]);
    const cantidad = f[COL_CONSUMO.CANTIDAD - 1];
    if (codigo === '' && !esNumero_(cantidad)) return; // fila apenas empezada (ej. solo una fecha)
    const prod = productos.get(codigo);
    consumoOut[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    const errs = [];
    if (!esFechaValida_(fecha)) errs.push('la fecha está vacía o no es una fecha');
    if (!codigo) errs.push('falta el código');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    else if (prod.tipo !== 'Producto') errs.push('solo se puede consumir un Producto del stock (no combos, vasos ni envíos)');
    if (!esNumero_(cantidad) || cantidad <= 0) errs.push('la cantidad debe ser un número mayor a 0');
    if (errs.length > 0) {
      errores.push({ hoja: HOJAS.CONSUMO, fila: fila, mensaje: errs.join('; ') + ' — la fila NO se contó' });
      return;
    }
    eventos.push({ clave: claveFecha_(fecha), prioridad: 2, fila: fila, tipo: 'consumo', codigo: codigo, cantidad: cantidad, indice: i });
  });

  ventasFilas.forEach(function (f, i) {
    if (filaVacia_(f)) return;
    const fila = i + 2;
    const fecha = f[COL_VENTAS.FECHA - 1];
    const codigo = normalizarCodigo_(f[COL_VENTAS.CODIGO - 1]);
    const cantidad = f[COL_VENTAS.CANTIDAD - 1];
    let precio = f[COL_VENTAS.PRECIO - 1];
    let descuento = f[COL_VENTAS.DESCUENTO - 1];
    const estado = String(f[COL_VENTAS.ESTADO - 1]).trim() === 'Fiado' ? 'Fiado' : 'Pagado';
    const cliente = f[COL_VENTAS.CLIENTE - 1];
    const medio = f[COL_VENTAS.MEDIO - 1];
    const errs = [];
    const avisos = [];

    if (codigo === '' && !esNumero_(cantidad)) return; // fila apenas empezada (ej. solo una fecha)
    if (!esFechaValida_(fecha)) errs.push('la fecha está vacía o no es una fecha');
    const prod = productos.get(codigo);
    ventasOut[i].nombre = codigo ? (prod ? prod.nombre : '(código inexistente)') : '';
    if (!codigo) errs.push('falta el código');
    else if (!prod) errs.push('el código "' + codigo + '" no existe en Productos');
    if (!esNumero_(cantidad) || cantidad === 0) errs.push('la cantidad debe ser un número distinto de 0');

    let precioCompletado = null;
    if (precio === '' || precio === null) {
      if (prod && prod.precio !== null) { precio = prod.precio; precioCompletado = prod.precio; }
      else errs.push('falta el precio y el producto no tiene precio de lista en Productos');
    } else if (!esNumero_(precio) || precio < 0) {
      errs.push('el precio debe ser un número (0 o más)');
    }

    if (descuento === '' || descuento === null) descuento = 0;
    else if (!esNumero_(descuento) || descuento < 0 || descuento > 100) { avisos.push('Descuento inválido: se tomó 0%'); descuento = 0; }
    else if (descuento >= 1) descuento = descuento / 100; // "10" o "50" tipeados = 10% / 50% (el desplegable ya da fracción)

    if (errs.length > 0) {
      ventasOut[i].aviso = errs.join('; ');
      errores.push({ hoja: HOJAS.VENTAS, fila: fila, mensaje: errs.join('; ') + ' — la fila NO se contó' });
      return;
    }

    const total = redondear2_(cantidad * precio * (1 - descuento));
    ventasOut[i].total = total;
    ventasOut[i].precioCompletado = precioCompletado;
    if (estado !== 'Fiado' && (medio === '' || medio === null)) avisos.push('Falta el medio de pago (no suma a Caja/Banco)');

    const info = {
      indice: i, fila: fila, estado: estado, tipo: prod.tipo, fecha: fecha, codigo: codigo,
      nombre: prod.nombre, cantidad: cantidad, total: total,
      cliente: (cliente === null || cliente === undefined) ? '' : String(cliente),
      avisos: avisos, invalido: false
    };
    ventaInfos.push(info);

    if (prod.tipo === 'Producto' || prod.tipo === 'Combo') {
      eventos.push({ clave: claveFecha_(fecha), prioridad: 1, fila: fila, tipo: 'venta', codigo: codigo, cantidad: cantidad, indice: i, info: info });
    } else if (prod.tipo === 'Vaso') {
      vasoVentas.push({ indice: i, clave: claveFecha_(fecha), fila: fila, cantidad: cantidad, total: total, info: info });
    } else if (prod.tipo === 'Envío') {
      const costoU = enviosCosto.has(codigo) ? enviosCosto.get(codigo) : null;
      if (costoU === null) avisos.push('Envío sin costo configurado en la hoja Envíos');
      const costo = redondear2_((costoU || 0) * cantidad);
      ventasOut[i].costo = costo;
      ventasOut[i].ganancia = redondear2_(total - costo);
    }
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

  // Consume "cantidad" del stock de "codigo" por FIFO; devuelve el costo. Empuja el
  // desglose a "notas" y un aviso de stock insuficiente a "avisos" (si se pasan).
  function consumirFIFO_(codigo, cantidad, notas, avisos) {
    const cola = colaDe(codigo);
    let pendiente = cantidad, costo = 0;
    while (pendiente > EPS && cola.inicio < cola.arr.length) {
      const lote = cola.arr[cola.inicio];
      if (lote.cantidad <= EPS) { cola.inicio++; continue; }
      const usa = Math.min(pendiente, lote.cantidad);
      lote.cantidad -= usa; pendiente -= usa; costo += usa * lote.costo;
      if (notas) notas.push(formatearCantidad_(usa) + ' un. de ' + codigo + ' a $' + lote.costo.toFixed(2) +
        (lote.indiceCompra !== null ? ' (compra fila ' + (lote.indiceCompra + 2) + ')' : ' (devolución reingresada)'));
      if (lote.cantidad <= EPS) cola.inicio++;
    }
    if (pendiente > EPS) {
      const costoUlt = ultimoCostoCompra.has(codigo) ? ultimoCostoCompra.get(codigo) : 0;
      costo += pendiente * costoUlt;
      sumar(deficit, codigo, pendiente);
      if (avisos) avisos.push('STOCK INSUFICIENTE: faltaron ' + formatearCantidad_(pendiente) + ' un. de ' + codigo +
        (costoUlt > 0 ? ' (se costearon al último costo conocido $' + costoUlt.toFixed(2) + ')' : ' (sin costo conocido: se costearon a $0)'));
      if (notas) notas.push(formatearCantidad_(pendiente) + ' un. de ' + codigo + ' SIN STOCK, a $' + costoUlt.toFixed(2));
    }
    ultimoCostoSalida.set(codigo, costo / cantidad);
    return costo;
  }

  const consumido = new Map();   // unidades consumidas en barra (vasos)
  const cierreCosto = new Map(); // clave de fecha de cierre -> costo total de insumos de ese cierre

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

    if (ev.tipo === 'consumo') {
      const avisosC = [];
      const costo = consumirFIFO_(ev.codigo, ev.cantidad, null, avisosC);
      consumoOut[ev.indice].costo = redondear2_(costo);
      sumar(consumido, ev.codigo, ev.cantidad);
      sumar(stockNum, ev.codigo, -ev.cantidad);
      cierreCosto.set(ev.clave, (cierreCosto.get(ev.clave) || 0) + costo);
      avisosC.forEach(function (a) { errores.push({ hoja: HOJAS.CONSUMO, fila: ev.fila, mensaje: a }); });
      return;
    }

    // ---- Venta (Producto / Combo): consume stock FIFO ----
    const info = ev.info;
    const notas = [];

    const demandas = explotarDemanda_(ev.codigo, ev.cantidad, productos, combos);
    if (demandas === null) {
      ventasOut[ev.indice].total = '';
      ventasOut[ev.indice].aviso = 'El combo "' + ev.codigo + '" no tiene composición cargada en la hoja Combos';
      info.invalido = true;
      errores.push({ hoja: HOJAS.VENTAS, fila: ev.fila, mensaje: ventasOut[ev.indice].aviso + ' — la fila NO se contó' });
      return;
    }

    let costoFila = 0;
    demandas.forEach(function (d) {
      if (d.cantidad > 0) {
        const avisosD = [];
        const c = consumirFIFO_(d.codigo, d.cantidad, notas, avisosD);
        avisosD.forEach(function (a) { info.avisos.push(a); errores.push({ hoja: HOJAS.VENTAS, fila: ev.fila, mensaje: a }); });
        sumar(vendido, d.codigo, d.cantidad);
        sumar(stockNum, d.codigo, -d.cantidad);
        costoFila += c;
      } else {
        // Devolución: reingresa al frente de la cola al costo de la última salida
        const cola = colaDe(d.codigo);
        const unidades = -d.cantidad;
        let base;
        if (ultimoCostoSalida.has(d.codigo)) base = ultimoCostoSalida.get(d.codigo);
        else if (ultimoCostoCompra.has(d.codigo)) base = ultimoCostoCompra.get(d.codigo);
        else base = 0;
        cola.arr.splice(cola.inicio, 0, { cantidad: unidades, costo: base, indiceCompra: null });
        sumar(vendido, d.codigo, d.cantidad);
        sumar(stockNum, d.codigo, unidades);
        costoFila += -unidades * base;
        notas.push('Devolución: reingresan ' + formatearCantidad_(unidades) + ' un. de ' + d.codigo + ' a $' + base.toFixed(2));
      }
    });

    const o = ventasOut[ev.indice];
    o.costo = redondear2_(costoFila);
    o.ganancia = redondear2_((esNumero_(info.total) ? info.total : 0) - costoFila);
    o.nota = notas.length > 0 ? 'Desglose FIFO:\n' + notas.join('\n') : '';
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
    if (prod.tipo !== 'Producto') { // Combo, Vaso y Envío no tienen stock propio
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
      consumido: redondear2_(consumido.get(codigo) || 0),
      stock: stock,
      ultimoCosto: ultimoCostoCompra.has(codigo) ? redondear2_(ultimoCostoCompra.get(codigo)) : '',
      valuacion: redondear2_(valuacion),
      aviso: stock < -EPS ? 'STOCK NEGATIVO' : ''
    };
    stockOut.push(datos);
    productosAuto.set(codigo, { stock: datos.stock, ultimoCosto: datos.ultimoCosto, valuacion: datos.valuacion });
  });

  // ---- Costeo de vasos por cierre ----
  // Cada fecha de "Consumo barra" es un cierre. Su costo total se reparte en partes
  // iguales (por unidad de vaso) entre los vasos vendidos en la ventana (cierre
  // anterior → este cierre]. Si un cierre no tiene vasos, su costo se arrastra al
  // siguiente. Los vasos posteriores al último cierre quedan "pendientes de costear".
  const clavesCierre = Array.from(cierreCosto.keys()).sort(function (a, b) { return a - b; });
  vasoVentas.sort(function (a, b) { return (a.clave - b.clave) || (a.fila - b.fila); });
  const vasosPorCierre = new Map();
  vasoVentas.forEach(function (vv) {
    let asignado = null;
    for (let k = 0; k < clavesCierre.length; k++) {
      if (clavesCierre[k] >= vv.clave) { asignado = clavesCierre[k]; break; }
    }
    if (asignado === null) {
      vv.info.avisos.push('Vaso pendiente de costear (cargá el consumo de barra del cierre)');
    } else {
      if (!vasosPorCierre.has(asignado)) vasosPorCierre.set(asignado, []);
      vasosPorCierre.get(asignado).push(vv);
    }
  });
  let pool = 0;
  clavesCierre.forEach(function (clave) {
    pool += cierreCosto.get(clave);
    const lista = vasosPorCierre.get(clave) || [];
    let unidades = 0;
    lista.forEach(function (vv) { unidades += vv.cantidad; });
    if (unidades > EPS) {
      const costoPorVaso = pool / unidades;
      lista.forEach(function (vv) {
        const c = redondear2_(costoPorVaso * vv.cantidad);
        ventasOut[vv.indice].costo = c;
        ventasOut[vv.indice].ganancia = redondear2_((esNumero_(vv.total) ? vv.total : 0) - c);
      });
      pool = 0;
    }
  });
  if (pool > EPS) {
    errores.push({ hoja: HOJAS.CONSUMO, fila: '-', mensaje: 'Hay $' + pool.toFixed(2) + ' de consumo de barra sin vasos para asignar en su período.' });
  }

  // ---- Gating de fiado + "Pendientes de cobrar" + aviso final por fila ----
  ventaInfos.forEach(function (info) {
    if (info.invalido) return; // ya tiene su aviso y su total en blanco
    const o = ventasOut[info.indice];
    if (info.estado === 'Fiado') {
      o.costo = '';
      o.ganancia = '';
      o.aviso = 'FIADO: pendiente de cobrar' + (info.avisos.length ? ' | ' + info.avisos.join(' | ') : '');
    } else {
      o.aviso = info.avisos.join(' | ');
    }
  });

  return {
    ventasOut: ventasOut,
    comprasOut: comprasOut,
    combosOut: combosOut,
    consumoOut: consumoOut,
    enviosOut: enviosOut,
    stockOut: stockOut,
    productosAuto: productosAuto,
    errores: errores
  };
}
