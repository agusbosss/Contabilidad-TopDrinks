# Arquitectura técnica — TopDrinks

Documento para quien mantenga el sistema (no para el usuario final; eso está en `README.md`, `GUIA_DE_USO.md` y la hoja **Info**).

## Qué es

Sistema de gestión y contabilidad para un local de bebidas, **todo en un único Google Sheets** manejado por un Apps Script (`Code.gs`). Cubre: catálogo (productos y combos), compras, ventas, **stock y ganancia por venta con costeo FIFO real por lotes**, saldos de **Caja** y **Banco** (únicas dos cuentas) y **gastos**. Usuario final no técnico, en Argentina (locale **es_AR**).

## Archivos

- `Code.gs` — script completo (setup + motores de cálculo + triggers). Único entregable que se pega en Apps Script.
- `tests/test_fifo.js` — tests de la lógica pura con Node (`node tests/test_fifo.js`).
- `README.md` — instalación + manual para el usuario.
- `GUIA_DE_USO.md` / `Instrucciones_para_pegar.txt` — uso diario y nomenclatura (la 2ª, en texto plano para pegar en una hoja).
- La hoja **Info** (la genera el script) replica lo esencial del uso diario adentro de la planilla.

## DECISIÓN DE DISEÑO CLAVE: el script NO escribe fórmulas

En el locale del usuario (es_AR, separador de argumentos `;`), las fórmulas que el script escribía con `setFormula` daban **`#ERROR!` ("Error de análisis de fórmula")** de forma sistemática — primero con `VLOOKUP`/`ARRAYFORMULA`/`FILTER`, después también con `SUMIF`/`SUMIFS`. La conversión de coma→punto y coma de `setFormula` no es confiable en ese locale.

**Solución definitiva (no regresionar):** **no hay NINGUNA fórmula en toda la planilla.** Todo lo calculado lo computa el Apps Script en memoria y lo escribe como **valores** con `setValues`. Esto es 100% independiente del locale y está cubierto por tests.

> ⚠️ No agregar `setFormula`/`ARRAYFORMULA`/`FILTER` al sistema. Si hace falta un cálculo nuevo, hacerlo en el script y escribir el valor.

Columnas/hojas que antes eran fórmulas y ahora las llena el script: Nombre y Total (Ventas/Compras), nombres de Combos, Stock entero, Productos (stock/costo/valuación), saldos de Caja y Banco, Resumen (general y por mes) y las listas de códigos de `_Listas`.

## Disparadores

- `onOpen()` — menú **TopDrinks**: *Recalcular todo*, *Reaplicar formato y validaciones*, *Ayuda*.
- `alEditar(e)` — **trigger instalable** de edición (lo crea `instalarTrigger_`; necesita autorización completa, por eso no alcanza el `onEdit` simple). Según la hoja editada:
  - **Productos** → `refrescarListas_` (actualiza desplegables de códigos).
  - **Gastos** o **Caja y Banco** → `actualizarSaldosYResumen_` (no recalcula FIFO).
  - **Ventas** → autocompleta Nombre y precio; si la fila quedó completa, `ejecutarRecalculo_`.
  - **Compras / Combos** → autocompleta nombres; si la fila quedó completa, `ejecutarRecalculo_`.
  - `LockService` evita recálculos superpuestos. Los `setValues` del script **no** re-disparan el trigger.

## Motores de cálculo (lógica pura, testeable sin Sheets)

1. **`motorFIFO_(productos, combos, compras, ventas, consumo, envios)`** — **full-recompute**: rehace todo desde cero. Línea de tiempo `(fecha, prioridad, fila)` con compras (0), ventas Producto/Combo (1) y Consumo barra (2) como salidas de stock; consume lotes FIFO con puntero; maneja stock insuficiente (costo al último conocido + aviso) y devoluciones (cantidad negativa). Tipos de producto: **Producto** (stock propio), **Combo** (FIFO de componentes), **Vaso** (costo repartido por cierre desde Consumo barra), **Envío** (costo fijo de la hoja Envíos). **Fiado**: venta fiada descuenta stock pero deja costo/ganancia en blanco; compra fiada sube el stock pero no descuenta caja; ninguna suma a Caja/Resumen hasta marcarse Pagado (total "pendiente de cobrar/pagar"). Devuelve qué escribir en Ventas, Compras (incluye su Aviso), Combos, Consumo barra, Envíos, Stock, Productos y los `errores`. Costeo de vasos: cada fecha de Consumo barra es un "cierre"; su costo se reparte por unidad entre los vasos de la ventana `(cierre previo → cierre]`, con arrastre si un cierre no tiene vasos; los vasos posteriores al último cierre quedan pendientes de costear.
2. **`calcularCajaYResumen_(ventas, compras, gastos, movimientos, valorStock, hoy)`** — calcula saldos de Caja/Banco (no necesita FIFO; suma los valores ya escritos) y el Resumen general + 24 meses (ventana móvil que termina en el mes actual, **mes actual arriba**). `hoy` se pasa como parámetro para testear.

Wrappers que leen/escriben Sheets: `ejecutarRecalculo_` (llama a `motorFIFO_` → `escribirResultados_` → `refrescarListas_` → `actualizarSaldosYResumen_`) y `actualizarSaldosYResumen_`.

El full-recompute es la propiedad clave de robustez: cualquier corrección/borrado/inserción retroactiva queda bien sin estado incremental.

## Hojas y columnas (índices en las constantes `COL_*` de `Code.gs`)

- **Productos**: Código, Nombre, Tipo (Producto/Combo/Vaso/Envío), Precio venta · *(script)* Stock, Último costo, Valor stock · Activo (vacío o "Sí" = activo; solo "No" desactiva).
- **Combos**: Código combo, *(script)* Nombre combo, Código componente, *(script)* Nombre componente, Cantidad por combo.
- **Envíos** (config, estilo Combos): Código del envío (tipo Envío), *(script)* Nombre, Costo del envío.
- **Compras** (12 cols, `COL_COMPRAS`): Fecha, Código, *(script)* Nombre, Cantidad, Costo unit, *(script)* Total, **Estado** (Pagado/Fiado), **Proveedor**, Medio (Caja/Banco/**Stock inicial**), *(script)* Restante del lote, *(script)* Aviso, Obs.
- **Ventas** (14 cols, `COL_VENTAS`): Fecha, Código, *(script)* Nombre, Cantidad (negativa = devolución), Precio (autocompletado), Descuento (%), **Estado** (Pagado/Fiado), **Cliente**, *(script)* Total, Medio, *(script)* Costo FIFO, Ganancia, Aviso, Obs.
- **Consumo barra**: Fecha, Código (tipo Producto), *(script)* Nombre, Cantidad, *(script)* Costo FIFO, Obs.
- **Gastos**: Fecha, Concepto, Categoría, Monto, Medio, Obs. (Categorías incluyen "Insumos" y "Arqueo de caja y banco".)
- **Caja y Banco**: B2/B3/B4 = saldos Caja/Banco/Total; B6/B7 = pendiente de cobrar/pagar (info aparte, no afecta el saldo) *(todo script)*; tabla de movimientos desde fila 11.
- **Stock** *(script)*: Código, Nombre, Comprado, Vendido, Consumido (barra), Stock, Último costo, Valor, Aviso.
- **Resumen** / **Info** — generadas por el script. Resumen general = B2:B11 (incluye "Pendiente de cobrar" y "Pendiente de pagar"); tabla por mes desde la fila 15.
- (Se eliminó la hoja "Pendientes de cobrar": el seguimiento es la fila roja + aviso en Ventas/Compras y los totales en Resumen/Caja.)
- **_Listas** (oculta) — A/B/C y K códigos (script: comprables, vendibles, combos, envíos) + D..J, L listas estáticas para validaciones.

⚠️ Si se reordena alguna columna, actualizar la constante `COL_*` correspondiente **y** los lectores por índice en `motorFIFO_`/`calcularCajaYResumen_`/`actualizarSaldosYResumen_`.

## Validaciones / desplegables

`aplicarValidaciones_` usa `requireValueInRange` apuntando a `_Listas`. Las columnas A/B/C de `_Listas` (códigos comprables, vendibles, combos) las llena `refrescarListas_` leyendo Productos (no fórmulas). Se refresca en el setup, al editar Productos y en cada recálculo.

## Setup idempotente

`configurarPlanilla()` se puede re-ejecutar sin perder datos: recrea hojas faltantes, reaplica encabezados/formato/validaciones/protecciones, limpia fórmulas viejas en las columnas automáticas y deja Caja/Resumen con valores. Fija `setSpreadsheetLocale('es_AR')`. Protecciones tipo *warning-only* sobre columnas automáticas.

## Formato (restricción del usuario)

Texto plano: **solo fondos de color y bordes negros, sin cambios de tipografía/tamaño**. Colores: amarillo `#FFF2CC` (carga manual), gris `#D9D9D9`/`#F3F3F3` (automático), rojo `#F4CCCC` (aviso, formato condicional), verde `#D9EAD3` (títulos).

## Testing

`tests/test_fifo.js` carga `Code.gs` en un contexto `vm` y prueba `motorFIFO_` y `calcularCajaYResumen_` con datos simulados (formato `getValues`). Cubre: FIFO por lotes, orden por fecha, combos, descuentos, stock insuficiente, devoluciones, errores de carga, saldos y resumen por mes. Correr ante cualquier cambio de lógica: `node tests/test_fifo.js`.

## Decisiones conceptuales/contables

- **FIFO real** (no promedio): el usuario lo eligió explícitamente.
- **Combos**: se venden a su precio (cargado en Productos como tipo Combo); descuentan stock y costean sobre sus componentes. No se compran ni tienen stock propio. Combo dentro de combo: rechazado.
- **Todo al contado**: compras y gastos descuentan Caja/Banco al instante; no hay cuenta corriente de proveedores.
- **Capital inicial por aportes** (no "saldo inicial"): la plata de arranque se carga como movimientos *Aporte del dueño (Caja/Banco)*. El stock inicial va aparte como compras con medio *Stock inicial* (no toca Caja/Banco).
- **Fiado** (ventas y compras): venta a crédito → descuenta stock pero no reconoce venta/costo/ganancia ni caja hasta marcarse Pagado. Compra a crédito → sube el stock (FIFO normal) pero no descuenta Caja/Banco hasta marcarse Pagada. Ambas con Estado (Pagado/Fiado), fila roja + aviso, y total "pendiente de cobrar/pagar" en Resumen y Caja (sin hojas dedicadas). Se reconoce en la fecha original.
- **Vasos preparados** (tipo Vaso): se venden sin costo al momento; el costo sale del consumo de barra (stock real FIFO) cargado en "Consumo barra" al cierre, repartido en partes iguales por unidad entre los vasos del período/cierre.
- **Envíos** (tipo Envío): se venden como un ítem más; precio en Productos, costo en la hoja Envíos. El costo solo resta de la ganancia (no descuenta Caja por separado).
- **Devoluciones** (cantidad negativa): reingresan al frente de la cola FIFO como un **lote aparte** valuado al último costo de venta (no al lote de compra original). Por eso la unidad devuelta suma al Stock y a la valuación, pero **no** reaparece en la columna "Restante del lote" de Compras (esa columna solo audita los lotes de compra). Es correcto financieramente; la suma de "Restante del lote" puede ser menor que el Stock cuando hubo devoluciones.

## Notas de QA / robustez

- El "Valor del stock" del Resumen lee la columna **8** de Stock (valuación = stock × costo), no la 7 (costo unitario). Si se reordenan columnas de Stock, actualizar `actualizarSaldosYResumen_`.
- El descuento de Ventas acepta tanto fracción del desplegable (0,10) como entero tipeado (10 → 10%); >100 o negativo se toma 0% con aviso.
- Filas "apenas empezadas" (solo fecha, sin código ni cantidad) en Compras/Ventas/Consumo se ignoran sin generar aviso.
- El recálculo automático (trigger `alEditar`) es best-effort y usa lock: ante cargas masivas/programáticas muy rápidas puede saltearse; **la garantía es el menú "Recalcular todo"**. Editar manualmente a velocidad humana dispara el recálculo bien.
- **Nomenclatura de códigos**: `CATEGORÍA-MARCA-TAMAÑO` (mayúsculas, sin espacios/tildes/ñ, guiones). Variantes/sabores pegados a la marca en el medio; el tamaño lo separa el 3er bloque. Combos con prefijo `C-`. **Product-agnostic**: para rubros nuevos (no bebidas) se agrega una categoría de 3 letras; el sistema funciona igual. **Ningún prefijo es obligatorio a nivel código**: el script solo exige que el código sea único y no vacío (`normalizarCodigo_` = `trim().toUpperCase()`), y lo que define un combo es la columna **Tipo = "Combo"**, no el prefijo `C-`. El formato es convención humana/visual, no se parsea.
