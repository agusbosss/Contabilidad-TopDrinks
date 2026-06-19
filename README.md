# Sistema de gestión TopDrinks (Google Sheets)

Planilla única de Google Sheets para administrar un local de venta de bebidas:

- **Compras** de mercadería y **ventas** (con medio de pago Caja o Banco).
- **Stock** actualizado automáticamente, incluso cuando se venden **combos**.
- **Ganancia de cada venta** calculada con costeo **FIFO real** (primero entrado, primero salido): cada venta consume los lotes de compra más viejos primero, al costo real de cada lote.
- Saldos de **Caja y Banco** al día.
- Registro de **gastos** (impuestos, servicios, etc.).
- **Resumen** general y por mes.

Todo se calcula solo: el sistema recalcula stock y ganancias automáticamente cada vez que se completa una fila de compra o de venta.

---

## 1. Instalación (se hace una sola vez)

1. Entrá a [sheets.google.com](https://sheets.google.com) y creá una **planilla en blanco**. Ponele un nombre (ej. "TopDrinks").
2. En el menú de la planilla, andá a **Extensiones → Apps Script**. Se abre una pestaña nueva con un editor de código.
3. Borrá todo lo que haya en el archivo `Código.gs` y **pegá el contenido completo del archivo `Code.gs`** de esta carpeta.
4. Guardá (ícono de disquete o `Ctrl+S`).
5. Arriba, en el desplegable de funciones, elegí **`configurarPlanilla`** y tocá **Ejecutar** (▶).
6. Google te va a pedir permisos la primera vez:
   - Tocá **Revisar permisos** y elegí tu cuenta.
   - Va a aparecer una pantalla que dice *"Google no verificó esta app"*. Es normal (es tu propio script, no una app de terceros). Tocá **Configuración avanzada → Ir a … (no seguro)** y después **Permitir**.
7. Cuando termine, volvé a la pestaña de la planilla. Vas a ver todas las hojas creadas y un menú nuevo arriba que dice **TopDrinks**.

> Si en algún momento se desconfigura algo (formatos, desplegables, cálculos), usá el menú **TopDrinks → Reaplicar formato y validaciones**. No borra ningún dato.

---

## 2. Cómo leer la planilla

**Regla de colores (vale para todas las hojas):**

| Color | Significado |
|---|---|
| Encabezado **amarillo** | Columna que cargás vos |
| Encabezado/columna **gris** | Se calcula sola — **no la toques** |
| Fila **roja** | Hay un aviso en esa fila: mirá la columna "Aviso" |

**Hojas:**

| Hoja | Para qué sirve |
|---|---|
| Info | Resumen de uso diario, reglas y nomenclatura. Solo lectura. |
| Resumen | Totales generales y resultado por mes. Solo lectura. |
| Ventas | Acá cargás cada venta (una fila por producto, combo, vaso o envío). |
| Compras | Acá cargás cada compra de mercadería. |
| Consumo barra | Al cierre, las bebidas usadas para armar vasos (descuenta stock y costea los vasos). |
| Stock | Stock y valuación de cada producto. Solo lectura. |
| Gastos | Gastos que no son mercadería (impuestos, servicios, insumos, etc.). |
| Caja y Banco | Saldos de las dos cuentas + transferencias, retiros, aportes y los totales pendientes de cobrar/pagar. |
| Productos | El catálogo: códigos, nombres, tipo (Producto/Combo/Vaso/Envío) y precios. |
| Combos | Qué productos componen cada combo. |
| Envíos | El costo de cada envío (el precio va en Productos). |

---

## 3. Puesta en marcha (el primer día)

### 3.1 Cargar el catálogo (hoja Productos)

Una fila por producto:

- **Código**: corto y único (ej. `FER750`, `COCA15`). Es lo que vas a elegir al cargar compras y ventas.
- **Nombre**: descripción (ej. "Fernet Branca 750ml").
- **Tipo**: `Producto` o `Combo`.
- **Precio de venta**: el precio de lista. Se puede cambiar cuando quieras; las ventas nuevas toman el precio vigente.
- **Activo**: `Sí`. Si un día dejás de vender algo, ponele `No` y desaparece de los desplegables sin perder el historial.

### 3.2 Armar los combos (hoja Combos)

Si vendés combos (ej. "Fernet + 2 Cocas"):

1. Primero creá el combo en **Productos** con Tipo = `Combo` y su precio de venta.
2. En la hoja **Combos**, una fila por componente. Ejemplo para `COMBO1` = 1 fernet + 2 cocas:

| Código del combo | Código del componente | Cantidad por combo |
|---|---|---|
| COMBO1 | FER750 | 1 |
| COMBO1 | COCA15 | 2 |

Al vender un combo, el sistema descuenta el stock de los componentes y calcula la ganancia con el costo FIFO de cada uno. Los combos no tienen stock propio ni se compran.

### 3.3 Cargar el capital inicial (hoja Caja y Banco)

La plata con la que arranca el negocio se carga como **aportes de los socios** en la tabla de movimientos: un movimiento **Aporte del dueño (Caja)** por el efectivo de hoy y un **Aporte del dueño (Banco)** por lo del banco (el socio va en Observaciones). El **Saldo actual** se calcula solo a partir de esos aportes y de todo lo que cargues después.

### 3.4 Cargar el stock inicial (hoja Compras)

La mercadería que ya tenés se carga como compras con **Medio de pago = `Stock inicial`**:

- Una fila por producto, con la fecha de hoy, la cantidad que tenés y el **costo unitario** al que la compraste (o tu mejor estimación).
- Al usar `Stock inicial`, esa "compra" **no descuenta plata** de Caja ni Banco: solo carga el stock con su costo, que es lo que FIFO necesita para calcular las ganancias.

Listo. A partir de acá, uso diario.

---

## 4. Uso diario

### Cargar una compra (hoja Compras)

Fecha → Código (desplegable) → Cantidad → Costo unitario → Medio de pago (`Caja` o `Banco`). El nombre y el total se completan solos. Al completar la fila, el stock se actualiza automáticamente y la plata se descuenta de la cuenta elegida.

### Cargar una venta (hoja Ventas)

Una fila por producto o combo vendido (si un cliente lleva 3 cosas distintas, son 3 filas):

1. **Fecha** y **Código** (desplegable). Al elegir el código, el **precio de lista aparece solo**.
2. **Cantidad**.
3. **Precio unitario**: si querés cobrar otro precio, pisalo y escribí el que quieras.
4. **Descuento** (opcional): elegí un porcentaje del desplegable y se aplica sobre el total.
5. **Medio de pago**: `Caja` o `Banco`.

Al completar la fila se calculan solos el **Total**, el **Costo (FIFO)** y la **Ganancia**. Si querés ver de qué lotes de compra salió el costo, pasá el mouse por la celda de Costo: hay una nota con el desglose.

### Ventas especiales

- **Venta fiada (a cuenta):** en la venta, poné **Estado = `Fiado`** (y dejá el medio de pago vacío). Se descuenta el stock pero **no** se cuenta la ganancia ni entra a la caja todavía; la fila queda roja. Cuando te pagan, cambiás **Estado = `Pagado`** y completás el medio: ahí se carga la ganancia y suma a la caja. El total de lo que te deben aparece en **Resumen** y en **Caja y Banco** ("Pendiente de cobrar").
- **Compra fiada (a pagar al proveedor):** en la compra, poné **Estado = `Fiado`** (medio vacío). Sube el stock pero **no** baja Caja/Banco todavía; la fila queda roja. Cuando le pagás al proveedor, ponés **Estado = `Pagado`** y el medio: ahí se descuenta de la cuenta. El total que debés aparece como "Pendiente de pagar".
- **Vaso preparado:** creá el producto en Productos con **Tipo = `Vaso`** y su precio. Cargás la venta del vaso como cualquier otra (al momento no tiene costo). Al cierre del fin de semana, en la hoja **Consumo barra** anotás las botellas/insumos que se usaron (código + cantidad); el sistema descuenta ese stock y reparte el costo entre los vasos vendidos.
- **Envío:** creá el envío en Productos con **Tipo = `Envío`** y su precio (lo que cobrás), y cargá su costo en la hoja **Envíos**. Cada envío se carga como una fila más de venta, con el código del envío.

### Cargar un gasto (hoja Gastos)

Fecha, concepto, categoría, monto y de dónde salió la plata (`Caja` o `Banco`).

### Movimientos de plata (hoja Caja y Banco)

En la tabla de movimientos cargás: depósitos de efectivo en el banco (*Transferencia Caja a Banco*), extracciones (*Transferencia Banco a Caja*), y retiros o aportes del dueño. Los saldos de arriba se actualizan solos.

---

## 5. Situaciones especiales

| Situación | Qué hacer |
|---|---|
| **Me equivoqué al cargar algo** | Corregí la fila (o borrala con clic derecho → Eliminar fila) y listo: el sistema recalcula todo desde cero, así que las correcciones de cualquier fecha quedan bien. Si no ves el cambio, menú **TopDrinks → Recalcular todo**. |
| **Un cliente devolvió un producto** | Cargá una fila en Ventas igual a la original pero con **cantidad negativa** (ej. `-1`). La plata, el stock y la ganancia se ajustan solos. |
| **Vendí algo sin stock cargado** | La fila queda **roja** con el aviso "STOCK INSUFICIENTE" y en Stock vas a ver stock negativo. Suele ser una compra que faltó cargar: cargala (con su fecha real) y el aviso desaparece al recalcular. |
| **Cambió el precio de un producto** | Cambialo en Productos. Las ventas ya cargadas no se tocan; las nuevas usan el precio nuevo. |
| **Cambió el costo de compra** | No hay que hacer nada especial: cada compra tiene su costo, y FIFO usa el costo del lote que corresponde. |
| **Quiero dejar de vender un producto** | En Productos, ponele Activo = `No`. |
| **El stock o la ganancia no se actualizaron** | Menú **TopDrinks → Recalcular todo**. |

---

## 6. Preguntas frecuentes

**¿Qué es FIFO?** "First in, first out": cuando vendés, el sistema asume que sale primero la mercadería más vieja, y usa el costo de esa compra para calcular la ganancia. Ejemplo: compraste 10 fernet a $1.000 y después 10 a $1.200; al vender 12, la ganancia se calcula con 10 a $1.000 y 2 a $1.200.

**¿La columna "Restante del lote" de Compras qué es?** Cuántas unidades de esa compra todavía no se vendieron. Sirve para auditar el FIFO.

**¿Puedo agregar categorías de gastos o porcentajes de descuento?** Sí: hoja `_Listas` (está oculta: clic derecho sobre las pestañas → Mostrar). Las categorías están en la columna D y los descuentos en la E.

**¿Puedo usar la planilla desde el celular?** Sí, con la app de Google Sheets. El recálculo automático también funciona.

**¿Cuánta historia aguanta?** Está preparada para 5.000 filas por hoja (varios años de un local chico). El recálculo tarda 1–3 segundos.

---

## 7. Verificación rápida (opcional, para probar que todo anda)

Cargá esto en una planilla recién configurada:

1. **Productos**: `FER750` / Fernet 750 / Producto / precio 12.000 — y `COCA15` / Coca 1.5L / Producto / precio 3.000 — y `COMBO1` / Combo Fernet + 2 Cocas / Combo / precio 16.000.
2. **Combos**: COMBO1 → FER750 × 1, y COMBO1 → COCA15 × 2.
3. **Compras**: hoy, FER750, 10 unidades a $1.000, `Stock inicial` — y hoy, COCA15, 10 unidades a $400, `Stock inicial`.
4. **Ventas**: hoy, COMBO1, cantidad 1, medio `Caja` (el precio 16.000 aparece solo).

Resultado esperado: la venta muestra **Total 16.000, Costo 1.800** (1 fernet a $1.000 + 2 cocas a $400) **y Ganancia 14.200**; en **Stock**, FER750 queda en 9 y COCA15 en 8; en **Caja y Banco**, la Caja subió $16.000.

---

*Para desarrolladores: ver `ARQUITECTURA.md` (diseño técnico, decisión de "sin fórmulas", motores y triggers). La lógica se testea sin Google Sheets con `node tests/test_fifo.js`.*
