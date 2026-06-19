# Guía de uso — TopDrinks

Esta guía explica **cómo poner los códigos a los productos** y **cómo es el uso de todos los días**. Para la instalación del sistema, ver el archivo `README.md`.

---

## 1. Todo se carga por CÓDIGO (no por nombre)

Cada producto tiene un **código** único. En las hojas de **Compras** y **Ventas** elegís el código del desplegable y:

- El **Nombre** aparece solo al lado, como confirmación. Si ves el nombre correcto, cargaste bien. Si ves "(código inexistente)", te equivocaste de código.
- En **Ventas**, además, el **precio se completa solo** con el precio de lista (lo podés pisar para una promo, o aplicar un descuento del desplegable).

**Truco para cargar rápido:** el desplegable **filtra mientras escribís**. Tocás la celda de Código, escribís `FER` y aparecen todos los fernets; escribís `COCA` y aparecen las cocas. No hace falta buscar en una lista larga. Por eso es importante que los códigos sigan la regla de abajo.

---

## 2. Cómo armar los códigos (nomenclatura)

### Productos

Formato: **`CATEGORÍA-MARCA-TAMAÑO`**, separado con guiones.

| Parte | Qué es | Ejemplos |
|---|---|---|
| Categoría | 3 letras del tipo de bebida | FER (fernet), VOD (vodka), WHI (whisky), GIN, RON, CER (cerveza), VIN (vino), ESP (espumante), APE (aperitivo), GAS (gaseosa), AGU (agua), ENE (energizante), HIE (hielo) |
| Marca | 3 a 5 letras de la marca | BRA (Branca), SMI (Smirnoff), QUI (Quilmes), COCA |
| Tamaño | volumen, siempre en la misma unidad (ml) | 750, 1000, 1500, 473 |

Ejemplos:

- Fernet Branca 750 ml → **`FER-BRA-750`**
- Vodka Smirnoff 700 ml → **`VOD-SMI-700`**
- Coca-Cola 1,5 L → **`GAS-COCA-1500`**
- Cerveza Quilmes lata 473 → **`CER-QUI-473`**
- Hielo 3 kg → **`HIE-3000`**

#### Marcas con varios sabores o variantes

El **tamaño ya lo resuelve el tercer segmento**: distintos tamaños del mismo producto se diferencian solos (`GIN-MER-700` y `GIN-MER-1000`), no hay que hacer nada especial.

Para el **sabor o variante** (cuando una marca tiene varias líneas), no agregues una cuarta sección: el sabor va **pegado a la marca en el segmento del medio**. Usá una abreviatura corta de marca (3 letras) y le pegás 3-4 letras del sabor. Al sabor más común dejalo sin sufijo (es el "default").

Ejemplo con Gin Merle:

| Producto | Código |
|---|---|
| Gin Merle clásico 700 | `GIN-MER-700` |
| Gin Merle clásico 1000 | `GIN-MER-1000` |
| Gin Merle Rosa 700 | `GIN-MERROSA-700` |
| Gin Merle Cítrico 700 | `GIN-MERCITR-700` |
| Gin Merle Cítrico 1000 | `GIN-MERCITR-1000` |

Cuándo aclarar el sabor:

- Si la marca tiene **un solo producto** (varía solo el tamaño) → no aclares nada (`VOD-SMI-700`, `VOD-SMI-1000`).
- Si la marca tiene **varios sabores/líneas** → recién ahí le pegás el sufijo del sabor en el medio.

Mantené **fija la abreviatura de cada marca** (si Merle es `MER`, siempre `MER`), para no mezclar `MER` con `MERLE`.

### Combos

Prefijo **`C-`** + un nombre corto, para que no se confundan con un producto suelto:

- Combo fernet + 2 cocas → **`C-FERCOCA`**
- Combo gin tonic → **`C-GINTONIC`**
- Promo previa → **`C-PREVIA1`**

### Reglas de oro

1. **Siempre MAYÚSCULAS, sin espacios, sin tildes ni ñ.** Usá guion en lugar de espacio (`FER-BRA-750`, no `FER BRA 750`).
2. **Un código = un producto, para siempre.** El mismo fernet de 750 lleva siempre el mismo código, lo compres al proveedor que lo compres y al precio que sea.
3. **Nunca reuses un código.** Si dejás de vender algo, ponele **Activo = No** en la hoja Productos (desaparece del desplegable, pero queda el historial). No uses ese código para otra cosa.
4. **No metas en el código nada que cambie:** ni precio, ni proveedor, ni fecha. Solo categoría, marca y tamaño.
5. **Elegí una unidad de tamaño y mantenela** (si arrancás en ml, todo en ml).

---

## 3. Puesta en marcha (la primera vez)

Esto se hace **una sola vez**, antes de empezar a usarlo todos los días. La idea es dejar cargado el catálogo y el punto de partida del negocio.

### Paso 1 — Registrar los productos (hoja Productos)
Cargá una fila por cada producto que solés vender. Conviene registrar de entrada **todos los que usás habitualmente**, así después solo los elegís del desplegable.

Para cada uno completá: **Código** (según la regla del punto 2), **Nombre**, **Tipo** (`Producto`), **Precio de venta** y **Activo** = `Sí`.

### Paso 2 — Armar los combos (hoja Combos)
Si vendés combos:

1. Primero creá el combo en **Productos** con **Tipo = `Combo`** y su precio de venta (ej. `C-FERCOCA`).
2. En la hoja **Combos**, cargá una fila por cada componente: código del combo, código del componente y cuántas unidades lleva.

Ejemplo, el combo `C-FERCOCA` (1 fernet + 2 cocas) son dos filas:

| Código del combo | Código del componente | Cantidad por combo |
|---|---|---|
| C-FERCOCA | FER-BRA-750 | 1 |
| C-FERCOCA | GAS-COCA-1500 | 2 |

Al vender el combo, el sistema descuenta solo el stock de los componentes y calcula la ganancia sobre ellos. Los combos no se compran ni tienen stock propio.

**Vasos preparados:** creá cada vaso en Productos con **Tipo = `Vaso`** y su precio (no tienen stock propio; el costo sale del Consumo barra).

**Envíos:** creá cada envío en Productos con **Tipo = `Envío`** y su precio (lo que cobrás), y cargá su costo en la hoja **Envíos**.

### Paso 3 — Cargar el capital inicial (hoja Caja y Banco)
La plata con la que arranca el negocio se carga como **aportes de los socios**, en la tabla de movimientos de la hoja Caja y Banco. Cargá, con la fecha de inicio:

- Un movimiento **Aporte del dueño (Caja)** por el efectivo que hay hoy (poné el socio en Observaciones).
- Un movimiento **Aporte del dueño (Banco)** por la plata que hay hoy en el banco.

A partir de ahí, el **Saldo actual** de Caja y Banco se arma solo con esos aportes más todo lo que vayas cargando.

### Paso 4 — Cargar el stock inicial (hoja Compras)
La mercadería que **ya tenés** se carga como compras con **Medio de pago = `Stock inicial`**. Una fila por producto, con la fecha de hoy, la cantidad que tenés y el costo al que lo compraste (o tu mejor estimación).

Al usar `Stock inicial`, esa carga **no descuenta plata** de Caja ni Banco: solo sube el stock con su costo, que es lo que el sistema necesita para calcular las ganancias FIFO.

Listo: con el catálogo, los saldos y el stock inicial cargados, ya podés usarlo todos los días.

---

## 4. Uso de todos los días

### Cuando llega mercadería del proveedor → hoja Compras
Una fila por producto: fecha, código, cantidad, costo unitario y de dónde sale la plata (**Caja** o **Banco**). El stock sube al instante.

### Las ventas → hoja Ventas
Una fila por producto, combo, vaso o envío vendido. Según el movimiento del local, dos formas:

- **Pocas ventas o ventas grandes:** cargá cada venta en el momento. El stock y la caja quedan siempre exactos.
- **Mucho mostrador:** anotá las ventas en el ticketero o papel durante el día y cargalas todas juntas al cierre.

### Ventas especiales
- **Venta fiada:** poné **Estado = Fiado** y dejá el medio de pago vacío. Descuenta stock pero no carga ganancia ni entra a la caja; queda en rojo. Cuando te pagan, ponés **Estado = Pagado** y el medio, y recién ahí cuenta. El total que te deben sale en Resumen y Caja ("Pendiente de cobrar").
- **Compra fiada:** en la compra, **Estado = Fiado** (medio vacío). Sube el stock pero no baja Caja/Banco; queda en rojo. Cuando le pagás al proveedor, ponés **Estado = Pagado** y el medio. El total que debés sale como "Pendiente de pagar".
- **Vaso preparado:** se carga como una venta normal (el producto es tipo Vaso). No tiene costo en el momento; el costo se calcula con el **Consumo barra** del cierre.
- **Envío:** se carga como una fila de venta más, con el código del envío (tipo Envío). Suma su precio y su costo.
- **Devolución:** una fila en Ventas con **cantidad negativa** (ej. -1).

### Al cierre del día
1. Cargá los **gastos** del día (servicios, impuestos, insumos, etc.) → hoja Gastos.
2. Cargá los **movimientos** de plata si hubo (depósito de efectivo en el banco, retiros del dueño) → hoja Caja y Banco.
3. **Arqueo de caja:** compará el efectivo real del cajón contra el **Saldo actual Caja** de la hoja Caja y Banco. Si no coinciden, primero fijate si es una venta o un gasto que faltó cargar. Si igual **falta plata** (un faltante real que no aparece de otra forma), cargalo como un **gasto** con la categoría **"Arqueo de caja y banco"** y el medio de pago correspondiente (Caja o Banco), así el saldo de la planilla vuelve a coincidir con la realidad.

### Al cierre del fin de semana (si vendés vasos)
En la hoja **Consumo barra**, cargá las botellas e insumos que se consumieron para armar vasos (fecha, código y cantidad). El sistema descuenta ese stock por FIFO y reparte su costo, en partes iguales, entre los vasos vendidos en ese período. Mientras no cargues el consumo, los vasos quedan "pendientes de costear".

### Una vez por semana
Mirá la hoja **Stock** (las filas rojas marcan problemas, como stock negativo) y el **Resumen** (ganancia, resultado del mes y los totales pendientes de cobrar y de pagar). Las ventas/compras fiadas pendientes quedan en rojo en sus hojas.

---

## 5. Cosas para tener en cuenta

- **Colores:** amarillo = lo cargás vos; gris = se calcula solo (no tocar); fila roja = revisá esa fila (mirá la columna "Aviso").
- **Se recalcula solo:** cada vez que completás una fila, el sistema actualiza stock y ganancias en 1–3 segundos. Si cargás muchas ventas de golpe, podés cargarlas todas y usar el menú **TopDrinks → Recalcular todo** una sola vez al final.
- **Me equivoqué:** corregí o borrá la fila y listo (el sistema rehace todo). Si no se actualiza, usá **TopDrinks → Recalcular todo**.
- **Devolución de un cliente:** cargá la venta con **cantidad negativa** (ej. -1).
- **Stock inicial:** la mercadería que ya tenías se carga en Compras con medio de pago **Stock inicial** (no descuenta plata).
