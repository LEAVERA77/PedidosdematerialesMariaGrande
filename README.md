# Pedido de Materiales · Almacén ENERSA María Grande

Aplicación web (HTML estático, GitHub Pages) para que los empleados **pidan materiales
matriculados** al Almacén María Grande, con **backend propio en Google Apps Script** y
registro de pedidos en `Pedidos_Maria_Grande.xlsx`.

Es la hermana de [MaterialesNoMatriculados](https://github.com/LEAVERA77/MaterialesNoMatriculados):
**mismo ingreso** (legajo + PIN autogestionado), **mismos criterios de búsqueda** y **mismas
unidades de medida**. Cada material tiene **matrícula**, y la matrícula se inserta sola cuando
el usuario elige el material mientras busca por nombre.

**Novedades de la versión 2**

* Cada pedido lleva **cuenta contable, centro de costo, uso y observaciones obligatorias**, y
  la app arma la **imputación** `1-E-cuenta-centro-uso-código de obra` con los **planes
  oficiales de ENERSA** (815 cuentas, 197 centros de costo, 402 usos y 158 ubicaciones).
* **Sin límite** de ítems por pedido.
* **ENCARGADO DE SUMINISTRO: ECKERT, ENZO EMANUEL (Leg. 11123)** — despacha cada pedido
  registrando **cuánto entrega por línea** y la **causa** de lo que falta.
* **Mails automáticos** al recibir el pedido y al registrar la entrega (4 destinatarios).
* **Remito imprimible** con lo entregado, lo pendiente y la causa de cada faltante.

---

## Aprobación del pedido: el solicitante SIEMPRE recibe el aviso

Cuando el almacenista aprueba un pedido (`pedido_entregar`), el mail con el
detalle va **al solicitante y al almacenista**. El solicitante va primero.

### El problema que hubo

El pedido `P-20261201-053909-2508` de **MAIER, FERNANDO (12684)** se aprobó pero
el aviso salió **sólo a `EECKERT@ENERSA.COM.AR`**. La causa no era la política
de mails (esa estaba bien): la pantalla de despacho mandaba `legajo_pedido`
**vacío**, así que el servidor no sabía a quién avisar.

Además el mail de entrega viajaba con **obra e imputación en blanco**, porque
esos datos tampoco se enviaban desde la pantalla de despacho.

### Tres defensas, para que no vuelva a pasar

1. **Índice de pedidos.** Al crear cada pedido, el script anota
   `pedido_<nro> = <legajo>|<nombre>` en las propiedades del script. Es el único
   almacén que funciona siempre: la planilla de respaldo (`SPREADSHEET_ID`) es
   opcional y con el sistema andando en GitHub Actions está vacía.
2. **Recuperación.** Si el payload llega sin legajo, `buscarSolicitante_()` lo
   saca del índice (y si no está, de la planilla).
3. **Freno en la app.** Sin legajo del solicitante **no se aprueba**: sale el
   mensaje *"no se puede aprobar sin poder avisarle por mail"*.

Además `completarDatosEntrega_()` rellena obra, imputación y nombre del
solicitante antes de armar el mail, y la respuesta del servidor devuelve
`mail.para` y `solicitante.avisado` para que la pantalla muestre a quién le llegó.

### Cómo verificarlo sin despachar nada

```
…/exec?mailtest=12684
```

Devuelve `destinatarios` (el aviso de pedido nuevo) y `destinatarios_entrega`
(la aprobación). Con Maier tiene que verse:

```json
"destinatarios": ["EECKERT@ENERSA.COM.AR"],
"destinatarios_entrega": ["FMAIER@ENERSA.COM.AR", "EECKERT@ENERSA.COM.AR"],
"el_solicitante_recibe_entrega": true
```

⚠ El índice se llena **desde que se publique esta versión**. Los pedidos
cargados antes se resuelven por la planilla; si no hay planilla, la app pide el
legajo en lugar de aprobar a ciegas.

## Quién ve los pedidos

| Rol | Legajos | Ve | Puede operar |
|---|---|---|---|
| **Administrador** | 12684 · 16088 · 10246 | todos | sí: entregar, anular, PIN |
| **Encargado de suministro** | 11123 | todos | sí: despachar |
| **Consulta** | **10486** GRIMALDI · **13871** ESTEBENET · **13870** GIMENEZ | **todos, de cualquier usuario** | **no** |
| Empleado | el resto | sólo los propios | sólo borrar los suyos pendientes |

Los de **consulta** ven el nombre de quien pidió cada uno, su estado
(PENDIENTE / ENTREGADO / ANULADO), el detalle y pueden sacar el remito de lo
entregado. **No** ven los botones de entregar, anular, despachar ni borrar, y
el servidor tampoco los dejaría.

Para darle el permiso a otro legajo: agregarlo en `CONSULTA_PEDIDOS` de
`src/app.js` y en `SUPERVISOR_LEGAJOS` del `Code.gs`.

## Tipo de pedido: cuatro radio buttons

Al empezar el pedido se elige el **tipo**. La mitad de la imputación se
completa sola y queda **bloqueada**; lo que dice *libre* lo elige quien carga.

| Tipo | Cuenta | C. de costo | Uso | Obra |
|---|---|---|---|---|
| **Mantenimiento** | `5120100` | `0642` | libre | `00000000` |
| **Obras** | `1555111` | `0642` | libre | libre |
| **Cruces de calle** | `1555111` | `0642` | `3401` | libre |
| **Conexiones Nuevas** | `1555111` | `0643` | `5000` | libre |

**La localización es 1551 en los cuatro casos** (ver más abajo: no depende del tipo).

- La tabla está en `src/app.js`: `const TIPOS_PEDIDO = {…}`. Cambiar un valor es
  tocar esa tabla.
- Los campos bloqueados se ven con candado y no se pueden escribir ni elegir.
  `valorCombo()` devuelve el valor de la tabla, no lo que haya en pantalla:
  aunque se habilite el campo con F12, el pedido sale con el código correcto.
- Al cambiar de tipo, lo que estaba fijo se **libera** y lo que estaba libre se
  **vacía**, para no arrastrar datos del tipo anterior.
- `limpiarFormulario()` (lo que corre al terminar de cargar un pedido) respeta
  lo que impone el tipo.
- Todos los códigos usados existen en los planes oficiales (cuentas, centros de
  costo y usos); está comprobado en `pruebas/tipopedido.test.js`.

## Localización fija: siempre 1551

El campo **Localización** no se elige: está fijo en **1551 · Area María Grande**
y bloqueado. Así ningún pedido puede salir con otra localización en la
imputación.

- La constante está en `src/app.js`: `const LOCALIZACION_FIJA = '1551';`
- Para volver a elegirla entre las cuatro del plan: `LOCALIZACION_FIJA = null`.
- `limpiarFormulario()` (lo que corre al terminar de cargar un pedido) la
  saltea y la vuelve a fijar en vez de vaciarla.
- `valorCombo('ubicacion')` devuelve la constante, no lo que haya en pantalla:
  aunque alguien habilite el campo desde las herramientas del navegador, el
  pedido sale con 1551.

## Borrar pedidos del registro (sin mails)

```powershell
# ver qué borraría, sin tocar nada
python scripts\borrar_pedidos.py --legajo 10246

# borrar de verdad
python scripts\borrar_pedidos.py --legajo 10246 --estados PENDIENTE ANULADO --aplicar
```

- **No envía ningún mail** y no pasa por el Apps Script: escribe directo el Excel.
- **No borra la bitácora.** Deja una entrada `BORRADO` por pedido y una `LIMPIEZA`
  con el resumen. Un pedido puede dejar de existir, pero no el hecho de que existió.
- Saca una copia `<registro>_antes_de_borrar.xlsx` antes de tocar nada.
- **No borra pedidos con entregas** (ENTREGADO o parcial), salvo `--forzar`.
- Sin `--aplicar` sólo simula.
- Lee las columnas por encabezado, no por posición.

## Impresión

Todo se imprime en **A4 vertical**, con las **observaciones siempre visibles**.

| Documento | Hoja | Escala | Copias | Observaciones |
|---|---|---|---|---|
| Comprobante del pedido (al presionar *Enviar pedido*) | A4 vertical | normal | 1 | ✅ |
| Remito de entrega (*Imprimir remito*) | A4 vertical | **99 %** | **ORIGINAL y DUPLICADO** | ✅ del pedido **y** del despacho |
| Listado de pedidos / Mis pedidos | A4 apaisado | normal | 1 | ✅ columna propia |

### El remito va por duplicado

Al presionar **Imprimir remito** salen **dos hojas A4 verticales**:

1. **ORIGINAL** — para el almacén
2. **DUPLICADO** — para quien recibe el material

Cada hoja lleva su sello arriba a la derecha y la leyenda `ORIGINAL Y DUPLICADO`
debajo del encabezado. La escala es **99 %**: ese 1 % de aire evita que el pie
con las firmas se corra a una segunda hoja. La última copia no lleva salto de
página, así no queda una hoja en blanco al final.

**Antes** el comprobante heredaba el `max-width: 470px` de la pantalla (quedaba
una tira angosta en el medio de la hoja) y las observaciones iban en una línea
`Rótulo … valor`, apretadas contra el margen derecho: un texto largo se
recortaba o directamente no entraba.

**Ahora:**

- los datos van en una grilla de dos columnas y la imputación en una fila completa
- las observaciones van en un **recuadro propio**, con `white-space: pre-wrap`
  (respeta los saltos de línea), sin `max-height` ni `overflow`
- el recuadro lleva `break-inside: avoid`: si no entra en la página, pasa
  entero a la siguiente en vez de partirse
- el listado suma la columna **Observaciones** (15 columnas, anchos que suman
  100 % exacto)
- la orientación se declara al abrir el documento, no al imprimir: no queda
  colgada la hoja apaisada de una impresión anterior


## A quién le llegan los mails

| Movimiento | Destinatarios |
|---|---|
| **Pedido nuevo** | **solo el almacenista** (EECKERT · Leg. 11123) |
| Entrega / remito | solicitante del pedido + almacenista |
| Anulación | solicitante + almacenista + administradores |

Un pedido nuevo genera **un único correo, del solicitante al almacén**. No se
copia a los administradores, ni al resto de la lista, ni al propio solicitante.

Antes de este cambio cada pedido salía a **7 casillas** y también llegaba a
quien lo cargaba, así que un pedido generaba correos para gente que no tenía
nada que despachar.

> Si mañana el almacén lo atiende otra persona, se cambia **una sola línea**
> en `Code.gs`: el arreglo `CASILLAS_ALMACEN`.


## Buscador de pedidos

El buscador del panel del almacén (y el de *Mis pedidos*) busca **por palabras,
en cualquier orden**, no por la frase exacta.

Antes se comparaba la frase entera como subcadena, así que **"vera 10246" no
encontraba nada**: entre el nombre y el legajo hay otros datos (número de
pedido, fecha, obra…). Ahora alcanza con que aparezcan todas las palabras.

| Escribís | Encuentra |
|---|---|
| `vera` | todos los de VERA |
| `10246` | por legajo |
| `vera 10246` | lo mismo, en cualquier orden |
| `2696` | por número de pedido |
| `abrazadera 0329` | material + prefijo de matrícula |
| `empresas constructoras` | por el **nombre** de la cuenta |

También indexa los **nombres** de los planes (cuenta, centro de costo,
localización, uso) además de los códigos, y ahora incluye la **localización**,
que antes no se buscaba. Con una búsqueda escrita, los filtros de fecha y
estado dejan de esconder resultados.


## Borrar pedidos pendientes

El **solicitante puede borrar los pedidos que cargó él**, mientras sigan
**PENDIENTES**. En *Mis pedidos* cada pedido pendiente tiene el botón
**Borrar pedido**; al confirmar se pide un motivo (opcional).

Reglas:

| Quién | Qué puede borrar |
|---|---|
| El creador | **su** pedido, solo si está **PENDIENTE** |
| Administradores (10246, 12684, 16088) | cualquier pedido pendiente |
| Encargado de suministro (11123) y el resto | nada |

- El pedido **no desaparece del registro**: queda **ANULADO** para la
  trazabilidad del almacén (quién lo borró y cuándo quedan en la bitácora).
- Un pedido **ya entregado** no se puede borrar, ni siquiera por su creador.
- El motivo que escribe el solicitante queda en `OBSERVACIONES`.
- El servidor valida las tres cosas (dueño, estado y permiso): no alcanza con
  ocultar el botón en la pantalla.


## Novedades de la versión 3

### Corrección: lectura del registro por nombre de columna
El registro tiene **19 columnas** desde que la imputación pasó a 5 bloques
(se agregó `LOCALIZACIÓN`). La app leía el Excel **por posición**, así que todo
quedaba corrido un lugar: `ESTADO` caía sobre `OBSERVACIONES` y ningún pedido
figuraba como PENDIENTE (por eso no aparecían los botones de despacho ni de
borrado). Ahora las columnas se buscan por su **encabezado**, así agregar
columnas en el futuro no rompe nada.

### Búsqueda de materiales por matrícula parcial
Escribiendo los primeros dígitos aparecen todos los materiales del grupo.
`0329` lista los 58 que empiezan así; `329` (sin el cero) los encuentra igual.
Con un prefijo único (`0151130647`) el material se completa solo; si hay varios,
la lista avisa **cuántos coinciden en total** y obliga a elegir.

### Impresión dentro de los márgenes
El listado de pedidos tiene 14 columnas y se imprimía en A4 vertical, donde no
entraba. Ahora:

- el **listado** sale en **A4 apaisado** (277 mm útiles, 14 columnas con ancho fijo)
- el **ticket y el remito** salen en **A4 vertical**
- la tabla usa `table-layout: fixed` con anchos que suman 100 %, y el texto
  largo se corta con `overflow-wrap: anywhere`: nada se va del margen
- la cabecera de la tabla se repite en cada hoja

### Imputaciones con nombre a la vista
Cada listbox (cuenta, centro de costo, uso, localización) muestra
`código — nombre`. Al elegir, el campo queda con el nombre completo y debajo
aparece una etiqueta verde con lo seleccionado. El recuadro de la imputación
agrega un desglose: cada bloque con su código y su nombre.

### Mail con la tabla de materiales
Los tres mails (pedido, entrega, anulación) llevan una **tabla HTML incrustada**
con estilos en línea, así se ve igual en Outlook, Gmail y el celular.

| N° | Matrícula | Descripción | UM | Cantidad |
|----|-----------|-------------|----|----------|
| 1  | 03290501023 | Abrazadera Ø 160 mm. para poste | Pieza | 2 |

La **matrícula va en su propia celda**, así el almacenista selecciona la columna
entera y la copia a Excel. El texto plano de respaldo usa tabulaciones y también
se pega en planilla.

### Paleta e interfaz
- Colores nuevos: **petróleo y cobre** (verde azulado profundo + ámbar tostado),
  sin el azul/violeta de las plantillas anteriores.
- Tipografía del sistema (sin descargar fuentes de Google).
- **Android**: botones de 44 px, teclado decimal en cantidades, `font-size: 16px`
  en los campos (evita el zoom automático), acciones fijas al pie al alcance del
  pulgar, tablas anchas con desplazamiento propio.


## 1. Cómo funciona

```
Empleado abre la página
        │
        ▼
[ Identificación ]  legajo + PIN  ──►  primer ingreso: crea su PIN (4-8 dígitos)
        │ válido
        ▼
Formulario: fecha · CÓDIGO DE OBRA (8 alfanuméricos) · cuenta · centro de costo
        │    · uso · observaciones · materiales (sin límite)
        │                 ▲
        │                 └── el buscador indexa 2.264 materiales por nombre,
        │                     palabra, matrícula y tolera errores de tipeo
        ▼
POST al Google Apps Script  ──►  MAIL "NUEVO PEDIDO" a los 4 destinatarios
        │                     └►  repository_dispatch  ──►  GitHub Action
        │                                                        │
        │                                                        ▼
        │                        Pedidos_Maria_Grande.xlsx (Pedidos + Detalle + Bitacora)
        ▼
ENCARGADO DE SUMINISTRO (Leg. 11123) abre "Despacho"
        │  escribe entregado por línea + causa de lo que falta
        ▼
POST al Google Apps Script  ──►  MAIL "ENTREGA PEDIDO · Remito R-…"
                            └►  GitHub Action: Pedido PARCIAL/ENTREGADO + Detalle
        ▼
REMITO imprimible (entregado · pendiente · causa) + firmas
```

* **Sin identificarse no se puede operar**: el botón *Enviar pedido* y los campos arrancan bloqueados.
* La sesión dura **12 horas** y se guarda por pestaña. *Cambiar* cierra la sesión.
* Cada pedido queda con **legajo, nombre, código de obra, uso/destino, ítems con matrícula y
  UM, número de pedido, estado, dispositivo y huella SHA-256**.
* **Mis pedidos**: cada empleado ve y filtra sus propios pedidos.
* **Despacho** (encargado de suministro y administradores): pedidos pendientes, con la
  entrega por línea, la causa de cada faltante y el remito.
* **Pedidos del almacén** (solo administradores): todos los pedidos, con filtros por estado,
  fecha, legajo, obra, cuenta, uso o material; permite **anular**, **reimprimir remitos**,
  exportar a Excel e imprimir.

---

## 2. El buscador de materiales (indización)

La app arma un **índice** en memoria con el maestro de matrículas y lo refresca en segundo
plano desde el repositorio. La lista de respaldo (2.264 materiales) está embebida en
`index.html`, así que **el buscador funciona incluso sin red**; cuando puede leer el Excel,
pasa a mostrar el índice oficial y lo cachea en el equipo.

### Criterios (los mismos de Materiales No Matriculados, más matrícula)

| Lo que se escribe | Qué encuentra |
|---|---|
| `aceite para trans` | **Aceite para transformador** · `01511306473` · Litro |
| `granulos` (sin tilde) | **Gránulos absorbentes de líquidos** |
| `union` | **Unión**, **Manguito unión**, **Conjunto de Unión**… |
| `trasnformador` (error) | **Transformador** (tolerancia de edición) |
| `0153101` (parte de la matrícula) | Todos los materiales con esa matrícula |
| `01511306473` (completa) | Ese material, primero en la lista |
| `medidor monofasico caja` (varias palabras, cualquier orden) | Materiales que contienen todas |

Cada sugerencia muestra **matrícula + descripción + UM**; al elegirla se completan solas la
matrícula y la unidad de medida. Nunca se muestran cantidades ni stock: esta app **no maneja
stock**, solo registra pedidos.

### Unidades de medida

Se toman del maestro, sin inventar equivalencias: **Pieza, Metro, Juego, Caja, Kilogramo,
Block, Rollo, Resma, Litro, Kilometro** (las 10 UM que usa el maestro).

### Cantidad de ítems

**Sin límite de materiales por pedido**, mínimo 1. Si el mismo material se carga dos veces,
el servidor lo suma en una sola línea de la hoja `Detalle`.

El contador de la pantalla muestra `N ítem(s) · sin límite`.

---

## 3. El Código de Obra

* Campo obligatorio, **8 caracteres alfanuméricos** (letras y números).
* Se normaliza solo: `ob-26 a1b2` → `OB26A1B2` (mayúsculas, sin separadores).
* Mientras se escribe, un aviso indica si está completo y válido.
* Ejemplos válidos: `26P02M01`, `26P03M01`, `00000000` (mantenimiento).
* El servidor lo vuelve a validar: un código que no tenga exactamente 8 alfanuméricos
  **rechaza el pedido completo** (no se escribe nada en el Excel).

---

## 4. Dónde queda registrado

### Hoja `Pedidos` (una fila por pedido)

`N° PEDIDO · FECHA · LEGAJO · EMPLEADO · CÓDIGO DE OBRA · CUENTA · CENTRO DE COSTO · USO ·
IMPUTACIÓN · OBSERVACIONES · ESTADO · ÍTEMS · CANTIDAD PEDIDA · CANTIDAD ENTREGADA ·
FECHA ENTREGA · ENTREGADO POR · DISPOSITIVO · HUELLA`

* `ESTADO`: **PENDIENTE** al enviar → **PARCIAL** (se entregó una parte) → **ENTREGADO**;
  **ANULADO** solo por un administrador.
* `IMPUTACIÓN` se guarda armada por el servidor: `1-E-<cuenta>-<centro de costo>-<uso>-<obra>`.
* `OBSERVACIONES` guarda las del solicitante y, al despachar, agrega `| Despacho: ...`.
* El número de pedido lo genera la app: `P-AAAAMMDD-HHMMSS-XXXX`.
* El **remito** del pedido es `R-` + el número de pedido sin la `P-`
  (ej.: pedido `P-20261130-101500-1234` → remito `R-20261130-101500-1234`).

### Hoja `Detalle` (una fila por material)

`N° PEDIDO · FECHA · LEGAJO · CÓDIGO DE OBRA · MATRÍCULA · DESCRIPCIÓN · UM · CANTIDAD ·
CANTIDAD ENTREGADA · PENDIENTE · CAUSA · ESTADO`

* `CANTIDAD` es lo pedido; `CANTIDAD ENTREGADA` y `PENDIENTE` los calcula el servidor en cada
  despacho (se pueden hacer **entregas parciales** sucesivas).
* `CAUSA` es obligatoria cuando una línea queda pendiente (mínimo 3 caracteres).
* La descripción y la UM se toman **del maestro del repositorio** (el servidor no confía en lo
  que manda el navegador) y la matrícula se valida contra ese maestro.

### Hoja `Empleados`

`LEGAJO · APELLIDO Y NOMBRE · PIN · ACTIVO · PIN ACTUALIZADO · NOTAS · ALTA`

* Viene con los **25 legajos** y la columna PIN **vacía**: cada empleado crea su PIN en el
  primer ingreso (se guarda como `SAL$HASH SHA-256`, nunca en texto).
* `ACTIVO = NO` bloquea el legajo.
* Agregá empleados escribiendo en esta hoja: la app los suma sin tocar el código.
* Un administrador puede **restablecer** un PIN desde la app (deja la celda vacía para que la
  persona cree uno nuevo).

### Hoja `Bitacora`

Auditoría de todo: `PEDIDO`, `ENTREGA`, `ANULADO`, `PIN_ALTA`, `PIN_RESET`, con fecha,
legajo, empleado, detalle y dispositivo.


---

## 4 bis. Imputación contable: planes oficiales de ENERSA

La imputación sale de los **cuatro planes oficiales** que están en la raíz del repositorio.
No hay listas escritas a mano:

| Archivo | Qué aporta | Registros |
|---|---|---|
| `Plan_de_Cuentas.xlsx` | **Cuenta** (7 dígitos) | 815 |
| `Plan de Centros de Costos.xlsx` | **Centro de costo** (4 dígitos) | 197 |
| `Plan_de_Usos.xls` | **Uso** (4 dígitos) | 402 (395 activos) |
| `Plan de Ubicaciones Geograficas.xls` | **Localización** (4 dígitos, obligatoria) | 158 |

El formato es de **cinco bloques**:

```
1-E-<Cuenta (7)>-<Centro de costo (4)>-<Localización (4)>-<Uso (4-5)>-<Código de obra (8)>
1-E-0000000-0000-0000-0000-00000000
ej.: 1-E-1555111-0642-3320-3401-26P01M01
```

### Cómo se cargan

```
Plan_de_Cuentas.xlsx ─┐
Centros de Costos ────┤  scripts/generar_catalogos.py   ┌─► src/catalogos.js ─► index.html
Plan_de_Usos.xls ─────┤  (una sola vez, en el build)    │     (planes embebidos)
Ubicaciones ──────────┘                                  └─► se leen también en la Action
```

* Generar/regenerar (cada vez que cambie un plan):

```powershell
python scripts/generar_catalogos.py
python scripts/build.py
```

* La app **no depende de la red** para la imputación: los 815 + 197 + 402 + 158 registros
  viajan embebidos en `index.html` (~120 KB).
* El **servidor** (GitHub Action) vuelve a leer los cuatro Excel y **rechaza** un pedido con
  una cuenta, centro de costo o uso que no exista en el plan (`cuenta_invalida`,
  `centro_costo_no_en_plan`, `uso_invalido`).

### Cómo se elige en pantalla

Con más de 800 cuentas un `<select>` no sirve: **Cuenta**, **Centro de costo**, **Uso** y
**Localización** son buscadores (los cuatro son obligatorios: los cuatro entran en la
imputación). Se escribe el código o parte del nombre (sin importar acentos ni
mayúsculas) y se elige de la lista con el mouse o con ↑ ↓ + Enter. El orden prioriza:

1. el código exacto,
2. el código que empieza igual,
3. el nombre que empieza igual,
4. el nombre que contiene las palabras escritas.

El campo se pinta en **verde** cuando el código elegido existe en el plan y en **rojo** cuando
no coincide con ninguno (y no deja enviar el pedido).

### Localización

Es la **ubicación geográfica** del plan (`3320 · S.E.T. María Grande`) y **sí forma parte de
la imputación**: es el tercer bloque. Se elige del mismo plan de 158 ubicaciones y viaja
también al mail del pedido y al remito.

La hoja **Pedidos** del registro tiene una columna **LOCALIZACIÓN** (19 columnas en total).
El script `crear_registro_inicial.py` migra solo los registros viejos de 18 columnas: agrega
la columna vacía y conserva los pedidos cargados.

### Agregar una cuenta nueva sin tocar el código

Si el plan todavía no tiene una cuenta y no querés regenerar el build, subí un
`cuentas_usos.xlsx` con las hojas **`Cuentas`**, **`Centros`** y/o **`Usos`**
(columna A el código, columna B el nombre): la app las suma a los planes oficiales.
El backend también las acepta.

> También se pueden cargar los planes desde Google Sheets: el Apps Script expone
> `GET ?planes=1` y devuelve cuentas, centros, usos y ubicaciones de las hojas
> `Cuentas`, `Centros de costo`, `Usos` y `Ubicaciones`.

---
## 4 ter. Mails automáticos

El **Apps Script** envía los mails con `MailApp` (la Action solo escribe el Excel).
En todos los casos los destinatarios son:

`EECKERT@ENERSA.COM.AR` · `LMATEO@ENERSA.COM.AR` · `FMAIER@ENERSA.COM.AR` · `LVERA@ENERSA.COM.AR`

| Momento | Asunto | Contenido |
|---|---|---|
| Al enviar el pedido | `NUEVO PEDIDO P-… · <empleado> · Obra <código>` | Solicitante, fecha, obra, cuenta, centro de costo, uso, **imputación**, observaciones y detalle con cantidades. |
| Al registrar la entrega | `ENTREGA PEDIDO P-… · Remito R-…` | Quién despachó, observaciones del despacho y, por línea: pedido / entregado / pendiente / **causa**. |
| Al anular | `PEDIDO ANULADO P-…` | Quién anuló y el motivo. |

**A quién le llega cada mail** (`apps-script/Code.gs`):

1. **Siempre** a las `CASILLAS_FIJAS` — los tres administradores, el encargado de
   suministro y los responsables del almacén:

   | Casilla | Quién | Legajo |
   |---|---|---|
   | `LVERA@ENERSA.COM.AR` | VERA, LEANDRO FEDERICO (admin) | 10246 |
   | `FMAIER@ENERSA.COM.AR` | MAIER, FERNANDO (admin) | 12684 |
   | `LMATEO@ENERSA.COM.AR` | MATEO, LUCAS JUAN MARCOS (admin) | 16088 |
   | `EECKERT@ENERSA.COM.AR` | ECKERT, ENZO EMANUEL (encargado de suministro) | 11123 |
   | `GGRIMALDI@ENERSA.COM.AR` | GRIMALDI, GABRIEL | 10486 |
   | `RGIMENEZ@ENERSA.COM.AR` | GIMENEZ, ROSENDO EMANUEL | 13870 |
   | `JESTEBEN@ENERSA.COM.AR` | ESTEBENET, JONATHAN | 13871 |

2. **Además, al que hizo el pedido**, según su legajo, con la tabla `MAILS_POR_LEGAJO`
   del `Code.gs`. El mail de la **entrega** y el de la **anulación** también le llegan
   al solicitante (la app manda `legajo_pedido`).

Las casillas repetidas se descartan solas. Si un legajo no tiene mail cargado, igual
salen los seis destinatarios fijos.

Para **cambiar o agregar una casilla** se edita solo esta línea del `Code.gs` y se
vuelve a implementar:

```js
'10486': 'GGRIMALDI@ENERSA.COM.AR',   // GRIMALDI, GABRIEL
'13871': 'JESTEBEN@ENERSA.COM.AR'     // ESTEBENET, JONATHAN
```

Para verificar qué quedó cargado, en el navegador:

```
https://script.google.com/macros/s/TU_ID/exec
```

Devuelve `destinatarios_fijos`, `destinatarios_admin` y `mails_por_legajo`.

* La primera vez hay que **autorizar** el permiso de Gmail al implementar el Apps Script.
* Cuota de Google: ~100 mails por cuenta y por día (alcanza de sobra para el almacén).
* Si el mail falla, el pedido **igual queda registrado** (el error va al log del Apps Script).

---

## 5. Instalación (3 pasos)

> **Atajo:** `PUBLICAR_V2.md` tiene la guía de PowerShell para publicar esta versión
> (copiar, pruebas, commit, push y prueba final) y `APPS_SCRIPT_PASO_A_PASO.md` el paso a paso
> del backend (token, permisos de Gmail, implementar y probar).

### Paso 1 — Archivos en el repositorio

Subir a la rama `main` (ver `SUBIR_A_GITHUB.md` para PowerShell):

```
index.html                                  App completa (generado; no editar a mano)
Pedidos_Maria_Grande.xlsx                   Registro: Empleados · Pedidos · Detalle · Bitacora
Maestro de matrículas ENERSA.xlsx           Maestro de matrículas (fuente del índice)
Plan_de_Cuentas.xlsx                        Plan oficial de cuentas
Plan de Centros de Costos.xlsx              Plan oficial de centros de costo
Plan_de_Usos.xls                            Plan oficial de usos
Plan de Ubicaciones Geograficas.xls         Plan oficial de ubicaciones
scripts/generar_catalogos.py                Convierte los planes en src/catalogos.js
scripts/procesar_pedido.py                  Lógica de la GitHub Action
scripts/crear_registro_inicial.py           Crea el registro si no existe
scripts/actualizar_maestro.py               (opcional) Rehace el respaldo embebido + rebuild
apps-script/Code.gs                         Backend de Google Apps Script
.github/workflows/actualizar_pedidos.yml    Action que escribe los pedidos
.github/workflows/deploy.yml                Action que publica el sitio
src/ · pruebas/ · README.md                 Código fuente, pruebas y documentación
```

> El `.xls` original del maestro se puede dejar en el repo: la app y la Action aceptan
> `.xlsx` o `.xls`. Si cambiás el maestro, regenerá el respaldo:
> `python scripts/actualizar_maestro.py`.

### Paso 2 — Google Apps Script

1. En [script.google.com](https://script.google.com) creá un proyecto nuevo (o reutilizá el de
   Materiales No Matriculados creando otro proyecto aparte, para no mezclar).
2. Pegá `apps-script/Code.gs` y completá las 4 constantes:

```js
const GH_OWNER = 'LEAVERA77';
const GH_REPO  = 'PedidosdematerialesMariaGrande';
const GH_TOKEN = '...';            // PAT fine-grained con "Contents: Read and write" en ESTE repo
const SPREADSHEET_ID = '...';      // opcional: planilla de Google para login y respaldo
```

3. **Implementar → Nueva implementación → Aplicación web**:
   * Ejecutar como: **Yo**
   * Quién tiene acceso: **Cualquier persona**
4. Copiá la URL que termina en `/exec`.

### Paso 3 — Pegar la URL en la app y verificar

**Opción A (recomendada, sin tocar código):** abrí la app → botón **Ayuda** →
**Conexión con el almacén** → pegá la URL `/exec` → **Guardar**. Queda guardada en ese
navegador y el aviso pasa a verde. Sirve para instalarla rápido en cada PC del almacén.

**Opción B (para todos, de una vez):** en `index.html`, dentro de `CONFIG`:

```js
URL_APPS_SCRIPT: 'https://script.google.com/macros/s/AKfy.../exec'
```

Si editás la fuente, cambiá `src/app.js` y ejecutá `python scripts/build.py`
(lo guardado con la opción A tiene prioridad sobre este valor).

> **Estado actual del despliegue:** la URL del Web App ya está configurada en
> `src/app.js` / `index.html`, `Pedidos_Maria_Grande.xlsx` está creado (19 columnas y vacío)
> y los dos workflows están activos. Falta únicamente revisar *Workflow permissions* (tabla
> de abajo) si todavía no está en *Read and write*.

Verificaciones en GitHub:

| Dónde | Qué |
|---|---|
| **Settings → Actions → General → Workflow permissions** | *Read and write permissions* (la Action necesita commitear el Excel) |
| **Settings → Pages → Source** | **GitHub Actions** |
| **Actions → Actualizar Pedidos → Run workflow** | Sirve para probar sin escribir datos |

Y probar la app: identificarse con un legajo, cargar un pedido y, en 1-2 minutos, verlo en
**Mis pedidos**.

> **Ojo con la caché:** después de un pedido, el Excel tarda 1-3 minutos en reflejarse
> (GitHub Actions + CDN). No es un error de la app.

---

## 6. Roles y permisos

| Acción | Empleado | Encargado de suministro (**11123** Eckert) | Administrador (12684 · 16088 · 10246) |
|---|---|---|---|
| Identificarse (legajo + PIN) | ✅ | ✅ | ✅ |
| Hacer pedidos | ✅ | ✅ | ✅ |
| Ver **Mis pedidos** | ✅ | ✅ | ✅ |
| Ver **Despacho** | ❌ (no ve el botón) | ✅ | ✅ |
| Registrar entregas por línea + remito | ❌ | ✅ | ✅ |
| Ver **Pedidos del almacén** | ❌ | ❌ | ✅ |
| Anular pedidos | ❌ | ❌ | ✅ |
| Administrar PIN (restablecer) | ❌ | ❌ | ✅ (VERA no puede tocar MAIER ni MATEO) |

Los permisos se controlan en la pantalla **y en el servidor**: tanto el Apps Script
(`ENCARGADO_LEGAJOS` / `ADMIN_LEGAJOS`) como la GitHub Action
(`ENCARGADO_LEGAJOS` / `ADMIN_LEGAJOS` del script) rechazan la entrega o la anulación si el
legajo que opera no corresponde, aunque alguien arme el pedido a mano.

---

## 7. Seguridad: qué protege y qué no

* ✅ No se puede pedir sin un legajo válido y su PIN.
* ✅ Los PIN se guardan como **hash SHA-256 con sal** (nunca en texto).
* ✅ Todo pedido queda con **legajo + dispositivo + huella + fecha/hora**; el estado solo lo
  cambian administradores, con registro en la **Bitacora**.
* ✅ El servidor revalida todo (legajo activo, obra de 8, cantidades, matrículas del maestro):
  **todo o nada**, si una línea está mal no se escribe ninguna.
* ⚠️ La validación del PIN en el navegador es una **barrera de uso**, no autenticación fuerte.
  Con `USAR_VALIDACION_SERVIDOR: true` y `SPREADSHEET_ID` configurado, además se valida en Google.
* ⚠️ El repositorio es público (lo necesita GitHub Pages): el código y los nombres son visibles.
  El Excel de pedidos también. Por eso los PIN no se guardan en texto.

---

## 8. Estructura del proyecto

```
index.html                          App completa (GENERADO por scripts/build.py)
src/
  index.template.html               Plantilla HTML
  estilos.css                       Estilos (escritorio + celular + impresión)
  cuerpo.html                       Pantallas y ventanas
  nucleo.js                         Núcleo puro: normalización, índice y búsqueda
  catalogos.js                      Planes oficiales embebidos (GENERADO)
  maestro.js                        Respaldo embebido del maestro (GENERADO)
  app.js                            Lógica de la aplicación (DOM, sesión, pedidos)
Plan_de_Cuentas.xlsx                Plan oficial de cuentas (815)
Plan de Centros de Costos.xlsx      Plan oficial de centros de costo (197)
Plan_de_Usos.xls                    Plan oficial de usos (402)
Plan de Ubicaciones Geograficas.xls Plan oficial de ubicaciones (158)
cuentas_usos.xlsx                   (OPCIONAL) Amplía los planes; hojas Cuentas, Centros, Usos
scripts/
  build.py                          Ensambla index.html desde src/
  generar_catalogos.py              Convierte los 4 planes en src/catalogos.js
  procesar_pedido.py                Lógica de la GitHub Action (Excel)
  crear_registro_inicial.py         Crea Pedidos_Maria_Grande.xlsx
  generar_maestro_embebido.py       Regenera src/maestro.js desde el maestro
  actualizar_maestro.py             Convierte .xls → .xlsx, regenera respaldo y rebuild
  generar_demo.py                   Genera Pedidos_Maria_Grande.demo.xlsx de ejemplo
pruebas/
  nucleo.test.js                    Pruebas del índice y la búsqueda (Node)
  app.dom.test.js                   Pruebas de interfaz con jsdom (opcional)
  backend.test.py                   Pruebas del backend (openpyxl, Excel temporal)
apps-script/Code.gs                 Backend Google Apps Script
.github/workflows/                  actualizar_pedidos.yml · deploy.yml
```

Los archivos que dicen **GENERADO** no se editan a mano:

```powershell
python scripts/build.py        # regenera index.html
```

---

## 9. Pruebas

```powershell
node pruebas/nucleo.test.js         # 91 pruebas del índice, búsqueda y planes de imputación
python pruebas/backend.test.py      # 85 pruebas del backend (Excel temporal, no toca el real)
npm install --no-save jsdom
node pruebas/app.dom.test.js        # 47 pruebas de interfaz
```

Resultado actual: **217 pruebas en verde** (85 + 85 + 47).

---

## 10. Uso diario

### Empleado

1. Entra a la URL del sitio e ingresa **legajo + PIN** (la primera vez crea el PIN).
2. Completa **fecha** (viene con la de hoy), **Código de Obra** y elegí **Cuenta contable**,
   **Centro de costo** y **Uso** en los buscadores (escribís el código o el nombre; la
   **ubicación geográfica** es opcional). Las **observaciones** son obligatorias.
   La caja **IMPUTACIÓN** muestra en vivo `1-E-cuenta-centro-uso-obra`.
3. Busca el material por nombre o por matrícula; elige la sugerencia (se completan matrícula y UM).
4. Carga la **cantidad** y agrega todos los materiales que necesite (sin límite).
5. **Enviar pedido** → sale el **comprobante** con el número, la imputación y el detalle
   (se puede imprimir). En ese momento se avisa por mail a los 4 destinatarios.
6. En **Mis pedidos** ve el estado: PENDIENTE / PARCIAL / ENTREGADO / ANULADO.

### Encargado de suministro (Leg. 11123 — ECKERT, ENZO EMANUEL)

1. **Despacho · Encargado de suministro** lista los pedidos pendientes (buscador por pedido,
   legajo, obra o material; filtro por estado).
2. Abre un pedido y escribe, **línea por línea**, la cantidad que entrega.
   Si entrega menos de lo pedido: **causa obligatoria** (mínimo 3 caracteres).
3. Carga las **observaciones del despacho** (obligatorias) y **Registrar entrega**.
4. Se graba en el Excel, sale el mail de entrega a los 4 destinatarios y se abre el
   **remito** (`R-...`) con lo entregado, lo pendiente y la causa de cada faltante — listo
   para imprimir (firmas de quien entrega y quien recibe).
5. El pedido queda **PARCIAL** si faltó algo o **ENTREGADO** si se completó; las entregas
   siguientes suman sobre el pendiente.

### Almacén (administrador)

1. **Pedidos del almacén** muestra todo, con el resumen de pendientes/entregados y el detalle
   de cada línea (pedido / entregado / pendiente / causa).
2. Filtrar por estado, fecha (hoy / 7 días / 30 días / últimos 180 días) o buscar por legajo,
   empleado, obra, cuenta, uso, imputación o material.
3. **Remito** reimprime el remito de cualquier pedido; **Anular** pide motivo.
4. **Exportar** (Excel con las 16 + 12 columnas nuevas) e **Imprimir**.

---

## 11. Problemas frecuentes

| Síntoma | Causa y solución |
|---|---|
| «Falta conectar el almacén: abrí «Ayuda» → «Conexión con el almacén»…» | No hay URL `/exec`: usar el configurador del botón **Ayuda** (paso 3, opción A). |
| «El servidor no registró el pedido» | Ver el run de **Actualizar Pedidos** en la pestaña Actions: el log dice el motivo exacto (legajo, cuenta, uso, etc.). |
| La Action falla en *Procesar el pedido* | Revisar que *Workflow permissions* esté en **Read and write**; el Excel del pedido lo commitea la propia Action. |
| «No se pudo leer el maestro del repositorio» | El buscador usa la copia local o el respaldo embebido; verificar que el archivo del maestro esté en la raíz del repo. |
| «Failed to load resource: api.github.com … ERR_CONNECTION_RESET» | Normal en redes de empresa: la API de GitHub está bloqueada. La app ya lee primero del propio sitio y de `raw.githubusercontent.com`; el aviso no impide operar (usa el respaldo embebido de 2.264 materiales). |
| «El servidor no registró el pedido» | Revisar la Action **Actualizar Pedidos**: el log dice el motivo exacto (`codigo_obra_invalido`, `matricula_no_en_maestro`, `legajo_inactivo`, etc.). |
| El pedido no aparece en «Mis pedidos» | El Excel tarda 1-2 minutos (Action + CDN). El botón **Actualizar** vuelve a leerlo. |
| «PIN incorrecto» en otro equipo | El PIN creado sin backend configurado queda solo en ese equipo; con la URL configurada se sincroniza al Excel. |
| La Action falla con «permiso denegado» | **Settings → Actions → General → Workflow permissions** en *Read and write*. |
| «causa_obligatoria» al despachar | Cuando se entrega menos de lo pedido hay que escribir la causa en esa línea. |
| No llegan los mails | El envío lo hace el Apps Script: la primera vez Google pide autorizar el permiso de Gmail (`MailApp.sendEmail`) y la cuota diaria es de ~100 mails por cuenta. |

---

## 12. Cambios respecto de Materiales No Matriculados

* Se quitó todo el manejo de **stock** (esta app solo pide): desaparecen Retirar, Devolver,
  Ingreso de material y Stock.
* Se agregó **Código de Obra** (8 alfanuméricos, obligatorio, validado también en el servidor).
* El buscador suma la **matrícula**: se muestra en cada sugerencia, se inserta al elegir y se
  puede buscar por número.
* La búsqueda ahora es **con índice** (claves precalculadas + prioridad por coincidencia),
  con búsqueda por palabras y matrícula además de la tolerancia a errores de tipeo.
* Nuevo registro `Pedidos_Maria_Grande.xlsx` con hojas **Pedidos**, **Detalle**, **Empleados**
  y **Bitacora**.
* Nuevas pantallas **Mis pedidos** y **Pedidos del almacén** (con entrega/anulación).
* El backend (`Code.gs`) despacha las acciones nuevas y conserva el canal
  `repository_dispatch` (máximo 10 propiedades en `client_payload`).
