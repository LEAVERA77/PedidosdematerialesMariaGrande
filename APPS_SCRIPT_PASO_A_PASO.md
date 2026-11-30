# Apps Script v2 — pasos exactos (copiar y pegar)

> **El `Code.gs` que pegaste era el de la versión 1.** Le faltan los mails, el legajo
> 11123 como encargado, la entrega por línea con causa y el remito. El correcto es el que
> está en `apps-script/Code.gs` de este proyecto (567 líneas, `version: '2.0'`).

---

## 1. Abrir el proyecto

1. Entrá a **https://script.google.com**
2. Abrí tu proyecto existente (el del Pedido de Materiales) o **Nuevo proyecto**.
3. En el panel izquierdo, sobre **Código.gs** (o `Code.gs`) → **seleccionar todo** (Ctrl+A) y **borrar**.

## 2. Pegar el archivo nuevo

Abrí `apps-script/Code.gs` del proyecto, **copiá todo** y pegalo en el editor.

Al principio vas a ver estas tres líneas. Completalas:

```js
const GH_OWNER = 'LEAVERA77';
const GH_REPO = 'PedidosdematerialesMariaGrande';
const GH_TOKEN = '';          // ← pegar el token (empieza con github_pat_)
const SPREADSHEET_ID = '';    // ← opcional: ID de la planilla de respaldo
```

### Cómo obtener el TOKEN

GitHub → foto → **Settings** → **Developer settings** → **Personal access tokens** →
**Fine-grained tokens** → **Generate new token**

- *Repository access*: **Only select repositories** → `PedidosdematerialesMariaGrande`
- *Permissions* → **Repository permissions** → **Contents: Read and write**
- **Generate token** y copiar (`github_pat_...`)

> El token que me pasaste está rechazado (`401 Bad credentials`): hay que generar uno nuevo.
> Dura como máximo 1 año; anotalo o renovalo cuando venza.

### Cómo obtener el SPREADSHEET_ID (opcional pero recomendado)

1. Creá una planilla nueva en **https://sheets.new** y llamala `Pedidos MG · respaldo`.
2. Mirá la URL: `https://docs.google.com/spreadsheets/d/`**`1AbC...XyZ`**`/edit`
3. Ese texto entre `/d/` y `/edit` es el `SPREADSHEET_ID`: pegalo.

Con eso el script guarda un respaldo de cada pedido en Google Sheets **y** expone los planes
oficiales en `?planes=1`. Si lo dejás vacío, igual funciona (solo no hay respaldo).

## 3. Guardar y autorizar

1. **Ctrl+S** para guardar.
2. Arriba, en el selector de funciones, elegí **`doGet`** y tocá **Ejecutar**.
3. Google va a pedir permisos:
   * **Revisar permisos** → elegir tu cuenta → **Avanzado** → **Ir a <proyecto> (no seguro)**
     → **Permitir**.
   * Tiene que autorizar sobre todo **"Enviar correo electrónico en tu nombre"** (`MailApp`).
     Sin eso los avisos a EECKERT, LMATEO, FMAIER y LVERA no salen.
4. En **Registro de ejecución** tiene que aparecer el JSON con `ok: true` y `version: '2.0'`.

## 4. Implementar (publicar la URL)

**Implementar** → **Administrar implementaciones**

- Si **ya existe** una implementación: **✏️ lápiz** → *Versión*: **Nueva versión** →
  **Implementar**. La URL `/exec` **no cambia**.
- Si **no existe**: **Implementar** → **Nueva implementación** → tipo **Aplicación web**
  → *Ejecutar como*: **Yo** · *Quién tiene acceso*: **Cualquier persona** → **Implementar**.

Copiá la URL que termina en **`/exec`**.

## 5. Probar el backend desde el navegador

Pegá en una pestaña nueva:

```
https://script.google.com/macros/s/TU_ID/exec
```

Tiene que responder algo así:

```json
{"ok":true,"servicio":"ENERSA Pedido de Materiales - Almacén María Grande","version":"2.0",
 "configurado":true,"encargado_suministro":"11123",
 "destinatarios":"EECKERT@ENERSA.COM.AR, LMATEO@ENERSA.COM.AR, FMAIER@ENERSA.COM.AR, LVERA@ENERSA.COM.AR",
 "repo":"LEAVERA77/PedidosdematerialesMariaGrande"}
```

**Si `configurado` dice `false`**, el `GH_TOKEN` quedó vacío o mal pegado.

Y para ver los planes (si cargaste el SPREADSHEET_ID):

```
https://script.google.com/macros/s/TU_ID/exec?planes=1
```

## 6. Pegar la URL en la app

En `index.html` (y en `src/app.js` para no perderlo al recompilar):

```js
URL_APPS_SCRIPT: '',
```

por:

```js
URL_APPS_SCRIPT: 'https://script.google.com/macros/s/TU_ID/exec',
```

```powershell
python scripts/build.py
git add index.html src/app.js
git commit -m "Configurar URL del backend Apps Script"
git push
```

## 7. Qué cambió en el v2 (para que lo verifiques)

| Antes (v1) | Ahora (v2) |
|---|---|
| solo admin entregaba | **Encargado 11123** despacha + admins |
| entregaba todo de una | **entrega por línea** con **causa** obligatoria |
| sin mails | **MailApp** a los 4 destinatarios al pedido y a la entrega |
| sin remito | remito `R-...` con entregado / pendiente / causa |
| `USO / DESTINO` libre | **cuenta + centro de costo + uso** con imputación `1-E-...` |
| respaldo con 14 columnas | respaldo con **18 columnas** (y Detalle con 12) |

Buscá en el editor: `ENCARGADO_LEGAJOS`, `MailApp.sendEmail`, `enviarMailEntrega_`,
`version: '2.0'`. Si no aparecen, el archivo pegado no es el correcto.

---

## Si algo falla

| Síntoma | Causa / solución |
|---|---|
| `configurado: false` | `GH_TOKEN` vacío o con espacios. |
| `"GitHub respondió 401"` en el log | Token vencido o sin *Contents: Read and write*. |
| `"GitHub respondió 404"` | `GH_OWNER` / `GH_REPO` mal escritos. |
| No llegan los mails | Falta autorizar el permiso de Gmail (paso 3.3) o están en spam. |
| `metodo_no_soportado` en login | `SPREADSHEET_ID` vacío: la app usa el login local, es normal. |
| Cambié el código y no pasa nada | **Implementar → Administrar implementaciones → Nueva versión**. |
