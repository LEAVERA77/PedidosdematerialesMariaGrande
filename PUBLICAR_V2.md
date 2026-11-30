# Publicar esta versión en GitHub (PowerShell)

Repositorio: **https://github.com/LEAVERA77/PedidosdematerialesMariaGrande**

Estado: **listo y probado** — 85 pruebas del núcleo + 85 del backend + 47 de interfaz = **217 en verde**.
`index.html` ya viene generado (481 KB) y el Excel vacío ya tiene las columnas nuevas: **no hace
falta compilar nada**.

> **Sobre el token:** probé el token que me pasaste y GitHub lo rechaza con
> `401 Bad credentials` (vencido, revocado o mal copiado), así que el push lo tenés que hacer vos.
> Si querés que quede el commit hecho por mí, generá uno nuevo y confirmámelo.

---

## 0. Clonar (si no lo tenés)

```powershell
cd C:\
mkdir Repos -Force
cd C:\Repos
git clone https://github.com/LEAVERA77/PedidosdematerialesMariaGrande.git
cd PedidosdematerialesMariaGrande
```

Si ya está clonado:

```powershell
cd C:\Repos\PedidosdematerialesMariaGrande
git pull
```

---

## 1. Copiar el proyecto encima del clon

Con la carpeta del workspace descargada (por ejemplo en `Downloads\PedidosdematerialesMariaGrande`):

```powershell
$origen  = "C:\Users\$env:USERNAME\Downloads\PedidosdematerialesMariaGrande"
$destino = "C:\Repos\PedidosdematerialesMariaGrande"

Copy-Item -Path "$origen\*" -Destination $destino -Recurse -Force
```

Controlá que estén los planes oficiales y los archivos de la v2:

```powershell
Get-ChildItem -Force
Get-ChildItem apps-script, src, scripts, pruebas, .github\workflows
```

Tiene que haber:

```
index.html                              ← ya generado (481 KB)
Pedidos_Maria_Grande.xlsx               ← registro vacío (18 + 12 columnas)
Plan_de_Cuentas.xlsx                    ← plan oficial de cuentas (815)
Plan de Centros de Costos.xlsx          ← plan oficial de centros de costo (197)
Plan_de_Usos.xls                        ← plan oficial de usos (402)
Plan de Ubicaciones Geograficas.xls     ← plan oficial de ubicaciones (158)
Maestro de matrículas ENERSA.xlsx       ← maestro del buscador
src\catalogos.js                        ← planes embebidos (generado)
apps-script\Code.gs                     ← backend con mails y legajo 11123
scripts\procesar_pedido.py              ← entrega por línea, remito y validaciones
```

---

## 2. (Opcional) Correr las pruebas

```powershell
python -m pip install openpyxl xlrd
node pruebas/nucleo.test.js
python pruebas/backend.test.py
npm install --no-save jsdom
node pruebas/app.dom.test.js
```

Esperado: `85`, `85` y `47` correctas, 0 fallidas.

> Si más adelante cambia alguno de los cuatro planes, regenerá antes de compilar:
> ```powershell
> python scripts/generar_catalogos.py
> python scripts/build.py
> ```

---

## 3. Commit y push

```powershell
git status
git add -A
git commit -m "v2: despacho, planes oficiales de imputacion y remito" -m "Imputacion 1-E-Cuenta-CentroCosto-Uso-Obra desde los planes oficiales del repositorio: 815 cuentas, 197 centros de costo, 402 usos y 158 ubicaciones. Buscadores de cuenta/centro/uso. Encargado de suministro ECKERT, ENZO EMANUEL (Leg. 11123) con entrega parcial por linea y causa obligatoria. Mails a EECKERT, LMATEO, FMAIER y LVERA. Remito imprimible R-<nro>. Pruebas: 85 nucleo + 85 backend + 47 DOM."
git push origin main
```

Si el push pide credenciales: GitHub ya no acepta contraseña. Generá un
**Personal Access Token** (Settings → Developer settings → Personal access tokens →
Fine-grained tokens) con permiso **Contents: Read and write** sobre este repositorio,
y pegalo cuando pida la contraseña:

```powershell
# alternativa: guardar el token en el credential manager
git config --global credential.helper manager
```

Si el remoto tiene commits nuevos:

```powershell
git pull --rebase origin main
git push origin main
```

---

## 4. Configuración en GitHub (una sola vez)

| Dónde | Qué marcar |
|---|---|
| **Settings → Actions → General → Workflow permissions** | **Read and write permissions** |
| **Settings → Pages → Source** | **GitHub Actions** |

Después del push, en **Actions**:

1. **Deploy to GitHub Pages** → verde. El sitio queda en
   `https://leavera77.github.io/PedidosdematerialesMariaGrande/`
2. **Actualizar Pedidos → Run workflow** → comprueba que la Action escribe el Excel.

---

## 5. Backend Google Apps Script (necesario para mails y registro)

1. [script.google.com](https://script.google.com) → abrir el proyecto (o **Nuevo proyecto**).
2. Reemplazar **todo** el contenido por `apps-script\Code.gs`.
3. Completar arriba del archivo:

```js
const GH_OWNER = 'LEAVERA77';
const GH_REPO  = 'PedidosdematerialesMariaGrande';
const GH_TOKEN = 'ghp_...';        // PAT con Contents: Read and write
const SPREADSHEET_ID = '';         // opcional (respaldo y planes en Google Sheets)
```

Los destinatarios y el encargado ya vienen cargados:

```js
const ADMIN_LEGAJOS     = ['12684', '16088', '10246'];
const ENCARGADO_LEGAJOS = ['11123'];   // ECKERT, ENZO EMANUEL
const DESTINATARIOS = ['EECKERT@ENERSA.COM.AR', 'LMATEO@ENERSA.COM.AR',
                       'FMAIER@ENERSA.COM.AR', 'LVERA@ENERSA.COM.AR'];
```

4. **Implementar → Administrar implementaciones → ✏️ → Nueva versión**
   (*Ejecutar como:* Yo · *Acceso:* Cualquier persona).
   Si es la primera vez: **Implementar → Nueva implementación → Aplicación web**.
5. **Autorizar los permisos** (incluye *enviar correo en tu nombre*, para los avisos).
6. Copiar la URL terminada en `/exec`.

---

## 6. Pegar la URL del backend

En `index.html` (y en `src/app.js` para que no se pierda al recompilar):

```js
URL_APPS_SCRIPT: '',
```

por:

```js
URL_APPS_SCRIPT: 'https://script.google.com/macros/s/AKfy.../exec',
```

```powershell
python scripts/build.py
git add index.html src/app.js
git commit -m "Configurar URL del backend Apps Script"
git push
```

---

## 7. Prueba final (5 minutos)

1. Abrir `https://leavera77.github.io/PedidosdematerialesMariaGrande/`.
2. Identificarse con un legajo real (la primera vez crea el PIN).
3. **Código de Obra** (8 caracteres, ej. `26P02M09`).
4. En **Cuenta contable** escribir `5120100` y elegir *Materiales* de la lista.
5. En **Centro de costo** escribir `almacen` y elegir **0253 · Almacenes**.
6. En **Uso** escribir `3401` y elegir el uso.
7. La caja **IMPUTACIÓN** tiene que mostrar
   `1-E-5120100-0253-3401-26P02M09`.
8. Agregar 2-3 materiales → **Enviar pedido** → sale el comprobante.
9. Llega el mail **NUEVO PEDIDO** a los cuatro destinatarios.
10. Entrar con el **Leg. 11123** (Eckert) → **Despacho** → cargar cantidades, dejar una
    línea incompleta con su **causa**, observaciones → **Registrar entrega**.
11. Se abre el **remito** y llega el mail **ENTREGA PEDIDO · Remito R-...**.

---

## 8. Si algo no anda

| Síntoma | Solución |
|---|---|
| «Falta configurar la URL del backend» | Falta el paso 6. |
| El pedido no aparece | Esperar 1-2 minutos (Action + CDN) y tocar **Actualizar**. |
| La Action falla con «permiso denegado» | Workflow permissions en *Read and write*. |
| «cuenta_invalida» | La cuenta no está en `Plan_de_Cuentas.xlsx` (tiene que ser de 7 dígitos y existir). |
| «centro_costo_no_en_plan» | Usar un centro del plan (0253, 0254, 0262, 0263…). |
| «uso_invalido» | Elegir el uso del buscador (3401, no "Red de BT"). |
| No llegan los mails | Reautorizar permisos del Apps Script y revisar spam. |
| «causa_obligatoria» al despachar | Escribir la causa en cada línea que quede pendiente. |
| Cambió un plan | `python scripts/generar_catalogos.py` → `python scripts/build.py` → commit. |

---

## 9. Todo en una línea (si ya está configurado)

```powershell
cd C:\Repos\PedidosdematerialesMariaGrande
# copiar los archivos del paso 1 y después:
git add -A; git commit -m "v2: despacho, planes oficiales de imputacion y remito"; git push origin main
```
