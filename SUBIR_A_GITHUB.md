# Subir el proyecto a GitHub desde PowerShell

El repositorio ya existe: **https://github.com/LEAVERA77/PedidosdematerialesMariaGrande**
(hoy tiene solo el maestro de matrículas).

Los archivos están en la carpeta `PedidosdematerialesMariaGrande/` de este workspace.
Hay dos formas: **A)** copiar todo de una vez (recomendada) y **B)** subir por la web.

---

## Antes que nada: descargá la carpeta

Descargá el ZIP del proyecto (o copiá la carpeta completa a tu PC). Dentro tiene que verse así:

```
PedidosdematerialesMariaGrande/
├── index.html
├── Pedidos_Maria_Grande.xlsx
├── Maestro de matrículas ENERSA.xlsx
├── Maestro de matrículas ENERSA.xls
├── README.md
├── SUBIR_A_GITHUB.md
├── package.json
├── .gitignore
├── apps-script/Code.gs
├── scripts/…  (5 archivos .py)
├── src/…      (6 archivos)
├── pruebas/…  (3 archivos)
└── .github/workflows/…  (2 archivos .yml)
```

---

## Opción A — Copiar la carpeta sobre el clon y hacer push

### 1. Clonar el repositorio (si no lo tenés clonado)

```powershell
cd C:\
mkdir Repos
cd C:\Repos
git clone https://github.com/LEAVERA77/PedidosdematerialesMariaGrande.git
cd PedidosdematerialesMariaGrande
```

> Si ya lo tenés clonado, actualizalo:
> ```powershell
> cd C:\Repos\PedidosdematerialesMariaGrande
> git pull
> ```

### 2. Copiar los archivos del proyecto

Con la carpeta descargada en `C:\Users\<usuario>\Downloads\PedidosdematerialesMariaGrande`:

```powershell
# Ajustá la ruta de origen si es distinta
$origen  = "C:\Users\$env:USERNAME\Downloads\PedidosdematerialesMariaGrande"
$destino = "C:\Repos\PedidosdematerialesMariaGrande"

# Copia todo (incluye las carpetas ocultas .github)
Copy-Item -Path "$origen\*" -Destination $destino -Recurse -Force
```

Verificá que estén los archivos clave:

```powershell
Get-ChildItem -Force
Get-ChildItem .github\workflows
```

### 3. Commit y push

```powershell
git status
git add .
git commit -m "Pedido de materiales matriculados: app, backend Apps Script y GitHub Action"
git push origin main
```

Si el push pide credenciales, usá un **Personal Access Token** (GitHub ya no acepta
contraseña): GitHub → Settings → Developer settings → Personal access tokens →
Fine-grained tokens → *Contents: Read and write* sobre este repo. En el prompt de
contraseña pegá el token.

---

## Opción B — Subir por la web (sin consola)

1. Entrá al repositorio → **Add file → Upload files**.
2. Arrastrá **el contenido** de la carpeta (no la carpeta en sí): `index.html`,
   `Pedidos_Maria_Grande.xlsx`, `Maestro de matrículas ENERSA.xlsx`, `README.md`, etc.
3. Para las carpetas (`apps-script`, `scripts`, `src`, `pruebas` y `.github/workflows`),
   arrastralas completas: GitHub respeta la ruta de las carpetas.
4. Commit a la rama `main`.

> `.github/workflows` se sube igual arrastrando la carpeta desde el explorador de Windows
> (si está oculta, activá "Elementos ocultos" en la pestaña Vista).

---

## Después del push: configuraciones en GitHub (una sola vez)

| Dónde | Qué marcar | Para qué |
|---|---|---|
| **Settings → Actions → General → Workflow permissions** | **Read and write permissions** | La Action necesita commitear el Excel de pedidos |
| **Settings → Pages → Source** | **GitHub Actions** | Publica `index.html` |
| **Actions → Actualizar Pedidos → Run workflow** | Ejecutar una vez | Prueba que la Action puede escribir el Excel |

La URL del sitio queda: `https://leavera77.github.io/PedidosdematerialesMariaGrande/`

---

## Google Apps Script (backend)

1. [script.google.com](https://script.google.com) → **Nuevo proyecto**.
2. Pegar `apps-script/Code.gs`.
3. Completar:

```js
const GH_OWNER = 'LEAVERA77';
const GH_REPO  = 'PedidosdematerialesMariaGrande';
const GH_TOKEN = 'ghp_...';       // PAT con Contents: Read and write en este repo
const SPREADSHEET_ID = '';        // opcional
```

4. **Implementar → Nueva implementación → Aplicación web**
   * Ejecutar como: **Yo**
   * Acceso: **Cualquier persona**
5. **Autorizar los permisos** cuando Google los pida (incluye *enviar correo en tu nombre*,
   que es lo que usan los avisos a `EECKERT`, `LMATEO`, `FMAIER` y `LVERA`).
6. Copiar la URL `/exec`.

> Si ya tenías una implementación de la versión 1: **Implementar → Administrar
> implementaciones → ✏️ → Nueva versión**, así la URL `/exec` sigue siendo la misma y solo
> cambia el código.

## Pegar la URL en la app

Abrí `index.html` en el Bloc de notas y buscá:

```js
URL_APPS_SCRIPT: '',
```

Reemplazá por:

```js
URL_APPS_SCRIPT: 'https://script.google.com/macros/s/AKfy.../exec',
```

Guardá, y subí otra vez `index.html`:

```powershell
git add index.html
git commit -m "Configurar URL del backend"
git push
```

> Si preferís cambiar la fuente: editá `src/app.js`, ejecutá `python scripts/build.py`
> y subí `index.html` generado.

---

## Prueba final

1. Abrir `https://leavera77.github.io/PedidosdematerialesMariaGrande/`.
2. Identificarse con un legajo real (el PIN se crea la primera vez).
3. Cargar un pedido de prueba con un Código de Obra de 8 caracteres.
4. **Actions → Actualizar Pedidos** debe correr en verde y, en 1-2 minutos, el pedido
   aparece en **Mis pedidos**.
5. Revisar que haya llegado el mail **NUEVO PEDIDO** a los 4 destinatarios.
6. Entrar con el **Leg. 11123** (Eckert) → botón **Despacho** → cargar cantidades y una causa
   → **Registrar entrega**: tiene que abrirse el **remito** y salir el mail de **ENTREGA**.

> En la primera prueba el Excel `Pedidos_Maria_Grande.xlsx` del repo se actualiza con el
> pedido real: para hacer pruebas “en limpio” conviene usar un Código de Obra de prueba
> (`00000000`) y anular el pedido después.
