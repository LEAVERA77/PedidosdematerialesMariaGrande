# Implementar el ZIP en C:\Repos\PedidosdematerialesMariaGrande

> **Estado de hoy:** el repositorio remoto está en `e62085a` y el contenido del ZIP es
> **idéntico** (verificado archivo por archivo). Por eso la implementación **no agrega
> archivos nuevos al repo**: solo deja tu copia local igual y republica el Apps Script.

---

## Antes de empezar

El ZIP debe estar en `C:\Migraciones2021\Migracion2017\Descargas\PedidosdematerialesMariaGrande.zip`
y pesar **562.599 bytes**. Si pesa otra cosa, es un ZIP viejo: **pará y avisá**.

---

## Paso 0 — Verificar el ZIP

```powershell
$origen = "C:\Migraciones2021\Migracion2017\Descargas\PedidosdematerialesMariaGrande.zip"

Get-Item $origen | Select-Object Name, Length, LastWriteTime
Get-FileHash $origen -Algorithm SHA256 | Select-Object -ExpandProperty Hash
```

Tiene que dar:

```
Length : 562599
Hash   : 1186DEF669FE9CDE83D5123ADD4A60461BCFA75865E43F175F951BA310AB31BC
```

Si el hash no coincide → el ZIP no es el bueno. No sigas.

---

## Paso 1 — Descargar la última versión del repo

**Este paso es obligatorio y va primero.** Si no lo hacés, sobrescribís pedidos que hayan
entrado (las Actions commitean `Pedidos_Maria_Grande.xlsx` todo el tiempo).

```powershell
cd C:\Repos\PedidosdematerialesMariaGrande
git pull origin main
git log --oneline -3
```

Tiene que mostrar arriba `e62085a README: casillas de Grimaldi (10486) y Estebenet (13871)`.

> Si `git pull` falla con *"cannot pull with rebase"* o *"diverged"*, hacé:
> `git reset --hard origin/main` y seguí.

---

## Paso 2 — Descomprimir y copiar

```powershell
$origen  = "C:\Migraciones2021\Migracion2017\Descargas\PedidosdematerialesMariaGrande.zip"
$destino = "C:\Repos\PedidosdematerialesMariaGrande"
$tmp     = "$env:TEMP\pedidos_mg_zip"

Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
Expand-Archive -Path $origen -DestinationPath $tmp -Force

Get-ChildItem -Path "$tmp\PedidosdematerialesMariaGrande" -Force |
    Copy-Item -Destination $destino -Recurse -Force
```

`-Force` es lo que copia `.github`, `.gitignore` y `.gitattributes` (las carpetas con punto
no las copia el Explorador de Windows).

---

## Paso 3 — Verificar antes de tocar git

```powershell
cd $destino

# a) Los tres archivos críticos
Test-Path .\index.html                                  # True
Test-Path .\.github\workflows\actualizar_pedidos.yml    # True
Test-Path .\.github\workflows\deploy.yml                # True

# b) Los hashes del ZIP
Get-FileHash apps-script\Code.gs, src\app.js, index.html, Pedidos_Maria_Grande.xlsx -Algorithm SHA256 |
    Select-Object @{n='Archivo';e={Split-Path $_.Path -Leaf}}, Hash
```

Los hashes tienen que ser **exactamente** estos:

| Archivo | SHA256 |
|---|---|
| `Code.gs` | `57C2758CB9D2100F1002985448E18A4D4299C4B7DAC09869FC247408B3055DFA` |
| `app.js` | `F3E5DA52E46C79B80AAB1B55930504D963BEE9759214842C91872A949147A626` |
| `index.html` | `597CD14917FD986803AFF7183E370A024F75C4350802CC579F0AC52D467E318B` |
| `Pedidos_Maria_Grande.xlsx` | `169C8992FBC37FEB9F4EC269C6DFDA30F608BE1F1287DB593748C3D9BCC93571` |

```powershell
# c) Que git no vea cambios (el ZIP es igual al repo)
git status --short
```

**Resultado esperado: no muestra nada.**

> Si muestra archivos modificados, **no sigas**: sería que entró un pedido nuevo después
> de tu `git pull`. Descartá la copia y volvé al Paso 1:
> ```powershell
> git checkout -- .
> git pull origin main
> ```

---

## Paso 4 — Si hay algo para subir (normalmente no hay nada)

```powershell
# Solo si el Paso 3.c mostró archivos
git add -A
git commit -m "Sincronizar con el ZIP del 2026-11-30"
git push origin main
```

Si no había cambios, salteá este paso: **no hay nada que pushear**, el repo ya está al día.

---

## Paso 5 — Publicar el Apps Script (esto es lo que falta de verdad)

El cambio de los mails **ya está en el repo pero no está funcionando** hasta que lo
publiques. Este paso se hace en el navegador, no en PowerShell.

1. Abrí **https://script.google.com** con tu cuenta.
2. Abrí el proyecto del Pedido de Materiales (el que tiene el `GH_TOKEN` cargado).
3. **Seleccioná todo** (Ctrl+A) y **borrá**.
4. Abrí `C:\Repos\PedidosdematerialesMariaGrande\apps-script\Code.gs`, **copiá todo** y pegalo.
5. Verificá que arriba del archivo estén estas dos constantes:
   ```js
   const GH_TOKEN = 'github_pat_...';     // tiene que estar tu token, no vacío
   const MAILS_POR_LEGAJO = {
     '10486': 'GGRIMALDI@ENERSA.COM.AR',
     '13871': 'JESTEBEN@ENERSA.COM.AR',
   ```
   Si `GH_TOKEN` quedó vacío, volvé a pegarlo y completalo.
6. **Ctrl+S** para guardar.
7. **Implementar → Administrar implementaciones → ✏️ (lápiz) → Versión: Nueva versión → Implementar**.
   La URL `/exec` **no cambia**.

Podes pegar `Code.gs` con el Bloc de notas desde PowerShell si preferís:

```powershell
notepad C:\Repos\PedidosdematerialesMariaGrande\apps-script\Code.gs
```

---

## Paso 6 — Verificar que quedó publicado

Abrí en el navegador (o con PowerShell):

```powershell
$url = "https://script.google.com/macros/s/AKfycbz7Qs8S9nKL4DLkr9B-dQszVoEp-tFSiOcvk9ZGLqyHbEfQ-SbXaar_bKPnn5onjZKS/exec"
$r = Invoke-RestMethod -Uri $url -Method Get

$r.version
$r.destinatarios_fijos
$r.mails_por_legajo
```

Tiene que mostrar:

```
version            : 2.0
destinatarios_fijos: LVERA@ENERSA.COM.AR, FMAIER@ENERSA.COM.AR,
                     LMATEO@ENERSA.COM.AR, EECKERT@ENERSA.COM.AR,
                     GGRIMALDI@ENERSA.COM.AR, RGIMENEZ@ENERSA.COM.AR,
                     JESTEBEN@ENERSA.COM.AR
mails_por_legajo   : 10246=LVERA@..., 10486=GGRIMALDI@..., 11123=EECKERT@...,
                     12684=FMAIER@..., 13870=RGIMENEZ@..., 13871=JESTEBEN@...,
                     16088=LMATEO@...
```

Si aparece `destinatarios` (sin **`_fijos`**) o **falta Estebenet** → todavía es el código
viejo: repetí el Paso 5, sobre todo el **"Nueva versión"**.

---

## Paso 7 — Prueba final de los mails

1. Abrí la app: **https://leavera77.github.io/PedidosdematerialesMariaGrande/**
2. Ingresá con un legajo de prueba y hacé un pedido de 1 material.
3. Revisá el correo del **solicitante**: tiene que llegarle una copia.
4. Revisá el correo de **Leandro Vera**, **Maier**, **Mateo**, **Eckert**, **Grimaldi**,
   **Giménez** y **Estebenet**.

> Los mails salen desde la cuenta de Google que tiene el script. Si a alguien no le llega,
> revisá **Spam** y que esa persona no haya bloqueado el remitente.

---

## Resumen de lo que hace cada paso

| Paso | Qué hace | ¿Obligatorio? |
|---|---|---|
| 0 | Verifica que el ZIP sea el correcto | Sí |
| 1 | Trae lo último del repo (no perder pedidos) | **Sí** |
| 2 | Copia los archivos | Sí |
| 3 | Verifica hashes y que no pise nada | Sí |
| 4 | Push (solo si hubo cambios) | Normalmente no |
| 5 | Publica el Code.gs nuevo | **Sí** ← es lo que falta |
| 6 | Verifica el backend | Sí |
| 7 | Prueba real de mails | Recomendado |

---

## Si algo sale mal

| Síntoma | Causa | Solución |
|---|---|---|
| `git status` muestra `Pedidos_Maria_Grande.xlsx` modificado | Entró un pedido nuevo | `git checkout -- .` y volver al Paso 1 |
| `git push` rechazado (*fetch first*) | Hay commits nuevos en el remoto | `git pull --no-rebase origin main` y volver a pushear |
| El hash del ZIP no coincide | ZIP viejo del navegador | Volver a descargarlo y fijarse el tamaño (562.599) |
| `destinatarios` sin `_fijos` en el Paso 6 | No se publicó la versión nueva | Paso 5 de nuevo, botón **Nueva versión** |
| `configurado: false` | `GH_TOKEN` vacío al pegar | Completarlo y republicar |
| Los mails no llegan a Estebenet | Código viejo publicado | Paso 5 + Paso 6 |
