// Aviso de versión nueva: GitHub Pages deja el index.html en caché hasta 10
// minutos, así que la página misma controla si el sitio cambió.
//   node pruebas/version.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const HTML = fs.readFileSync(path.join(RAIZ, 'src', 'cuerpo.html'), 'utf8');
const CSS = fs.readFileSync(path.join(RAIZ, 'src', 'estilos.css'), 'utf8');
const PLANTILLA = fs.readFileSync(path.join(RAIZ, 'src', 'index.template.html'), 'utf8');
const BUILD = fs.readFileSync(path.join(RAIZ, 'scripts', 'build.py'), 'utf8');
const BUILT = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

console.log('\n\u2022 La versión va arriba de todo, en el <head>');
ok(/<meta name="app-version" content="__VERSION__">/.test(PLANTILLA),
   'la plantilla trae el <meta app-version>');
const posMeta = PLANTILLA.indexOf('name="app-version"');
const posCss = PLANTILLA.indexOf('<style>');
ok(posMeta > 0 && posMeta < posCss, 'está ANTES del CSS (son los primeros KB del archivo)');
const bytesAntes = Buffer.byteLength(PLANTILLA.slice(0, posMeta), 'utf8');
ok(bytesAntes < 1024, 'queda a ' + bytesAntes + ' bytes del principio');

console.log('\n\u2022 El build la graba y el resultado es reproducible');
ok(/import hashlib/.test(BUILD), 'build.py usa hashlib');
ok(/def huella_de_version/.test(BUILD), 'hay una función que calcula la huella');
ok(/html\.replace\('__VERSION__', version\)/.test(BUILD), 'reemplaza el marcador por la versión');
ok(/version = huella_de_version\(html\)/.test(BUILD), 'la huella sale del contenido compilado');

// La misma cuenta que hace build.py, sobre el HTML con el marcador puesto.
const marcador = '<meta name="app-version" content="__VERSION__">';
ok(BUILT.indexOf('<meta name="app-version"') !== -1, 'index.html compilado trae el meta');
const m = BUILT.match(/<meta name="app-version" content="([^"]+)">/);
ok(!!m, 'el meta tiene contenido');
const version = m ? m[1] : '';
ok(/^[0-9a-f]{12}$/.test(version), 'es una huella de 12 hexadecimales: ' + version);
ok(version !== '__VERSION__' && version !== 'dev', 'no quedó el marcador sin reemplazar');

// Recalcular la huella sobre el compilado, poniendo el marcador de vuelta,
// tiene que dar exactamente la versión grabada (si no, el build no es reproducible).
const reconstruido = BUILT.replace('<meta name="app-version" content="' + version + '">', marcador);
const recalculada = crypto.createHash('sha256').update(reconstruido, 'utf8').digest('hex').slice(0, 12);
ok(recalculada === version, 'recalcular la huella da la misma versión (build reproducible)');

console.log('\n\u2022 La página se queda con su propia versión al cargar');
ok(/function extraerVersionDeHTML/.test(APP), 'sabe leer la versión de un HTML');
ok(APP.indexOf('<meta\\s+name="app-version"') !== -1,
   'lee el <meta app-version> (no busca texto en todo el archivo)');
ok(/querySelector\('meta\[name="app-version"\]'\)/.test(APP),
   'la versión propia sale del documento cargado');
ok(APP.indexOf("REVISAR_VERSION: /\\/(index\\.html)?$/.test(location.pathname)") !== -1,
   'si la página no se abrió como /index.html no revisa nada');
ok(/if \(!CONFIG\.REVISAR_VERSION\) return;/.test(APP),
   'y esa condición se respeta al armar la revisión');

console.log('\n\u2022 Consulta liviana: sólo el principio del archivo');
ok(/'Range': 'bytes=0-8191'/.test(APP), 'pide sólo los primeros 8 KB con HTTP Range');
ok(/cache: 'no-cache'/.test(APP), 'no reusa la copia en caché del navegador');
ok(/ver=' \+ Date\.now\(\)/.test(APP), 'agrega un parámetro para que no la cachee el proxy');
ok(/res\.status === 206/.test(APP), 'si viene recortado, descarta el último trozo partido');
ok(/setTimeout\(function \(\) \{ ctrl\.abort\(\); \}, 12000\)/.test(APP), 'corta a los 12 s si no responde');

console.log('\n\u2022 Cuándo y cómo avisa');
ok(/function revisarVersion/.test(APP), 'hay una revisión');
ok(/enServidor === propia/.test(APP), 'no avisa si la versión es la misma');
ok(/function versionDelDocumento/.test(APP), 'la versión propia sale del documento');
ok(/function tieneCartelDeVersion/.test(APP), 'sabe si esta copia trae el cartel');
ok(/if \(!tieneCartelDeVersion\(\)\) \{[\s\S]{0,80}rescatarVersionVieja/.test(APP),
   'las copias sin cartel van al rescate, no al aviso');
ok(/recargarPorVersionNueva\(\);/.test(APP), 'con cartel, la versión nueva dispara la recarga');
ok(/function recargarPorVersionNueva/.test(APP), 'existe la recarga automática');
ok(/setTimeout\(function \(\) \{[\s\S]{0,120}location\.reload\(\);/.test(APP),
   'recarga sola (con una pausa para que se vea el aviso)');
ok(/if \(recargaPorVersionHecha\) return;/.test(APP), 'la recarga no se repite en la misma carga');
ok(/function yaRecargoHacePoco/.test(APP), 'hay una marca de tiempo que evita el bucle');
ok(/Date\.now\(\) - cuando\) < 120000/.test(APP), 'la marca vence a los dos minutos');
ok(/if \(yaRecargoHacePoco\(\)\) return;/.test(APP),
   'el rescate no insiste si ya se recargó hace poco');
ok(!/formularioVacio/.test(APP),
   'recarga aunque haya algo escrito (es lo que pidió el usuario)');
ok(/MS_REVISION_VERSION: 120000/.test(APP), 'revisa cada dos minutos');
ok(/setInterval\(revisarVersion, CONFIG\.MS_REVISION_VERSION\)/.test(APP), 'deja el control periódico armado');
ok(/visibilitychange/.test(APP), 'revisa al volver a la pestaña');
ok(/addEventListener\('focus', revisarVersion\)/.test(APP), 'y al enfocar la ventana');
ok(/if \(!CONFIG\.REVISAR_VERSION \|\| avisoVersionMostrado \|\| document\.hidden\) return;/.test(APP),
   'no consulta si la pestaña está en segundo plano');

console.log('\n\u2022 El aviso no interrumpe');
ok(/function mostrarAvisoVersion/.test(APP) && /hidden = false/.test(APP), 'muestra la franja');
ok(/function pidiendoRecarga/.test(APP), 'la franja dice que se está actualizando');
ok(/Actualizando la página/.test(APP), 'con ese texto');
ok(/boton\.hidden = true/.test(APP), 'y esconde el botón mientras recarga');
ok(/avisoVersionMostrado = true/.test(APP) || /recargaPorVersionHecha/.test(APP),
   'el aviso/recarga no se repite');

console.log('\n\u2022 El cartel');
ok(/id="avisoVersion"/.test(HTML), 'está en el cuerpo');
ok(/id="avisoVersionBoton"/.test(HTML), 'con el botón «Recargar ahora»');
ok(/id="avisoVersionCerrar"/.test(HTML), 'y una cruz para cerrarlo');
ok(/hidden/.test(HTML.match(/<div class="aviso-version"[\s\S]{0,200}/)[0]), 'arranca oculto');
ok(/role="status"/.test(HTML), 'anunciado como estado (lectores de pantalla)');
ok(!/style="display:\s*none/.test(HTML.match(/<div class="aviso-version"[\s\S]{0,200}/)[0]),
   'se oculta con hidden, no con display:none a mano');

console.log('\n\u2022 Estilos');
ok(/\.aviso-version \{[\s\S]{0,300}position: sticky/.test(CSS), 'queda pegado arriba');
ok(/\.aviso-version\[hidden\] \{ display: none !important; \}/.test(CSS), 'hidden lo oculta de verdad');
ok(/z-index: 2000/.test(CSS), 'por encima del contenido');
ok(/max-width: 560px[\s\S]{0,200}aviso-version/.test(CSS), 'se acomoda en el celular');

console.log('\n\u2022 Está en el HTML compilado');
ok(/<meta name="app-version"/.test(BUILT), 'index.html trae la versión');
ok(/id="avisoVersion"/.test(BUILT), 'y el cartel');
ok(/Actualizando la página/.test(BUILT) || /versión nueva/.test(BUILT),
   'con el texto para el usuario');

console.log('\n' + '\u2500'.repeat(44));
console.log('Pruebas del aviso de versión: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
