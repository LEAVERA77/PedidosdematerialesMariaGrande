#!/usr/bin/env python3
"""
Ensambla index.html a partir de los archivos de src/.
Uso:  python scripts/build.py
No requiere dependencias externas.
"""
import hashlib
import pathlib

RAIZ = pathlib.Path(__file__).resolve().parent.parent
SRC = RAIZ / 'src'


def huella_de_version(html_sin_version: str) -> str:
    """Huella corta del contenido de la página (no del commit).

    Va grabada como VERSION en el index.html compilado. La página la compara
    contra la del servidor para avisar cuando GitHub Pages todavía está
    sirviendo una copia vieja (el HTML se cachea hasta 10 minutos).

    Sale del contenido y no del commit para que el build sea reproducible:
    compilar dos veces lo mismo da el mismo archivo, aunque haya cambiado el
    commit (un commit por el Excel de pedidos, por ejemplo, no cambia la
    página y no tiene por qué disparar el aviso).
    """
    return hashlib.sha256(html_sin_version.encode('utf-8')).hexdigest()[:12]


def leer(nombre: str) -> str:
    return (SRC / nombre).read_text(encoding='utf-8')


def main() -> None:
    plantilla = leer('index.template.html')
    estilos = leer('estilos.css')
    cuerpo = leer('cuerpo.html')
    nucleo = leer('nucleo.js')
    catalogos = leer('catalogos.js')
    maestro = leer('maestro.js')
    app = leer('app.js')

    html = (plantilla
            .replace('/*__ESTILOS__*/', estilos.rstrip())
            .replace('<!--__CUERPO__-->', cuerpo.rstrip())
            .replace('/*__NUCLEO_JS__*/', nucleo.rstrip())
            .replace('/*__CATALOGOS_JS__*/', catalogos.rstrip())
            .replace('/*__MAESTRO_JS__*/', maestro.rstrip())
            .replace('/*__APP_JS__*/', app.rstrip()))

    # La huella se calcula sobre el HTML con el marcador y después se graba en
    # su lugar: así el archivo no depende de sí mismo y el build es reproducible.
    if '__VERSION__' not in html:
        raise SystemExit('ERROR: no se encontró el marcador __VERSION__ en la plantilla')
    if html.count('__VERSION__') != 1:
        raise SystemExit('ERROR: el marcador __VERSION__ está repetido en el HTML compilado')
    version = huella_de_version(html)
    html = html.replace('__VERSION__', version)

    for marcador in ('__ESTILOS__', '__CUERPO__', '__NUCLEO_JS__', '__CATALOGOS_JS__',
                     '__MAESTRO_JS__', '__APP_JS__', '__VERSION__'):
        if marcador in html:
            raise SystemExit(f'ERROR: quedó sin reemplazar el marcador {marcador}')

    destino = RAIZ / 'index.html'
    destino.write_text(html, encoding='utf-8')
    print(f'index.html generado: {destino} ({len(html.encode("utf-8")) / 1024:.0f} KB · versión {version})')


if __name__ == '__main__':
    main()
