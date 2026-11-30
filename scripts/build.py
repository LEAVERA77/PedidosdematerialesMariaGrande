#!/usr/bin/env python3
"""
Ensambla index.html a partir de los archivos de src/.
Uso:  python scripts/build.py
No requiere dependencias externas.
"""
import pathlib

RAIZ = pathlib.Path(__file__).resolve().parent.parent
SRC = RAIZ / 'src'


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

    for marcador in ('__ESTILOS__', '__CUERPO__', '__NUCLEO_JS__', '__CATALOGOS_JS__',
                     '__MAESTRO_JS__', '__APP_JS__'):
        if marcador in html:
            raise SystemExit(f'ERROR: quedó sin reemplazar el marcador {marcador}')

    destino = RAIZ / 'index.html'
    destino.write_text(html, encoding='utf-8')
    print(f'index.html generado: {destino} ({len(html.encode("utf-8")) / 1024:.0f} KB)')


if __name__ == '__main__':
    main()
