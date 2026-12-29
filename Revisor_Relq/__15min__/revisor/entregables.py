"""Donde estan los entregables que usan los actualizadores.

Se trabajan directo en ``00 Entregables``, sin maestro afuera (Italo, 2026-12-28:
el disco T tiene poco espacio). En ``04 Planilla 9`` quedan solo las entradas
(prorrata, Reporte_CRA) y el pagos_varios, y en ``01 Sobrecostos`` los SC_Cfrec.

Siempre se usa el de ``00 Entregables``. Si en esas carpetas quedo una version mas
nueva, el Revisor lo avisa y ofrece «Traer» (Italo, 2026-12-29).
"""

import os
from pathlib import Path
import shutil

from .archivos import TOL_MTIME, buscar_archivo, es_copia, mtime, resolver_carpeta


EXTENSIONES = (".xlsm", ".xlsx", ".xlsb")
# Carpeta de cada uno, por partes desde el caso. Los mismos de NODOS del Revisor.
PLANILLAS = ["00 Entregables"]
SOBRECOSTOS = ["00 Entregables", "01 Sobrecostos"]


def buscar(base, carpeta, patron, extensiones=EXTENSIONES):
    """El archivo mas nuevo que calce en esa carpeta del caso, o None."""
    return buscar_archivo(resolver_carpeta(base, carpeta), patron, extensiones)


def por_traer(ent, afuera):
    """``afuera`` si es mas nuevo que el de Entregables (o si alla falta); si no,
    None. Que el de Entregables sea mas nuevo es lo normal: ahi se trabaja. Las
    copias de Windows ("- copia", "(2)") no cuentan."""
    if afuera is None or es_copia(afuera.stem):
        return None
    if ent is not None and (mtime(afuera) or 0) <= (mtime(ent) or 0) + TOL_MTIME:
        return None
    return afuera


def traer(base, carpeta, origen, actual=None):
    """Copia ``origen`` a la carpeta del entregable y devuelve la ruta nueva.

    copy2 conserva la fecha, que es lo que se compara. Se copia a un .tmp y se
    renombra: si el disco compartido corta la copia, el entregable queda como
    estaba. ``actual`` se borra al final si tenia otro nombre.
    """
    raiz = resolver_carpeta(base, carpeta[:1])
    if raiz is None:
        raise ValueError(f"No existe la carpeta {carpeta[0]}.")
    destino = (resolver_carpeta(base, carpeta) or Path(raiz, *carpeta[1:])) / origen.name
    destino.parent.mkdir(exist_ok=True)
    tmp = destino.with_name(destino.name + ".tmp")
    try:
        shutil.copy2(str(origen), str(tmp))
        os.replace(str(tmp), str(destino))
    except OSError:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise
    if actual is not None and actual.name.lower() != destino.name.lower():
        actual.unlink()
    return destino
