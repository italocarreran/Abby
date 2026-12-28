"""Las planillas 3, 5 y 6 se trabajan directo en ``00 Entregables``.

Pedido de Italo (2026-12-28): el disco T tiene poco espacio y antes cada una
estaba dos veces, el maestro en ``04 Planilla 9`` y su copia en
``00 Entregables``. En ``04 Planilla 9`` quedan solo las entradas (prorrata,
Reporte_CRA) y el pagos_varios.

Los meses anteriores todavia las tienen en ``04 Planilla 9``. Mientras sea asi,
de las dos vale la mas nueva; si tienen la misma fecha, la de entregables. Asi
no se usa en silencio una copia vieja. Unica definicion de esa regla: la usan
el Revisor y los actualizadores.
"""

import os
from pathlib import Path

from .archivos import TOL_MTIME, buscar_archivo, buscar_carpeta, es_copia, mtime


CARPETA_ENT = "00 Entregables"
CARPETA_P9 = "04 Planilla 9"
EXTENSIONES = (".xlsm", ".xlsx", ".xlsb")


def ubicar(base, patron, extensiones=EXTENSIONES):
    """(la de 00 Entregables, la que quedo en 04 Planilla 9); None la que falte.

    Una copia de Windows ("- copia", "(2)") no compite con el original de la otra
    carpeta: aunque sea mas nueva, no lo reemplaza ni hace que se borre.
    """
    ent, antigua = (buscar_archivo(buscar_carpeta(base, c), patron, extensiones)
                    for c in (CARPETA_ENT, CARPETA_P9))
    if ent is not None and antigua is not None:
        if es_copia(ent.stem) and not es_copia(antigua.stem):
            ent = None
        elif es_copia(antigua.stem) and not es_copia(ent.stem):
            antigua = None
    return ent, antigua


def vigente(ent, antigua):
    """Cual de las dos se usa."""
    if ent is None or antigua is None:
        return ent or antigua
    return antigua if (mtime(antigua) or 0) > (mtime(ent) or 0) + TOL_MTIME else ent


def buscar(base, patron, extensiones=EXTENSIONES):
    """La planilla que vale para el caso ``base``, o None."""
    return vigente(*ubicar(base, patron, extensiones))


def aviso(ent, antigua):
    """Texto corto para la fila del arbol; None si no quedo nada antiguo."""
    if antigua is None:
        return None
    if ent is None:
        return "SIGUE EN 04 PLANILLA 9"
    if vigente(ent, antigua) == antigua:
        return "MÁS NUEVA EN 04 PLANILLA 9"
    return "REPETIDA EN 04 PLANILLA 9"


def plan(base, ent, antigua):
    """Que hacer para dejar una sola, en 00 Entregables. No toca el disco.

    Devuelve (mover, borrar): mover es (origen, destino) o None, y borrar la
    lista de archivos que sobran. Levanta ValueError si no se puede.
    """
    if antigua is None:
        return None, []
    if vigente(ent, antigua) == ent:
        return None, [antigua]
    carpeta = buscar_carpeta(base, CARPETA_ENT)
    if carpeta is None:
        raise ValueError(f"No existe la carpeta {CARPETA_ENT}.")
    destino = Path(carpeta) / antigua.name
    # Con el mismo nombre no hace falta borrar: el movimiento la reemplaza.
    sobra = [ent] if ent is not None and ent.name.lower() != antigua.name.lower() else []
    return (antigua, destino), sobra


def ejecutar(mover, borrar):
    """Mueve y despues borra, en ese orden: si mover falla no se pierde nada.

    os.replace es un cambio de nombre dentro del mismo disco: no copia el
    archivo (no ocupa espacio de mas ni se corta a la mitad) y conserva la fecha.
    """
    if mover:
        os.replace(str(mover[0]), str(mover[1]))
    for ruta in borrar:
        Path(ruta).unlink()
