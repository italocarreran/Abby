"""Los entregables se trabajan directo en ``00 Entregables``.

Pedido de Italo (2026-12-28): el disco T tiene poco espacio y antes cada uno
estaba dos veces, el maestro afuera y su copia en ``00 Entregables``:

* planillas 3, 5 y 6: antes en ``04 Planilla 9``, donde quedan solo las entradas
  (prorrata, Reporte_CRA) y el pagos_varios;
* Cálculo_SobrecostosSSCC: antes en ``01 Sobrecostos``, donde quedan los
  SC_Cfrec. El entregable va en ``00 Entregables/01 Sobrecostos``.

Los meses anteriores todavia los tienen en la carpeta antigua. Mientras sea asi,
de los dos vale el mas nuevo; si tienen la misma fecha, el de entregables. Asi
no se usa en silencio una copia vieja. Unica definicion de esa regla: la usan
el Revisor y los actualizadores.
"""

import os
from pathlib import Path

from .archivos import TOL_MTIME, buscar_archivo, es_copia, mtime, resolver_carpeta


CARPETA_ENT = "00 Entregables"
# (carpeta del entregable, carpeta antigua), cada una por partes desde el caso.
PLANILLAS = ([CARPETA_ENT], ["04 Planilla 9"])
SOBRECOSTOS = ([CARPETA_ENT, "01 Sobrecostos"], ["01 Sobrecostos"])
EXTENSIONES = (".xlsm", ".xlsx", ".xlsb")


def ubicar(base, carpetas, patron, extensiones=EXTENSIONES):
    """(el de 00 Entregables, el que quedo en la antigua); None el que falte.

    Una copia de Windows ("- copia", "(2)") no compite con el original de la otra
    carpeta: aunque sea mas nueva, no lo reemplaza ni hace que se borre.
    """
    ent, antigua = (buscar_archivo(resolver_carpeta(base, c), patron, extensiones)
                    for c in carpetas)
    if ent is not None and antigua is not None:
        if es_copia(ent.stem) and not es_copia(antigua.stem):
            ent = None
        elif es_copia(antigua.stem) and not es_copia(ent.stem):
            antigua = None
    return ent, antigua


def vigente(ent, antigua):
    """Cual de los dos se usa."""
    if ent is None or antigua is None:
        return ent or antigua
    return antigua if (mtime(antigua) or 0) > (mtime(ent) or 0) + TOL_MTIME else ent


def buscar(base, carpetas, patron, extensiones=EXTENSIONES):
    """El archivo que vale para el caso ``base``, o None."""
    return vigente(*ubicar(base, carpetas, patron, extensiones))


def aviso(ent, antigua):
    """Texto corto para la fila del arbol; None si no quedo nada antiguo."""
    if antigua is None:
        return None
    donde = antigua.parent.name
    if ent is None:
        return f"SIGUE EN {donde}"
    if vigente(ent, antigua) == antigua:
        return f"MÁS NUEVO EN {donde}"
    return f"REPETIDO EN {donde}"


def plan(base, carpetas, ent, antigua):
    """Que hacer para dejar uno solo, en 00 Entregables. No toca el disco.

    Devuelve (mover, borrar): mover es (origen, destino) o None, y borrar la
    lista de archivos que sobran. Levanta ValueError si no se puede.
    """
    if antigua is None:
        return None, []
    if vigente(ent, antigua) == ent:
        return None, [antigua]
    raiz = resolver_carpeta(base, carpetas[0][:1])
    if raiz is None:
        raise ValueError(f"No existe la carpeta {CARPETA_ENT}.")
    # La subcarpeta si puede faltar: la crea ejecutar().
    carpeta = resolver_carpeta(base, carpetas[0]) or Path(raiz, *carpetas[0][1:])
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
        Path(mover[1]).parent.mkdir(exist_ok=True)
        os.replace(str(mover[0]), str(mover[1]))
    for ruta in borrar:
        Path(ruta).unlink()
