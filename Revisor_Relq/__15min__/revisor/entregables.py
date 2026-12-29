"""Donde estan los entregables que usan los actualizadores.

Se trabajan directo en ``00 Entregables``, sin maestro afuera (Italo, 2026-12-28:
el disco T tiene poco espacio). En ``04 Planilla 9`` quedan solo las entradas
(prorrata, Reporte_CRA) y el pagos_varios, y en ``01 Sobrecostos`` los SC_Cfrec.
"""

from .archivos import buscar_archivo, resolver_carpeta


EXTENSIONES = (".xlsm", ".xlsx", ".xlsb")
# Carpeta de cada uno, por partes desde el caso. Los mismos de NODOS del Revisor.
PLANILLAS = ["00 Entregables"]
SOBRECOSTOS = ["00 Entregables", "01 Sobrecostos"]


def buscar(base, carpeta, patron, extensiones=EXTENSIONES):
    """El archivo mas nuevo que calce en esa carpeta del caso, o None."""
    return buscar_archivo(resolver_carpeta(base, carpeta), patron, extensiones)
