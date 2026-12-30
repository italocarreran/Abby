"""«Actualizar nombres»: que los entregables terminen en el proceso del balance.

Al cerrar un mes hay que cambiar a mano el pre / def / R01P / R01D del nombre de
cada archivo (Italo, 2026-12-29). Aca se calcula y se hace el cambio: el proceso
viejo se reemplaza en su lugar, si no hay ninguno se agrega y si ya esta bien no se
toca. El AAMM no se toca nunca. Solo cambia el nombre: el contenido y la fecha
quedan igual, asi que las verificaciones siguen vigentes.
"""

import os
from pathlib import Path
import re

from .archivos import es_copia, es_temporal, normalizar, resolver_carpeta
from .comprimir import es_comprimido_del_balance
from .entregables import EXTENSIONES, PLANILLAS, SOBRECOSTOS

# Como se escribe un proceso en los nombres, ademas de los del balance.
_CONOCIDOS = (r"R\d{2}[A-Z]", "pre", "prel", "prelim", "preliminar",
              "def", "definitivo", "definitiva", "rpre", "rdef")
# Version al final: el proceso que falta se agrega antes («_R01D_v2»).
_RE_VERSION = re.compile(r"[_ -]v\d+$", re.IGNORECASE)
# A estos se les agrega el proceso si no traen ninguno. A otro archivo que haya en
# la carpeta (notas, respaldos) solo se le cambia el que ya diga.
_RE_ENTREGABLE = re.compile(r"^(\d+_|calculo_sobrecostossscc|cprt_)")


def _patron(procesos):
    opciones = sorted((re.escape(p) for p in procesos if p), key=len, reverse=True)
    # Palabra suelta: «def» no calza dentro de «defecto». «R01Pv2» si vale.
    return re.compile(r"(?<![^\W_])(?:" + "|".join([*opciones, *_CONOCIDOS])
                      + r")(?=v\d|[\W_]|$)", re.IGNORECASE)


def nombre_nuevo(nombre, proceso, procesos=()):
    """El nombre con el proceso que corresponde (el mismo si ya esta bien)."""
    ruta = Path(nombre)
    raiz, ext = ruta.stem, ruta.suffix
    hallados = list(_patron([proceso, *procesos]).finditer(raiz))
    if hallados:
        m = hallados[-1]
        return raiz[:m.start()] + proceso + raiz[m.end():] + ext
    if (ext.lower() not in (*EXTENSIONES, ".csv")
            or not _RE_ENTREGABLE.search(normalizar(raiz))):
        return nombre
    v = _RE_VERSION.search(raiz)
    corte = v.start() if v else len(raiz)
    return f"{raiz[:corte]}_{proceso}{raiz[corte:]}{ext}"


def planear(base, proceso, procesos=()):
    """(cambios, repetidos): dos listas de (ruta, nombre_nuevo). En repetidos van
    los que no se pueden cambiar porque el nombre nuevo ya lo tiene otro archivo."""
    cambios, repetidos = [], []
    for partes in (PLANILLAS, SOBRECOSTOS):
        carpeta = resolver_carpeta(base, partes)
        if carpeta is None:
            continue
        archivos = sorted(p for p in carpeta.iterdir() if p.is_file())
        ocupados = [p.name.lower() for p in archivos]
        pedidos = []
        for p in archivos:
            if (es_temporal(p.name) or p.suffix.lower() == ".tmp" or es_copia(p.stem)
                    or es_comprimido_del_balance(p.name)):
                continue
            nuevo = nombre_nuevo(p.name, proceso, procesos)
            if nuevo != p.name:
                pedidos.append((p, nuevo))
        destinos = [n.lower() for _p, n in pedidos]
        for p, nuevo in pedidos:
            clave = nuevo.lower()
            choca = destinos.count(clave) > 1 or (
                clave != p.name.lower() and clave in ocupados)
            (repetidos if choca else cambios).append((p, nuevo))
    return cambios, repetidos


def renombrar(cambios):
    """Hace los cambios. Devuelve (hechos, fallidos): [(ruta, nombre)] y
    [(ruta, error)]. Si uno falla (abierto en Excel) sigue con los demas."""
    hechos, fallidos = [], []
    for ruta, nuevo in cambios:
        destino = ruta.with_name(nuevo)
        try:
            # rename no pisa en Windows; en otros sistemas si, por eso se mira antes.
            if nuevo.lower() != ruta.name.lower() and destino.exists():
                raise FileExistsError("ya hay un archivo con ese nombre")
            os.rename(ruta, destino)
        except OSError as e:
            fallidos.append((ruta, e))
        else:
            hechos.append((ruta, nuevo))
    return hechos, fallidos
