"""«Comprimir entregables»: ``00 Entregables`` en un .zip con el nombre del balance.

    Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip

Queda dentro de ``00 Entregables`` y lleva todo lo que hay ahi, con subcarpetas y el
comprimido de antecedentes. Los de versiones anteriores se conservan y no van adentro:
al comprimir de nuevo, el que habia pasa a «... - v1.zip» (Italo, 2026-12-29).
"""

import os
from pathlib import Path
import re
import zipfile

from __comun__ import balance as _balance

from .archivos import es_temporal, normalizar

_RE_BALANCE = re.compile(r"^balance[ _-]+sscc\b.*\.(zip|rar|7z)$")

ETAPAS = {"P": "Preliminar", "D": "Definitivo"}
_SUELTOS = {"pre": "Preliminar", "preliminar": "Preliminar",
            "def": "Definitivo", "definitivo": "Definitivo"}
# Ya vienen comprimidos por dentro: se guardan tal cual, que es mas rapido.
_YA_COMPRIMIDOS = (".xlsm", ".xlsx", ".xlsb", ".zip", ".docx", ".pdf")


def nombre_zip(aamm, proceso):
    """('2605', 'R01P') -> 'Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip'."""
    ano, mes = _balance.ano_mes_de(aamm)
    if not ano or not proceso:
        raise ValueError("Falta el mes o el proceso del balance.")
    m = re.fullmatch(r"R(\d{2})([PD])", proceso, re.IGNORECASE)
    if m:
        fin = f"Reliquidación {m.group(1)} - {ETAPAS[m.group(2).upper()]}"
    else:
        fin = _SUELTOS.get(proceso.lower(), proceso)
    return f"Balance SSCC {mes.lower()} {ano} - {fin}.zip"


def es_comprimido_del_balance(nombre):
    """True si es el comprimido de un balance: el de ahora o uno anterior."""
    return bool(_RE_BALANCE.search(normalizar(nombre)))


def ruta_anterior(destino):
    """Con que nombre se guarda el que ya habia: el primer « - vN» libre, despues
    del numero mas alto, para que el orden diga cual es mas viejo."""
    destino = Path(destino)
    patron = re.compile(re.escape(destino.stem) + r" - v(\d+)", re.IGNORECASE)
    usados = [int(m.group(1)) for p in destino.parent.glob("*.zip")
              if (m := patron.fullmatch(p.stem))]
    return destino.with_name(f"{destino.stem} - v{max(usados, default=0) + 1}.zip")


def _archivos(carpeta):
    for p in sorted(Path(carpeta).rglob("*")):
        if (p.is_file() and not es_temporal(p.name)
                and p.suffix.lower() != ".tmp" and p.name.lower() != "thumbs.db"
                and not es_comprimido_del_balance(p.name)):
            yield p


def comprimir(carpeta, destino):
    """Arma ``destino`` con todo lo de ``carpeta``. Devuelve (cuantos archivos van,
    con que nombre quedo guardado el anterior o None).

    Se escribe en un .tmp y se renombra al final: si algo falla no queda un .zip a
    medias, y el que hubiera sigue como estaba. OSError dice que archivo fallo."""
    destino = Path(destino)
    anterior = None
    tmp = destino.with_name(destino.name + ".tmp")
    n = 0
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED,
                             strict_timestamps=False) as z:
            for p in _archivos(carpeta):
                tipo = (zipfile.ZIP_STORED if p.suffix.lower() in _YA_COMPRIMIDOS
                        else zipfile.ZIP_DEFLATED)
                try:
                    z.write(p, p.relative_to(carpeta), compress_type=tipo)
                except PermissionError as e:
                    raise OSError(f"No se pudo leer {p.name}. Ciérralo en Excel y "
                                  "vuelve a intentar.") from e
                n += 1
        if not n:
            raise OSError("La carpeta 00 Entregables está vacía.")
        if destino.exists():
            anterior = ruta_anterior(destino)
            os.rename(destino, anterior)
        os.rename(tmp, destino)
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass
    return n, anterior
