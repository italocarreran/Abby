"""«Comprimir entregables»: ``00 Entregables`` en un .zip con el nombre del balance.

    Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip

Queda en la carpeta del caso, al lado de ``00 Entregables`` (Italo, 2026-12-29).
"""

import os
from pathlib import Path
import re
import zipfile

from __comun__ import balance as _balance

from .archivos import es_temporal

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


def _archivos(carpeta):
    for p in sorted(Path(carpeta).rglob("*")):
        if (p.is_file() and not es_temporal(p.name)
                and p.suffix.lower() != ".tmp" and p.name.lower() != "thumbs.db"):
            yield p


def comprimir(carpeta, destino):
    """Arma ``destino`` con todo lo de ``carpeta`` y devuelve cuantos archivos van.

    Se escribe en un .tmp y se renombra al final: si algo falla no queda un .zip a
    medias, y el que hubiera sigue como estaba. OSError dice que archivo fallo."""
    destino = Path(destino)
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
        os.replace(tmp, destino)
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass
    return n
