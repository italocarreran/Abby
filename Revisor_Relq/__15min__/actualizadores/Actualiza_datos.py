# ── Imports ─────────────────────────────────────────────────────────────────
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import json, sys, re, socket, os, traceback, unicodedata, time

def _morir(titulo, mensaje):
    """Aborta mostrando el motivo en una ventana. Sin esto, lanzado desde el
    Revisor con pythonw (sin consola) el script moriria callado y solo se veria
    que la ventana no aparece. No puede vivir en __comun__/: es justamente lo
    que avisa cuando __comun__/ es lo que falta."""
    try:
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror(titulo, mensaje)
        r.destroy()
    except Exception:
        pass
    print(f"{titulo}\n\n{mensaje}", file=sys.stderr)
    raise SystemExit(1)

# Implementaciones compartidas; los envoltorios conservan la interfaz historica.
# Va detras de _morir a proposito: lanzado por el Revisor con pythonw no hay
# consola, asi que un ImportError suelto moriria callado.
_RAIZ_COMUN = Path(__file__).resolve().parents[2]
if str(_RAIZ_COMUN) not in sys.path:
    sys.path.insert(0, str(_RAIZ_COMUN))
try:
    from __comun__ import config as _cfg
    from __comun__ import traspaso as _traspaso
    from __comun__ import texto as _texto
except ImportError as e:
    _morir("Falta la carpeta __comun__/",
           "No se pudieron cargar los modulos de __comun__/.\n\n"
           "Tiene que estar la carpeta '__comun__' adentro de Revisor_Relq.\n"
           "Baja el repositorio completo, no los .py sueltos.\n\n"
           f"Carpeta actual: {_RAIZ_COMUN}\n\nDetalle: {e}")

# La ventana chica comun de esta version (actualizadores/ventana_chica.py).
try:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "actualizadores"))
    from ventana_chica import VentanaChica
except ImportError as e:
    _morir("Falta ventana_chica.py",
           "No se pudo cargar actualizadores/ventana_chica.py.\n\n"
           "Copia la carpeta Revisor_Relq completa, no los .py sueltos.\n\n"
           f"Detalle: {e}")


# config.json es compartido con el Revisor y el resto de los actualizadores.
CONFIG_PATH = _cfg.carpeta_config() / "config.json"

get_usuario = _cfg.clave_equipo

# Modo 15 minutos: config.json se comparte con la version horaria, que vive en
# la misma raiz con el mismo __comun__/ y el mismo __config__/. Para que una no
# le pise a la otra la carpeta, el ultimo mes ni las rutas recordadas, todo lo
# de esta version va dentro de la clave SECCION_CONFIG, con la MISMA forma que
# el archivo entero ({equipo_usuario: {...}, "_valores": {...}}). Lo que hay
# afuera es de la horaria y no se toca. Se resuelve aca y no en __comun__/ a
# proposito: asi sirve cualquiera de las dos copias de esa carpeta.
# El valor tiene que ser el mismo en todos los scripts de esta version (lo
# comprueba revisor/test_seccion_config.py).
SECCION_CONFIG = "modo_15min"


def _seccion_config(todo):
    """La seccion de esta version dentro del archivo completo. Si existe pero
    no es un dict no se pisa: modificar() toma la excepcion como fallo y no
    escribe."""
    sec = todo.setdefault(SECCION_CONFIG, {})
    if not isinstance(sec, dict):
        raise TypeError(f"{SECCION_CONFIG} no es un dict")
    return sec


def leer_config():
    sec = _cfg.leer_todo(CONFIG_PATH).get(SECCION_CONFIG)
    data = sec.get(get_usuario(), {}) if isinstance(sec, dict) else {}
    return data if isinstance(data, dict) else {}


def _modificar_config(mutador):
    return _cfg.modificar(CONFIG_PATH, lambda todo: mutador(_seccion_config(todo)))


def guardar_config(data):
    return _modificar_config(
        lambda todo: todo.setdefault(get_usuario(), {}).update(data))

escribir_json = _cfg.escribir_json


# ── Traspaso desde el Revisor ───────────────────────────────────────────────
# El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1].
# Sin argumento el script funciona como siempre: busca los archivos solo.
TRASPASO_ORIGEN = _traspaso.ORIGEN
TRASPASO_VERSION_MAX = _traspaso.VERSION_ACTUAL

def leer_traspaso(argv):
    return _traspaso.leer_argumento(argv)

# ── Utilidades ──────────────────────────────────────────────────────────────
normalizar = _texto.suave_requerido

# ── Mapeos ───────────────────────────────────────────────────────────────────
# fila_det_origen: columna (letra) usada para detectar última fila en origen
# fila_det_destino: columna (letra) usada para detectar última fila en destino

MAPEO_SOBRECOSTOS_FD = [
    {
        "hoja_origen":    "CT Diario",
        "cols_origen":    [("D", "I")],
        "fila_ini_origen": 12,
        "fila_det_origen": "D",
        "hoja_destino":   "FD_CT",
        "cols_destino":   [("C", "H")],
        "fila_ini_destino": 12,
        "fila_det_destino": "C",
        "cols_formulas":  [("B", "B")],
    },
    {
        "hoja_origen":    "CPF Horario",
        "cols_origen":    [("B", "J")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CPF",
        "cols_destino":   [("C", "K")],
        "fila_ini_destino": 12,
        "fila_det_destino": "C",
        "cols_formulas":  [("B", "B"), ("L", "P")],
    },
    {
        "hoja_origen":    "CSF Horario",
        "cols_origen":    [("B", "H")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CSF",
        "cols_destino":   [("C", "I")],
        "fila_ini_destino": 12,
        "fila_det_destino": "C",
        "cols_formulas":  [("A", "B"), ("J", "M")],
    },
    {
        "hoja_origen":    "CTF Horario",
        "cols_origen":    [("B", "I")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CTF",
        "cols_destino":   [("C", "J")],
        "fila_ini_destino": 12,
        "fila_det_destino": "C",
        "cols_formulas":  [("A", "B"), ("K", "N")],
    },
    {
        "hoja_origen":    "CSF Horario",
        "cols_origen":    [("B", "D"), ("F", "F")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CSF_Disponibilidad",
        "cols_destino":   [("B", "E")],
        "fila_ini_destino": 12,
        "fila_det_destino": "B",
        "cols_formulas":  [("A", "A"), ("F", "H")],
    },
    {
        "hoja_origen":    "CTF Horario",
        "cols_origen":    [("B", "D"), ("G", "G")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CTF_Disponibilidad",
        "cols_destino":   [("B", "E")],
        "fila_ini_destino": 12,
        "fila_det_destino": "B",
        "cols_formulas":  [("A", "A"), ("F", "H")],
    },
]

# MAPEO_SOBRECOSTOS_CONSOLIDADO ("Traer Consolidado" desde el 02
# Consolidado_Tabulado a la hoja SOBRECOSTOS) se saco: en el modo 15 minutos
# el tabulado no existe.

# Planilla 3, modo 15 minutos: en las tres hojas el bloque que se pega empieza
# en la F (antes D / E / E). La forma de cada hoja, segun la usuaria:
#   CPF_FD: A:D formula | E "CPF" en toda la columna | F:N se pega | P:R formula
#   CSF_FD: A:B formula | C "CSF" | D:E formula | F:L se pega | N:O y Q:Y formula
#   CTF_FD: A:B formula | C "CTF" | D:E formula | F:M se pega | O:Q y S:Z formula
# El origen (SSCC_Desempeno) se lee igual que antes. La columna del rotulo fijo
# (E en CPF, C en CSF/CTF) va con las de formula: como ellas, solo se limpia
# lo que sobre abajo cuando el mes trae menos filas.
MAPEO_P3_FD = [
    {
        "hoja_origen":    "CPF Horario",
        "cols_origen":    [("B", "J")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "CPF_FD",
        "cols_destino":   [("F", "N")],
        "fila_ini_destino": 9,
        "fila_det_destino": "F",
        "cols_formulas":  [("A", "E"), ("P", "R")],
    },
    {
        "hoja_origen":    "CSF Horario",
        "cols_origen":    [("B", "H")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "CSF_FD",
        "cols_destino":   [("F", "L")],
        "fila_ini_destino": 9,
        "fila_det_destino": "F",
        "cols_formulas":  [("A", "E"), ("N", "O"), ("Q", "Y")],
    },
    {
        "hoja_origen":    "CTF Horario",
        "cols_origen":    [("B", "I")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "CTF_FD",
        "cols_destino":   [("F", "M")],
        "fila_ini_destino": 9,
        "fila_det_destino": "F",
        "cols_formulas":  [("A", "E"), ("O", "Q"), ("S", "Z")],
    },
]

MAPEO_P5_FD = [
    {
        "hoja_origen":    "CPF Horario",
        "cols_origen":    [("B", "J")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CPF",
        "cols_destino":   [("B", "J")],
        "fila_ini_destino": 7,
        "fila_det_destino": "B",
        "cols_formulas":  [("A", "A")],
    },
    {
        "hoja_origen":    "CSF Horario",
        "cols_origen":    [("B", "H")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CSF",
        "cols_destino":   [("B", "H")],
        "fila_ini_destino": 7,
        "fila_det_destino": "B",
        "cols_formulas":  [("A", "A")],
    },
    {
        "hoja_origen":    "CTF Horario",
        "cols_origen":    [("B", "I")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD_CTF",
        "cols_destino":   [("B", "I")],
        "fila_ini_destino": 7,
        "fila_det_destino": "B",
        "cols_formulas":  [("A", "A")],
    },
]

MAPEO_P6_FD = [
    {
        "hoja_origen":    "CT Diario",
        "cols_origen":    [("B", "B"), ("D", "I")],
        "fila_ini_origen": 12,
        "fila_det_origen": "B",
        "hoja_destino":   "FD",
        "cols_destino":   [("B", "H")],
        "fila_ini_destino": 7,
        "fila_det_destino": "B",
        "cols_formulas":  [],
    },
]

# ── Búsqueda de archivos ─────────────────────────────────────────────────────
def buscar_sscc_desempeno(carpeta_reliq: Path) -> Path | None:
    """FD está un nivel arriba de 02 CASO RELIQUIDACION."""
    carpeta_fd = carpeta_reliq.parent / "FD"
    if not carpeta_fd.exists():
        # Buscar case-insensitive
        for sub in carpeta_reliq.parent.iterdir():
            if sub.is_dir() and normalizar(sub.name) == "fd":
                carpeta_fd = sub
                break
        else:
            return None
    patron = re.compile(r"sscc_desempeno.*\.(xlsx|xlsm)$", re.IGNORECASE)
    candidatos = [f for f in carpeta_fd.iterdir()
                  if f.is_file() and patron.search(f.name) and not f.name.startswith("~$")]
    if not candidatos:
        return None
    candidatos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatos[0]

def buscar_sobrecostos_xlsm(carpeta_reliq: Path) -> Path | None:
    objetivo_carpeta = normalizar("01 sobrecostos")
    carpeta_sc = None
    for sub in carpeta_reliq.iterdir():
        if sub.is_dir() and normalizar(sub.name) == objetivo_carpeta:
            carpeta_sc = sub
            break
    if carpeta_sc is None:
        return None
    patron = re.compile(r"c[áa]lculo[_ ]sobrecostossscc.*\.xlsm$", re.IGNORECASE)
    candidatos = [f for f in carpeta_sc.iterdir()
                  if f.is_file() and patron.search(f.name) and not f.name.startswith("~$")]
    if not candidatos:
        return None
    candidatos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatos[0]

def buscar_sc_cfrec_coyailen(carpeta_reliq: Path) -> Path | None:
    """La salida de Reorganiza_SC_Cfrec.py: 01 Sobrecostos/SC_CfrecSinFD_*_para_coyailen.csv."""
    objetivo_carpeta = normalizar("01 sobrecostos")
    carpeta_sc = next((s for s in carpeta_reliq.iterdir() if s.is_dir()
                       and normalizar(s.name) == objetivo_carpeta), None)
    if carpeta_sc is None:
        return None
    patron = re.compile(r"^sc_cfrecsinfd_.*_para_coyailen\.csv$", re.IGNORECASE)
    candidatos = [f for f in carpeta_sc.iterdir() if f.is_file() and patron.search(f.name)]
    if not candidatos:
        return None
    return max(candidatos, key=lambda p: p.stat().st_mtime)

def buscar_planilla9(carpeta_reliq: Path, prefijo: str) -> Path | None:
    p9 = None
    for sub in carpeta_reliq.iterdir():
        if sub.is_dir() and "planilla 9" in normalizar(sub.name):
            p9 = sub
            break
    if p9 is None:
        return None
    prefijo_norm = normalizar(prefijo)
    candidatos = [
        f for f in p9.iterdir()
        if f.is_file() and f.suffix.lower() in (".xlsm", ".xlsx")
        and normalizar(f.name).startswith(prefijo_norm)
        and not f.name.startswith("~$")
    ]
    if not candidatos:
        return None
    candidatos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatos[0]

def buscar_reporte_cra(carpeta_reliq: Path) -> Path | None:
    """04 Planilla 9/Reporte_CRA_15min_AAMM.csv — origen del CO de "SC y CO"."""
    p9 = None
    for sub in carpeta_reliq.iterdir():
        if sub.is_dir() and "planilla 9" in normalizar(sub.name):
            p9 = sub
            break
    if p9 is None:
        return None
    candidatos = [f for f in p9.iterdir()
                  if f.is_file() and f.suffix.lower() == ".csv"
                  and normalizar(f.name).startswith("reporte_cra")]
    if not candidatos:
        return None
    candidatos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatos[0]

def buscar_prorrata(carpeta_reliq: Path) -> Path | None:
    """04 Planilla 9/Prorrata_Retiros_AAMM…"""
    p9 = None
    for sub in carpeta_reliq.iterdir():
        if sub.is_dir() and "planilla 9" in normalizar(sub.name):
            p9 = sub
            break
    if p9 is None:
        return None
    patron = re.compile(r"prorrata_retiros.*\.(xlsx|xlsm)$", re.IGNORECASE)
    candidatos = [f for f in p9.iterdir()
                  if f.is_file() and patron.search(f.name) and not f.name.startswith("~$")]
    if not candidatos:
        return None
    candidatos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatos[0]

# ── Lógica xlwings ───────────────────────────────────────────────────────────
def col_letra_a_num(letra: str) -> int:
    n = 0
    for c in letra.upper():
        n = n * 26 + (ord(c) - ord("A") + 1)
    return n

def expandir_cols(rangos: list) -> list:
    out = []
    for ini, fin in rangos:
        for n in range(col_letra_a_num(ini), col_letra_a_num(fin) + 1):
            out.append(n)
    return out

def ultima_fila(sheet, col_letra: str, desde: int) -> int:
    """Última fila con valor O fórmula en la columna, desde 'desde'."""
    col_num = col_letra_a_num(col_letra)
    ultima = sheet.cells.last_cell.row
    if ultima < desde:
        return desde - 1
    rng = sheet.range((desde, col_num), (ultima, col_num))
    fila = desde - 1
    # Leer fórmulas (devuelve la fórmula si la hay, valor si no)
    formulas = rng.formula
    if formulas is None:
        return desde - 1
    if not isinstance(formulas, (list, tuple)):
        formulas = [[formulas]]
    elif not isinstance(formulas[0], (list, tuple)):
        formulas = [[v] for v in formulas]
    for i, row in enumerate(formulas):
        v = row[0] if row else None
        if v not in (None, ""):
            fila = desde + i
    return fila

def sheet_last_row_col(sheet, col_num: int, desde: int) -> int:
    """Última fila con valor o fórmula en columna por número, desde 'desde'."""
    try:
        ultima = sheet.cells.last_cell.row
        if ultima < desde:
            return desde - 1
        rng = sheet.range((desde, col_num), (ultima, col_num))
        formulas = rng.formula
        if formulas is None:
            return desde - 1
        if not isinstance(formulas, (list, tuple)):
            formulas = [[formulas]]
        elif not isinstance(formulas[0], (list, tuple)):
            formulas = [[v] for v in formulas]
        fila = desde - 1
        for i, row in enumerate(formulas):
            v = row[0] if row else None
            if v not in (None, ""):
                fila = desde + i
        return fila
    except Exception:
        return desde - 1

def ultima_fila_usedrange(sheet, fila_ini: int) -> int:
    """Última fila usada en la hoja según UsedRange (incluye fórmulas y formatos)."""
    try:
        last = sheet.api.UsedRange.Row + sheet.api.UsedRange.Rows.Count - 1
        return max(fila_ini - 1, last)
    except Exception:
        return sheet.cells.last_cell.row

def _pair_dest(cols_origen: list, cols_destino: list) -> list:
    if len(cols_destino) == 1 and len(cols_origen) > 1:
        ini = col_letra_a_num(cols_destino[0][0])
        out = []
        cursor = ini
        for ori_par in cols_origen:
            ancho = col_letra_a_num(ori_par[1]) - col_letra_a_num(ori_par[0]) + 1
            out.append(cursor)
            cursor += ancho
        return out
    return [col_letra_a_num(par[0]) for par in cols_destino]

def fmt_tiempo(segundos):
    m, s = divmod(int(segundos), 60)
    h, m = divmod(m, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"

def _quitar_filtros(sh, log_func):
    """quitar_filtros vive en Actualiza_SC_CO.py (misma carpeta). Si no se puede
    cargar, se avisa y se sigue: no es motivo para no pegar."""
    try:
        from Actualiza_SC_CO import quitar_filtros
    except ImportError as e:
        log_func(f"     (no se revisan filtros: no se pudo cargar Actualiza_SC_CO.py: {e})")
        return 0
    return quitar_filtros(sh, log_func)

def aplicar_mapeo(app_xw, wb_o, wb_d, mapeo: list, log_func=print, progreso_func=None):
    """Aplica una lista de mapeos entre wb_o (origen) y wb_d (destino)."""
    total = len(mapeo)
    for idx, m in enumerate(mapeo, 1):
        pct = int(idx / total * 100)
        t_ini = time.time()
        log_func(f"  [{idx}/{total} - {pct}%] Actualizando {m['hoja_destino']} (desde {m['hoja_origen']})…")
        if progreso_func:
            progreso_func(idx - 1, total, f"Actualizando {m['hoja_destino']}")
        sh_o = wb_o.sheets[m["hoja_origen"]]
        sh_d = wb_d.sheets[m["hoja_destino"]]
        # Con un filtro puesto en el destino el pegado se corre de fila.
        _quitar_filtros(sh_d, log_func)

        fila_ini_o = m["fila_ini_origen"]
        fila_ini_d = m["fila_ini_destino"]

        # Detectar fin de datos en origen
        if m.get("detectar_fin_primera_vacia"):
            # Primera fila VACÍA en col_det_origen
            col_det_num = col_letra_a_num(m["fila_det_origen"])
            ultima_posible = sh_o.cells.last_cell.row
            rng_det = sh_o.range((fila_ini_o, col_det_num), (ultima_posible, col_det_num))
            vals_det = rng_det.value
            if not isinstance(vals_det, list):
                vals_det = [vals_det]
            fila_fin_o = fila_ini_o - 1
            for i, v in enumerate(vals_det):
                if v in (None, ""):
                    break
                fila_fin_o = fila_ini_o + i
        else:
            fila_fin_o = ultima_fila(sh_o, m["fila_det_origen"], fila_ini_o)

        if fila_fin_o < fila_ini_o:
            log_func("     sin datos en origen, se omite")
            continue

        cols_dest_nums = expandir_cols(m["cols_destino"])
        cols_form_nums = expandir_cols(m["cols_formulas"]) if m["cols_formulas"] else []
        dest_starts = _pair_dest(m["cols_origen"], m["cols_destino"])

        # Si hay filtro, leer columna de filtro y construir lista de filas válidas
        filas_validas = None  # None = todas; lista = subset filtrado
        if m.get("filtro_col") and m.get("filtro_valor") is not None:
            filtro_col_num = col_letra_a_num(m["filtro_col"])
            vals_filtro = sh_o.range((fila_ini_o, filtro_col_num),
                                      (fila_fin_o, filtro_col_num)).value
            if not isinstance(vals_filtro, list):
                vals_filtro = [vals_filtro]
            filas_validas = [i for i, v in enumerate(vals_filtro)
                             if v == m["filtro_valor"]]
            log_func(f"     filtro {m['filtro_col']}={m['filtro_valor']}: {len(filas_validas)} de {len(vals_filtro)} filas")

        # Pegar valores
        for ori_par, dest_ini in zip(m["cols_origen"], dest_starts):
            ori_ini = col_letra_a_num(ori_par[0])
            ori_fin = col_letra_a_num(ori_par[1])
            ancho = ori_fin - ori_ini + 1

            vals = sh_o.range((fila_ini_o, ori_ini), (fila_fin_o, ori_fin)).value
            # Normalizar a lista 2D
            n_total = fila_fin_o - fila_ini_o + 1
            if not isinstance(vals, list):
                vals = [[vals]]
            elif n_total == 1:
                vals = [vals] if not isinstance(vals[0], list) else vals
            elif ancho == 1:
                vals = [[v] for v in vals]

            # Aplicar filtro: tomar solo filas con índices válidos
            if filas_validas is not None:
                vals = [vals[i] for i in filas_validas if i < len(vals)]

            n_filas_pegar = len(vals)
            if n_filas_pegar == 0:
                continue
            fila_fin_d_nueva = fila_ini_d + n_filas_pegar - 1
            sh_d.range((fila_ini_d, dest_ini),
                       (fila_fin_d_nueva, dest_ini + ancho - 1)).value = vals

        # Definir n_filas_nuevas según filtro aplicado o no
        if filas_validas is not None:
            n_filas_nuevas = len(filas_validas)
        else:
            n_filas_nuevas = fila_fin_o - fila_ini_o + 1

        # Extender/recortar fórmulas para que calcen exactamente con las filas
        # pegadas (solo si el mapeo lo pide). Se replica la fórmula de la fila
        # modelo (fila_ini_d) hacia abajo; Excel ajusta las referencias relativas.
        # El borrado posterior recorta cualquier fórmula sobrante más abajo.
        if m.get("ajustar_formulas") and cols_form_nums and n_filas_nuevas >= 1:
            fila_fin_form = fila_ini_d + n_filas_nuevas - 1
            for c in cols_form_nums:
                f_modelo = sh_d.range((fila_ini_d, c)).formula
                if f_modelo in (None, ""):
                    continue
                sh_d.range((fila_ini_d, c), (fila_fin_form, c)).formula = f_modelo

        # Borrar todo debajo de lo pegado hasta UsedRange (cols destino + fórmulas)
        # solo si realmente hay algo abajo
        fila_ini_borrar = fila_ini_d + n_filas_nuevas
        try:
            fila_fin_borrar = sh_d.api.UsedRange.Row + sh_d.api.UsedRange.Rows.Count - 1
        except Exception:
            fila_fin_borrar = 0

        if fila_ini_borrar <= fila_fin_borrar:
            # Verificar que realmente hay contenido en alguna de las cols a borrar
            hay_contenido = False
            for c in cols_dest_nums + cols_form_nums:
                try:
                    rng_check = sh_d.range((fila_ini_borrar, c), (fila_fin_borrar, c))
                    vals = rng_check.formula
                    if vals is None:
                        continue
                    if not isinstance(vals, (list, tuple)):
                        vals = [vals]
                    elif vals and isinstance(vals[0], (list, tuple)):
                        vals = [r[0] for r in vals]
                    if any(v not in (None, "") for v in vals):
                        hay_contenido = True
                        break
                except Exception:
                    pass

            if hay_contenido:
                for c in cols_dest_nums + cols_form_nums:
                    sh_d.range((fila_ini_borrar, c), (fila_fin_borrar, c)).clear_contents()
                log_func(f"     filas pegadas: {n_filas_nuevas} | borrado fila {fila_ini_borrar} a {fila_fin_borrar} | {fmt_tiempo(time.time() - t_ini)}")
            else:
                log_func(f"     filas pegadas: {n_filas_nuevas} | nada que borrar abajo | {fmt_tiempo(time.time() - t_ini)}")
        else:
            log_func(f"     filas pegadas: {n_filas_nuevas} | nada que borrar abajo | {fmt_tiempo(time.time() - t_ini)}")

        if progreso_func:
            progreso_func(idx, total, f"Hoja {m['hoja_destino']} OK")

# ── SOBRECOSTOS desde SC sin FD (para Coyailen) ─────────────────────────────
# Modo 15 minutos (usuaria, 2026-10-29): la hoja SOBRECOSTOS de
# Cálculo_SobrecostosSSCC se llena con la salida de Reorganiza_SC_Cfrec.py,
# 01 Sobrecostos/SC_CfrecSinFD_AAMM_para_coyailen.csv (columnas A..R). Se pegan
# solo los datos (sin el encabezado del csv) desde A7, y se borra en A:R lo que
# quede abajo de la pegada anterior. Es lo que antes hacia "Traer Consolidado"
# desde el tabulado.
# Las formulas de S:EH se extienden o se recortan al largo de lo pegado,
# tomando como modelo la fila 7. Las columnas que en la fila 7 no tienen
# formula (vacias o con un valor fijo) no se tocan.
SOBRECOSTOS_COYAILEN = {
    "hoja_destino": "SOBRECOSTOS",
    "fila_ini": 7,
    "col_ini": "A",
    "col_fin": "R",
    "formulas_desde": "S",
    "formulas_hasta": "EH",
}

_RE_FECHA = re.compile(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$")
_RE_FECHA_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$")

def valor_csv(texto):
    """Texto del csv -> lo que se escribe en Excel. Los numeros van como numero
    (con punto decimal, que es como los escribe el csv: si se mandaran como
    texto, un Excel en español podria leer "3.5" como 35), las fechas
    DD-MM-AAAA / DD/MM/AAAA / AAAA-MM-DD como fecha, lo vacio como celda vacia
    y el resto tal cual."""
    from datetime import datetime
    t = (texto or "").strip()
    if t == "":
        return None
    try:
        if re.fullmatch(r"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?", t):
            return float(t)
    except ValueError:
        pass
    for rx, orden in ((_RE_FECHA, (2, 1, 0)), (_RE_FECHA_ISO, (0, 1, 2))):
        m = rx.match(t)
        if m:
            g = m.groups()
            a, mes, d = (int(g[i]) for i in orden)
            try:
                return datetime(a, mes, d, int(g[3] or 0), int(g[4] or 0), int(g[5] or 0))
            except ValueError:
                return t
    return t

def leer_csv_coyailen(ruta: Path, n_cols: int = 18) -> list:
    """Filas de datos (sin encabezado) del csv para Coyailen, ya convertidas y
    con n_cols columnas cada una. Sin filas vacias."""
    import csv as _csv, io as _io
    datos = Path(ruta).read_bytes()
    try:
        texto = datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = datos.decode("cp1252")
    filas = list(_csv.reader(_io.StringIO(texto, newline="")))[1:]
    out = []
    for f in filas:
        if not any(c.strip() for c in f):
            continue
        f = (f + [""] * n_cols)[:n_cols]
        out.append([valor_csv(c) for c in f])
    return out

def pegar_sobrecostos_coyailen(wb_d, ruta_csv: Path, cfg: dict = SOBRECOSTOS_COYAILEN,
                               log_func=print) -> int:
    """Pega el csv para Coyailen en la hoja SOBRECOSTOS desde A7 y borra en A:R
    lo que sobre de la pegada anterior. Las formulas de S:EH quedan del mismo
    largo que lo pegado (ver ajustar_formulas_al_largo). Devuelve cuantas
    filas pego."""
    t_ini = time.time()
    hoja = cfg["hoja_destino"]
    sh_d = next((sh for sh in wb_d.sheets if normalizar(sh.name) == normalizar(hoja)), None)
    if sh_d is None:
        raise RuntimeError(f"No está la hoja '{hoja}' en {wb_d.name}.")
    c_ini, c_fin = col_letra_a_num(cfg["col_ini"]), col_letra_a_num(cfg["col_fin"])
    n_cols = c_fin - c_ini + 1
    filas = leer_csv_coyailen(ruta_csv, n_cols)
    log_func(f"  {ruta_csv.name}: {len(filas)} filas")
    if not filas:
        raise RuntimeError(f"{ruta_csv.name} no trae datos.")
    _quitar_filtros(sh_d, log_func)
    f_ini = cfg["fila_ini"]
    viejo_fin = ultima_fila_usedrange(sh_d, f_ini)
    nuevo_fin = f_ini + len(filas) - 1
    sh_d.range((f_ini, c_ini), (nuevo_fin, c_fin)).value = filas
    if viejo_fin > nuevo_fin:
        sh_d.range((nuevo_fin + 1, c_ini), (viejo_fin, c_fin)).clear_contents()
        log_func(f"     borrado {cfg['col_ini']}{nuevo_fin + 1}:{cfg['col_fin']}{viejo_fin}")
    if cfg.get("formulas_desde"):
        ajustar_formulas_al_largo(sh_d, f_ini, nuevo_fin, viejo_fin,
                                  cfg["formulas_desde"], cfg["formulas_hasta"], log_func)
    log_func(f"     {hoja}!{cfg['col_ini']}{f_ini}:{cfg['col_fin']}{nuevo_fin} pegado "
             f"| {fmt_tiempo(time.time() - t_ini)}")
    return len(filas)

def ajustar_formulas_al_largo(sh, f_modelo, nuevo_fin, viejo_fin, col_desde, col_hasta,
                              log_func=print):
    """Deja cada columna de col_desde:col_hasta que tenga formula en la fila
    f_modelo con esa formula hasta nuevo_fin (Excel corre las referencias
    relativas, como al arrastrar) y borra lo que tenga debajo hasta viejo_fin.
    Las columnas sin formula en la fila modelo no se tocan. Devuelve cuantas
    columnas ajusto."""
    c0, c1 = col_letra_a_num(col_desde), col_letra_a_num(col_hasta)
    fila = sh.range((f_modelo, c0), (f_modelo, c1)).formula
    if not isinstance(fila, (list, tuple)):
        fila = [fila]
    elif fila and isinstance(fila[0], (list, tuple)):
        fila = fila[0]
    n = 0
    for i, f in enumerate(fila):
        if not (isinstance(f, str) and f.startswith("=")):
            continue
        c = c0 + i
        if nuevo_fin > f_modelo:
            sh.range((f_modelo, c), (nuevo_fin, c)).formula = f
        if viejo_fin > nuevo_fin:
            sh.range((nuevo_fin + 1, c), (viejo_fin, c)).clear_contents()
        n += 1
    log_func(f"     fórmulas {col_desde}:{col_hasta}: {n} columna(s) llevadas a la fila "
             f"{nuevo_fin}" + (f", borradas de {nuevo_fin + 1} a {viejo_fin}"
                               if viejo_fin > nuevo_fin else ""))
    return n

# ── Configuración Prorrata (pivot tabla→matriz) ──────────────────────────────
# Origen: hoja "Prorrata 15min" (en el modo horario era PRORRATA_HORARIA_TABULAR),
#   fila 2 en adelante. Mismas columnas que la horaria:
#   Col A: bloque de 15 min del mes | Col B: Suministrador | Col C: Prorrata
# Destino: hoja PRORRATA_RETIROS, matriz desde B8
#   B8='Hora' | C8,D8...=suministradores alfabético | B9,B10...=horas | resto=valores (0 si falta)
#
# MODO 15 MINUTOS: la columna A ya no es la hora del mes sino el bloque de 15
# minutos del mes (4 por hora). La matriz pasa de 744 filas maximas a
# 31 x 24 x 4 = 2976 (+4 si el mes trae el cambio de hora que agrega una hora).
# El pivote no cambia: agrupa por lo que venga en la columna A, sea hora o
# bloque. Lo que cambia es cuanto se borra antes de pegar y el control del
# largo (ver aplicar_prorrata).
BLOQUES_POR_HORA = 4
MAX_FILAS_PRORRATA = 31 * 24 * BLOQUES_POR_HORA + BLOQUES_POR_HORA   # 2980

PRORRATA_CONFIG = {
    "hoja_origen":   "Prorrata 15min",
    "fila_ini_origen": 2,
    "col_hora":      "A",
    "col_suministrador": "B",
    "col_valor":     "C",
    "hoja_destino":  "PRORRATA_RETIROS",
    "celda_inicio":  ("B", 8),       # esquina B8 donde va "Hora"
    "borrar_desde":  ("B", 8),       # rango a borrar antes de pegar
    # Las COLUMNAS a borrar siguen siendo B:EC: a la derecha las planillas 5 y
    # 6 tienen otros bloques (montos por suministrador) que no se tocan.
    # La FILA ya no es fija (antes 756, pensada para 744 horas): se borra hasta
    # donde llegue la matriz vieja o la nueva, la que sea mas larga.
    "borrar_hasta_col": "EC",
}


def _hoja_prorrata_origen(wb_o, nombre, log_func):
    """La hoja tabular del Prorrata_Retiros. Primero por su nombre exacto; si no,
    comparando normalizado (sin tildes, espacios ni guiones bajos, sin importar
    mayusculas), para que "PRORRATA_15MIN" o "prorrata 15 min" tambien sirvan.
    Si no calza ninguna se corta diciendo que hojas hay."""
    nombres = [sh.name for sh in wb_o.sheets]
    if nombre in nombres:
        return wb_o.sheets[nombre]
    cand = [n for n in nombres if _texto.clave(n) == _texto.clave(nombre)]
    if len(cand) == 1:
        log_func(f"  OJO: no está la hoja «{nombre}» tal cual; se usa «{cand[0]}».")
        return wb_o.sheets[cand[0]]
    raise ValueError(
        f"No se encontró la hoja «{nombre}» en el Prorrata_Retiros. "
        f"Hojas del archivo: {', '.join(nombres)}")


def aplicar_prorrata(app_xw, wb_o, wb_d, cfg: dict, log_func=print, progreso_func=None):
    """Transforma tabla larga (Hora,Suministrador,Valor) a matriz pivote en destino."""
    import time as _t
    t_ini = _t.time()
    log_func(f"  Leyendo {cfg['hoja_origen']}…")
    if progreso_func:
        progreso_func(0, 1, "Leyendo tabla de prorrata")

    sh_o = _hoja_prorrata_origen(wb_o, cfg["hoja_origen"], log_func)
    sh_d = wb_d.sheets[cfg["hoja_destino"]]
    _quitar_filtros(sh_d, log_func)

    fila_ini_o = cfg["fila_ini_origen"]
    c_hora = col_letra_a_num(cfg["col_hora"])
    c_sum  = col_letra_a_num(cfg["col_suministrador"])
    c_val  = col_letra_a_num(cfg["col_valor"])

    # Detectar fin de datos por col Hora (primera vacía). Se lee hasta el
    # used_range y no hasta la ultima fila de la hoja (1.048.576): en 15
    # minutos la tabla es 4 veces mas larga y leer la hoja entera sobra.
    ultima_posible = max(sh_o.used_range.last_cell.row, fila_ini_o)
    col_min = min(c_hora, c_sum, c_val)
    col_max = max(c_hora, c_sum, c_val)
    datos = sh_o.range((fila_ini_o, col_min), (ultima_posible, col_max)).value
    if not isinstance(datos, list):
        datos = [datos]
    if datos and not isinstance(datos[0], list):
        datos = [datos]

    # Índices relativos dentro del bloque leído
    idx_hora = c_hora - col_min
    idx_sum  = c_sum - col_min
    idx_val  = c_val - col_min

    # Construir diccionario {(hora, suministrador): valor}, recolectar horas y suministradores
    valores = {}
    horas = []
    horas_set = set()
    suministradores_set = set()
    for fila in datos:
        h = fila[idx_hora] if idx_hora < len(fila) else None
        if h in (None, ""):
            break  # primera fila vacía = fin de datos
        s = fila[idx_sum] if idx_sum < len(fila) else None
        v = fila[idx_val] if idx_val < len(fila) else None
        if s in (None, ""):
            continue
        valores[(h, s)] = v
        if h not in horas_set:
            horas_set.add(h)
            horas.append(h)
        suministradores_set.add(s)

    suministradores = sorted(suministradores_set)  # orden alfabético
    log_func(f"  {len(horas)} bloques × {len(suministradores)} suministradores")

    # Control del largo. Un mes de 15 minutos tiene entre 28 x 96 = 2688 y
    # 31 x 96 = 2976 bloques. 744 o menos es casi seguro un Prorrata_Retiros
    # HORARIO: se pega igual (puede ser a proposito), pero se avisa fuerte.
    if len(horas) > MAX_FILAS_PRORRATA:
        raise ValueError(
            f"La prorrata trae {len(horas)} bloques; el máximo de un mes de "
            f"15 minutos es {MAX_FILAS_PRORRATA}. Revisa el Prorrata_Retiros.")
    if len(horas) <= 31 * 24 + 1:
        log_func(f"  OJO: {len(horas)} filas de tiempo es el largo de una "
                 "prorrata HORARIA, no de 15 minutos. Revisa que el "
                 "Prorrata_Retiros sea el del modo nuevo.")

    # ── Borrar contenido previo ─────────────────────────────────────────────
    # Hasta la ultima fila de la matriz VIEJA (la columna B corrida desde la
    # fila del encabezado, hasta la primera vacia) o de la NUEVA, la que sea
    # mayor. Asi una planilla que todavia viene con el largo horario queda
    # limpia, y un mes mas corto no deja filas del mes anterior abajo.
    bc, br = cfg["borrar_desde"]
    ec = cfg["borrar_hasta_col"]
    col_b = col_letra_a_num(bc)
    tope = br + MAX_FILAS_PRORRATA + 10
    vieja = sh_d.range((br + 1, col_b), (tope, col_b)).value
    if not isinstance(vieja, list):
        vieja = [vieja]
    n_vieja = 0
    for v in vieja:
        if v in (None, ""):
            break
        n_vieja += 1
    er = br + max(n_vieja, len(horas))
    log_func(f"  Matriz anterior: {n_vieja} fila(s). Borrando {bc}{br}:{ec}{er}…")
    sh_d.range((br, col_b), (er, col_letra_a_num(ec))).clear_contents()

    # ── Construir matriz completa de una vez ─────────────────────────────────
    if progreso_func:
        progreso_func(0, 1, "Construyendo matriz de prorrata")
    col_ini_letra, fila_ini_d = cfg["celda_inicio"]
    col_ini_num = col_letra_a_num(col_ini_letra)

    # Fila de encabezado: ["Hora", sum1, sum2, ...]
    matriz = []
    matriz.append(["Hora"] + suministradores)
    # Filas de datos: [hora, val(s1), val(s2), ...]
    for h in horas:
        fila = [h]
        for s in suministradores:
            v = valores.get((h, s), 0)
            if v in (None, ""):
                v = 0
            fila.append(v)
        matriz.append(fila)

    n_filas = len(matriz)
    n_cols = len(suministradores) + 1

    # Escribir todo el bloque de una sola vez (rápido)
    log_func(f"  Escribiendo matriz {n_filas} filas × {n_cols} cols…")
    sh_d.range((fila_ini_d, col_ini_num)).value = matriz

    log_func(f"  Prorrata completada en {fmt_tiempo(_t.time() - t_ini)}")
    if progreso_func:
        progreso_func(1, 1, "Prorrata OK")

SIN_GUARDAR = ("Se actualizó, pero no se pudo guardar.\n\nEl libro quedó abierto en Excel "
               "con los cambios: usa «Guardar como» y déjalo en una carpeta de tu PC.")


def ejecutar_actualizacion(carpeta_reliq: Path, planilla: str,
                            hacer_fd: bool, hacer_otro: bool,
                            log_func=print, progreso_func=None,
                            rutas: dict | None = None,
                            hacer_sc_co: list | None = None,
                            guardar_en: Path | None = None) -> tuple[bool, list]:
    """
    planilla: 'sc' | 'p3' | 'p5' | 'p6'
    hacer_fd: actualizar FD
    hacer_sc_co: solo p5, subconjunto de ["SC", "CO"]: la hoja "SC y CO", con el
           motor de Actualiza_SC_CO.py (actualizar_en_libro) sobre el mismo
           libro abierto. Va despues de FD y prorrata.
    hacer_otro: p3/p5/p6=Prorrata. sc=hoja SOBRECOSTOS desde
                SC_CfrecSinFD_AAMM_para_coyailen.csv (reemplaza al "Traer
                Consolidado" del modo horario).
    rutas: dict del traspaso del Revisor. Las claves que vengan se usan tal
           cual y NO se vuelve a buscar el archivo; las que falten caen al
           buscar_* de siempre.
    guardar_en: ruta completa donde dejar el destino actualizado (Italo,
           2026-12-28: guardar en el disco compartido se corta al final). El
           original se abre de solo lectura y no se toca.
    Retorna (ok, lista_rutas_modificadas). (False, [ruta]) es que se actualizo
    pero no se pudo guardar: el libro queda abierto en Excel con los cambios.
    """
    try:
        import xlwings as xw
    except ImportError:
        log_func("ERROR: Falta instalar xlwings: pip install xlwings")
        return False, []

    rutas = rutas or {}

    def _resolver(clave: str, buscador, etiqueta: str) -> Path | None:
        """Prefiere la ruta que manda el Revisor; si no vino, la busca."""
        dada = rutas.get(clave)
        if dada:
            p = Path(dada)
            if p.is_file():
                log_func(f"  {etiqueta}: ruta recibida del Revisor")
                return p
            log_func(f"  OJO: la ruta de {etiqueta} que mandó el Revisor no existe:")
            log_func(f"       {p}")
            log_func(f"       se busca el archivo como en modo manual.")
        return buscador()

    app_xw = None
    libros = {}
    rutas_ok = []

    try:
        # Excel invisible para máxima velocidad
        app_xw = xw.App(visible=False, add_book=False)
        app_xw.display_alerts = False
        app_xw.screen_updating = False

        # ── Abrir archivos necesarios ────────────────────────────────────────
        ruta_sscc = _resolver("sscc_desempeno",
                              lambda: buscar_sscc_desempeno(carpeta_reliq),
                              "SSCC_Desempeno")
        ruta_destino = None

        if planilla == "sc":
            ruta_destino = _resolver(
                "calculo_sscc_maestro",
                lambda: buscar_sobrecostos_xlsm(carpeta_reliq),
                "Cálculo_SobrecostosSSCC")
        elif planilla == "p3":
            ruta_destino = _resolver(
                "p3", lambda: buscar_planilla9(carpeta_reliq, "3_remuneracion_subastas"),
                "3_REMUNERACIÓN_SUBASTAS")
        elif planilla == "p5":
            ruta_destino = _resolver(
                "p5", lambda: buscar_planilla9(carpeta_reliq, "5_remuneracion_cra"),
                "5_REMUNERACIÓN_CRA")
        elif planilla == "p6":
            ruta_destino = _resolver(
                "p6", lambda: buscar_planilla9(carpeta_reliq, "6_remuneracion_rea"),
                "6_REMUNERACIÓN_REA")

        if ruta_destino is None or not ruta_destino.exists():
            log_func("ERROR: No se encontró archivo destino.")
            app_xw.quit()
            return False, []

        log_func(f"Abriendo archivo destino (puede tardar)…")
        log_func(f"  {ruta_destino.name}")
        wb_d = app_xw.books.open(str(ruta_destino), update_links=False,
                                 read_only=guardar_en is not None)
        wb_d.app.calculation = "manual"
        libros["destino"] = wb_d
        log_func("Destino abierto ✓")

        # ── FD ───────────────────────────────────────────────────────────────
        if hacer_fd:
            if ruta_sscc is None or not ruta_sscc.exists():
                log_func("ERROR: No se encontró SSCC_Desempeno.")
                raise FileNotFoundError("SSCC_Desempeno no encontrado")

            if "sscc" not in libros:
                log_func(f"Abriendo origen SSCC_Desempeno (puede tardar)…")
                log_func(f"  {ruta_sscc.name}")
                libros["sscc"] = app_xw.books.open(str(ruta_sscc), read_only=True, update_links=False)
                log_func("Origen SSCC abierto ✓")

            mapeo_fd = {
                "sc": MAPEO_SOBRECOSTOS_FD,
                "p3": MAPEO_P3_FD,
                "p5": MAPEO_P5_FD,
                "p6": MAPEO_P6_FD,
            }[planilla]

            log_func("── Actualizando FD ──")
            aplicar_mapeo(app_xw, libros["sscc"], wb_d, mapeo_fd, log_func, progreso_func)
            rutas_ok.append(ruta_destino)

        # ── Prorrata (p3, p5, p6) ────────────────────────────────────────────
        if hacer_otro and planilla in ("p3", "p5", "p6"):
            ruta_prorrata = _resolver("prorrata_retiros",
                                      lambda: buscar_prorrata(carpeta_reliq),
                                      "Prorrata_Retiros")
            if ruta_prorrata is None or not ruta_prorrata.exists():
                log_func("ERROR: No se encontró Prorrata_Retiros.")
                raise FileNotFoundError("Prorrata_Retiros no encontrado")

            if "prorrata" not in libros:
                log_func(f"Abriendo origen Prorrata_Retiros (puede tardar)…")
                log_func(f"  {ruta_prorrata.name}")
                libros["prorrata"] = app_xw.books.open(str(ruta_prorrata), read_only=True, update_links=False)
                log_func("Origen Prorrata abierto ✓")

            log_func("── Actualizando Prorrata ──")
            aplicar_prorrata(app_xw, libros["prorrata"], wb_d, PRORRATA_CONFIG, log_func, progreso_func)
            if ruta_destino not in rutas_ok:
                rutas_ok.append(ruta_destino)

        # ── SOBRECOSTOS desde SC sin FD para Coyailen (solo sc) ──────────────
        if hacer_otro and planilla == "sc":
            ruta_coy = _resolver("sc_cfrec_coyailen",
                                 lambda: buscar_sc_cfrec_coyailen(carpeta_reliq),
                                 "SC_CfrecSinFD_para_coyailen")
            if ruta_coy is None or not ruta_coy.exists():
                log_func("ERROR: No se encontró SC_CfrecSinFD_*_para_coyailen.csv en "
                         "01 Sobrecostos (se arma con «Generar para Coyailen»).")
                raise FileNotFoundError("SC_CfrecSinFD_para_coyailen no encontrado")
            log_func("── Actualizando SOBRECOSTOS (SC sin FD para Coyailen) ──")
            pegar_sobrecostos_coyailen(wb_d, ruta_coy, log_func=log_func)
            if ruta_destino not in rutas_ok:
                rutas_ok.append(ruta_destino)

        # ── SC y CO (solo p5) ────────────────────────────────────────────────
        # Antes era un boton aparte en el Revisor (Actualiza_SC_CO.py). Ahora es
        # una casilla mas de la planilla 5, pero el motor sigue siendo UNO solo:
        # se importa de Actualiza_SC_CO.py, que vive en esta misma carpeta.
        if hacer_sc_co and planilla == "p5":
            try:
                import Actualiza_SC_CO as _scco
            except ImportError as e:
                log_func("ERROR: no se pudo cargar Actualiza_SC_CO.py, que tiene "
                         "que estar en la misma carpeta que este script.")
                raise RuntimeError(f"Falta Actualiza_SC_CO.py: {e}")
            rutas_scco = {}
            if "SC" in hacer_sc_co:
                rutas_scco["SC"] = _resolver(
                    "calculo_sscc_maestro",
                    lambda: buscar_sobrecostos_xlsm(carpeta_reliq),
                    "Cálculo_SobrecostosSSCC (origen SC)")
            if "CO" in hacer_sc_co:
                rutas_scco["CO"] = _resolver(
                    "reporte_cra", lambda: buscar_reporte_cra(carpeta_reliq),
                    "Reporte_CRA_15min (origen CO)")
            for cual, r in rutas_scco.items():
                if r is None or not Path(r).exists():
                    log_func(f"ERROR: no se encontró el origen de {cual}.")
                    raise FileNotFoundError(f"Origen de {cual} no encontrado")

            def _prog(a, t=100, m=None):
                if progreso_func:
                    progreso_func(a, t, m or "SC y CO")

            log_func("── Actualizando SC y CO ──")
            _, n_sc, n_co, avisos = _scco.actualizar_en_libro(
                app_xw, wb_d, rutas_scco, list(hacer_sc_co), None, log_func, _prog)
            log_func(f"  SC y CO: {n_sc} SC + {n_co} CO = {n_sc + n_co} filas"
                     + (f" | {len(avisos)} aviso(s), ver arriba" if avisos else ""))
            if ruta_destino not in rutas_ok:
                rutas_ok.append(ruta_destino)

        # ── Cerrar orígenes (no el destino) ─────────────────────────────────
        log_func("Cerrando orígenes…")
        for key in ("sscc", "prorrata"):
            if key in libros:
                libros[key].close()

        # Restaurar cálculo automático y recalcular
        log_func("Recalculando fórmulas…")
        wb_d.app.calculation = "automatic"

        # Guardar el archivo con los cambios aplicados
        if guardar_en is not None:
            log_func(f"Guardando en {guardar_en}…")
            rutas_ok = [guardar_en]
        else:
            log_func("Guardando archivo…")
        guardado = True
        try:
            wb_d.save(str(guardar_en) if guardar_en is not None else None)
            log_func("Archivo guardado ✓")
        except Exception as e:
            # No se cierra: se perderia todo lo que ya se actualizo.
            guardado = False
            log_func(f"ERROR al guardar: {e}")
            log_func("El libro queda abierto en Excel con los cambios. Usa «Guardar "
                     "como» y déjalo en una carpeta de tu PC.")

        # Hacer visible — SIN UserControl/Interactive que rompen detección de cambios
        log_func("Mostrando archivo en Excel…")
        app_xw.api.Visible = True
        app_xw.screen_updating = True
        app_xw.display_alerts = True
        wb_d.activate()

        # Liberar referencias pero NO setear app_xw=None ni hacer gc.collect.
        # xlwings mantiene el handle de Excel vivo internamente; al salir de la
        # función Python suelta sus refs y Excel queda como proceso autónomo
        # que SÍ detecta modificaciones del usuario.
        libros.clear()
        wb_d = None

        return guardado, rutas_ok

    except Exception as e:
        tb = traceback.format_exc()
        log_func(f"EXCEPCIÓN: {e}")
        try:
            for wb in libros.values():
                try:
                    wb.close()
                except Exception:
                    pass
            if app_xw is not None:
                app_xw.quit()
        except Exception:
            pass
        return False, []

def ejecutar_en_hilo(*args, **kwargs):
    """ejecutar_actualizacion desde un hilo que no es el de la ventana: COM
    (xlwings) hay que inicializarlo en cada hilo. Asi la ventana no se congela
    mientras corre (usuaria, 2026-10-30)."""
    try:
        import pythoncom
    except ImportError:
        pythoncom = None
    if pythoncom is not None:
        pythoncom.CoInitialize()
    try:
        return ejecutar_actualizacion(*args, **kwargs)
    finally:
        if pythoncom is not None:
            pythoncom.CoUninitialize()

# ── Ventana ──────────────────────────────────────────────────────────────────
def main():
    cfg = leer_config()
    traspaso = leer_traspaso(sys.argv)
    # modo["traspaso"] se apaga si el usuario elige otra carpeta a mano: desde
    # ese momento la ventana vuelve a buscar los archivos por su cuenta.
    modo = {"traspaso": traspaso is not None}

    v = VentanaChica("Actualizar data — planillas 3, 5 y 6",
                     "Elige la planilla y marca qué traer. Los Excel destino tienen "
                     "que estar cerrados.", traspaso, alto=470)
    var_carpeta = tk.StringVar(
        value=(traspaso or {}).get("carpeta_reliq") or cfg.get("carpeta_reliq", ""))
    # El Revisor manda desde qué archivo se apretó el botón: se preselecciona.
    plan_ini = (traspaso or {}).get("planilla")
    # Cálculo_SobrecostosSSCC tiene su propia ventana (Actualiza_Sobrecostos.py).
    var_planilla = tk.StringVar(value=plan_ini if plan_ini in ("p3", "p5", "p6") else "p3")

    # Viniendo del Revisor las casillas arrancan en blanco a propósito: el
    # usuario tiene que decir qué quiere actualizar. A mano, FD premarcado.
    fd_ini = not modo["traspaso"]
    opciones = {k: {"fd": tk.BooleanVar(value=fd_ini), "otro": tk.BooleanVar(value=False)}
                for k in ("p3", "p5", "p6")}
    opciones["p5"]["sc"] = tk.BooleanVar(value=False)
    opciones["p5"]["co"] = tk.BooleanVar(value=False)

    rutas_v = {
        "p3": {"destino": tk.StringVar(), "sscc": tk.StringVar(), "prorrata": tk.StringVar()},
        "p5": {"destino": tk.StringVar(), "sscc": tk.StringVar(), "prorrata": tk.StringVar(),
               "sc_origen": tk.StringVar(), "co_origen": tk.StringVar()},
        "p6": {"destino": tk.StringVar(), "sscc": tk.StringVar(), "prorrata": tk.StringVar()},
    }
    # Claves del JSON de traspaso que alimentan cada archivo de la ventana.
    MAPA_TRASPASO = {
        "p3": {"destino": "p3", "sscc": "sscc_desempeno", "prorrata": "prorrata_retiros"},
        "p5": {"destino": "p5", "sscc": "sscc_desempeno", "prorrata": "prorrata_retiros",
               "sc_origen": "calculo_sscc_maestro", "co_origen": "reporte_cra"},
        "p6": {"destino": "p6", "sscc": "sscc_desempeno", "prorrata": "prorrata_retiros"},
    }

    # ── planilla (una sola) ─────────────────────────────────────────────────
    fr_rb = tk.Frame(v.cuerpo)
    fr_rb.pack(fill="x", pady=(4, 0))
    frames = {}
    for k, et in (("p3", "Planilla 3"), ("p5", "Planilla 5"), ("p6", "Planilla 6")):
        tk.Radiobutton(fr_rb, text=et, variable=var_planilla, value=k,
                       font=("Segoe UI", 9, "bold"),
                       command=lambda: mostrar()).pack(side="left", padx=(0, 8))

    def armar(k, titulo):
        fr = tk.LabelFrame(v.cuerpo, text=titulo, font=("Segoe UI", 8, "bold"),
                           padx=6, pady=2)
        frames[k] = fr
        v.archivo(fr, "Destino", rutas_v[k]["destino"])
        v.casilla(fr, "FD", opciones[k]["fd"], "desde SSCC_Desempeno")
        v.archivo(fr, "", rutas_v[k]["sscc"], sangria=24)
        v.casilla(fr, "Prorrata", opciones[k]["otro"], "desde Prorrata_Retiros")
        v.archivo(fr, "", rutas_v[k]["prorrata"], sangria=24)
        if k == "p5":
            # Hoja "SC y CO": SC y CO por separado; el que no se marca se
            # conserva (ver Actualiza_SC_CO.py).
            v.casilla(fr, "SC", opciones[k]["sc"], 'hoja "SC y CO", desde Cálculo_Sobrecostos')
            v.archivo(fr, "", rutas_v[k]["sc_origen"], sangria=24)
            v.casilla(fr, "CO", opciones[k]["co"], 'hoja "SC y CO", desde Reporte_CRA')
            v.archivo(fr, "", rutas_v[k]["co_origen"], sangria=24)

    armar("p3", "3_REMUNERACIÓN_SUBASTAS_E_ID")
    armar("p5", "5_REMUNERACIÓN_CRA")
    armar("p6", "6_REMUNERACIÓN_REA_Y_CO_ERNC")

    def mostrar():
        for k, fr in frames.items():
            if k == var_planilla.get():
                fr.pack(fill="x", pady=(4, 0))
            else:
                fr.pack_forget()

    # Abajo de las tres planillas: vale para la que este elegida.
    fr_g = tk.Frame(v.cuerpo)
    fr_g.pack(side="bottom", fill="x", pady=(4, 0))
    en_otra = v.otra_carpeta(fr_g, cfg.get("carpeta_guardar", ""),
                             lambda r: guardar_config({"carpeta_guardar": r}))

    # ── rutas ───────────────────────────────────────────────────────────────
    def refrescar(*_):
        if modo["traspaso"]:
            dadas = traspaso.get("rutas", {})
            for plan, subs in MAPA_TRASPASO.items():
                for sub, clave in subs.items():
                    rutas_v[plan][sub].set(dadas.get(clave) or "[el Revisor no lo mandó]")
            return
        ruta = var_carpeta.get()
        if not ruta or not Path(ruta).is_dir():
            for subs in rutas_v.values():
                for x in subs.values():
                    x.set("[elige la carpeta 02 CASO RELIQUIDACION]")
            return
        reliq = Path(ruta)

        def poner(x, r, falta):
            x.set(str(r) if r else f"[{falta} no encontrado]")

        sscc = buscar_sscc_desempeno(reliq)
        sc = buscar_sobrecostos_xlsm(reliq)
        prorrata = buscar_prorrata(reliq)
        for k in rutas_v:
            poner(rutas_v[k]["sscc"], sscc, "SSCC_Desempeno")
        for k in ("p3", "p5", "p6"):
            poner(rutas_v[k]["prorrata"], prorrata, "Prorrata_Retiros")
        poner(rutas_v["p5"]["sc_origen"], sc, "Cálculo_SobrecostosSSCC")
        poner(rutas_v["p5"]["co_origen"], buscar_reporte_cra(reliq), "Reporte_CRA_15min")
        poner(rutas_v["p3"]["destino"], buscar_planilla9(reliq, "3_remuneracion_subastas"),
              "3_REMUNERACIÓN_SUBASTAS")
        poner(rutas_v["p5"]["destino"], buscar_planilla9(reliq, "5_remuneracion_cra"),
              "5_REMUNERACIÓN_CRA")
        poner(rutas_v["p6"]["destino"], buscar_planilla9(reliq, "6_remuneracion_rea"),
              "6_REMUNERACIÓN_REA")

    def sel_carpeta():
        ini = var_carpeta.get()
        ruta = filedialog.askdirectory(title="Selecciona 02 CASO RELIQUIDACION",
                                       initialdir=ini if ini and Path(ini).is_dir() else "")
        if ruta:
            var_carpeta.set(ruta)
            guardar_config({"carpeta_reliq": ruta})
            # Si el usuario elige carpeta a mano, manda él, no el traspaso.
            modo["traspaso"] = False
            refrescar()

    # ── ejecutar ────────────────────────────────────────────────────────────
    def ejecutar():
        ruta = var_carpeta.get()
        # Con traspaso las rutas son absolutas y la carpeta solo es respaldo.
        if not modo["traspaso"] and (not ruta or not Path(ruta).is_dir()):
            messagebox.showerror("Error", "Elige la carpeta 02 CASO RELIQUIDACION.")
            return
        plan = var_planilla.get()
        hacer_fd = opciones[plan]["fd"].get()
        hacer_otro = opciones[plan]["otro"].get()
        hacer_sc_co = [c for c, k in (("SC", "sc"), ("CO", "co"))
                       if k in opciones[plan] and opciones[plan][k].get()]
        if not hacer_fd and not hacer_otro and not hacer_sc_co:
            messagebox.showwarning("Aviso", "Marca al menos una opción.")
            return
        destino = rutas_v[plan]["destino"].get()
        guardar_en = None if destino.startswith("[") else en_otra(destino)
        if guardar_en is False:
            return
        v.limpiar_log()
        v.log(f"Planilla: {plan} | FD: {hacer_fd} | Otro: {hacer_otro}"
              + (f" | SC y CO: {'+'.join(hacer_sc_co)}" if hacer_sc_co else ""))

        def trabajo():
            return ejecutar_en_hilo(
                Path(ruta) if ruta else Path("."), plan, hacer_fd, hacer_otro,
                log_func=v.log, progreso_func=lambda a, t=100, m=None: v.estado(m or ""),
                rutas=traspaso.get("rutas") if modo["traspaso"] else None,
                hacer_sc_co=hacer_sc_co, guardar_en=guardar_en)

        def fin(r):
            ok, rutas = r
            if ok and rutas:
                v.var_estado.set(f"Listo en {v.var_tiempo.get()}")
                messagebox.showinfo("Listo", "Actualizado (queda abierto en Excel):\n\n"
                                    + "\n".join(Path(x).name for x in rutas)
                                    + (f"\n\nGuardado en:\n{guardar_en.parent}\n\nEl de 04 "
                                       "Planilla 9 sigue sin cambios. Cierra este en Excel y "
                                       "cópialo allá." if guardar_en else ""))
            elif rutas:
                v.var_estado.set("No se pudo guardar: quedó abierto en Excel")
                messagebox.showerror("No se pudo guardar", SIN_GUARDAR)
            elif not ok:
                v.var_estado.set("Terminó con errores — revisa el log")
                messagebox.showerror("Error", "Hubo un error. Revisa el log.")

        # En un hilo aparte (con COM inicializado ahí): la ventana sigue
        # respondiendo y el log se puede mover mientras corre.
        v.correr(trabajo, fin, boton=btn, estado="Iniciando…")

    btn = v.boton("EJECUTAR", ejecutar, principal=True)
    v.boton("Carpeta…", sel_carpeta)
    v.boton("Salir", v.root.destroy)
    refrescar()
    mostrar()
    v.iniciar()


if __name__ == "__main__":
    main()
