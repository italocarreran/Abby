# -*- coding: utf-8 -*-
"""El balance del caso: AÑO_MES_PROCESO.

Lo usan los dos Revisores (el horario y el de 15 minutos) para el recuadro
«Balance del caso», que es el de la ventana del BESS
(``Balance_SSCC/Balance_BESS.py``): tres casillas que se leen
«2026_Enero_R01D», la ruta del balance al lado y los
botones «Ir a este balance», «Examinar» y «Bloquear caso».

Lo que cambia por dentro:

* **Los procesos** son los de ``PROCESOS_FIJOS``. Para sumar uno para todos
  basta con agregarlo ahi; cada usuario puede sumar los suyos (Definitivo,
  R02P...) con «+ Agregar más...».
* **Una carpeta por balance**, no por mes: la reliquidacion preliminar y la
  definitiva del mismo mes son dos casos. Se recuerdan en
  ``carpetas_por_balance`` (``{"2601_R01D": ruta}``) del
  config.json. ``carpetas_por_mes`` se sigue escribiendo; una carpeta anotada
  solo por mes (de antes de que hubiera proceso) se ofrece para el proceso que
  se elija, preguntando (``carpeta_sin_proceso``).
* **El estado de las verificaciones va por balance** (usuaria): en
  ``__config__/AAAA/MM Mes/<Proceso>/``. Un caso sin proceso sigue en
  ``__config__/AAAA/MM Mes/``, donde ya estaba. La primera vez que un balance
  toma una carpeta que ya era de ese mes, o de otro proceso de ese mes, se
  COPIA su estado (no se mueve ni se borra nada).
* **Bloqueo**: como en el BESS, un archivo ``CASO_BLOQUEADO.txt`` en la
  carpeta del caso, asi viaja con ella y lo ve cualquiera que la abra.

Por dentro los Revisores siguen usando el AAMM («2601»), que sale del año y el
mes. Solo biblioteca estandar; sin tkinter, para poder probarlo sin pantalla.
"""

import shutil
import time
import unicodedata
from pathlib import Path

from __comun__ import texto as _texto

ANO_INICIAL = 2025

MESES = (
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
    "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
)

# Los que estan siempre, en los dos Revisores (Italo, 2026-12-23). Los demas
# (Definitivo, R02P...) los agrega cada usuario con el "+" de la lista y quedan
# en config.json (clave CLAVE_PROCESOS). El nombre es tambien el de la carpeta
# del estado: para cambiar uno, anotar el anterior en PROCESOS_RENOMBRADOS.
PROCESOS_FIJOS = ("R01P", "R01D")
PROCESOS_RENOMBRADOS = {
    "Reliquidación Preliminar": "R01P",
    "Reliquidación Definitiva": "R01D",
}
OPCION_AGREGAR_PROCESO = "+ Agregar más..."
CLAVE_PROCESOS = "procesos"
CLAVE_CARPETAS = "carpetas_por_balance"

ARCHIVO_BLOQUEO = "CASO_BLOQUEADO.txt"


# ── Año, mes y proceso ──────────────────────────────────────────────────────

def anos_disponibles(ano_actual=None, extra=()):
    """['2025', '2026', ...] hasta el año de hoy, mas los años de 'extra'
    (los de balances ya recordados) aunque sean de antes de ANO_INICIAL."""
    actual = int(ano_actual or time.localtime().tm_year)
    anos = set(range(ANO_INICIAL, max(actual, ANO_INICIAL) + 1))
    for a in extra:
        try:
            anos.add(int(a))
        except (TypeError, ValueError):
            pass
    return [str(a) for a in sorted(anos)]


def aamm_de(ano, mes):
    """('2026', 'Enero') -> '2601'. '' si falta algo o no es valido."""
    try:
        numero = MESES.index(str(mes)) + 1
        ano = int(ano)
    except (ValueError, TypeError):
        return ""
    return f"{ano % 100:02d}{numero:02d}"


def ano_mes_de(aamm):
    """'2601' -> ('2026', 'Enero'). ('', '') si no es un AAMM."""
    aamm = str(aamm or "").strip()
    if len(aamm) != 4 or not aamm.isdigit() or not 1 <= int(aamm[2:]) <= 12:
        return "", ""
    return str(2000 + int(aamm[:2])), MESES[int(aamm[2:]) - 1]


def nombre_balance(ano, mes, proceso):
    """'2026_Enero_Definitivo' (lo que falte no se escribe)."""
    return "_".join(str(p) for p in (ano, mes, proceso) if p)


def clave_balance(aamm, proceso):
    """'2601_Definitivo'; solo '2601' si no hay proceso."""
    aamm = str(aamm or "").strip()
    return f"{aamm}_{proceso}" if aamm and proceso else aamm


def partir_clave(clave):
    """'2601_Definitivo' -> ('2601', 'Definitivo'); '2601' -> ('2601', '')."""
    aamm, _, proceso = str(clave or "").strip().partition("_")
    return aamm, proceso


def nombre_de_clave(clave):
    """'2601_Definitivo' -> '2026_Enero_Definitivo'."""
    aamm, proceso = partir_clave(clave)
    ano, mes = ano_mes_de(aamm)
    return nombre_balance(ano, mes, proceso) if ano else str(clave)


def limpiar_proceso(texto):
    """El nombre de un proceso: letras, numeros, guiones y espacios simples (es
    tambien el nombre de una carpeta). '' si no queda nada."""
    texto = unicodedata.normalize("NFC", str(texto or ""))
    limpio = "".join(c for c in texto if c.isalnum() or c in "- ")
    return " ".join(limpio.split())


def _nombre_actual(proceso):
    """'Reliquidación Definitiva' -> 'R01D'; los demas quedan igual."""
    for viejo, nuevo in PROCESOS_RENOMBRADOS.items():
        if str(proceso).lower() == viejo.lower():
            return nuevo
    return proceso


def procesos_de(cfg):
    """Los fijos, los que agrego este usuario y los que ya tienen un balance
    guardado (asi lo anotado con un nombre que dejo de ser fijo, como el
    «Definitivo» que tuvo el de 15 min, se sigue pudiendo abrir)."""
    cfg = cfg or {}
    extra = cfg.get(CLAVE_PROCESOS)
    candidatos = list(extra) if isinstance(extra, list) else []
    candidatos += [partir_clave(k)[1] for k in carpetas_de(cfg)]
    candidatos.append(cfg.get("proceso"))
    procesos = list(PROCESOS_FIJOS)
    for p in candidatos:
        p = limpiar_proceso(p)
        if p and p.lower() not in (x.lower() for x in procesos):
            procesos.append(p)
    return procesos


def con_proceso_nuevo(cfg, texto):
    """(proceso, lista_para_guardar_o_None). La lista es None si el proceso
    ya estaba (no hay que escribir nada); proceso '' si el texto no sirve."""
    nuevo = _nombre_actual(limpiar_proceso(texto))
    if not nuevo:
        return "", None
    procesos = procesos_de(cfg)
    for p in procesos:
        if p.lower() == nuevo.lower():
            return p, None
    return nuevo, [p for p in procesos if p not in PROCESOS_FIJOS] + [nuevo]


def proceso_en_el_nombre(ruta, procesos=PROCESOS_FIJOS):
    """El proceso que dice el nombre de la carpeta, o '' si no dice ninguno
    (o dice mas de uno). Se mira la carpeta y la de arriba: la del caso
    suele llamarse siempre «02 CASO RELIQUIDACION»."""
    p = Path(str(ruta or ""))
    for nombre in (_plano(p.name), _plano(p.parent.name)):
        hallados = [x for x in procesos if _plano(x) in nombre]
        # «Definitivo 2» tambien contiene «Definitivo»: gana el
        # nombre mas completo.
        hallados = [x for x in hallados
                    if not any(x != y and _plano(x) in _plano(y) for y in hallados)]
        if len(hallados) == 1:
            return hallados[0]
    return ""


def _plano(texto):
    """Sin tildes, espacios ni guiones, en minuscula."""
    return "".join(c for c in _texto.sin_tildes(str(texto)).lower() if c.isalnum())


# ── Carpeta de cada balance ─────────────────────────────────────────────────

def carpetas_de(cfg):
    c = (cfg or {}).get(CLAVE_CARPETAS)
    return dict(c) if isinstance(c, dict) else {}


def _existe(ruta):
    try:
        return bool(ruta) and Path(ruta).is_dir()
    except OSError:
        return False


def carpeta_del_balance(cfg, aamm, proceso):
    """La carpeta de ese balance si ya tiene una y todavia existe; '' si no.
    Una carpeta anotada solo por mes (``carpetas_por_mes``, de antes de que
    hubiera proceso) sirve si su nombre dice ese proceso."""
    ruta = carpetas_de(cfg).get(clave_balance(aamm, proceso), "")
    if not ruta and proceso:
        vieja = ((cfg or {}).get("carpetas_por_mes") or {}).get(str(aamm), "")
        if vieja and proceso_en_el_nombre(vieja, procesos_de(cfg)) == proceso:
            ruta = vieja
    return ruta if _existe(ruta) else ""


def carpeta_sin_proceso(cfg, aamm):
    """La carpeta anotada solo por mes que todavia no es de ningun balance, o
    ''. No dice de que proceso es: el que llama tiene que preguntarlo. Si su
    nombre dice un proceso no se ofrece aca (ver carpeta_del_balance)."""
    ruta = ((cfg or {}).get("carpetas_por_mes") or {}).get(str(aamm), "")
    if (not _existe(ruta) or balance_de_la_carpeta(cfg, ruta)
            or proceso_en_el_nombre(ruta, procesos_de(cfg))):
        return ""
    return ruta


def misma_carpeta(a, b):
    """True si las dos rutas son la misma carpeta (resolviendo)."""
    try:
        return Path(a).resolve() == Path(b).resolve()
    except OSError:
        return str(a) == str(b)


def balance_de_la_carpeta(cfg, ruta):
    """La clave del balance que ya usa esa carpeta ('2601_Preliminar'), o ''."""
    if not ruta:
        return ""
    for clave, otra in carpetas_de(cfg).items():
        if otra and misma_carpeta(otra, ruta):
            return clave
    return ""


def carpetas_con(cfg, clave, ruta):
    """``carpetas_por_balance`` con 'ruta' anotada para 'clave'. Una carpeta
    es de un solo balance: si otro la tenia, la pierde."""
    carpetas = {k: v for k, v in carpetas_de(cfg).items()
                if k == clave or not misma_carpeta(v, ruta)}
    if clave and ruta:
        carpetas[clave] = str(ruta)
    return carpetas


# ── Estado de las verificaciones, por balance ───────────────────────────────

def dir_balance(dir_config_mes, clave, crear=False):
    """``__config__/AAAA/MM Mes/<Proceso>`` (o la del mes si no hay proceso).
    ``dir_config_mes`` es la del Revisor, que vive en ``__comun__/salidas.py``:
    la carpeta del mes no se arma a mano (ver AGENTS.md)."""
    aamm, proceso = partir_clave(clave)
    base = dir_config_mes(aamm, crear=crear)
    if not proceso:
        return base
    ruta = Path(base) / proceso
    if crear:
        ruta.mkdir(parents=True, exist_ok=True)
    return ruta


def origen_del_estado(cfg, clave, ruta):
    """De donde copia su estado el balance 'clave' al tomar la carpeta 'ruta':
    la clave del otro proceso del mismo mes que la tenia, el AAMM si era la del
    mes, o '' si no corresponde. Hay que llamarla ANTES de anotar la carpeta.

    Solo la primera vez: con el balance ya anotado no se hereda, porque si no
    «Reiniciar este balance» reviviria lo viejo al releer."""
    aamm, proceso = partir_clave(clave)
    if not aamm or not proceso or clave in carpetas_de(cfg):
        return ""
    duena = balance_de_la_carpeta(cfg, ruta)
    if duena:
        return duena if partir_clave(duena)[0] == aamm else ""
    del_mes = ((cfg or {}).get("carpetas_por_mes") or {}).get(aamm, "")
    return aamm if del_mes and misma_carpeta(del_mes, ruta) else ""


def heredar_estado(dir_config_mes, clave, origen, archivos):
    """Copia a la carpeta del balance 'clave' los archivos de estado de
    'origen' (ver origen_del_estado) que todavia no tenga. No borra ni mueve
    nada. Devuelve los nombres copiados."""
    if not origen or origen == clave:
        return []
    desde = Path(dir_balance(dir_config_mes, origen))
    pendientes = [a for a in archivos
                  if (desde / a).is_file()
                  and not (Path(dir_balance(dir_config_mes, clave)) / a).exists()]
    if not pendientes:
        return []
    destino = dir_balance(dir_config_mes, clave, crear=True)
    for a in pendientes:
        shutil.copy2(desde / a, destino / a)
    return pendientes


def renombrar_procesos(cfg, dir_config_mes, archivos):
    """Pasa lo guardado con los nombres de antes (PROCESOS_RENOMBRADOS) a los
    de ahora. Devuelve las claves de cfg que cambian, para guardarlas; {} si no
    hay nada que pasar. El estado se copia: la carpeta de antes queda.

    Si el balance ya tiene carpeta con los dos nombres no se elige por el
    usuario: el de antes queda en la lista, tal cual."""
    cfg = cfg or {}
    carpetas = carpetas_de(cfg)
    abierto = str(cfg.get("proceso") or "")
    aamm_abierto = str(cfg.get("ultimo_mes") or "")
    nuevas = {}
    for clave, ruta in carpetas.items():
        aamm, proceso = partir_clave(clave)
        nueva = clave_balance(aamm, _nombre_actual(proceso))
        nuevas[clave if nueva != clave and nueva in carpetas else nueva] = ruta

    cambios = {}
    if nuevas != carpetas:
        cambios[CLAVE_CARPETAS] = nuevas
    clave_abierta = clave_balance(aamm_abierto, abierto)
    if _nombre_actual(abierto) != abierto and clave_abierta not in nuevas:
        cambios["proceso"] = _nombre_actual(abierto)
    lista = cfg.get(CLAVE_PROCESOS)
    if isinstance(lista, list):
        limpia = [p for p in lista if _nombre_actual(p) == p]
        if limpia != lista:
            cambios[CLAVE_PROCESOS] = limpia

    pasan = set(carpetas) - set(nuevas)
    if "proceso" in cambios and aamm_abierto:
        pasan.add(clave_abierta)
    for clave in sorted(pasan):
        aamm, proceso = partir_clave(clave)
        heredar_estado(dir_config_mes, clave_balance(aamm, _nombre_actual(proceso)),
                       clave, archivos)
    return cambios


# ── Bloqueo del caso ────────────────────────────────────────────────────────

def ruta_bloqueo(carpeta_base):
    return Path(carpeta_base) / ARCHIVO_BLOQUEO


def info_bloqueo(carpeta_base):
    """{"quien", "cuando", "motivo"} si el caso esta bloqueado; None si no
    (o si no hay carpeta)."""
    if not carpeta_base:
        return None
    ruta = ruta_bloqueo(carpeta_base)
    try:
        if not ruta.is_file():
            return None
        texto = ruta.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return None
    datos = {"quien": "", "cuando": "", "motivo": ""}
    for linea in texto.splitlines():
        k, _, v = linea.partition(":")
        k = k.strip().lower()
        if k in datos:
            datos[k] = v.strip()
    return datos


def bloquear(carpeta_base, quien, motivo=""):
    """Deja el archivo de bloqueo. Devuelve su ruta."""
    ruta = ruta_bloqueo(carpeta_base)
    ruta.write_text(
        "Caso bloqueado: el Revisor no lanza actualizadores ni trae "
        "maestros en este caso.\n"
        "Para desbloquearlo, usar el boton 'Desbloquear caso' (o borrar este "
        "archivo).\n"
        f"quien: {quien}\n"
        f"cuando: {time.strftime('%d-%m-%Y %H:%M')}\n"
        f"motivo: {motivo}\n",
        encoding="utf-8",
    )
    return ruta


def desbloquear(carpeta_base):
    """Borra el archivo de bloqueo. True si habia uno."""
    try:
        ruta_bloqueo(carpeta_base).unlink()
    except FileNotFoundError:
        return False
    return True
