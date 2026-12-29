# -*- coding: utf-8 -*-
"""La bitacora de la ventana (modo 15 minutos): colores, resumen de lo que fallo
y enlaces a la parte del log donde fallo.

No importa tkinter: recibe el ``Text`` y le habla. Un renglon es un ``str``, un
``Ancla`` (un lugar al que se puede saltar, no se ve) o un ``Enlace`` (un texto
en el que se hace clic).

Que se pinta de rojo (Italo, 2026-12-27: pintaba tambien lo que cuadraba):
  * lo que empieza con ">>" y el detalle de una comprobacion que fallo;
  * NO la fila que cuadra dentro de una comprobacion que fallo, ni lo que se
    escribe despues de un ".." (todavia no se sabe si falla).
"""

import re
from typing import NamedTuple

from revisor.archivos import fmt_monto

C_LOG_MALO = "#c00000"      # rojo: algo no cuadra
C_LOG_DUDA = "#b45309"      # ambar: aviso, o no se pudo comprobar
C_LOG_BIEN = "#1d6b1d"      # verde: cuadra
C_LOG_AQUI = "#fff2a8"      # fondo del renglon al que se salto

# Palabras que pintan la linea sin importar el bloque en que caiga.
_PALABRAS_MALO = (
    "FALTA ", "FALTA EL ARCHIVO", "NO CUADRA", "NO SE LANZÓ", "NO SE LANZO",
    "ERROR", "REPETIDA", "SOBRAN", "FALTAN", "descuadrada",
    "no encontrada:", "sin ninguna fórmula",
)
# Ojo: aca NO van "omitidas" ni "descartadas". Aparecen en toda corrida sana
# (siempre hay una fila vacia al final de una tabla), y pintar de ambar algo que
# sale siempre le ensena al usuario a ignorar el ambar.
# VENCIDA va aca y no en rojo: hay que volver a correrla, no es un descuadre.
_PALABRAS_DUDA = (
    "OJO", "AMARILLO", "ADVERTENCIA", "SIN DATOS", "desactualizado",
    "no se pudo", "No se pudo", "NO SE PUDO", "ya no está vigente", "VENCIDA",
    "Problemas al leer", "sin verificar", "APROBADO MANUAL",
)
# Detalle que no es el problema aunque cuelgue de una comprobacion que fallo.
_RE_CUADRA = re.compile(
    r"dif +-?0,00(?!\d)|cuadran dentro|convención de la planilla|"
    # Los conteos que acompañan a la fila mala (V10; Italo, 2026-12-28).
    r"^\d+ fila\(s\) (con datos|revisadas|suman [\d.]+$)|^debería llegar hasta la fila|"
    r"^centrales: \d+ de la lista|suministrador\(es\) del origen cuadran|"
    r"^\((no hace falta|al terminar)|"
    r"^(izq|der|total izquierda|total derecha|origen|destino|lista) *[: ]")
# Los cuadros Recibe / Paga / Neto: el rotulo no hereda el color de lo anterior y
# el que lleva el color es el renglon del resultado (Italo, 2026-12-28).
_RE_ROTULO = re.compile(
    r"^(((Hoja|Total por|Pago por|Contra|Cambios de dueño) [^:]+"
    r"|Empresas y montos|Reemplazos|Cuadro de pago):$|Cuadro N° \d)")
_RE_NETO = re.compile(r"^(Neto +=|Cuadro 1 \+ Cuadro 2 =)")
# El titulo de una comprobacion va con a lo mas esta sangria; mas adentro, un
# ">>" o un "OK" es una fila de su detalle.
SANGRIA_TITULO = 4
_RE_VEREDICTO = r"^ {0,%d}(>>|\?|OK)" % SANGRIA_TITULO


class Ancla(NamedTuple):
    nombre: str


class Enlace(NamedTuple):
    texto: str
    destino: str


def configurar_tags_log(widget):
    """Deja el widget listo para recibir lineas con color."""
    widget.tag_config("aqui", background=C_LOG_AQUI)
    widget.tag_config("malo", foreground=C_LOG_MALO)
    widget.tag_config("duda", foreground=C_LOG_DUDA)
    widget.tag_config("bien", foreground=C_LOG_BIEN)
    widget.tag_config("enlace", underline=True)
    widget.tag_bind("enlace", "<Enter>", lambda _e: widget.config(cursor="hand2"))
    widget.tag_bind("enlace", "<Leave>", lambda _e: widget.config(cursor=""))


def clasificar_linea(linea, bloque=None):
    """(tag, bloque_nuevo) para una linea del log.

    bloque recuerda como termino la comprobacion en curso ("malo", "duda",
    "bien" o None), para que su detalle herede el color. Devolverlo permite
    pintar de a una linea (log en vivo) o una lista entera (el detalle)."""
    txt = str(linea)
    pelado = txt.strip()
    if not pelado:
        return None, bloque

    # Separadores y encabezados cierran el bloque anterior.
    if set(pelado) <= set("=-_") and len(pelado) > 3:
        return None, None

    if _RE_ROTULO.match(pelado):
        return None, None
    if _RE_NETO.match(pelado):
        tag = "malo" if "NO CUADRA" in pelado else "bien"
        return tag, tag

    es_titulo = len(txt) - len(txt.lstrip()) <= SANGRIA_TITULO
    if pelado.startswith(">>"):
        return "malo", ("malo" if es_titulo else bloque)
    if re.match(r"OK\b", pelado):
        # Dentro del detalle la fila que cuadra va sin color, para que resalte
        # la que no.
        return ("bien", "bien") if es_titulo else (None, bloque)
    if pelado.startswith("?"):
        return "duda", ("duda" if es_titulo else bloque)
    if pelado.startswith(".."):
        # Empieza otra comprobacion y todavia no se sabe como termina: no puede
        # heredar el rojo de la anterior. ("... y 3 mas" es detalle.)
        if not pelado.startswith("..."):
            return None, None

    indentada = txt[:1].isspace()

    # "Resumen: 3 archivo(s) faltante(s)" tiene que decidir por si misma y no
    # heredar el color del bloque anterior, que puede ser cualquiera.
    m_res = re.search(r"Resumen:\s*(\d+)\s*archivo", txt)
    if m_res:
        return ("malo" if int(m_res.group(1)) else None), None

    # El resultado cierra la ultima comprobacion: lo que sigue es explicacion.
    if pelado.startswith("RESULTADO"):
        return ("malo" if "NO CUADRA" in pelado else
                "duda" if "NO SE PUDO" in pelado else "bien"), None

    # Una palabra fuerte manda por sobre la herencia.
    for p in _PALABRAS_MALO:
        if p in txt:
            return "malo", (bloque if indentada else "malo")
    for p in _PALABRAS_DUDA:
        if p in txt:
            return "duda", (bloque if indentada else "duda")

    if indentada and bloque in ("malo", "duda") and not _RE_CUADRA.search(pelado):
        # Detalle de un bloque que fallo: se pinta igual que el bloque.
        return bloque, bloque
    if indentada:
        # Detalle de un bloque bueno: sin color, para que el rojo resalte.
        return None, bloque
    return None, None


# =============================================================================
#  ESCRIBIR EN EL TEXT
# =============================================================================
def poner(widget, item, bloque=None):
    """Agrega un renglon al final. Devuelve el bloque en que quedo."""
    if isinstance(item, Ancla):
        widget.mark_set(item.nombre, "end-1c")
        widget.mark_gravity(item.nombre, "left")
        return bloque
    if isinstance(item, Enlace):
        tag, _ = clasificar_linea(item.texto)
        ir = f"ir:{item.destino}"
        widget.tag_bind(ir, "<Button-1>", lambda _e: ir_a(widget, item.destino))
        sangria = len(item.texto) - len(item.texto.lstrip())
        widget.insert("end", item.texto[:sangria])
        widget.insert("end", item.texto[sangria:],
                      tuple(t for t in (tag, "enlace", ir) if t))
        widget.insert("end", "\n")
        return bloque
    tag, bloque = clasificar_linea(item, bloque)
    widget.insert("end", str(item) + "\n", (tag,) if tag else ())
    return bloque


def _ancla_siguiente(widget, ancla):
    """Donde empieza lo que viene despues de esa ancla ("end" si es la ultima)."""
    marca = widget.mark_next(ancla)
    while marca:
        # "insert", "current" y las "tk::..." son de tkinter, no nuestras.
        if (marca not in ("insert", "current") and not marca.startswith("tk::")
                and widget.compare(marca, ">", ancla)):
            return marca
        marca = widget.mark_next(marca)
    return "end"


def ir_a(widget, ancla):
    """Muestra la comprobacion de esa ancla y destaca su titulo. Si el ancla ya
    no esta (se limpio el log), no hace nada."""
    if ancla not in widget.mark_names():
        return
    donde = ancla
    if not ancla.endswith("inicio"):
        # Solo hasta donde empieza la siguiente: una que no se pudo leer sale sin
        # titulo, y el de mas abajo es de otra.
        donde = widget.search(_RE_VEREDICTO, ancla, stopindex=_ancla_siguiente(widget, ancla),
                              regexp=True) or ancla
    widget.tag_remove("aqui", "1.0", "end")
    widget.tag_add("aqui", f"{donde} linestart", f"{donde} lineend +1c")
    widget.yview(f"{donde} linestart")


# =============================================================================
#  QUE FALLO
# =============================================================================
def que_fallo(r):
    """En pocas palabras, el resultado de una comprobacion que no paso."""
    if r.get("estado") == "SIN DATOS":
        return "no se pudo revisar"
    if r.get("diferencia") is not None:
        return f"diferencia {fmt_monto(r['diferencia'])}"
    n = r.get("n_difs")
    if not n:
        return ""
    texto = f"{n} diferencia(s)"
    if r.get("tipo") in ("planilla4", "pago_por_empresa", "pago_por_concepto") and r.get("difs"):
        nombre, _, _, dif = max(r["difs"], key=lambda d: abs(d[3]))
        texto += f"; la mayor, {nombre}: {fmt_monto(dif)}"
    return texto


def fallas(comprobaciones, ancla):
    """[Enlace] de las comprobaciones que no pasaron, con lo que dio cada una.
    ``ancla(i)`` da el nombre del lugar de la comprobacion i."""
    out = []
    for i, r in enumerate(comprobaciones):
        if r.get("estado") in ("OK", "DESACTIVADA"):
            continue
        marca = "?" if r.get("estado") == "SIN DATOS" else ">>"
        que = que_fallo(r)
        out.append(Enlace(f"     {marca} {r.get('desc')}" + (f"   ({que})" if que else ""),
                          ancla(i)))
    return out


def resumen_final(corridas):
    """Lo que va al final del log despues de verificar.

    corridas: [(vid, registro o None si se cayo, aprobado_manual, ancla(i))]."""
    bien = [v for v, reg, manual, _ in corridas if reg and reg["resultado"] == "OK"]
    manuales = [x for x in corridas if x[1] and x[2]]
    malas = [x for x in corridas if x[0] not in bien and not x[2]]
    out = ["=" * 96]
    if malas:
        out.append("QUÉ FALLÓ   (haz clic en una línea para ir a esa parte)")
    for vid, reg, _, ancla in malas:
        if reg is None:
            out.append(Enlace(f"  >> {vid}: se cayó, no alcanzó a terminar", ancla("inicio")))
            continue
        out.append(f"  {vid}")
        out += fallas(reg["comprobaciones"], ancla)
    for vid, reg, _, ancla in manuales:
        out.append(f"  {vid}: APROBADO MANUAL. Lo que falta son casos que ya te saltaste:")
        out += [Enlace(e.texto.replace(">>", "-", 1), e.destino)
                for e in fallas(reg["comprobaciones"], ancla)]
    if bien:
        out.append(f"  OK {', '.join(bien)}")
    for vid, reg, _, ancla in corridas:
        revision = (reg or {}).get("revision_saltados") or {}
        faltan = sum(not x["ok"] for x in revision.values())
        if faltan:
            out.append(Enlace(f"  OJO: {faltan} caso(s) saltado(s) sin corregir según {vid}",
                              ancla("saltados")))
        elif revision and reg["resultado"] == "OK":
            out.append(f"  OK casos saltados: {vid} confirma que quedaron corregidos")
    return out
