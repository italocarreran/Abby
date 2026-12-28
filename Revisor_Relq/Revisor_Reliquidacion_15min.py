# -*- coding: utf-8 -*-
"""
Revisor de entregables - CASO RELIQUIDACION (15 minutos)
=========================================================
Ventana que replica la estructura de carpetas de "02 CASO RELIQUIDACION" y permite:

  * ACTUALIZAR  -> ubica todos los archivos, compara copias contra su maestro por
                   fecha y hora de modificacion (pinta AMARILLO las copias
                   desactualizadas, ROJO lo que falta) y revisa la vigencia de
                   las verificaciones de valores.
  * VERIFICAR   -> boton por archivo que compara sumas de sobrecostos entre
                   archivos (.xlsm / .xlsx) y deja registrada la verificacion
                   con su fecha y las fechas de modificacion de sus dependencias.

Modo 15 minutos: no hay detalles diarios, CCA, 02 Consolidado_Tabulado ni
bases Access. El arbol, las verificaciones y los actualizadores ya no los
incluyen.

Requisitos:  pip install xlwings openpyxl
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
from datetime import datetime
import json, subprocess, sys, re, socket, os, traceback, unicodedata, time, csv
import shutil
import threading, queue

def _morir_import(mensaje, titulo="Falta la carpeta __comun__/"):
    """Como no hay ventana todavia, esto puede correr antes que exista
    cualquier otra. Sin esto, lanzado con pythonw (sin consola) moriria
    callado si falta __comun__/ o revisor/."""
    try:
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror(titulo, mensaje)
        raiz.destroy()
    except Exception:
        print(mensaje)
    raise SystemExit(1)


DIR_RAIZ_CODIGO = Path(__file__).resolve().parent
if str(DIR_RAIZ_CODIGO) not in sys.path:
    sys.path.insert(0, str(DIR_RAIZ_CODIGO))
# Lo propio de esta version (revisor/, actualizadores/, Reemplazos REUC/) vive
# en __15min__/. Va PRIMERO en sys.path: las dos versiones tienen un paquete
# "revisor", y en un PC actualizado puede quedar ademas el viejo al lado.
DIR_VERSION = Path(__file__).resolve().parent / "__15min__"
sys.path.insert(0, str(DIR_VERSION))
try:
    from __comun__ import salidas as _sal
    from __comun__ import config as _cfg
    from __comun__ import traspaso as _traspaso
    from __comun__ import excel_xml as _excel_xml
    from __comun__ import texto as _texto
    from __comun__ import archivos as _archivos
    from __comun__ import balance as _balance
except ImportError as e:
    _morir_import(
        "No se pudo cargar __comun__/salidas.py.\n\n"
        "Tiene que estar la carpeta '__comun__' adentro de Revisor_Relq.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta actual: {DIR_RAIZ_CODIGO}\n\nDetalle: {e}")


# =============================================================================
#  >>> ZONA A AJUSTAR <<<
#  Aca se declara DONDE esta cada valor dentro de cada archivo.
#  Mientras "hoja"/"celda"/"tabla"/"columna" esten vacios, el verificador
#  correspondiente no compara: solo abre el archivo y escribe en el log los
#  nombres de hojas / tablas / columnas disponibles para que puedas completarlos.
#
#  "celda" acepta:   "H120"        -> valor de una celda
#                    "H10:H200"    -> suma de todas las celdas numericas del rango
# =============================================================================

TOLERANCIA = 1.0        # diferencia maxima aceptada al comparar montos (en pesos)

# Residuo maximo aceptado en el descuadre del cuadro de pago (CPRT!I3). No es
# una tolerancia de comparacion: es el redondeo acumulado del reparto
# proporcional, que crece con la cantidad de empresas. En 2312, con 481 pares,
# dio 31,3 pesos.
UMBRAL_DESCUADRE_CPRT = 1000.0

# Diferencia maxima aceptada al comparar el pago por empresa y concepto entre la
# planilla 1 y la 9 (o la 4). Son dos calculos PARALELOS del mismo numero, asi que
# la diferencia legitima es solo arrastre de redondeo. En 2409 la peor fue de 58
# pesos sobre 664 pares.
TOL_PAGO_EMPRESA = 150.0

# La misma diferencia, en proporcion al monto, para la planilla 4 de 15 minutos.
# En 2606 la suma por retiro queda 5e-8 bajo la suma por suministrador: 230 pesos
# en los 4.800 millones que paga la empresa mas grande.
TOL_PAGO_REL = 1e-7

# Las filas de prorrata suman el 100%, escrito como 1 o como 100 segun la
# planilla. Se aceptan los dos y se avisa si un mismo archivo mezcla ambos.
TOTALES_PRORRATA = (1.0, 100.0)
TOL_PRORRATA = 0.0001         # sobre el total 1; para 100 se escala x100

# Diferencia maxima al comparar la suma por suministrador de la prorrata de una
# planilla contra el Prorrata_Retiros. Son los MISMOS numeros reordenados, asi
# que lo unico legitimo es el redondeo al leerlos.
TOL_PRORRATA_SUMA = 0.0001

# Una central que termina en "-numero" es una unidad, y las unidades son lo que
# tienen los embalses. Si aparece una asi que no esta en la lista, puede ser una
# unidad nueva que nadie agrego todavia.
RE_UNIDAD_CENTRAL = re.compile(r"-\d+\s*$")


clave_concepto = _texto.clave_mayusculas


clave_central = _texto.clave_mayusculas


# ---------------------------------------------------------------------------
#  Centrales de embalse
# ---------------------------------------------------------------------------
#  OJO: esta lista esta TAMBIEN en Actualiza_SC_CO.py. Si se agrega o quita una
#  central, hay que cambiarla EN LOS DOS.
#
#  Que pasa si se desincronizan (las dos las caza V10, por suerte):
#    - si alla hay una central que aca no: se pega igual, y la comprobacion
#      "en E9:E solo hay centrales de embalse" la marca.
#    - si aca hay una que alla no: no se pega, y la comprobacion
#      "no quedo fuera ninguna central «-numero»" la marca.
#  O sea que la lista vieja se nota al verificar, no pasa en silencio.
#
#  Al agregar una unidad nueva va con el nombre EXACTO como viene en el origen
#  (columna U de Calculo_SobrecostosSSCC / columna H del Reporte_CRA_15min).
CENTRALES_EMBALSE = [
    "CANUTILLAR-1", "CANUTILLAR-2",
    "ELTORO-1", "ELTORO-2", "ELTORO-3", "ELTORO-4",
    "RALCO-1", "RALCO-2",
    "RAPEL-1", "RAPEL-2", "RAPEL-3", "RAPEL-4", "RAPEL-5",
    "PEHUENCHE-1", "PEHUENCHE-2",
    "COLBUN-1", "COLBUN-2",
    "CIPRESES-1", "CIPRESES-2", "CIPRESES-3",
    "PANGUE-1", "PANGUE-2",
    "ANTUCO-1", "ANTUCO-2",
    "ANGOSTURA-1", "ANGOSTURA-2", "ANGOSTURA-3",
]
# Las que se agregaron o descartaron desde la ventana que abre V10 al ver una
# central "-numero" nueva (revisor/embalses.py, __config__/
# centrales_embalse_15min.json). main() las carga: las agregadas se suman EN
# EL LUGAR a CENTRALES_EMBALSE y las descartadas van aca, para no volver a
# preguntar. Las dos listas son las mismas que recibe revisor/verificaciones.py.
CENTRALES_IGNORADAS = set()
# TOL_MTIME (2 s, tolerancia al comparar fechas de modificacion) vive en
# revisor/archivos.py, que es quien lo usa, y se importa mas abajo. NO
# redefinirlo aca: el import lo pisaria y el cambio no haria nada.

VALORES = {
    # --- totales que son una COLUMNA completa bajo un encabezado -----------
    #   columna      : letra de la columna de montos
    #   fila_inicio  : primera fila CON DATOS (la del encabezado + 1)
    #   columna_filtro / valores_filtro : para sumar solo ciertos tipos
    #   (los que habia comparaban contra el tabulado o contra los Access, que
    #   en el modo 15 minutos no existen)

    # pagos_varios_AAMM.csv (04 Planilla 9): la suma de Pago (D) por fuente,
    # filtrando por Tipo_pago (E). Es lo que reemplaza al Ocupar_este.mdb.
    # Un csv no tiene hojas: "(csv)" solo llena el campo (los chequeos de
    # "valor sin configurar" piden una hoja) y el lector de csv lo ignora.
    "PV_SUBASTAS": {
        "tipo": "excel_col", "archivo": "a_pagos_varios",
        "hoja": "(csv)", "columna": "D", "fila_inicio": 2,
        "columna_filtro": "E",
        "valores_filtro": ["CPF(+)", "CPF(-)", "CSF(+)", "CSF(-)", "CTF(+)", "CTF(-)"],
        "etiqueta": "pagos_varios: Subastas (CPF, CSF y CTF, + y -)",
    },
    "PV_CRA": {
        "tipo": "excel_col", "archivo": "a_pagos_varios",
        "hoja": "(csv)", "columna": "D", "fila_inicio": 2,
        "columna_filtro": "E", "valores_filtro": ["CRA"],
        "etiqueta": "pagos_varios: CRA",
    },
    "PV_CO_ERNC": {
        "tipo": "excel_col", "archivo": "a_pagos_varios",
        "hoja": "(csv)", "columna": "D", "fila_inicio": 2,
        "columna_filtro": "E", "valores_filtro": ["CO_ERNC"],
        "etiqueta": "pagos_varios: CO_ERNC",
    },
    "PV_REA": {
        "tipo": "excel_col", "archivo": "a_pagos_varios",
        "hoja": "(csv)", "columna": "D", "fila_inicio": 2,
        "columna_filtro": "E", "valores_filtro": ["REA"],
        "etiqueta": "pagos_varios: REA",
    },

    # --- celdas puntuales --------------------------------------------------

    # 3_REMUNERACION_SUBASTAS_E_ID  (en 00 Entregables)
    # El descuadre del cuadro de pago. En la hoja CPRT del cuadro cero:
    #   I1 = SUM(G:G)                                  total del cuadro de pago
    #   I2 = SUM('01.SSCC_Recurso_Tecnico'!K:K)        total de origen
    #   I3 = I2 - I1                                   el residuo
    # Nunca da 0 exacto porque la matriz reparte proporcionalmente y redondea;
    # lo que importa es que sea CHICO. Por eso se compara contra un umbral y no
    # contra cero.
    "DESCUADRE_CPRT": {
        "tipo": "excel", "archivo": "a_0_cuadros", "hoja": "CPRT", "celda": "I3",
        "etiqueta": "Descuadre del cuadro de pago (CPRT!I3 = I2 - I1)",
    },
    "P3_RES_D7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "D7",
                  "etiqueta": "Planilla 3  RESUMEN!D7"},
    "P3_RES_E7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "E7",
                  "etiqueta": "Planilla 3  RESUMEN!E7"},
    "P3_RES_F7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "F7",
                  "etiqueta": "Planilla 3  RESUMEN!F7"},
    "P3_RES_L7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "L7",
                  "etiqueta": "Planilla 3  RESUMEN!L7"},
    "P3_RES_M7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "M7",
                  "etiqueta": "Planilla 3  RESUMEN!M7"},
    "P3_RES_N7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "N7",
                  "etiqueta": "Planilla 3  RESUMEN!N7"},
    "P3_RES_U7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "U7",
                  "etiqueta": "Planilla 3  RESUMEN!U7  (total Subastas)"},
    "P3_RES_V7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "V7",
                  "etiqueta": "Planilla 3  RESUMEN!V7"},
    "P3_RES_W7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN", "celda": "W7",
                  "etiqueta": "Planilla 3  RESUMEN!W7"},
    "P3_DES_D7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "D7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!D7"},
    "P3_DES_E7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "E7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!E7"},
    "P3_DES_F7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "F7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!F7"},
    "P3_DES_K7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "K7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!K7"},
    "P3_DES_L7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "L7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!L7"},
    "P3_DES_M7": {"tipo": "excel", "archivo": "a_3_p9", "hoja": "RESUMEN_DESGLOSADO",
                  "celda": "M7", "etiqueta": "Planilla 3  RESUMEN_DESGLOSADO!M7"},

    # 5_REMUNERACION_CRA  (maestro)
    "P5_D7": {"tipo": "excel", "archivo": "a_5_p9", "hoja": "RESUMEN", "celda": "D7",
              "etiqueta": "Planilla 5  RESUMEN!D7  (total CRA)"},
    "P5_E7": {"tipo": "excel", "archivo": "a_5_p9", "hoja": "RESUMEN", "celda": "E7",
              "etiqueta": "Planilla 5  RESUMEN!E7"},
    "P5_F7": {"tipo": "excel", "archivo": "a_5_p9", "hoja": "RESUMEN", "celda": "F7",
              "etiqueta": "Planilla 5  RESUMEN!F7"},

    # 6_REMUNERACION_REA_Y_CO_ERNC  (maestro)
    "P6_E7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "E7",
              "etiqueta": "Planilla 6  RESUMEN!E7  (total REA)"},
    "P6_F7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "F7",
              "etiqueta": "Planilla 6  RESUMEN!F7"},
    "P6_G7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "G7",
              "etiqueta": "Planilla 6  RESUMEN!G7"},
    "P6_L7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "L7",
              "etiqueta": "Planilla 6  RESUMEN!L7  (total CO-ERNC)"},
    "P6_M7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "M7",
              "etiqueta": "Planilla 6  RESUMEN!M7"},
    "P6_N7": {"tipo": "excel", "archivo": "a_6_p9", "hoja": "RESUMEN", "celda": "N7",
              "etiqueta": "Planilla 6  RESUMEN!N7"},

    # 9_Pagos_Retiros_AAMM_*.csv  (en 00 Entregables; en 15 minutos es un csv).
    # Total de la columna J (Pago). Hoja "(csv)": ver los PV_* de pagos_varios.
    "P9_TOTAL": {
        "tipo": "excel_col", "archivo": "a_9_pagos",
        "hoja": "(csv)", "columna": "J", "fila_inicio": 2,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Planilla 9 (csv): suma de Pago (J)",
    },
    # El mismo total sin SCMT ni OTRO, que no pasan por la planilla 1 (van por
    # otro camino; usuaria, 2026-11-23). Se excluye en vez de listar los tipos
    # que entran: un tipo nuevo en la 9 suma igual y hace saltar el descuadre.
    "P9_TOTAL_P1": {
        "tipo": "excel_col", "archivo": "a_9_pagos",
        "hoja": "(csv)", "columna": "J", "fila_inicio": 2,
        "columna_filtro": "H", "valores_filtro": [],
        "excluir_filtro": ["SCMT", "OTRO"],
        "etiqueta": "Planilla 9 (csv): Pago (J) sin SCMT ni OTRO (H)",
    },
    # 1_CUADROS_PAGO_SSCC, hoja RESUMEN
    "P1_C10": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C10",
               "etiqueta": "1_CUADROS_PAGO  C10"},
    "P1_C11": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C11",
               "etiqueta": "1_CUADROS_PAGO  C11"},
    "P1_C12": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C12",
               "etiqueta": "1_CUADROS_PAGO  C12"},
    "P1_C14": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C14",
               "etiqueta": "1_CUADROS_PAGO  C14"},
    "P1_C15": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C15",
               "etiqueta": "1_CUADROS_PAGO  C15"},
    "P1_C16": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C16",
               "etiqueta": "1_CUADROS_PAGO  C16 (BESS)"},
    "P1_C17_C25": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN",
                   "celda": "C17:C25", "etiqueta": "1_CUADROS_PAGO  suma C17:C25"},
}


# =============================================================================
#  Verificadores
#  Cada uno se dibuja como boton al lado de su archivo y corre una lista de
#  comprobaciones. Tipos de comprobacion:
#
#   igualdad  izq / der : listas de claves de VALORES; se suma cada lado y se
#                         comparan con TOLERANCIA. Una clave con '-' delante
#                         entra con signo cambiado: der=["-P5_E7"]
#                         "absoluto": True compara sin importar el signo. Usarlo
#                         solo donde el signo sea una convencion del archivo, NO
#                         donde el signo sea justamente lo que se verifica.
#   cero      claves    : todas deben valer 0
#   cuadro    recibe, paga, neto : el total recibe = el total paga y neto 0.
#                         suma_recibe / suma_paga: ademas, el total es la suma
#                         de esos otros. Se crea con _cuadro()
#   largo     hoja, referencia, bloques, fila_inicio : la ultima fila con datos
#                         de cada bloque de columnas debe coincidir con la del
#                         bloque de referencia (detecta formulas sin extender)
#   marcas    hoja, fila_inicio, reglas : busca valores de error (#N/D, #REF!...)
#                         y textos prohibidos en rangos de columnas
#
#   tabla     compara dos tablas de empresa+montos entre archivos distintos,
#             sin importar el orden, y omite las filas sin empresa
#   pertenencia  todas las empresas de unas columnas deben estar en otras
#   ultimo_igual el ultimo dato util de dos columnas debe coincidir (omite
#             vacios, ceros y errores tipo #REF!)
#
#   planilla4 modo      : la planilla 4 contra sus origenes (revisor/planilla4.py)
#
#   Cualquier comprobacion acepta "activa": False para apagarla sin borrarla.
#
#   "seccion": el rotulo que va en el log antes de las que la comparten.
#   "breve": True deja un solo renglon cuando cuadra; si no, sale todo. Con
#            "avisar_sobrantes", tambien si la prorrata trae columnas de mas.
#
#   depende       : archivos cuya fecha de modificacion invalida la verificacion
#   verif_previas : verificadores que deberian estar OK antes de este
# =============================================================================

# Tipos de pago de la planilla 4 que salen de la planilla 3.
_P4_SUBASTAS = ["CPF(+)", "CPF(-)", "CSF(+)", "CSF(-)", "CTF(+)", "CTF(-)"]


def _p4(modo, desc, **extra):
    """Una comprobacion de la planilla 4 (revisor/planilla4.py). La planilla 4
    reparte por retiro y las demas por suministrador: el redondeo de la
    prorrata crece con el monto, por eso la tolerancia relativa."""
    return {"tipo": "planilla4", "modo": modo, "desc": desc, "archivo": "a_4_rem",
            "tolerancia": TOL_PAGO_EMPRESA, "tolerancia_rel": TOL_PAGO_REL, **extra}


def _cuadro(hoja, numero, titulo, prefijo, cols, **extra):
    """Un cuadro Recibe / Paga / Neto con el total en la fila 7. ``cols``: las
    letras de esas tres columnas; ``prefijo``: el de sus claves en VALORES."""
    recibe, paga, neto = (f"{prefijo}{c}7" for c in cols)
    return {"tipo": "cuadro", "seccion": f"Hoja {hoja}",
            "titulo": f"Cuadro N° {numero}: {titulo}",
            "desc": f"{hoja}, Cuadro N° {numero}: {titulo}",
            "recibe": recibe, "paga": paga, "neto": neto, **extra}


# Las tablas del RESUMEN de la 3, la 5 y la 6 (Italo, 2026-12-26: son las de la
# horaria). "col": la columna del total que ya miran V9, V10 y V11 (fila 7).
# "fija": donde esta la tabla si los encabezados no bastan. "horaria": el pago
# es por hora y se reparte parejo en sus 4 cuartos.
_RES_P3 = [{"tipo": "Subastas", "col": "U", "suma": _P4_SUBASTAS, "horaria": True,
            "fija": {"empresa": "T", "recibe": "U", "paga": "V", "fila": 9}}]
_RES_P5 = [{"tipo": "CRA", "col": "D",
            "fija": {"empresa": "C", "recibe": "D", "paga": "E", "fila": 9}}]
_RES_P6 = [{"tipo": "REA", "col": "E",
            "fija": {"empresa": "D", "recibe": "E", "paga": "F", "fila": 9}},
           {"tipo": "CO_ERNC", "col": "L",
            "fija": {"empresa": "K", "recibe": "L", "paga": "M", "fila": 9}}]


# Las hojas que quedan en un solo renglon si todas sus comprobaciones cuadran
# (Italo, 2026-12-28). Si una falla sale cada una, y la que falla con su detalle.
RESUMEN_SECCION = {"Hoja SC y CO": "datos, centrales y fórmulas al día"}


VERIFICADORES = {
    # V8 (Calculo_SobrecostosSSCC: 'SOBRECOSTOS TOTAL'!H1 = 0 y marcas) se saco
    # (usuaria, 2026-10-30): en 15 minutos esa hoja no trae la informacion y
    # salia desaprobado siempre. La usuaria va a dar la forma nueva de
    # verificar esa planilla.
    "V9": {
        "archivo": "a_3_p9",
        "titulo": "Planilla 3 (maestro)",
        "depende": ["a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            # Los titulos son los de la planilla y el formato lo pidio Italo
            # (2026-12-28): Total Recibe, Total Paga y Neto, sin las celdas.
            _cuadro("RESUMEN", 1, "Resumen de la remuneración Subastas CSF y CTF "
                    "por subasta adjudicada", "P3_RES_", "DEF"),
            _cuadro("RESUMEN", 2, "Resumen de la remuneración Subastas CSF y CTF "
                    "por instrucción a precio máximo", "P3_RES_", "LMN"),
            _cuadro("RESUMEN", 3, "Totalizador", "P3_RES_", "UVW",
                    suma_recibe=["P3_RES_D7", "P3_RES_L7"],
                    suma_paga=["P3_RES_E7", "P3_RES_M7"]),
            _cuadro("RESUMEN_DESGLOSADO", 1, "Resumen de la remuneración Subastas "
                    "CSF y CTF adjudicados", "P3_DES_", "DEF"),
            _cuadro("RESUMEN_DESGLOSADO", 2, "Resumen de la remuneración Subastas "
                    "CSF y CTF por instrucción directa a precio máximo",
                    "P3_DES_", "KLM"),
            # Que las dos hojas esten al dia entre si (Italo, 2026-12-28). Con
            # el Recibe basta: los cuadros ya exigen que el Paga sea igual.
            {"tipo": "igualdad", "breve": True, "seccion": "Hoja RESUMEN_DESGLOSADO",
             "desc": "Cuadro 1 + Cuadro 2 = Totalizador de la hoja RESUMEN",
             "izq": ["P3_DES_D7", "P3_DES_K7"], "der": ["P3_RES_U7"]},
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata es la de este mes",
             "seccion": "Hoja PRORRATA_RETIROS", "breve": True,
             # En la 5 y la 6 siempre hay columnas de montos al lado.
             "avisar_sobrantes": True,
             "archivo": "a_3_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "Prorrata 15min", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    "V10": {
        "archivo": "a_5_p9",
        "titulo": "Planilla 5 (maestro)",
        "depende": ["a_calc_sscc_01", "a_reporte_cra", "a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            _cuadro("RESUMEN", 1, "Resumen de la remuneración CRA", "P5_", "DEF"),

            # --- la hoja "SC y CO" -------------------------------------------
            # Cada fila de prorrata reparte el 100% entre los suministradores, asi
            # que tiene que sumar 1 (o 100). Es la comprobacion que caza una
            # prorrata pegada a medias o corrida de columna.
            # Lo unico que dice si los datos son los de ESTE mes: se compara cada
            # bloque contra su origen, por separado, para poder decir cual traer.
            {"tipo": "bloque_contra_origen",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": "SC: filas y monto de la planilla 5 = origen (embalses)",
             "destino": {"archivo": "a_5_p9", "hoja": "SC y CO", "fila_inicio": 9,
                         "col_tipo": "D", "tipo": "SCCF", "col_monto": "G",
                         "col_central": "E"},
             "origen": {"archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS",
                        "fila_inicio": 7, "col_central": "U", "col_monto": "W"}},
            {"tipo": "bloque_contra_origen",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": "CO: filas y monto de la planilla 5 = origen (embalses)",
             "destino": {"archivo": "a_5_p9", "hoja": "SC y CO", "fila_inicio": 9,
                         "col_tipo": "D", "tipo": "CO", "col_monto": "G",
                         "col_central": "E"},
             # 15 minutos: el CO sale del Reporte_CRA_15min (csv), no del
             # Calculo_CO. La hoja no aplica en un csv.
             "origen": {"archivo": "a_reporte_cra", "hoja": "",
                        "fila_inicio": 2, "col_central": "H", "col_monto": "I"}},

            # 15 minutos: se revisan las tres sumas por servicio (AA:AC), que
            # existen para SC y para CO. Las 18 de I:Z son solo de los SC.
            {"tipo": "suma_fila",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": 'cada fila de AA:AC (CPF+CSF+CTF) suma el 100%',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             "rango": "AA:AC", "fila_inicio": 9, "col_referencia": "E",
             "col_tipo": "D"},

            # Solo pueden estar los embalses de la lista.
            {"tipo": "centrales_en_lista",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": 'en E9:E solo hay centrales de embalse',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             "columna": "E", "fila_inicio": 9, "exigir": True},

            # Las formulas tienen que cubrir exactamente las filas que hay. Es la
            # misma particion que BLOQUES_FORMULA de Actualiza_SC_CO.py (15 min):
            # AD (residuo), AF:AG (homologacion dict_SCCO) y AI (control). AE y
            # AH quedan AFUERA: no llevan formula. AA:AC ya no son formula: el
            # actualizador pega ahi las sumas calculadas.
            {"tipo": "formulas_cubren",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": 'las fórmulas de AD, AF:AG y AI cubren todas las filas',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             "cols": ["AD", "AF:AG", "AI"], "fila_inicio": 9,
             "referencia": {"archivo": "a_5_p9", "hoja": "SC y CO",
                            "col": "E", "fila_inicio": 9}},

            # En el ORIGEN: si aparece una central "-numero" que no esta en la
            # lista, puede ser una unidad de embalse nueva y estaria quedando fuera.
            {"tipo": "centrales_en_lista",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": "origen SC: no quedó fuera ninguna central «-número»",
             "archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS",
             "columna": "U", "fila_inicio": 7, "avisar_sufijo": True},
            {"tipo": "centrales_en_lista",
             "seccion": "Hoja SC y CO", "breve": True,
             "desc": "origen CO: no quedó fuera ninguna central «-número»",
             "archivo": "a_reporte_cra", "hoja": "",
             "columna": "H", "fila_inicio": 2, "avisar_sufijo": True},
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata es la de este mes",
             "seccion": "Hoja PRORRATA_RETIROS", "breve": True,
             "archivo": "a_5_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "Prorrata 15min", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    "V11": {
        "archivo": "a_6_p9",
        "titulo": "Planilla 6 (maestro)",
        "depende": ["a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            _cuadro("RESUMEN", 1, "Resumen de la remuneración REA", "P6_", "EFG"),
            _cuadro("RESUMEN", 2, "Resumen de la remuneración CO", "P6_", "LMN"),
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata es la de este mes",
             "seccion": "Hoja PRORRATA_RETIROS", "breve": True,
             "archivo": "a_6_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "Prorrata 15min", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    # -------------------------------------------------------------------------
    # V12 - pagos_varios_AAMM.csv. En el modo horario V12 era el Access
    # Ocupar_este_para_Reliquidacion contra los mismos cuatro totales; en 15
    # minutos ese Access es este csv. Cada fuente se compara por separado con
    # el total de SU resumen, para saber cual volver a armar.
    # -------------------------------------------------------------------------
    "V12": {
        "archivo": "a_pagos_varios",
        "titulo": "pagos_varios contra las planillas 3, 5 y 6",
        "depende": ["a_3_p9", "a_5_p9", "a_6_p9"],
        "verif_previas": ["V9", "V10", "V11"],
        "comprobaciones": [
            *({"tipo": "igualdad", "breve": True, "seccion": "Total por tipo de pago",
               "desc": f"{que}: pagos_varios = planilla {n}", "izq": [mio], "der": [suyo]}
              for que, n, mio, suyo in (("Subastas", 3, "PV_SUBASTAS", "P3_RES_U7"),
                                        ("CRA", 5, "PV_CRA", "P5_D7"),
                                        ("CO_ERNC", 6, "PV_CO_ERNC", "P6_L7"),
                                        ("REA", 6, "PV_REA", "P6_E7"))),
            # El total calza aunque un pago quede en otro cuarto de hora, y eso
            # cambia lo que paga cada suministrador (junio 2026, Subastas).
            *(_p4("reparto", f"{que}: lo que paga cada uno = planilla {n}",
                  seccion="Pago por suministrador (pagos_varios con la prorrata)",
                  breve=True, listar=5, archivo="a_pagos_varios",
                  archivo_b=f"a_{n}_p9", nombre=f"P{n}", hoja="RESUMEN", bloques=bloques)
              for que, n, bloques in (("Subastas", 3, _RES_P3), ("CRA", 5, _RES_P5),
                                      ("REA y CO_ERNC", 6, _RES_P6))),
        ],
    },
    # V13 (planilla 9: total general A/B = D/E) se saco: en 15 minutos la
    # planilla 9 es un csv, sin esa hoja de totales.
    # -------------------------------------------------------------------------
    # V14 - LA PLANILLA 4 CONTRA SUS ORIGENES (Italo, 2026-12-26). En 15 minutos
    # la 4 no tiene la hoja VERIFICADORES (era K6 = -L6): trae una hoja
    # PAGO_EMPRESAS_* por tipo de pago. Se compara por empresa lo que RECIBE cada
    # una y lo que PAGA cada suministrador. Lo lee revisor/planilla4.py.
    # La 7 y la 8 no entran: no aportan ningun tipo de pago a la 4 (el EDAC-BF de
    # la 8 va directo a la planilla 1). El BESS sale de la 11.
    # -------------------------------------------------------------------------
    "V14": {
        "archivo": "a_4_rem",
        "titulo": "Planilla 4: recibe por empresa y paga por suministrador = planillas 3, 5, 6, 9 y 11",
        "depende": ["a_3_p9", "a_5_p9", "a_6_p9", "a_pagos_varios", "a_9_pagos",
                    "a_11_bess"],
        "verif_previas": ["V12"],
        "comprobaciones": [
            _p4("mes", "los retiros de PAGO_RETIRO son del mes del archivo"),
            _p4("totales", "cada tipo de pago: RECIBE = PAGA = fila TOTAL"),
            _p4("retiros", "PAGA por suministrador = suma de PAGO_RETIRO",
                nombre="PAGO_RETIRO"),
            _p4("configuracion",
                "SC_SSCC + CO: RECIBE por empresa = PAGO_Configuracion",
                nombre="PAGO_Configuracion"),
            _p4("retiros", "PAGA por suministrador y tipo = planilla 9",
                archivo_b="a_9_pagos", nombre="P9", excluir=["SCMT", "OTRO"]),
            _p4("centrales",
                "Subastas, CRA, CO_ERNC y REA: RECIBE por empresa = pagos_varios",
                archivo_b="a_pagos_varios", nombre="pagos_varios",
                tipos=[*_P4_SUBASTAS, "CRA", "CO_ERNC", "REA"]),
            _p4("resumen", "Subastas por empresa = planilla 3 (RESUMEN)",
                archivo_b="a_3_p9", nombre="P3", hoja="RESUMEN",
                bloques=_RES_P3),
            _p4("resumen", "CRA por empresa = planilla 5 (RESUMEN)",
                archivo_b="a_5_p9", nombre="P5", hoja="RESUMEN",
                bloques=_RES_P5),
            _p4("resumen", "REA y CO_ERNC por empresa = planilla 6 (RESUMEN)",
                archivo_b="a_6_p9", nombre="P6", hoja="RESUMEN",
                bloques=_RES_P6),
            _p4("resumen", "BESS por empresa = planilla 11 (Resumen)",
                archivo_b="a_11_bess", nombre="P11", hoja="Resumen",
                # Desde el formato de Balance_BESS (octubre 2026, aprox.): B
                # empresa, C recibe, D paga, desde la fila 4; se ubica por los
                # encabezados. Antes: N, O y P desde la 9 (Italo, 2026-12-26).
                bloques=[{"tipo": "BESS",
                          "fija": {"empresa": "N", "recibe": "O", "paga": "P",
                                   "fila": 9}}]),
        ],
    },
    "V15": {
        "archivo": "a_1_cuadros",
        "titulo": "1_CUADROS_PAGO: totales, total por tipo y pago por empresa contra planillas 4 y 9",
        # La planilla 9 sale del pagos_varios (V12), asi que V12 entra como previa
        # donde antes estaba V13.
        "depende": ["a_4_rem", "a_9_pagos"],
        "verif_previas": ["V14", "V12"],
        "comprobaciones": [
            # 15 minutos (usuaria, 2026-11-23): la 9 trae tambien CO (C11),
            # C.Frec (= SC_SSCC, C10) y BESS (C16); SCMT y OTRO quedan fuera.
            # En la horaria era C12 + C14 + C15 + C17:C25 contra todo la 9.
            {"tipo": "igualdad", "absoluto": True,
             "desc": "C10 + C11 + C12 + C14 + C15 + C16 + suma(C17:C25) = "
                     "planilla 9 sin SCMT ni OTRO",
             "izq": ["P1_C10", "P1_C11", "P1_C12", "P1_C14", "P1_C15", "P1_C16",
                     "P1_C17_C25"],
             "der": ["P9_TOTAL_P1"],
             # La 9 va por retiro, redondeada: como en V14, el descuadre crece
             # con el monto (junio 2026: 1.073 pesos en 27.730 millones).
             "tolerancia": TOL_PAGO_EMPRESA, "tolerancia_rel": TOL_PAGO_REL},

            # --- el pago por empresa y concepto -------------------------------
            # La planilla 1 y las planillas 9 y 4 son dos calculos PARALELOS del
            # mismo pago: la 1 lo saca por empresa y concepto directo, las otras
            # prorratean por retiros y despues agrupan.
            #
            # Va en V15 y no en V13/V14 porque la planilla 1 se arma DESPUES de
            # la 9: al verificar la 1 tiene sentido compararla contra lo que ya
            # estaba hecho. Al reves, verificar la 9 obligaria a tener lista la 1,
            # que todavia no existe.
            #
            # Las dos comprobaciones ya tienen las dependencias que hacen falta:
            # V15 depende de a_4_rem y a_9_pagos, y arrastra V12 y V14 como
            # previas.
            #
            # 15 minutos: la planilla 9 es 9_Pagos_Retiros_*.csv, desde la fila
            # 2: E suministrador, H tipo de pago, J pago. No trae los EDAC (que
            # en la planilla 1 vienen de la planilla 8): se dejan fuera.
            {"tipo": "pago_por_empresa",
             "desc": "pago por suministrador y tipo de pago: planilla 9 = planilla 1",
             "detalle": {"archivo": "a_9_pagos", "hoja": "(csv)",
                         "fila_inicio": 2, "nombre": "P9",
                         "col_concepto": "H", "col_empresa": "E",
                         "col_monto": "J"},
             "excluir_conceptos": ["EDAC-BF"],
             "resumen": {"archivo": "a_1_cuadros",
                         "hoja": "01.SSCC_Recurso_Técnico",
                         "fila_inicio": 9, "nombre": "P1",
                         "col_concepto": "B", "col_empresa": "C",
                         # La E es PAGA. La D (RECIBE) no corresponde: verificado
                         # en 2409, contra PAGA cuadran los 664 pares y contra
                         # RECIBE solo 41.
                         "col_monto": "E"},
             "tolerancia": TOL_PAGO_EMPRESA},
            # El total de cada tipo de pago, sin abrir por empresa. La 9 y la 1
            # prorratean distinto: el monto por empresa puede diferir (lo ve la
            # de arriba) y el total del tipo igual tiene que coincidir.
            # Revision 2601 (usuaria, 2026-11-23): el CRA del cuadro de pago no
            # era el de la planilla 9. El C.Frec de la 9 es el SC_SSCC de la 1;
            # SCMT y OTRO quedan fuera, van por otro camino (usuaria), y EDAC-BF
            # tambien (como en la de arriba: no esta en la 9).
            {"tipo": "pago_por_concepto",
             "desc": "total por tipo de pago: planilla 9 = planilla 1",
             "detalle": {"archivo": "a_9_pagos", "hoja": "(csv)",
                         "fila_inicio": 2, "nombre": "P9",
                         "col_concepto": "H", "col_monto": "J"},
             "equivalencias": {"C.Frec": "SC_SSCC"},
             "excluir_conceptos": ["SCMT", "OTRO", "EDAC-BF"],
             "resumen": {"archivo": "a_1_cuadros",
                         "hoja": "01.SSCC_Recurso_Técnico",
                         "fila_inicio": 9, "nombre": "P1",
                         "col_concepto": "B", "col_monto": "E"},
             "tolerancia": TOL_PAGO_EMPRESA, "tolerancia_rel": TOL_PAGO_REL},
            # La 1 se arma pegando las hojas PAGO_EMPRESAS_* de la 4.
            _p4("cuadro1", "recibe y paga por empresa y tipo: planilla 4 = planilla 1",
                archivo_b="a_1_cuadros", nombre="P1"),
        ],
    },
    # -------------------------------------------------------------------------
    # V16 - EL CUADRO CERO. Es el que se va a pago: si sale mal hay que
    # refacturarle a todas las empresas. Por eso es el mas detallado.
    #
    # "#3" es la TERCERA hoja del libro. Se pide por posicion y no por nombre,
    # pero ojo: la cuenta incluye las hojas OCULTAS, y este libro tiene dos
    # antes de la que interesa. O sea "#3" es la primera hoja visible.
    # Las dos hojas 01.SSCC_Recurso_Tecnico (la del cuadro 1 y la del cuadro 0)
    # se llaman IGUAL pero son de archivos distintos: ojo al leer.
    # -------------------------------------------------------------------------
    "V16": {
        "archivo": "a_0_cuadros",
        "titulo": "0_CUADROS_RELIQUIDACION: el cuadro que se va a pago",
        "depende": ["a_1_cuadros"],
        "verif_previas": ["V15"],
        # Los cambios de empresa que se saltan en V14 se corrigen aca, con un
        # reemplazo (Italo, 2026-12-27). Ver revisor/saltados.py.
        "revisa_saltados_de": "V14",
        "comprobaciones": [
            # 1) La tabla que se copia del cuadro 1 al cuadro 0. Al ser copiar y
            #    pegar tienen que ser identicas; el orden puede cambiar, asi que
            #    se compara indexando por empresa.
            {"tipo": "tabla",
             "desc": "tabla I9:K del 1_CUADROS = tabla A5:C del cuadro 0 (por empresa)",
             "archivo_a": "a_0_cuadros", "hoja_a": "#3",
             "cols_a": ["A", "B", "C"], "fila_a": 5, "nombre_a": "cuadro 0 A5:C",
             "archivo_b": "a_1_cuadros", "hoja_b": "01.SSCC_Recurso_Técnico",
             "cols_b": ["I", "J", "K"], "fila_b": 9, "nombre_b": "1_CUADROS I9:K",
             "nombres_valor": ["paga", "recibe"],
             "sin_duplicados": True},

            # 2) La columna K es la lista consolidada de empresas: tiene que
            #    contener todo lo de A y de F, y no repetir ninguna.
            {"tipo": "pertenencia",
             "desc": "K5:K contiene todas las empresas de A5:A y F5:F, sin repetir",
             "archivo": "a_0_cuadros", "hoja": "#3", "fila_inicio": 5,
             "origen": ["A", "F"], "destino": ["K"],
             "sin_duplicados_destino": True},

            # 3) Las formulas L:U tienen que llegar justo hasta la ultima
            #    empresa de K. La Q queda AFUERA a proposito: esta vacia, es el
            #    espacio que separa dos tablas.
            {"tipo": "formulas_cubren",
             "desc": "las fórmulas de L:P y R:U cubren todas las empresas y no sobran",
             "archivo": "a_0_cuadros", "hoja": "#3",
             "cols": ["L:P", "R:U"], "fila_inicio": 5,
             "referencia": {"archivo": "a_0_cuadros", "hoja": "#3",
                            "col": "K", "fila_inicio": 5}},

            # 3.b) La D es aparte: D5 = B5+C5, o sea que acompaña a la TABLA
            #      PEGADA (A:C), no a la lista K. Y la K suele ser mas larga que
            #      la A, porque junta las empresas de A y de F. Si se comparara
            #      contra K, esta comprobacion fallaria siempre.
            #      Importa porque la D es lo que suma L5 (=SUMAR.SI(A:A;K5;D:D)):
            #      si se queda corta, las ultimas empresas suman 0.
            {"tipo": "formulas_cubren",
             "desc": "la fórmula de D cubre toda la tabla pegada (A:C) y no sobra",
             "archivo": "a_0_cuadros", "hoja": "#3",
             "cols": ["D"], "fila_inicio": 5,
             "referencia": {"archivo": "a_0_cuadros", "hoja": "#3",
                            "col": "A", "fila_inicio": 5}},

            # 4) La columna A de 01.SSCC_Recurso_Tecnico del CUADRO 0 tiene que
            #    tener EXACTAMENTE las mismas empresas que la K de la hoja #3:
            #    ni una de mas ni una de menos. Los 0 y los vacios del final se
            #    descartan, esos pueden estar.
            {"tipo": "mismas_empresas",
             "desc": "las empresas de K5:K (hoja #3) son las mismas de A9:A (01.SSCC del cuadro 0)",
             "lado_a": {"archivo": "a_0_cuadros", "hoja": "#3",
                        "col": "K", "fila_inicio": 5, "nombre": "hoja #3 K5:K"},
             "lado_b": {"archivo": "a_0_cuadros", "hoja": "01.SSCC_Recurso_Técnico",
                        "col": "A", "fila_inicio": 9, "nombre": "01.SSCC A9:A"}},

            # 5) El neto por empresa. En C9:C las empresas vienen REPETIDAS
            #    (una fila por reemplazo), asi que hay que agrupar y sumar G9:G
            #    y comparar contra J+K de la tabla resumen I9:K. Esta misma
            #    comprobacion cubre que las empresas de C y de I sean las mismas,
            #    porque avisa las que estan en un lado y no en el otro.
            {"tipo": "suma_por_empresa",
             "desc": "empresas de C9:C = empresas de I9:I, y suma de G9:G por empresa = J+K",
             "archivo": "a_0_cuadros", "hoja": "01.SSCC_Recurso_Técnico",
             "fila_inicio": 9,
             "col_empresa": "C", "col_monto": "G",
             "cols_resumen": ["I", "J", "K"],
             "nombre_resumen": "tabla I9:K del cuadro 0"},

            # 6) El descuadre del cuadro de pago, que hasta ahora se miraba a ojo.
            {"tipo": "umbral",
             "desc": "el descuadre del cuadro de pago (CPRT!I3) es chico",
             "clave": "DESCUADRE_CPRT", "maximo": UMBRAL_DESCUADRE_CPRT},

            # 7) La matriz esta armada con los datos de ahora, y el nombre
            #    definido la cubre justo. Caza que falte «Cuadro de pagos» o
            #    que falte «Actualiza Rango».
            {"tipo": "matriz_al_dia",
             "desc": "la matriz del cuadro de pagos está al día (y CPTEE la cubre)",
             "archivo": "a_0_cuadros", "hoja": "01.SSCC_Recurso_Técnico",
             "fila_tabla": 9, "nombre_definido": "CPTEE"},

            # 8) El CPRT corresponde a esa matriz. Caza que falte refrescar la
            #    tabla dinámica.
            # 9) Las formulas de la H del CPRT tienen que llegar a todas las filas:
            #    el csv se arma con la H, y donde no llegue el monto sale vacio.
            {"tipo": "formulas_cubren",
             "desc": "CPRT: las fórmulas de la H llegan a todas las filas",
             "archivo": "a_0_cuadros", "hoja": "CPRT",
             # solo_faltan: que la formula siga mas abajo esta bien; la dinamica
             # cambia de largo y el exportador corta por la columna A.
             "cols": ["H"], "fila_inicio": 7, "solo_faltan": True,
             "referencia": {"archivo": "a_0_cuadros", "hoja": "CPRT",
                            "col": "A", "fila_inicio": 7}},

            # 10) H solo puede ser igual a G o cero. Y avisa cuanto se retiene.
            {"tipo": "retencion_coherente",
             "desc": "CPRT: la H es igual a la G o es 0 (retención)",
             "archivo": "a_0_cuadros", "hoja": "CPRT", "fila_inicio": 7,
             "col_g": "G", "col_h": "H", "col_referencia": "A"},

            {"tipo": "cprt_al_dia",
             "desc": "el CPRT corresponde a la matriz (dinámica refrescada)",
             "archivo": "a_0_cuadros",
             "hoja_matriz": "01.SSCC_Recurso_Técnico",
             "hoja_cprt": "CPRT", "fila_cprt": 7},
        ],
    },
}

# =============================================================================
#  Definicion del arbol de carpetas / archivos
#  tipo: "carpeta" | "archivo"
#  espejo: id del archivo maestro con el que se compara la fecha de modificacion
# =============================================================================
# Modo 15 minutos: ya no existen los detalles diarios, el CCA, el 02
# Consolidado_Tabulado ni las bases Access (03b ENTRADA_SOB_SSCC, 03b
# ENTRADA_SOB y Ocupar_este_para_Reliquidacion). Sus nodos se sacaron del arbol
# junto con las verificaciones y los actualizadores que colgaban de ellos.
# Tampoco se usan (usuaria, 2026-10-23) la carpeta 01.a Sobrecostos de Energia
# (Consolidado_AAMM y Pago_Sobrecostos, con su V7), 00 Entregables/02 Costo de
# Oportunidad, ni el Retiros_h.parquet (con su Carga_Retiros.py).

XL = (".xlsm", ".xlsx", ".xlsb")

NODOS = [
    # La carpeta FD NO es parte de 02 CASO RELIQUIDACION: esta un nivel arriba.
    # Es el origen de todas las hojas FD, asi que se muestra para avisar si
    # falta antes de lanzar una actualizacion, y para ver si es mas nueva que
    # el archivo que se actualizo con ella. No se verifica: es solo origen.
    # "sube": la carpeta se resuelve desde base.parent, no desde base.
    dict(id="c_fd", tipo="carpeta", pref="",
         texto="../FD/          « ORIGEN — fuera de 02 CASO RELIQUIDACION »"),
    dict(id="a_sscc_desempeno", tipo="archivo", pref="    └── ",
         texto="SSCC_Desempeno*.xlsx|xlsm   (origen de las hojas FD)",
         carpeta=["FD"], sube=True, solo_info=True,
         patron=r"^sscc_desempeno", ext=XL, espejo=None),

    dict(id="c_ent", tipo="carpeta", pref="├── ", texto="00 Entregables/"),

    dict(id="c_ent_sob", tipo="carpeta", pref="│   ├── ", texto="01 Sobrecostos/"),
    dict(id="a_calc_sscc_ent", tipo="archivo", pref="│   │   └── ", texto="Cálculo_SobrecostosSSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables", "01 Sobrecostos"],
         patron=r"^calculo_sobrecostossscc_", ext=XL, espejo="a_calc_sscc_01"),

    dict(id="a_0_cuadros", tipo="archivo", pref="│   ├── ", texto="0_CUADROS_RELIQUIDACIÓN SSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^0_cuadros", ext=XL, espejo=None),
    dict(id="a_1_cuadros", tipo="archivo", pref="│   ├── ", texto="1_CUADROS_PAGO_SSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^1_cuadros", ext=XL, espejo=None),
    # Las 3, 5 y 6 se trabajan aca (Italo, 2026-12-28); antes el maestro estaba en
    # 04 Planilla 9. "entregable": se busca tambien alla, por los meses
    # anteriores (revisor/entregables.py). El id conserva el "_p9" a proposito:
    # con el estan guardadas las verificaciones de esos meses.
    dict(id="a_3_p9", tipo="archivo", pref="│   ├── ", texto="3_REMUNERACIÓN_SUBASTAS_E_ID_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^3_remuneracion_subastas", ext=XL, espejo=None,
         entregable=True),
    dict(id="a_4_rem", tipo="archivo", pref="│   ├── ", texto="4_REMUNERACIÓN_SC_CO_Y_Pagos_Retiros_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^4_remuneracion_sc", ext=XL, espejo=None),
    dict(id="a_5_p9", tipo="archivo", pref="│   ├── ", texto="5_REMUNERACIÓN_CRA_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^5_remuneracion_cra", ext=XL, espejo=None,
         entregable=True),
    dict(id="a_6_p9", tipo="archivo", pref="│   ├── ", texto="6_REMUNERACIÓN_REA_Y_CO_ERNC_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^6_remuneracion_rea", ext=XL, espejo=None,
         entregable=True),
    # Origen del pago de control de contingencias (EDAC) de la planilla 1. Por
    # lo general no se actualiza; Actualiza_Cuadro1.py lo deja elegir.
    dict(id="a_8_cc", tipo="archivo", pref="│   ├── ",
         texto="8_REMUNERACIÓN_CONTROL_CONTINGENCIAS_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^8_remuneracion_control", ext=XL,
         espejo=None),
    # 15 minutos: la planilla 9 es un csv.
    dict(id="a_9_pagos", tipo="archivo", pref="│   ├── ", texto="9_Pagos_Retiros_AAMM_*.csv",
         carpeta=["00 Entregables"], patron=r"^9_pagos_retiros(?!_plabacom)", ext=(".csv",), espejo=None),
    # Origen del BESS de la planilla 4 (lo compara V14).
    dict(id="a_11_bess", tipo="archivo", pref="│   └── ", texto="11_PAGOS_BESS_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^11_pagos_bess", ext=XL, espejo=None),

    dict(id="c_sob", tipo="carpeta", pref="├── ", texto="01 Sobrecostos/          « MAESTRO »"),
    dict(id="a_calc_sscc_01", tipo="archivo", pref="│   ├── ", texto="Cálculo_SobrecostosSSCC_AAMM_*.xlsm  (maestro)",
         carpeta=["01 Sobrecostos"], patron=r"^calculo_sobrecostossscc_", ext=XL, espejo=None),
    # 15 minutos: Reorganiza_SC_Cfrec.py arma la salida para Coyailen desde este
    # csv, en la misma carpeta (usuaria, 2026-10-29). La salida es
    # "crea_salida": en rojo si falta, con el boton activo.
    dict(id="a_sc_cfrec", tipo="archivo", pref="│   ├── ",
         texto="SC_CfrecSinFD_AAMM.csv   (entrada para Coyailen)",
         carpeta=["01 Sobrecostos"], patron=r"^sc_cfrecsinfd_(?!.*para_coyailen$)",
         ext=(".csv",), espejo=None),
    dict(id="a_sc_cfrec_coyailen", tipo="archivo", pref="│   └── ",
         texto="SC_CfrecSinFD_AAMM_para_coyailen.csv",
         carpeta=["01 Sobrecostos"], patron=r"^sc_cfrecsinfd_.*para_coyailen$",
         ext=(".csv",), espejo=None, crea_salida=True),

    dict(id="c_p9", tipo="carpeta", pref="└── ", texto="04 Planilla 9/          « ENTRADAS y pagos_varios »"),
    dict(id="a_prorrata", tipo="archivo", pref="    ├── ", texto="Prorrata_Retiros_AAMM_*.xlsx",
         carpeta=["04 Planilla 9"], patron=r"^prorrata_retiros", ext=XL, espejo=None),
    # 15 minutos: el CO de «SC y CO» sale de este csv, que reemplaza al
    # Calculo_CO (la carpeta 02 Costo de Oportunidad ya no se usa). Va en
    # 04 Planilla 9 (confirmado por la usuaria, 2026-10-23).
    dict(id="a_reporte_cra", tipo="archivo", pref="    ├── ",
         texto="Reporte_CRA_15min_AAMM.csv   (origen del CO de «SC y CO»)",
         carpeta=["04 Planilla 9"], patron=r"^reporte_cra", ext=(".csv",), espejo=None),
    # 15 minutos: reemplaza al Access Ocupar_este_para_Reliquidacion. Lo arma
    # Actualiza_Pagos_Varios.py desde las planillas 3, 5 y 6. "crea_salida": si
    # no existe se pinta en rojo, pero el boton queda activo, porque es
    # justamente el que lo crea.
    dict(id="a_pagos_varios", tipo="archivo", pref="    └── ",
         texto="pagos_varios_AAMM.csv   (Subastas + CRA + CO_ERNC + REA)",
         carpeta=["04 Planilla 9"], patron=r"^pagos_varios", ext=(".csv",),
         espejo=None, crea_salida=True),
]

NODO_POR_ID = {n["id"]: n for n in NODOS}


def _base_de(base, nodo):
    """Carpeta desde la que se resuelve un nodo. Casi todos bajan desde la raiz
    del caso; los marcados con "sube" (la carpeta FD) cuelgan un nivel arriba."""
    return Path(base).parent if nodo.get("sube") else Path(base)


# =============================================================================
#  Botón "Actualizar data": qué script lanza cada archivo maestro
# =============================================================================
# Solo va en los archivos que el usuario edita. La copia de
# Cálculo_SobrecostosSSCC en "00 Entregables" se actualiza copiando el maestro.
#   script   : ruta relativa a la carpeta del revisor. Puede traer subcarpeta.
#   planilla : para Actualiza_datos.py, cual radio preseleccionar.
#   texto    : rotulo del boton (por omision "Actualizar data").
# El valor es una LISTA porque una fila puede tener mas de un actualizador: el
# cuadro cero tiene dos, los reemplazos y los pasos del cuadro.
ACTUALIZADORES = {
    # Cálculo_SobrecostosSSCC tiene su propia ventana (FD y SOBRECOSTOS), aparte
    # de la de las planillas 3, 5 y 6 (usuaria, 2026-10-30).
    "a_calc_sscc_01": [dict(script="actualizadores/Actualiza_Sobrecostos.py")],
    "a_3_p9":         [dict(script="actualizadores/Actualiza_datos.py", planilla="p3")],

    # 15 minutos: la hoja "SC y CO" es una casilla mas de la planilla 5 dentro
    # de Actualiza_datos.py (junto con FD y prorrata), no un boton aparte. El
    # motor sigue en Actualiza_SC_CO.py, que Actualiza_datos importa.
    "a_5_p9":         [dict(script="actualizadores/Actualiza_datos.py", planilla="p5")],
    # Antes, el Access de la planilla 9 (Actualiza_Access_P9.py). En 15 minutos
    # es un csv que se arma desde las planillas 3, 5 y 6.
    "a_pagos_varios": [dict(script="actualizadores/Actualiza_Pagos_Varios.py")],
    "a_sc_cfrec_coyailen": [dict(script="actualizadores/Reorganiza_SC_Cfrec.py",
                                 texto="Generar para Coyailen")],
    "a_6_p9":         [dict(script="actualizadores/Actualiza_datos.py", planilla="p6")],
    # 15 minutos: la hoja 01.SSCC_Recurso_Técnico se arma desde las hojas
    # PAGO_EMPRESAS_* de la planilla 4 y, si se elige, el RESUMEN de la 8.
    "a_1_cuadros":    [dict(script="actualizadores/Actualiza_Cuadro1.py",
                            texto="Actualizar data")],
    "a_0_cuadros": [
        # Reemplazos REUC vive en su propia subcarpeta y tiene su propio
        # reemplazos_reuc.json (dentro de __config__), no el compartido.
        dict(script="Reemplazos REUC/ActualizaRemplazos.py",
             texto="Actualizar reemplazos"),
        # Los pasos del propio cuadro: tabla, tasa, formulas, macros, dinamica.
        dict(script="actualizadores/Actualiza_Cuadro0.py", texto="Actualizar cuadro 0"),
    ],
}

# Traduccion de los id del arbol a las claves del JSON de traspaso, que son las
# que esperan los actualizadores.
CLAVES_TRASPASO = {
    "a_sscc_desempeno": "sscc_desempeno",
    "a_prorrata":       "prorrata_retiros",
    "a_calc_sscc_01":   "calculo_sscc_maestro",
    "a_reporte_cra":    "reporte_cra",
    "a_pagos_varios":   "pagos_varios",
    "a_sc_cfrec":       "sc_cfrec",
    "a_sc_cfrec_coyailen": "sc_cfrec_coyailen",
    "a_3_p9":           "p3",
    "a_5_p9":           "p5",
    "a_6_p9":           "p6",
    "a_0_cuadros":      "cuadro_0",
    "a_1_cuadros":      "cuadro_1",
    "a_4_rem":          "p4",
    "a_8_cc":           "p8",
}

ARCHIVO_TRASPASO = "_traspaso_actualizador.json"
TRASPASO_VERSION = _traspaso.VERSION_ACTUAL

# Acciones que corren DENTRO del revisor, sin lanzar otro proceso. Se distinguen
# de ACTUALIZADORES porque no abren ventana ni tocan Excel: leen y escriben
# nomas, asi que no vale la pena un .py aparte.
#   {id del arbol: [(rotulo del boton, nombre del metodo), ...]}
ACCIONES_INTERNAS = {
    "a_0_cuadros": [("Exportar CPRT", "_exportar_cprt")],
}

# colores
C_OK        = "#1a7f1a"
C_FALTA     = "#c00000"
C_AMARILLO  = "#ffe600"
C_VENCIDA   = "#ff9900"
C_GRIS      = "#777777"
C_NEUTRO    = "SystemButtonFace"

DIR_SCRIPT = Path(__file__).resolve().parent
DIR_CONFIG = _cfg.carpeta_config()
CONFIG_PATH = DIR_CONFIG / "config.json"
DIR_SALIDAS = _sal.raiz_salidas()


def dir_mes(aamm, crear=False):
    """00_Salidas/AAAA/MM Mes, adentro de Revisor_Relq.

    La logica vive en __comun__/salidas.py porque los comparadores tienen que armar
    exactamente la misma ruta; si se separan, uno lee donde el otro no escribe.
    """
    return _sal.carpeta_mes(DIR_SALIDAS, aamm, crear=crear)


def dir_config_mes(aamm, crear=False):
    """__config__/AAAA/MM Mes para estado, cache y traspasos internos."""
    return _sal.carpeta_mes(DIR_CONFIG, aamm, crear=crear)


def dir_config_balance(clave, crear=False):
    """__config__/AAAA/MM Mes/<Proceso>: el estado y el cache de UN balance
    ('2601_Definitivo'). Sin proceso ('2601') es la del mes, como antes.
    Ver __comun__/balance.py."""
    return _balance.dir_balance(dir_config_mes, clave, crear=crear)


escribir_json = _cfg.escribir_json


# =============================================================================
#  Utilidades
# =============================================================================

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
CLAVE_ALTO_LOG = "alto_bitacora"        # en pixeles, por usuario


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


def leer_valores_cfg():
    """La ubicacion de los valores es estructural, no por usuario: va en la
    clave compartida '_valores', DENTRO de la seccion de esta version (ver
    SECCION_CONFIG). Los '_valores' de afuera son los de la horaria."""
    sec = _cfg.leer_todo(CONFIG_PATH).get(SECCION_CONFIG)
    valores = sec.get("_valores", {}) if isinstance(sec, dict) else {}
    return valores if isinstance(valores, dict) else {}


def guardar_valores_cfg(clave, campos):
    return _modificar_config(
        lambda todo: todo.setdefault("_valores", {}).setdefault(clave, {}).update(campos))


def aplicar_valores_cfg():
    guardado = leer_valores_cfg()
    permitidos = ("hoja", "celda", "columna",
                  "fila_inicio", "columna_filtro", "valores_filtro",
                  "columna_etiqueta", "texto_fila", "columna_valor")
    for clave, campos in guardado.items():
        if clave not in VALORES:
            continue
        for k, v in campos.items():
            if k not in permitidos:
                continue
            if k == "fila_inicio":
                try:
                    v = int(str(v).strip())
                except Exception:
                    continue
            elif k == "valores_filtro" and isinstance(v, str):
                v = [x.strip() for x in v.split(",") if x.strip()]
            VALORES[clave][k] = v


def abrir_en_explorador(ruta, es_archivo=False):
    if not ruta:
        return
    p = Path(ruta)
    if not p.exists():
        return
    carpeta = p.parent if es_archivo else p
    try:
        if sys.platform == "win32":
            subprocess.Popen(["explorer", str(carpeta)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(carpeta)])
        else:
            subprocess.Popen(["xdg-open", str(carpeta)])
    except Exception:
        pass


normalizar = _texto.suave_textual


# La búsqueda y el caché de directorios viven en un módulo interno cohesivo.
# Guardado como los de __comun__: lanzado con pythonw no hay consola, así que un
# ImportError suelto mataría el Revisor en silencio.
try:
    from revisor.archivos import (
        TOL_MTIME, RE_COPIA, buscar_archivo, buscar_carpeta, cache_directorios,
        es_copia, es_temporal, fmt_fecha, fmt_monto, iguales_mtime, leer_dir,
        mtime, resolver_carpeta, tamano,
    )
    from revisor import entregables as _entregables
except ImportError as e:
    _morir_import(
        "No se pudo cargar la carpeta 'revisor/', que va adentro de\n"
        "Revisor_Relq/__15min__, al lado de Revisor_Reliquidacion_15min.py.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta actual: {DIR_VERSION}\n\nDetalle: {e}",
        titulo="Falta la carpeta revisor/")


# =============================================================================
#  Estado de verificaciones (se guarda dentro de la carpeta del caso)
# =============================================================================

def detectar_aamm(rutas):
    """Deduce el AAMM reliquidado del sufijo _AAMM_ de los nombres de archivo
    (se queda con el mas repetido). Devuelve (aamm, motivo) o (None, motivo).
    En el modo horario habia un segundo intento con las fechas AAAAMMDD de los
    detalles diarios; en el modo 15 minutos esos archivos no existen."""
    votos = {}
    pat = re.compile(r"_(\d{4})_")
    for r in rutas.values():
        if not r or not hasattr(r, "stem"):
            continue
        for m in pat.finditer(r.stem):
            votos[m.group(1)] = votos.get(m.group(1), 0) + 1
    if votos:
        top = max(votos.items(), key=lambda kv: (kv[1], kv[0]))
        detalle = ", ".join(f"{k}×{v}" for k, v in sorted(votos.items(),
                                                          key=lambda kv: -kv[1]))
        return top[0], f"del nombre de los archivos ({detalle})"
    return None, "no se pudo deducir"


def firma_verificador(vid):
    """Huella corta y estable de COMO esta definida una verificacion.

    Existe para que un resultado guardado con una definicion vieja no se muestre
    nunca como si fuera del chequeo actual. Si se cambian las hojas, columnas,
    filas o comprobaciones de un verificador, la huella cambia y el registro
    anterior se descarta en vez de quedar mostrando datos de rangos que ya no se
    leen (por ejemplo columnas que ni existen en la definicion nueva).
    """
    import hashlib
    v = VERIFICADORES.get(vid) or {}
    # Solo lo que define QUE se lee y QUE se compara. El titulo no entra: cambiar
    # una palabra del rotulo no deberia invalidar un resultado bueno.
    relevante = {
        "archivo": v.get("archivo"),
        "depende": list(v.get("depende") or []),
        "previas": list(v.get("verif_previas") or []),
        "comprobaciones": v.get("comprobaciones") or [],
    }
    crudo = json.dumps(relevante, sort_keys=True, ensure_ascii=False,
                       default=str)
    return hashlib.sha1(crudo.encode("utf-8")).hexdigest()[:12]


try:
    from revisor.estado import (
        ARCHIVO_CACHE, ARCHIVO_ESTADO, CacheValores as _CacheValores,
        Estado as _Estado, leer_estado_mes as _leer_estado_mes,
    )
    from revisor import cambio_hora as _cambio_hora
except ImportError as e:
    _morir_import(
        "No se pudo cargar la carpeta 'revisor/', que va adentro de\n"
        "Revisor_Relq/__15min__, al lado de Revisor_Reliquidacion_15min.py.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta actual: {DIR_VERSION}\n\nDetalle: {e}",
        titulo="Falta la carpeta revisor/")


class Estado(_Estado):
    """Compatibilidad histórica con las dependencias del punto de entrada."""

    def __init__(self):
        # Por balance (año_mes_proceso), no por mes: ver __comun__/balance.py.
        super().__init__(dir_config_balance, escribir_json, firma_verificador)


def partir_signo(clave):
    """En las listas de comprobaciones una clave puede llevar '-' delante para
    entrar con signo cambiado.  '-P4_L6' -> ('P4_L6', -1.0)"""
    c = str(clave)
    if c.startswith("-"):
        return c[1:], -1.0
    return c, 1.0


def huella_spec(spec):
    """Firma de QUE se lee de un archivo. Si cambia la hoja, la celda, la
    columna o el filtro, la huella cambia y el cache no aplica."""
    t = spec.get("tipo")
    if t == "excel_col":
        return "|".join(["col", str(spec.get("hoja", "")), str(spec.get("columna", "")),
                         str(spec.get("fila_inicio", "")),
                         str(spec.get("columna_filtro", "")),
                         ",".join(spec.get("valores_filtro") or [])]
                        # Solo si lo hay, para no cambiar la huella (y vaciar
                        # el cache) de los valores que no lo usan.
                        + (["sin:" + ",".join(spec["excluir_filtro"])]
                           if spec.get("excluir_filtro") else []))
    if t == "excel":
        return "|".join(["celda", str(spec.get("hoja", "")), str(spec.get("celda", ""))])
    if t == "excel_etiqueta":
        return "|".join(["etq", str(spec.get("hoja", "")),
                         str(spec.get("columna_etiqueta", "")),
                         str(spec.get("texto_fila", "")),
                         str(spec.get("columna_valor", "")),
                         str(spec.get("fila_inicio", ""))])
    return str(t)


class CacheValores(_CacheValores):
    """Compatibilidad histórica con las dependencias del punto de entrada."""

    def __init__(self):
        super().__init__(dir_config_balance, escribir_json, mtime, tamano, fmt_fecha)


CACHE = CacheValores()


def leer_estado_mes(clave):
    """Lee el estado de cualquier balance ('2601_Definitivo', o '2601' sin
    proceso) sin tocar el estado en uso."""
    return _leer_estado_mes(clave, dir_config_balance)


ESTADO = Estado()


# =============================================================================
#  Lectura de valores
# =============================================================================
# Los adaptadores Excel viven en revisor/lectores.py. Se reexportan para
# conservar los nombres históricos que usan los verificadores de este archivo.
try:
    from revisor import lectores as _lectores
    from revisor.lectores import (
        # _suma_rango_openpyxl es privado del modulo pero leer_valor_excel se
        # quedo aca y lo usa: sin importarlo el rango cae al camino de Excel.
        _suma_rango_openpyxl,
        CACHE_COLUMNAS, NS_XL, NS_REL, armar_tabla,
        buscar_marcas_rapido, col_letra, col_letra_a_num, desescapar_xml,
        diagnosticar_celda, es_significativo, es_zip_excel, expandir_columnas,
        leer_celdas_rapido, leer_columna_excel, leer_columnas_rapido, leer_formulas_rapido,
        resolver_hoja, ubicar_hoja_xml,
    )
except ImportError as e:
    _morir_import(
        "No se pudo cargar revisor/lectores.py.\n\n"
        f"Carpeta actual: {DIR_VERSION}\n\nDetalle: {e}",
        titulo="Falta la carpeta revisor/")


# =============================================================================
#  Exportar el CPRT a csv
# =============================================================================
# El cuadro cero trae en su hoja "CPRT" el cuadro de pago ya armado. Hay que
# sacarlo tal cual a un .csv que se manda a pago.
#
# Detalles que importan y no son obvios:
#  - La codificacion es cp1252, NO utf-8. Y la hoja trae "Fecha Generaci„n:" con
#    el caracter roto de fabrica; se copia ASI COMO ESTA a proposito, sin
#    arreglarlo, porque el archivo que espera el destinatario lo trae asi.
#  - Fin de linea CRLF, y todas las lineas con el mismo ancho (las de cabecera
#    se rellenan con comas vacias).
#  - Debajo de los datos hay filas con formulas que arrastran 0. Se cortan por
#    la columna A: si A no dice "Fila", la fila no va.
HOJA_CPRT = "CPRT"
CPRT_FILAS_META = 5          # las 5 lineas de cabecera (Coordinador, Concepto, ...)
CPRT_FILA_ENCABEZADO = 6     # la fila de nombres de columna
# El csv lleva 7 campos: A:F mas UNA columna de monto. Esa columna es la H
# ("Monto retenido"), NO la G ("Monto"):
#     H = G puesta en 0 cuando el acreedor esta en la lista de retenciones
#         =SI(CONTAR.SI('Retenciones Empresas FMCP'!I:I;E7)<>0;0;1)*G7
# O sea que el csv paga el monto NETO DE RETENCIONES, igual que hace la macro
# CPRT_csv del libro (su columna M concatena hasta la H).
CPRT_N_CAMPOS = 7
CPRT_COL_MONTO = 8           # 1-based: 8 = H. Poner 7 para volver a la G.
# El ROTULO de esa columna se sigue tomando de la G, o sea que el encabezado dice
# "Monto" y no "Monto retenido". Es a proposito: el unico csv que sabemos que el
# destinatario acepto (CPRT_2312_R01D.csv) dice "Monto", y si el sistema que lo
# lee mira el nombre de la columna, cambiarlo lo rompe. Los DATOS si salen de la
# H. Poner False para que el rotulo tambien salga de la H.
CPRT_ROTULO_DESDE_G = True
CPRT_CODIF = "cp1252"


def _celda_csv(v):
    """Convierte un valor de celda al texto que va en el csv."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        # Los montos van enteros y sin separador de miles.
        return str(int(round(v))) if abs(v - round(v)) < 1e-9 else repr(v)
    if isinstance(v, datetime):
        return f"{v.month}/{v.day}/{v.year} {v.hour}:{v.minute:02d}"
    return str(v).strip()


def exportar_cprt(ruta_xlsm, ruta_csv, log):
    """Escribe el csv del CPRT. Devuelve (n_filas_datos, n_con_retencion)."""
    import openpyxl
    wb = openpyxl.load_workbook(str(ruta_xlsm), data_only=True, read_only=True)
    try:
        hoja = next((n for n in wb.sheetnames
                     if normalizar(n) == normalizar(HOJA_CPRT)), None)
        if hoja is None:
            raise RuntimeError(
                f"No está la hoja '{HOJA_CPRT}'. Hojas: {', '.join(wb.sheetnames)}")
        sh = wb[hoja]
        im = CPRT_COL_MONTO - 1           # indice 0-based de la columna de monto
        salida, n_datos, n_retenidas, retenido = [], 0, 0, 0.0
        raras = []
        for i, f in enumerate(sh.iter_rows(min_row=1, max_row=sh.max_row,
                                           min_col=1, max_col=8,
                                           values_only=True), 1):
            # Las 6 primeras son A:F; la septima es la columna de monto elegida.
            fila = list(f[:CPRT_N_CAMPOS - 1]) + [f[im]]
            if i <= CPRT_FILAS_META or i == CPRT_FILA_ENCABEZADO:
                if i == CPRT_FILA_ENCABEZADO and CPRT_ROTULO_DESDE_G:
                    fila[-1] = f[6]       # el rotulo de la G ("Monto")
                salida.append([_celda_csv(v) for v in fila])
                continue
            if f[0] is None or not str(f[0]).strip():
                continue          # cola de formulas arrastrando 0
            g, h = f[6], f[7]
            if isinstance(g, (int, float)) and isinstance(h, (int, float)):
                if abs(h - g) > TOLERANCIA:
                    if abs(h) <= TOLERANCIA:
                        n_retenidas += 1
                        retenido += float(g)
                    else:
                        # H no es G ni 0: la formula de la H esta mal.
                        raras.append((i, g, h))
            salida.append([_celda_csv(v) for v in fila])
            n_datos += 1
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if not n_datos:
        raise RuntimeError("La hoja CPRT no tiene filas de datos: no se escribe nada.")

    tmp = Path(ruta_csv).with_suffix(".csv.tmp")
    with open(tmp, "w", newline="", encoding=CPRT_CODIF, errors="replace") as fh:
        csv.writer(fh, delimiter=",", lineterminator="\r\n",
                   quoting=csv.QUOTE_MINIMAL).writerows(salida)
    os.replace(tmp, ruta_csv)

    letra = col_letra(CPRT_COL_MONTO)
    log(f"        {n_datos} fila(s) de datos, {len(salida)} línea(s) en total")
    log(f"        {CPRT_N_CAMPOS} campos (A:F + {letra}), "
        f"codificación {CPRT_CODIF}, fin de línea CRLF")
    if CPRT_ROTULO_DESDE_G and CPRT_COL_MONTO != 7:
        log(f"        los datos salen de la {letra}, pero el rótulo sigue diciendo "
            f'"{_celda_csv(salida[CPRT_FILA_ENCABEZADO - 1][-1])}"')
    if n_retenidas:
        log(f"        OJO: {n_retenidas} fila(s) van en 0 por retención, o sea "
            f"{fmt_monto(retenido)} que NO se paga.")
        log(f"        El csv lleva la columna {letra} (Monto retenido), así que eso "
            f"es a propósito. Confírmalo antes de mandarlo.")
    if raras:
        log(f"        >> {len(raras)} fila(s) con H que no es G ni 0: la fórmula "
            f"de la H está mal.")
        for i, g, h in raras[:10]:
            log(f"             fila {i}: G={fmt_monto(g)}  H={fmt_monto(h)}")
    return n_datos, n_retenidas


# =============================================================================
#  El cuadro de pagos: la matriz y la tabla dinamica
# =============================================================================
# CuadroPago arma en 01.SSCC_Recurso_Tecnico una matriz cruzada:
#     N8  = "Pagan"            O8:..8 = las empresas que RECIBEN
#     N9:N.. = las que PAGAN   el interior = el reparto proporcional
# Despues Actualiza_rango_1 apunta el nombre CPTEE a esa matriz, y de ahi la
# Power Query alimenta la dinamica de CPRT, que es de donde sale el csv de pago.
#
# La cadena tiene tres puntos donde se puede quedar desincronizada, y el usuario
# no se entera porque cada pieza sigue mostrando numeros del paso anterior:
#   1. se actualizaron los datos pero no se corrio CuadroPago  -> matriz vieja
#   2. se corrio CuadroPago pero no Actualiza Rango            -> CPTEE viejo
#   3. no se refresco la dinamica                              -> CPRT viejo
UMBRAL_PAR_SEGURO = 100.0     # ver comentario en comparar_cprt_con_matriz


def columnas_de_fila(ruta, hoja, fila, log):
    """Letras de las columnas que tienen algo en esa fila, en orden.

    Existe para no poner un tope fijo de columnas. La matriz del cuadro de pagos
    tiene una columna por cada empresa que RECIBE, y eso cambia todos los meses:
    con un tope escrito a mano, el mes que se pase se pierden receptores en
    silencio y las verificaciones reportan faltantes que en realidad estan ahi.
    """
    import zipfile
    if not es_zip_excel(ruta):
        log(f"    ! {Path(ruta).name}: formato no soportado")
        return None
    fila = int(fila)
    # El \D del final evita que la fila 8 matchee con la 80 o la 815.
    patron = re.compile(rb'<c r="([A-Z]{1,3})' + str(fila).encode() + rb'"')
    encontradas = set()
    try:
        with zipfile.ZipFile(str(ruta)) as z:
            ruta_hoja, hojas = ubicar_hoja_xml(z, hoja)
            if ruta_hoja is None:
                log(f"    ! La hoja '{hoja}' no existe. Hojas: {', '.join(hojas)}")
                return None
            with z.open(ruta_hoja) as f:
                cola = b""
                while True:
                    trozo = f.read(1 << 20)
                    if not trozo:
                        break
                    buf = cola + trozo
                    fin = 0
                    for m in patron.finditer(buf):
                        fin = m.end()
                        encontradas.add(m.group(1).decode())
                    cola = buf[fin:] if fin else buf[-64:]
    except Exception as e:
        log(f"    ! No se pudieron leer las columnas de la fila {fila}: {e}")
        return None
    return sorted(encontradas, key=col_letra_a_num)


def leer_matriz_pago(ruta, hoja, log, fila_enc=8, col_ini="N"):
    """Lee la matriz cruzada. Devuelve dict con:
        pagan     : {nombre: fila}
        reciben   : {nombre: columna}
        montos    : {(pagador, receptor): monto}
        ultima_fila / ultima_col  (numero de columna)
    o None si no se pudo leer.

    Se descartan la fila y la columna de totales: CuadroPago escribe un "Total"
    al final de cada lado, y esos no son pares de pago.
    """
    # Hasta donde llega el encabezado de la matriz lo dice el propio archivo.
    presentes = columnas_de_fila(ruta, hoja, fila_enc, log)
    if presentes is None:
        return None
    n_ini = col_letra_a_num(col_ini)
    ultima = max((col_letra_a_num(c) for c in presentes if
                  col_letra_a_num(c) >= n_ini), default=n_ini)
    cols = [col_letra(n) for n in range(n_ini, ultima + 1)]
    log(f"        encabezado de la matriz: {col_ini}{fila_enc} a "
        f"{col_letra(ultima)}{fila_enc}  ({len(cols)} columna(s))")
    datos = leer_columnas_rapido(ruta, hoja, cols, fila_enc, log)
    if datos is None:
        return None

    def es_nombre(v):
        return (isinstance(v, str) and v.strip()
                and not v.startswith("#")
                and normalizar(v) not in ("", "0", "total"))

    # Receptores: la fila del encabezado, de la segunda columna en adelante.
    reciben = {}
    for c in cols[1:]:
        v = datos.get(c, {}).get(fila_enc)
        if v is None or (isinstance(v, str) and not v.strip()):
            break                      # la matriz termina en el primer hueco
        if es_nombre(v):
            reciben[str(v).strip()] = c
    # Pagadores: la primera columna, de la fila siguiente hacia abajo.
    pagan = {}
    for f in sorted(datos.get(cols[0], {})):
        if f <= fila_enc:
            continue
        v = datos[cols[0]][f]
        if es_nombre(v):
            pagan[str(v).strip()] = f
    montos = {}
    for p, f in pagan.items():
        for r, c in reciben.items():
            v = datos.get(c, {}).get(f)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                montos[(normalizar(p), normalizar(r))] = float(v)
    return {"pagan": pagan, "reciben": reciben, "montos": montos,
            "ultima_fila": max(pagan.values()) if pagan else fila_enc,
            "ultima_col": max((col_letra_a_num(c) for c in reciben.values()),
                              default=col_letra_a_num(col_ini))}


def leer_nombre_definido(ruta, nombre):
    """El rango al que apunta un nombre definido, tal como esta guardado.
    Puede venir en A1 ($N$8:$T$89) o en R1C1 localizado (F8C14:F84C22)."""
    import zipfile
    try:
        with zipfile.ZipFile(str(ruta)) as z:
            wx = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    except Exception:
        return None
    m = re.search(r'<definedName name="' + re.escape(nombre)
                  + r'"[^>]*>([^<]*)</definedName>', wx)
    return m.group(1) if m else None


def celdas_de_rango(texto):
    """(fila_fin, col_fin) del final de un rango, sea A1 o R1C1 localizado.
    Devuelve None si no se entiende."""
    if not texto:
        return None
    t = texto.replace("=", "").strip()
    t = t.split("!")[-1]
    # R1C1 localizado: F8C14:F84C22  (Fila/Columna, en Excel en espanol)
    m = re.search(r"[FR](\d+)[CL](\d+)\s*$", t)
    if m:
        return int(m.group(1)), int(m.group(2))
    # A1: $N$8:$T$89
    m = re.search(r"\$?([A-Z]{1,3})\$?(\d+)\s*$", t)
    if m:
        return int(m.group(2)), col_letra_a_num(m.group(1))
    return None


# =============================================================================
#  "Traer maestro": rehacer una copia a partir de su maestro
# =============================================================================
# La copia de Cálculo_SobrecostosSSCC en "00 Entregables" no se genera con un
# script: se copia del maestro a mano. Este boton hace eso mismo.
#
# CLAVE: se copia con shutil.copy2, que CONSERVA la fecha de modificacion. Si se
# copiara con copy() a secas, la copia quedaria con la fecha de ahora y el revisor
# la seguiria marcando en amarillo, porque compara justamente por fecha.


def plan_traer_maestro(nodo, ruta_copia, ruta_maestro, carpeta_copia):
    """Arma la lista de operaciones, sin tocar el disco.

    Devuelve (acciones, avisos). Cada accion es
        ("copiar"|"reemplazar"|"borrar", origen_o_None, destino, etiqueta)

    Se separa del ejecutor a proposito: asi se puede mostrar al usuario exactamente
    que se va a hacer ANTES de hacerlo, y se puede probar sin borrar nada.
    """
    acciones, avisos = [], []

    if ruta_maestro is None:
        avisos.append("No se encontro el archivo maestro.")
        return [], avisos
    if carpeta_copia is None:
        avisos.append("No existe la carpeta de destino.")
        return [], avisos
    destino = carpeta_copia / ruta_maestro.name
    if ruta_copia is None:
        acciones.append(("copiar", ruta_maestro, destino, ruta_maestro.name))
    elif iguales_mtime(mtime(ruta_maestro), mtime(ruta_copia)):
        pass                                       # ya esta al dia
    else:
        if ruta_copia.name != ruta_maestro.name:
            acciones.append(("borrar", None, ruta_copia, ruta_copia.name))
        acciones.append(("reemplazar", ruta_maestro, destino, ruta_maestro.name))
    return acciones, avisos


def ids_de_verificacion(vid):
    """Nodos del arbol que un verificador necesita leer.

    Se usa para releer del disco SOLO lo que hace falta antes de verificar. En
    un disco de red la lectura completa del arbol se lleva su tiempo, y para
    verificar un archivo no aporta nada.

    Se juntan de todos lados para no dejar ninguno afuera: el archivo propio, los
    "depende", los archivos que nombra cada comprobacion (incluidos los anidados
    en referencia/lado_a/lado_b) y los de los VALORES que use.
    """
    v = VERIFICADORES.get(vid)
    if not v:
        return set()
    ids = {v["archivo"]}
    ids.update(v.get("depende", []))
    for c in v.get("comprobaciones", []):
        for k in ("archivo", "archivo_a", "archivo_b"):
            if c.get(k):
                ids.add(c[k])
        for anidado in ("referencia", "lado_a", "lado_b"):
            sub = c.get(anidado)
            if isinstance(sub, dict) and sub.get("archivo"):
                ids.add(sub["archivo"])
        for k in _verificaciones.claves_de(c):
            spec = VALORES.get(k)
            if spec and spec.get("archivo"):
                ids.add(spec["archivo"])
    return {i for i in ids if i}


def ids_de_verificaciones(vids):
    """Union de los nodos que necesitan varios verificadores, con sus previas."""
    ids, pendientes, vistos = set(), list(vids), set()
    while pendientes:
        vid = pendientes.pop()
        if vid in vistos:
            continue
        vistos.add(vid)
        ids |= ids_de_verificacion(vid)
        # Las previas se evaluan tambien, asi que sus archivos entran igual.
        pendientes += VERIFICADORES.get(vid, {}).get("verif_previas", [])
    return ids


def ultimo_significativo(datos, columna):
    """(fila, valor) del ultimo dato util de una columna, omitiendo vacios,
    ceros y errores. (None, None) si no hay ninguno."""
    for f in sorted(datos.get(columna, {}), reverse=True):
        v = datos[columna][f]
        if es_significativo(v):
            return f, v
    return None, None


def leer_valor_por_etiqueta(ruta, hoja, col_etiqueta, texto, col_valor,
                            fila_inicio, log):
    """Busca la fila cuya col_etiqueta diga `texto` y devuelve el numero que hay
    en col_valor de esa misma fila. Sirve para tablas que cambian de largo: no
    importa en que fila quede el "Total general", se lo busca por el rotulo.
    Si aparece mas de una vez se usa la ULTIMA."""
    datos = leer_columnas_rapido(ruta, hoja, [col_etiqueta, col_valor],
                                 fila_inicio, log)
    if datos is None:
        return None
    objetivo = normalizar(texto)
    filas = []
    for f, v in datos.get(col_etiqueta, {}).items():
        if isinstance(v, str) and normalizar(v) == objetivo:
            filas.append(f)
    if not filas:
        parecidas = [f"{col_etiqueta}{f}={str(v)[:24]!r}"
                     for f, v in sorted(datos.get(col_etiqueta, {}).items())[-6:]]
        log(f"    ! No encontré la fila '{texto}' en la columna {col_etiqueta}.")
        if parecidas:
            log(f"      últimos rótulos leídos: {', '.join(parecidas)}")
        return None
    fila = max(filas)
    if len(filas) > 1:
        log(f"      '{texto}' aparece {len(filas)} veces; se usa la fila {fila}")
    v = datos.get(col_valor, {}).get(fila)
    if not isinstance(v, (int, float)):
        log(f"    ! {col_valor}{fila} no es un número: {str(v)[:40]!r}")
        return None
    log(f"      fila '{texto}' = {col_etiqueta}{fila}, valor en {col_valor}{fila}")
    return float(v)


def leer_valor_excel(ruta, hoja, celda, log):
    """Lee una celda o la suma de un rango. Tres caminos, del mas rapido al mas
    lento: streaming del XML, openpyxl, y por ultimo Excel via xlwings."""
    # --- 1) streaming del XML: no carga el libro, corta al pasar la fila -----
    if ":" not in celda:
        rapido = leer_celdas_rapido(ruta, hoja, [celda])
        if rapido:
            v = rapido.get(celda.upper())
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return float(v)
            if isinstance(v, str) and v.startswith("#"):
                log(f"    ! {hoja}!{celda} tiene un error de fórmula: {v}")
                return None

    # --- 2) openpyxl --------------------------------------------------------
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(ruta), data_only=True, read_only=True)
        try:
            real = resolver_hoja(wb.sheetnames, hoja)
            if real is None:
                log(f"    ! La hoja '{hoja}' no existe. Hojas: {', '.join(wb.sheetnames)}")
                return None
            ws = wb[real]
            if ":" in celda:
                v = _suma_rango_openpyxl(ws, celda)
            else:
                v = ws[celda].value
                if not isinstance(v, (int, float)):
                    v = None
            if v is not None:
                return float(v)
            log(f"    · {hoja}!{celda} sin valor guardado en el archivo:")
            if ":" not in celda:
                diagnosticar_celda(ruta, hoja, celda, log)
            log("    · reintentando abriendo Excel...")
        finally:
            wb.close()
    except Exception as e:
        log(f"    · openpyxl no pudo leer ({e}); reintentando con Excel...")

    # --- xlwings ------------------------------------------------------------
    app = wb2 = None
    try:
        import xlwings as xw
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        wb2 = app.books.open(str(ruta), read_only=True, update_links=False)
        nombres = [s.name for s in wb2.sheets]
        real = resolver_hoja(nombres, hoja)
        if real is None:
            log(f"    ! La hoja '{hoja}' no existe. Hojas: {', '.join(nombres)}")
            return None
        sh = wb2.sheets[real]
        val = sh.range(celda).value
        if isinstance(val, list):
            total, hubo = 0.0, False
            pila = [val]
            while pila:
                x = pila.pop()
                if isinstance(x, list):
                    pila.extend(x)
                elif isinstance(x, (int, float)):
                    total += float(x)
                    hubo = True
            return total if hubo else None
        return float(val) if isinstance(val, (int, float)) else None
    except Exception as e:
        log(f"    ! Error leyendo con Excel: {e}")
        return None
    finally:
        try:
            if wb2 is not None:
                wb2.close()
            if app is not None:
                app.quit()
        except Exception:
            pass


def obtener_hojas(ruta):
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(ruta), data_only=True, read_only=True)
        nombres = list(wb.sheetnames)
        wb.close()
        return nombres
    except Exception:
        pass
    app = wb2 = None
    try:
        import xlwings as xw
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        wb2 = app.books.open(str(ruta), read_only=True, update_links=False)
        return [s.name for s in wb2.sheets]
    except Exception:
        return []
    finally:
        try:
            if wb2 is not None:
                wb2.close()
            if app is not None:
                app.quit()
        except Exception:
            pass


def listar_hojas(ruta, log):
    hojas = obtener_hojas(ruta)
    if hojas:
        log(f"    Hojas de {ruta.name}: {', '.join(hojas)}")
    else:
        log(f"    No se pudieron listar las hojas de {ruta.name}")


def obtener_valor(clave, rutas, log, usar_cache=True):
    return _lectores.obtener_valor(clave, rutas, log, usar_cache)


try:
    from revisor import verificaciones as _verificaciones
    from revisor import lanzamiento as _lanzamiento
    from revisor import embalses as _embalses
    from revisor import planilla4 as _planilla4
    from revisor import diagnostico_planilla4 as _diagnostico_p4
    from revisor import registro as _registro
    from revisor import saltados as _saltados
except ImportError as e:
    _morir_import(
        "No se pudieron cargar los motores internos del Revisor.\n\n"
        f"Detalle: {e}", titulo="Falta la carpeta revisor/")

# Los módulos reciben las dependencias históricas sin importar este punto de
# entrada; así no hay ciclos y los nombres externos siguen viviendo acá.
_lectores.configurar(globals())
_verificaciones.configurar(globals())
_lanzamiento.configurar(globals())

# =============================================================================
#  Aplicacion
# =============================================================================

class Revisor:
    def __init__(self, root):
        self.root = root
        self.cfg = leer_config()
        aviso_procesos = self._renombrar_procesos()
        self.rutas = {}          # id -> Path | None
        self.ubicadas = {}       # planillas 3, 5 y 6: id -> (entregables, 04 Planilla 9)
        self.filas = {}          # id -> dict de widgets
        self.cola = queue.Queue()
        # Centrales "-numero" fuera de la lista que vio la ultima tanda de
        # verificaciones: al terminar se pregunta si son embalses nuevos.
        self.sufijo_pendientes = {}
        self.trabajando = False
        self.timer = {"on": False, "t0": 0.0}

        root.title("Revisor de entregables — CASO RELIQUIDACION (15 minutos)")
        # Arranca MAXIMIZADA, aprovechando toda la pantalla: las filas del arbol
        # son anchas (nombre + fecha + estado + hasta cuatro botones) y en un
        # monitor chico se cortaban.
        # El geometry va igual como respaldo: es el tamano que toma la ventana
        # cuando el usuario la desmaximiza.
        root.geometry("1500x820")
        try:
            root.state("zoomed")                    # Windows
        except tk.TclError:
            try:
                root.attributes("-zoomed", True)    # varios Linux
            except tk.TclError:
                # Ultimo recurso: del tamano de la pantalla, pegada arriba a la
                # izquierda. No se usa -fullscreen a proposito, porque esconde la
                # barra de titulo y deja sin como cerrar o minimizar.
                root.geometry(f"{root.winfo_screenwidth()}x"
                              f"{root.winfo_screenheight()}+0+0")

        self.var_base = tk.StringVar(value=self.cfg.get("carpeta_base", "[sin seleccionar]"))
        self.var_estado = tk.StringVar(value="Listo")
        self.var_tiempo = tk.StringVar(value="00:00:00")
        self.var_aamm = tk.StringVar(value=self.cfg.get("ultimo_mes", ""))
        self.var_releer = tk.BooleanVar(value=False)
        self.var_aamm_info = tk.StringVar(
            value="último mes visto" if self.cfg.get("ultimo_mes") else "se detecta al actualizar")
        # El proceso del caso ABIERTO (R01P, R01D...). Un
        # config de antes no lo tiene: se toma del nombre de la carpeta, y si
        # tampoco lo dice queda vacio (el estado sigue en la carpeta del mes).
        self.var_proceso = tk.StringVar(
            value=_balance.limpiar_proceso(self.cfg.get("proceso", ""))
            or _balance.proceso_en_el_nombre(self.cfg.get("carpeta_base", ""),
                                             _balance.procesos_de(self.cfg)))
        self.bloqueo = None      # lo que dice CASO_BLOQUEADO.txt del caso abierto

        self._construir()
        if aviso_procesos:
            self.log(aviso_procesos)
        if self.var_base.get() and Path(self.var_base.get()).is_dir():
            self.root.after(200, self.actualizar)
        self.root.after(300, self._bombear_cola)

    def _renombrar_procesos(self):
        """Lo guardado como «Reliquidación Preliminar/Definitiva» pasa a R01P y
        R01D. Devuelve el aviso para el log, que todavia no existe."""
        try:
            cambios = _balance.renombrar_procesos(
                self.cfg, dir_config_mes, [ARCHIVO_ESTADO, ARCHIVO_CACHE])
        except OSError as e:
            return f"  ! No se pudo pasar lo guardado a R01P / R01D: {e}"
        if not cambios:
            return ""
        self.cfg.update(cambios)
        guardar_config(cambios)
        return ("Los procesos ahora se llaman R01P y R01D: lo guardado como "
                "Reliquidación Preliminar y Definitiva pasó a esos nombres.")

    # ------------------------------------------------------------------ UI --
    def _construir(self):
        root = self.root

        # 1) barra inferior fija
        barra = tk.Frame(root)
        barra.pack(side="bottom", fill="x", pady=6)

        self.btn_act = tk.Button(barra, text="ACTUALIZAR", bg="#1f5fa8", fg="white",
                                 font=("Segoe UI", 10, "bold"), width=16,
                                 command=self.actualizar)
        self.btn_act.pack(side="left", padx=(16, 6))

        self.btn_todo = tk.Button(barra, text="Verificar todo", width=16,
                                  command=self.verificar_todo)
        self.btn_todo.pack(side="left", padx=6)

        self.btn_cfg = tk.Button(barra, text="Configurar valores...", width=20,
                                 command=self.configurar_valores)
        self.btn_cfg.pack(side="left", padx=6)

        self.chk_releer = tk.Checkbutton(
            barra, text="Releer todo (ignorar lo ya calculado)",
            variable=self.var_releer, font=("Segoe UI", 8))
        self.chk_releer.pack(side="left", padx=6)

        tk.Label(barra, textvariable=self.var_estado, anchor="w").pack(side="left", padx=14)
        tk.Label(barra, textvariable=self.var_tiempo, font=("Consolas", 10, "bold"),
                 fg="#2d7a2d").pack(side="right", padx=16)

        # 2) el arbol arriba y el log abajo; el borde entre los dos se arrastra
        # para agrandar o achicar el log (Italo, 2026-12-28).
        self.paneles = tk.PanedWindow(root, orient="vertical", sashwidth=8,
                                      sashrelief="raised", borderwidth=0)
        self.paneles.pack(side="top", fill="both", expand=True)
        marco_arbol = tk.Frame(self.paneles)
        self.marco_log = marco_log = tk.LabelFrame(self.paneles, text="Bitácora")
        self.paneles.add(marco_arbol, stretch="always", minsize=120)
        self.paneles.add(marco_log, stretch="never", minsize=60, padx=12, pady=2)
        alto = self.cfg.get(CLAVE_ALTO_LOG)
        if isinstance(alto, int) and alto > 0:
            # Con tope: el monitor de ahora puede ser mas chico.
            self.paneles.paneconfigure(
                marco_log, height=min(alto, root.winfo_screenheight() * 2 // 3))
        # after_idle: al soltar, el panel todavia no termina de acomodarse.
        self.paneles.bind("<ButtonRelease-1>",
                          lambda _e: root.after_idle(self._recordar_alto_log))
        self.txt_log = tk.Text(marco_log, height=9, font=("Consolas", 9), wrap="none")
        _registro.configurar_tags_log(self.txt_log)
        self._bloque_log = None
        sb_log = tk.Scrollbar(marco_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb_log.set)
        sb_log.pack(side="right", fill="y")
        self.txt_log.pack(side="left", fill="both", expand=True)

        # Sin barra de progreso (usuaria, 2026-10-29): queda solo el tiempo, que
        # es lo que dice que esta corriendo.

        # 3) canvas con scroll
        canvas = tk.Canvas(marco_arbol, borderwidth=0, highlightthickness=0)
        scroll = tk.Scrollbar(marco_arbol, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        contenedor = tk.Frame(canvas)
        win = canvas.create_window((0, 0), window=contenedor, anchor="nw")

        def ajustar(_e=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(win, width=canvas.winfo_width())
        contenedor.bind("<Configure>", ajustar)
        canvas.bind("<Configure>", ajustar)
        # La rueda del mouse: el canvas del arbol solo scrollea si el puntero NO
        # esta sobre un widget que scrollea solo (la bitacora, o el texto de
        # cualquier ventana de detalle).
        #
        # bind_all captura la rueda GLOBALMENTE. Sin este filtro, al intentar
        # subir en la bitacora se movia la ventana entera: los dos respondian a
        # la misma rueda.
        def _rueda(e):
            w = e.widget.winfo_toplevel().winfo_containing(e.x_root, e.y_root)
            pasos = int(-e.delta / 120)
            # Se sube por los padres: el puntero puede estar sobre un hijo.
            while w is not None:
                if isinstance(w, (tk.Text, tk.Listbox)):
                    w.yview_scroll(pasos, "units")
                    return "break"
                if w is canvas:
                    break
                w = getattr(w, "master", None)
            canvas.yview_scroll(pasos, "units")

        canvas.bind_all("<MouseWheel>", _rueda)

        # --- el balance del caso: AÑO _ MES _ PROCESO
        # Igual al de la ventana del BESS (usuaria, 2026-11-24): tres casillas
        # que se leen «2026_Enero_R01D», debajo el nombre y
        # la ruta del balance (clic abre la carpeta) y los botones. Elegir ahi
        # NO cambia el caso abierto: recien lo cambian «Ir a este balance» o
        # «Examinar». var_base / var_aamm / var_proceso son los del caso ABIERTO.
        self._armar_balance(contenedor)

        # --- leyenda
        leyenda = tk.Frame(contenedor)
        leyenda.pack(fill="x", padx=18, pady=(2, 6))
        for txt, bg, fg in [("desactualizado (copia ≠ maestro)", C_AMARILLO, "black"),
                            ("falta el archivo", C_NEUTRO, C_FALTA),
                            ("verificación vigente", C_NEUTRO, C_OK),
                            ("aprobado manual (casos saltados)", C_AMARILLO, "black"),
                            ("verificación vencida", C_VENCIDA, "black"),
                            ("sin verificar", C_NEUTRO, C_GRIS)]:
            tk.Label(leyenda, text=" " + txt + " ", bg=bg, fg=fg,
                     font=("Segoe UI", 8), relief="groove", bd=1).pack(side="left", padx=3)

        # --- arbol
        arbol = tk.LabelFrame(contenedor,
                              text="02 CASO RELIQUIDACION/   (+ la carpeta FD, que está un nivel arriba)",
                              padx=6, pady=6)
        arbol.pack(fill="both", expand=True, padx=14, pady=4)

        enc = tk.Frame(arbol)
        enc.pack(fill="x")
        tk.Label(enc, text="Estructura (nombre real del archivo)",
                 font=("Segoe UI", 8, "bold"), width=74, anchor="w").pack(side="left")
        tk.Label(enc, text="Fecha de modificación", font=("Segoe UI", 8, "bold"),
                 width=20, anchor="w").pack(side="left")
        tk.Label(enc, text="Estado", font=("Segoe UI", 8, "bold"), width=26,
                 anchor="w").pack(side="left")

        for nodo in NODOS:
            self._fila(arbol, nodo)

    def _fila(self, parent, nodo):
        fr = tk.Frame(parent)
        fr.pack(fill="x")
        widgets = {"frame": fr, "nodo": nodo}

        if nodo["tipo"] == "carpeta":
            lbl = tk.Label(fr, text=nodo["pref"] + nodo["texto"], font=("Consolas", 9, "bold"),
                           width=74, anchor="w")
            lbl.pack(side="left")
            widgets["lbl"] = lbl
            self.filas[nodo["id"]] = widgets
            return

        lbl = tk.Label(fr, text=nodo["pref"] + nodo["texto"], font=("Consolas", 9),
                       width=74, anchor="w", cursor="hand2")
        lbl.pack(side="left")
        lbl.bind("<Button-1>", lambda e, i=nodo["id"]: self._abrir(i))
        widgets["lbl"] = lbl

        lbl_fecha = tk.Label(fr, text="—", font=("Consolas", 8), width=20, anchor="w",
                             fg=C_GRIS)
        lbl_fecha.pack(side="left")
        widgets["fecha"] = lbl_fecha

        lbl_est = tk.Label(fr, text="", font=("Segoe UI", 8), width=26, anchor="w")
        lbl_est.pack(side="left")
        widgets["estado"] = lbl_est

        vid = next((k for k, v in VERIFICADORES.items() if v["archivo"] == nodo["id"]), None)

        # El resultado de la verificacion va ANTES de los botones a proposito.
        # Es informacion que hay que poder leer siempre; los botones, si la fila
        # se queda corta, se corren a la derecha. Al final se cortaba justo esto
        # en la fila del cuadro cero, que es la que mas botones tiene.
        if vid:
            widgets["vid"] = vid
            b = tk.Button(fr, text="Verificar", font=("Segoe UI", 8), bg="#e8eef7",
                          command=lambda v=vid: self.verificar(v))
            b.pack(side="left", padx=4)
            widgets["btn_ver"] = b
            bd = tk.Button(fr, text="detalle", font=("Segoe UI", 7),
                           command=lambda v=vid: self.ver_detalle_verificacion(v))
            bd.pack(side="left", padx=(0, 4))
            widgets["btn_det_ver"] = bd
            if any(c.get("modo") == "resumen" and c["tipo"] == "planilla4"
                   for c in VERIFICADORES[vid]["comprobaciones"]):
                bs = tk.Button(fr, text="Saltar casos", font=("Segoe UI", 7),
                               state="disabled",
                               command=lambda v=vid: self.saltar_casos(v))
                bs.pack(side="left", padx=(0, 4))
                widgets["btn_saltar"] = bs

        # Los botones de actualizar y de exportar van UNO SOBRE OTRO, en una
        # columna. Es el unico motivo de este Frame: en la fila del cuadro cero
        # son tres y en una sola linea la fila se salia de la pantalla. Las filas
        # que tienen un solo boton se ven igual que antes.
        col = tk.Frame(fr)
        col.pack(side="left", padx=(0, 4))
        # Botones bajitos, para que la columna de tres no estire la fila:
        #   pady=0  quita el relleno interno vertical (por omision son 3px arriba
        #           y 3 abajo, o sea 6px por boton)
        #   bd=1    borde de 1px en vez de 2 (otros 2px)
        # Con los dos, cada boton pasa de ~23px de alto a ~15px.
        BAJO = dict(pady=0, bd=1)

        # Boton de actualizacion: solo en los maestros. Lanza el actualizador
        # que corresponde en una ventana aparte, ya apuntado al mes en curso.
        for k, spec in enumerate(ACTUALIZADORES.get(nodo["id"], [])):
            ba = tk.Button(col, text=spec.get("texto", "Actualizar data"),
                           font=("Segoe UI", 8), bg="#fdf0d5", **BAJO,
                           command=lambda i=nodo["id"], j=k:
                               self._lanzar_actualizador(i, j))
            ba.pack(fill="x")
            widgets.setdefault("btn_act_data", []).append(ba)

        # "Traer maestro": va solo en las filas que SON copia de otra, o sea las
        # que declaran espejo. No hay que listarlas a mano: el espejo ya dice
        # cuales son. Va en la misma columna que los otros botones.
        if nodo.get("espejo"):
            bm = tk.Button(col, text="Traer maestro", font=("Segoe UI", 8),
                           bg="#e8eef7", **BAJO,
                           command=lambda i=nodo["id"]: self._traer_maestro(i))
            bm.pack(fill="x")
            widgets.setdefault("btn_acciones", []).append(bm)

        # Planillas 3, 5 y 6 de meses anteriores: _releer lo muestra solo cuando
        # todavia hay una en 04 Planilla 9.
        if nodo.get("entregable"):
            be = tk.Button(col, text="Dejar solo en Entregables", font=("Segoe UI", 8),
                           bg="#fff4c2", **BAJO,
                           command=lambda i=nodo["id"]: self._dejar_en_entregables(i))
            widgets["btn_entregable"] = be
            widgets.setdefault("btn_acciones", []).append(be)

        # Acciones que corren dentro del revisor (por ejemplo exportar el csv).
        for rotulo, metodo in ACCIONES_INTERNAS.get(nodo["id"], []):
            bx = tk.Button(col, text=rotulo, font=("Segoe UI", 8), bg="#e6f0e6",
                           **BAJO,
                           command=lambda m=metodo, i=nodo["id"]:
                               getattr(self, m)(i))
            bx.pack(fill="x")
            widgets.setdefault("btn_acciones", []).append(bx)

        if vid:
            lv = tk.Label(fr, text="sin verificar", font=("Segoe UI", 8), fg=C_GRIS,
                          anchor="w", width=30)
            lv.pack(side="left")
            widgets["lbl_ver"] = lv
            if "btn_saltar" in widgets:
                # Aparece cuando el cuadro 0 ya reviso los casos saltados.
                widgets["btn_nota"] = tk.Button(
                    fr, text="ver nota", font=("Segoe UI", 7), **BAJO,
                    command=lambda v=vid: self.ver_nota_saltados(v))

        self.filas[nodo["id"]] = widgets

    # ------------------------------------------------------------- helpers --
    def _recordar_alto_log(self):
        """Al soltar el borde: la proxima vez el log parte de ese alto."""
        alto = self.marco_log.winfo_height()
        if alto != self.cfg.get(CLAVE_ALTO_LOG):
            self.cfg[CLAVE_ALTO_LOG] = alto
            guardar_config({CLAVE_ALTO_LOG: alto})

    def log(self, msg=""):
        # El bloque se guarda entre llamadas porque el log llega de a una linea:
        # asi las lineas indentadas heredan el color del ">>" que las encabeza.
        self._bloque_log = _registro.poner(self.txt_log, msg, self._bloque_log)
        self.txt_log.see("end")
        self.root.update_idletasks()

    # ------------------------------------------------ BALANCE DEL CASO --
    def _armar_balance(self, contenedor):
        fp = tk.LabelFrame(contenedor, text="Balance del caso", padx=10, pady=6)
        fp.pack(fill="x", padx=14, pady=(10, 4))

        fila = tk.Frame(fp)
        fila.pack(fill="x")
        ano_ab, mes_ab = _balance.ano_mes_de(self.var_aamm.get())
        hoy = time.localtime()
        self.var_sel_ano = tk.StringVar(
            value=ano_ab or str(max(hoy.tm_year, _balance.ANO_INICIAL)))
        self.var_sel_mes = tk.StringVar(value=mes_ab or _balance.MESES[hoy.tm_mon - 1])
        self.var_sel_proceso = tk.StringVar(
            value=self.var_proceso.get() or _balance.PROCESOS_FIJOS[-1])
        self._proceso_anterior = self.var_sel_proceso.get()

        def casilla(valores, variable, ancho):
            caja = ttk.Combobox(fila, textvariable=variable, values=valores,
                                state="readonly", width=ancho,
                                font=("Consolas", 11, "bold"), justify="center")
            caja.pack(side="left")
            return caja

        def guion():
            tk.Label(fila, text="_", font=("Consolas", 11, "bold")).pack(side="left", padx=2)

        anos_vistos = [_balance.ano_mes_de(_balance.partir_clave(k)[0])[0]
                       for k in list(_balance.carpetas_de(self.cfg))
                       + list((self.cfg.get("carpetas_por_mes") or {}))]
        casilla(_balance.anos_disponibles(extra=[a for a in anos_vistos if a]),
                self.var_sel_ano, 6)
        guion()
        casilla(list(_balance.MESES), self.var_sel_mes, 11)
        guion()
        self.cb_proceso = casilla(
            _balance.procesos_de(self.cfg) + [_balance.OPCION_AGREGAR_PROCESO],
            self.var_sel_proceso, 18)

        # Nombre del balance y su ruta (la ruta abre la carpeta).
        fila_ruta = tk.Frame(fp)
        fila_ruta.pack(fill="x", pady=(6, 0))
        self.var_nombre_balance = tk.StringVar(value="")
        self.var_ruta_balance = tk.StringVar(value="")
        tk.Label(fila_ruta, textvariable=self.var_nombre_balance,
                 font=("Segoe UI", 10, "bold"), anchor="w").pack(side="left")
        self.lbl_ruta_balance = tk.Label(
            fila_ruta, textvariable=self.var_ruta_balance, font=("Segoe UI", 9),
            anchor="w", justify="left", wraplength=1100, cursor="hand2")
        self.lbl_ruta_balance.pack(side="left", padx=(4, 0))
        self.lbl_ruta_balance.bind("<Button-1>", lambda e: self._abrir_carpeta_balance())

        botones = tk.Frame(fp)
        botones.pack(anchor="w", fill="x", pady=(6, 0))
        self.btn_ir_balance = tk.Button(botones, text="Ir a este balance", width=18,
                                        font=("Segoe UI", 9, "bold"),
                                        command=self.ir_a_mes)
        self.btn_ir_balance.pack(side="left")
        self.btn_examinar_balance = tk.Button(botones, text="Examinar", width=14,
                                              command=self.examinar)
        self.btn_examinar_balance.pack(side="left", padx=8)
        self._color_boton = self.btn_examinar_balance.cget("bg")
        # Bloquear / Desbloquear el caso ABIERTO, como en el BESS ("para no
        # correr un caso anterior por error"). Ver __comun__/balance.py.
        self.btn_bloqueo = tk.Button(botones, text="Bloquear caso", width=16,
                                     command=self.alternar_bloqueo)
        self.btn_bloqueo.pack(side="left", padx=(16, 0))
        tk.Button(botones, text="Ver estado guardado",
                  command=self.ver_estado_mes).pack(side="left", padx=(16, 4))
        tk.Button(botones, text="Reiniciar este balance", fg="#a00000",
                  command=self.reiniciar_mes).pack(side="left", padx=8)
        tk.Label(botones, textvariable=self.var_aamm_info, font=("Segoe UI", 8),
                 fg="#444444", anchor="w").pack(side="left", padx=6)

        # Cambio de hora del mes elegido: se detecta solo con el AAMM
        # (revisor/cambio_hora.py) y queda a la vista mientras se trabaja.
        self.var_cambio_hora = tk.StringVar(value="")
        self.lbl_cambio_hora = tk.Label(fp, textvariable=self.var_cambio_hora,
                                        font=("Segoe UI", 9, "bold"), fg="#444444",
                                        wraplength=1100, justify="left", anchor="w")
        self.lbl_cambio_hora.pack(fill="x", pady=(6, 0))

        self.lbl_salidas = tk.Label(fp, text=f"Salidas: {DIR_SALIDAS}",
                                    font=("Consolas", 8), fg="blue", anchor="w",
                                    cursor="hand2")
        self.lbl_salidas.pack(fill="x", pady=(3, 0))
        self.lbl_salidas.bind("<Button-1>",
                              lambda e: abrir_en_explorador(dir_mes(self.var_aamm.get())
                                                            if dir_mes(self.var_aamm.get()).is_dir()
                                                            else DIR_SALIDAS))

        self.cb_proceso.bind("<<ComboboxSelected>>", self._proceso_elegido)
        for v in (self.var_sel_ano, self.var_sel_mes, self.var_sel_proceso):
            v.trace_add("write", lambda *_: self._refrescar_balance())
        self._refrescar_balance()
        self._actualizar_bloqueo()

    def _seleccion(self):
        """(aamm, proceso, nombre) de lo elegido en las casillas."""
        proceso = self.var_sel_proceso.get()
        if proceso == _balance.OPCION_AGREGAR_PROCESO:
            proceso = ""
        ano, mes = self.var_sel_ano.get(), self.var_sel_mes.get()
        return _balance.aamm_de(ano, mes), proceso, _balance.nombre_balance(ano, mes, proceso)

    def _clave_abierta(self):
        """La clave del balance ABIERTO ('2601_Definitivo'), la del estado."""
        return _balance.clave_balance(self.var_aamm.get().strip(),
                                      self.var_proceso.get().strip())

    def _abrir_carpeta_balance(self):
        aamm, proceso, _ = self._seleccion()
        ruta = (_balance.carpeta_del_balance(self.cfg, aamm, proceso)
                or _balance.carpeta_sin_proceso(self.cfg, aamm))
        if ruta:
            abrir_en_explorador(ruta)

    def _mostrar_cambio_hora(self):
        aamm = self._seleccion()[0]
        try:
            texto = _cambio_hora.describir_periodo(aamm) if aamm else ""
            hay = bool(aamm) and bool(_cambio_hora.cambios_del_periodo(aamm))
        except (ValueError, OverflowError):
            texto, hay = "", False
        self.var_cambio_hora.set(texto)
        self.lbl_cambio_hora.config(fg="#c0392b" if hay else "#444444")
        return texto, hay

    def _refrescar_balance(self):
        """La ruta y los dos botones segun lo elegido en las casillas."""
        aamm, proceso, nombre = self._seleccion()
        ruta = (_balance.carpeta_del_balance(self.cfg, aamm, proceso)
                if aamm and proceso else "")
        abierto = (bool(ruta) and ruta == self.var_base.get()
                   and aamm == self.var_aamm.get() and proceso == self.var_proceso.get())
        self.var_nombre_balance.set(nombre)
        if ruta:
            self.var_ruta_balance.set(f"- {ruta}" + ("   (abierto)" if abierto else ""))
            self.lbl_ruta_balance.config(fg=C_OK if abierto else "blue")
            self.btn_ir_balance.config(state="normal", bg="#1f5fa8", fg="white")
            self.btn_examinar_balance.config(bg=self._color_boton, fg="black",
                                             font=("Segoe UI", 9))
        elif aamm and proceso and _balance.carpeta_sin_proceso(self.cfg, aamm):
            # De antes de que hubiera proceso: «Ir a este balance» pregunta.
            self.var_ruta_balance.set(
                f"- {_balance.carpeta_sin_proceso(self.cfg, aamm)}   (guardada sin proceso)")
            self.lbl_ruta_balance.config(fg=C_GRIS)
            self.btn_ir_balance.config(state="normal", bg="#1f5fa8", fg="white")
            self.btn_examinar_balance.config(bg=self._color_boton, fg="black",
                                             font=("Segoe UI", 9))
        else:
            self.var_ruta_balance.set("- (sin carpeta: elígela con Examinar)")
            self.lbl_ruta_balance.config(fg=C_FALTA)
            self.btn_ir_balance.config(state="disabled", bg=self._color_boton, fg="black")
            self.btn_examinar_balance.config(bg="#c0392b", fg="white",
                                             font=("Segoe UI", 9, "bold"))
        self._mostrar_cambio_hora()

    def _proceso_elegido(self, _e=None):
        """El '+' de la lista: pide el nombre del proceso nuevo y lo guarda."""
        if self.var_sel_proceso.get() != _balance.OPCION_AGREGAR_PROCESO:
            self._proceso_anterior = self.var_sel_proceso.get()
            return
        from tkinter import simpledialog
        texto = simpledialog.askstring(
            "Agregar proceso", "Nombre del proceso (por ejemplo Definitivo o R02P):",
            parent=self.root)
        nuevo, lista = _balance.con_proceso_nuevo(self.cfg, texto)
        if not nuevo:
            self.var_sel_proceso.set(self._proceso_anterior)
            return
        if lista is not None:
            self.cfg[_balance.CLAVE_PROCESOS] = lista
            guardar_config({_balance.CLAVE_PROCESOS: lista})
            self.log(f"Proceso agregado a la lista: {nuevo}")
        self.cb_proceso.config(values=_balance.procesos_de(self.cfg)
                               + [_balance.OPCION_AGREGAR_PROCESO])
        self.var_sel_proceso.set(nuevo)

    def _heredar_estado(self, clave, ruta):
        """La primera vez que un balance toma una carpeta que ya era del mes
        (o de otro proceso del mes), arranca con una COPIA de su estado."""
        origen = _balance.origen_del_estado(self.cfg, clave, ruta)
        try:
            copiados = _balance.heredar_estado(
                dir_config_mes, clave, origen, [ARCHIVO_ESTADO, ARCHIVO_CACHE])
        except OSError as e:
            self.log(f"  ! No se pudo copiar el estado de {origen}: {e}")
            return
        if copiados:
            self.log(f"  Estado de {_balance.nombre_de_clave(origen)} copiado a "
                     f"{dir_config_balance(clave)}: {', '.join(copiados)}")

    def _usar_carpeta(self, ruta):
        """Pasa a trabajar sobre esa carpeta como la del balance de las
        casillas: la anota como la de ese balance, la guarda y relee."""
        ruta = str(ruta)
        aamm, proceso, nombre = self._seleccion()
        clave = _balance.clave_balance(aamm, proceso)
        self._heredar_estado(clave, ruta)       # antes de anotar la carpeta
        carpetas = _balance.carpetas_con(self.cfg, clave, ruta)
        cambios = {"carpeta_base": ruta, "proceso": proceso,
                   _balance.CLAVE_CARPETAS: carpetas}
        self.cfg.update(cambios)
        guardar_config(cambios)
        self.var_base.set(ruta)
        self.var_aamm.set(aamm)
        self.var_proceso.set(proceso)
        self.log("=" * 96)
        self.log(f"Balance {nombre}: {ruta}")
        texto, hay = self._mostrar_cambio_hora()
        if hay:
            self.log(f"  {texto}")
        self._actualizar_bloqueo()
        self.actualizar()
        self._refrescar_balance()
        # Si los archivos de esa carpeta son de otro mes, actualizar() lo
        # detecta y deja el mes real: se avisa.
        real = self.var_aamm.get().strip()
        if real and real != aamm:
            messagebox.showwarning(
                "El mes no coincide",
                f"Elegiste {nombre}, pero los archivos de esa carpeta son del "
                f"mes {real}.\n\nLa ventana quedó en {real}.")

    def examinar(self):
        """Elige la carpeta 02 CASO RELIQUIDACION del balance de las casillas.
        Si esa carpeta ya era la de otro balance se pregunta: una carpeta es
        de un solo balance."""
        if self.trabajando:
            return
        aamm, proceso, nombre = self._seleccion()
        if not aamm or not proceso:
            messagebox.showwarning("Falta el balance", "Elige el año, el mes y el proceso.")
            return
        ini = _balance.carpeta_del_balance(self.cfg, aamm, proceso) or self.var_base.get()
        if not ini or not Path(ini).is_dir():
            ini = ""
        r = filedialog.askdirectory(
            title=f"Carpeta 02 CASO RELIQUIDACION del balance {nombre}", initialdir=ini)
        if not r:
            return
        duena = _balance.balance_de_la_carpeta(self.cfg, r)
        clave = _balance.clave_balance(aamm, proceso)
        if duena and duena != clave and not messagebox.askyesno(
                "Carpeta de otro balance",
                f"{r}\n\nya es la carpeta de {_balance.nombre_de_clave(duena)}.\n\n"
                f"¿Pasa a ser la de {nombre}? (cada balance tiene su propia carpeta: "
                f"{_balance.nombre_de_clave(duena)} queda sin carpeta)"):
            return
        self._usar_carpeta(r)

    def ir_a_mes(self):
        """«Ir a este balance»: abre la carpeta que ya tiene el balance elegido
        en las casillas, con su estado guardado."""
        if self.trabajando:
            return
        aamm, proceso, nombre = self._seleccion()
        ruta = _balance.carpeta_del_balance(self.cfg, aamm, proceso)
        if not ruta and aamm and proceso:
            ruta = _balance.carpeta_sin_proceso(self.cfg, aamm)
            if ruta and not messagebox.askyesno(
                    "Carpeta guardada sin proceso",
                    f"{ruta}\n\nEsta carpeta se guardó solo con el mes.\n\n"
                    f"¿Es la de {nombre}?"):
                return
        if not ruta:
            self._refrescar_balance()
            return
        self._usar_carpeta(ruta)

    def _actualizar_bloqueo(self):
        """Lee CASO_BLOQUEADO.txt del caso abierto y pinta el boton."""
        base = self.var_base.get()
        hay_caso = bool(base) and Path(base).is_dir()
        self.bloqueo = _balance.info_bloqueo(base) if hay_caso else None
        if self.bloqueo is not None:
            self.btn_bloqueo.config(text="Desbloquear caso", bg="#b00020", fg="white",
                                    font=("Segoe UI", 9, "bold"))
        else:
            self.btn_bloqueo.config(text="Bloquear caso", bg=self._color_boton,
                                    fg="black", font=("Segoe UI", 9))
        self.btn_bloqueo.config(state="normal" if hay_caso and not self.trabajando
                                else "disabled")

    def avisar_si_bloqueado(self):
        """True (y lo avisa) si el caso abierto esta bloqueado. Lo consultan
        lanzar un actualizador, «Traer maestro» y exportar el CPRT; verificar
        no, porque solo lee."""
        self._actualizar_bloqueo()
        if self.bloqueo is None:
            return False
        info = self.bloqueo
        messagebox.showwarning(
            "Caso bloqueado",
            "Este caso está bloqueado: no se lanzan actualizadores, no se trae "
            "ningún maestro ni se exporta el CPRT.\n\n"
            + (f"Lo bloqueó {info['quien']} el {info['cuando']}.\n\n"
               if info.get("quien") else "")
            + "Si de verdad hay que correrlo, usa «Desbloquear caso» (arriba, "
              "junto a Examinar).")
        return True

    def alternar_bloqueo(self):
        """Bloquea o desbloquea el caso abierto (pregunta antes)."""
        base = self.var_base.get()
        if self.trabajando or not base or not Path(base).is_dir():
            return
        ano, mes = _balance.ano_mes_de(self.var_aamm.get())
        nombre = (_balance.nombre_balance(ano, mes, self.var_proceso.get())
                  or Path(base).name)
        self._actualizar_bloqueo()
        try:
            if self.bloqueo is None:
                if not messagebox.askyesno(
                        "Bloquear caso",
                        f"¿Bloquear {nombre}?\n\n{base}\n\nMientras esté bloqueado "
                        "no se lanzan actualizadores, no se trae ningún maestro ni "
                        "se exporta el CPRT (verificar sí se puede). Queda un "
                        f"archivo {_balance.ARCHIVO_BLOQUEO} en la carpeta: lo ve "
                        "cualquiera que la abra."):
                    return
                _balance.bloquear(base, quien=get_usuario())
                self.log(f"Caso bloqueado: {nombre}")
            else:
                if not messagebox.askyesno(
                        "Desbloquear caso",
                        f"¿Desbloquear {nombre}?\n\n{base}\n\nSe van a poder volver "
                        "a lanzar sus actualizadores y cambiar sus archivos.",
                        icon="warning"):
                    return
                _balance.desbloquear(base)
                self.log(f"Caso desbloqueado: {nombre}")
        except OSError as e:
            messagebox.showerror("No se pudo cambiar el bloqueo", str(e))
        self._actualizar_bloqueo()

    def _abrir(self, nid):
        r = self.rutas.get(nid)
        if r:
            abrir_en_explorador(r, es_archivo=True)
            return
        nodo = NODO_POR_ID[nid]
        base = self.var_base.get()
        if base and Path(base).is_dir():
            carp = resolver_carpeta(_base_de(base, nodo), nodo["carpeta"])
            if carp:
                abrir_en_explorador(carp)

    def _fmt_tiempo(self, seg):
        m, s = divmod(int(seg), 60)
        h, m = divmod(m, 60)
        return f"{h:02d}:{m:02d}:{s:02d}"

    def _tick(self):
        if self.timer["on"]:
            self.var_tiempo.set(self._fmt_tiempo(time.time() - self.timer["t0"]))
            self.root.after(500, self._tick)

    def _bloquear(self, on):
        est = "disabled" if on else "normal"
        self.btn_act.config(state=est, bg="#aaaaaa" if on else "#1f5fa8")
        self.btn_todo.config(state=est)
        self.btn_cfg.config(state=est)
        self.chk_releer.config(state=est)
        # El recuadro «Balance del caso»: no se cambia de caso a media corrida.
        for b in (self.btn_ir_balance, self.btn_examinar_balance):
            b.config(state=est)
        if not on:
            self._refrescar_balance()
            self._actualizar_bloqueo()
        else:
            self.btn_bloqueo.config(state="disabled")
        for w in self.filas.values():
            if "btn_ver" in w:
                w["btn_ver"].config(state=est)
            # Mientras corren verificaciones no se lanza ningun actualizador: si
            # el archivo cambia a media verificacion el resultado no sirve.
            for b in w.get("btn_act_data", []) + w.get("btn_acciones", []):
                b.config(state=est)
            # Solo se apaga: lo prende _actualizar_verificaciones si hay casos.
            if on and "btn_saltar" in w:
                w["btn_saltar"].config(state="disabled")

    # ---------------------------------------------------------- ACTUALIZAR --
    def actualizar(self, motivo=None, solo_ids=None):
        """Relee la carpeta: reubica los archivos, repinta fechas y recalcula la
        vigencia de las verificaciones. Devuelve True si pudo.

        solo_ids: si viene, se releen SOLO esos nodos del arbol, que en un disco
        de red ahorra tiempo. El resto de las rutas queda como estaba en memoria. Con
        None se relee todo, que es lo que hace el boton ACTUALIZAR.

        Es sincronico y no toca self.trabajando, asi que se puede llamar justo
        antes de verificar o de lanzar un actualizador para no trabajar sobre
        una foto vieja del disco."""
        base = self.var_base.get()
        if not base or not Path(base).is_dir():
            messagebox.showwarning("Falta la carpeta",
                                   "Selecciona primero la carpeta 02 CASO RELIQUIDACION.")
            return False
        base = Path(base)

        # La primera vez no hay nada en memoria, asi que no se puede releer a
        # medias: se relee todo aunque pidan lo contrario.
        parcial = bool(solo_ids) and bool(self.rutas)
        if parcial:
            solo_ids = set(solo_ids)
            # Los espejos de los nodos pedidos entran igual: se comparan fechas
            # contra el maestro y hace falta tener resuelta su ruta.
            for nid in list(solo_ids):
                esp = NODO_POR_ID.get(nid, {}).get("espejo")
                if esp:
                    solo_ids.add(esp)
            for nodo in NODOS:
                if nodo.get("espejo") in solo_ids:
                    solo_ids.add(nodo["id"])

        # Al log solo van los problemas (Italo, 2026-12-28): lo que falta, lo
        # desactualizado y lo vencido se ve en el arbol.
        self.var_estado.set("Actualizando" + (f" ({motivo})" if motivo else "") + "...")
        self.root.update_idletasks()

        # Todo el trabajo de disco va dentro del cache de directorios: cada
        # carpeta se recorre UNA vez en vez de una por nodo. Se apaga al salir del
        # with, asi que lo que venga despues (comprobar si una verificacion vencio)
        # vuelve a leer del disco y no arrastra datos viejos.
        with cache_directorios():
            self._releer(base, parcial, solo_ids)
        faltan = sum(self.rutas.get(n["id"]) is None
                     for n in NODOS if n["tipo"] != "carpeta")
        self.var_estado.set(f"Actualizado {datetime.now():%H:%M:%S}"
                            + (f"   ({faltan} archivo(s) faltante(s))" if faltan else ""))
        return True

    def _releer(self, base, parcial, solo_ids):
        """El trabajo de disco de actualizar(): ubicar los archivos y pintar el
        arbol. Separado para poder envolverlo en el cache de directorios."""
        # 1) ubicar archivos y carpetas
        if not parcial:
            self.rutas = {}
        for nodo in NODOS:
            if nodo["tipo"] == "carpeta":
                continue
            if parcial and nodo["id"] not in solo_ids:
                continue
            if nodo.get("entregable"):
                par = _entregables.ubicar(base, nodo["patron"], nodo["ext"])
                self.ubicadas[nodo["id"]] = par
                self.rutas[nodo["id"]] = _entregables.vigente(*par)
                continue
            carp = resolver_carpeta(_base_de(base, nodo), nodo["carpeta"])
            self.rutas[nodo["id"]] = buscar_archivo(carp, nodo["patron"], nodo["ext"])

        # 1b) deducir el mes reliquidado y cargar el estado de ese mes.
        # En una relectura PARCIAL todo esto se salta: el mes no cambia por
        # releer un archivo, y recargar el estado desde el disco no aporta nada.
        if parcial:
            aamm = (self.var_aamm.get() or "").strip()
        else:
            aamm, det = detectar_aamm(self.rutas)
            manual = self.var_aamm.get().strip()
            if aamm:
                if manual and manual != aamm:
                    self.log(f"  OJO: el mes elegido ({manual}) no coincide con el "
                             f"detectado ({aamm}). Se usa el detectado.")
                self.var_aamm.set(aamm)
                self.var_aamm_info.set(f"detectado {det}")
                # Se recuerda la carpeta de cada mes para poder volver a el despues.
                carpetas = dict(self.cfg.get("carpetas_por_mes") or {})
                carpetas[aamm] = str(base)
                cambios = {"ultimo_mes": aamm, "carpetas_por_mes": carpetas}
                # Y la del balance (año_mes_proceso), que es la que usan las
                # casillas de arriba. Ver __comun__/balance.py.
                if self.var_proceso.get():
                    clave = _balance.clave_balance(aamm, self.var_proceso.get())
                    self._heredar_estado(clave, base)   # antes de anotarla
                    cambios[_balance.CLAVE_CARPETAS] = _balance.carpetas_con(
                        self.cfg, clave, str(base))
                self.cfg.update(cambios)
                guardar_config(cambios)
            elif manual:
                aamm = manual
                self.var_aamm_info.set("el elegido (no se pudo detectar)")
            else:
                self.var_aamm_info.set("no se pudo detectar: elige el balance")
            if aamm:
                clave = _balance.clave_balance(aamm, self.var_proceso.get())
                ESTADO.cargar(clave)
                CACHE.cargar(clave)
            else:
                ESTADO.cargar(None)
                CACHE.cargar(None)
                self.log("  Sin AAMM: las verificaciones no se podrán guardar.")

        # 2) pintar archivos y comparar espejos
        for nodo in NODOS:
            if nodo["tipo"] == "carpeta":
                continue
            if parcial and nodo["id"] not in solo_ids:
                continue          # no se releyo: se deja como estaba
            w = self.filas[nodo["id"]]
            w["lbl"].config(bg=C_NEUTRO, fg="black")
            w["estado"].config(bg=C_NEUTRO, fg="black", text="")

            r = self.rutas[nodo["id"]]
            aviso_p9 = (_entregables.aviso(*self.ubicadas[nodo["id"]])
                        if nodo.get("entregable") else None)
            if "btn_entregable" in w:
                if aviso_p9:
                    w["btn_entregable"].pack(fill="x")
                else:
                    w["btn_entregable"].pack_forget()
            if r is None:
                w["fecha"].config(text="—", fg=C_GRIS)
                w["lbl"].config(text=nodo["pref"] + nodo["texto"], fg=C_FALTA)
                w["estado"].config(text="FALTA EL ARCHIVO", fg=C_FALTA)
                # Un archivo que arma su propio actualizador ("crea_salida")
                # falta y se pinta en rojo, pero el boton queda activo: es el
                # que lo crea.
                if nodo.get("crea_salida"):
                    w["estado"].config(text="NO EXISTE: se crea con el botón",
                                       fg=C_FALTA)
                for b in w.get("btn_act_data", []):
                    b.config(state="normal" if nodo.get("crea_salida") else "disabled")
                continue

            for b in w.get("btn_act_data", []):
                b.config(state="normal")

            w["lbl"].config(text=nodo["pref"] + r.name)
            w["fecha"].config(text=fmt_fecha(mtime(r)), fg="black")
            if nodo.get("solo_info"):
                # Nodos que son solo origen: no tienen maestro ni verificacion de
                # valores (la carpeta FD, el Retiros_h.parquet). El texto se puede
                # cambiar por nodo con "estado_info".
                w["estado"].config(text=nodo.get("estado_info",
                                                 "origen (no se verifica)"),
                                   fg=C_GRIS)
                continue
            if aviso_p9:
                w["lbl"].config(bg=C_AMARILLO)
                w["estado"].config(text=aviso_p9, bg=C_AMARILLO, fg="black")
                continue
            esp = nodo.get("espejo")
            if not esp:
                w["estado"].config(text="ok", fg=C_OK)
                continue

            maestro = self.rutas.get(esp)
            if maestro is None:
                w["estado"].config(text="falta el maestro", fg=C_FALTA)
                continue
            if iguales_mtime(mtime(r), mtime(maestro)):
                w["estado"].config(text="igual al maestro", fg=C_OK)
            else:
                w["lbl"].config(bg=C_AMARILLO)
                w["estado"].config(text="DESACTUALIZADO", bg=C_AMARILLO, fg="black")

        # 3) vigencia de verificaciones. Es en memoria, no toca el disco.
        self._actualizar_verificaciones()

    # -------------------------------------------------- ACTUALIZAR DATA --
    def _bloqueado_para_escritura(self, ruta):
        return _lanzamiento.bloqueado_para_escritura(self, ruta)

    def _lock_excel(self, ruta):
        return _lanzamiento.lock_excel(self, ruta)

    def _dueno_del_lock(self, lock):
        return _lanzamiento.dueno_del_lock(self, lock)

    def _armar_traspaso(self, aamm, planilla, nid=None):
        # OJO: los dos argumentos se REENVIAN. Poner aca el valor por omision
        # (nid=None, indice=0) no falla ni avisa: el traspaso sale sin "nodo" y
        # el boton de abajo lanza siempre el primer script de la fila.
        return _lanzamiento.armar_traspaso(self, aamm, planilla, nid=nid)

    def _lanzar_actualizador(self, nid, indice=0):
        return _lanzamiento.lanzar_actualizador(self, nid, indice=indice)

    def _traer_maestro(self, nid):
        """Rehace esta copia a partir de su maestro."""
        if self.avisar_si_bloqueado():
            return
        nodo = NODO_POR_ID[nid]
        esp = nodo.get("espejo")
        if not esp:
            return
        maestro = NODO_POR_ID[esp]

        # Se relee primero: si el maestro cambio recien, hay que copiar el de
        # ahora y no el que estaba en memoria.
        if not self.actualizar(motivo=f"previo a traer el maestro de {nid}",
                               solo_ids={nid, esp}):
            return

        base = Path(self.var_base.get())
        carpeta_copia = resolver_carpeta(_base_de(base, nodo), nodo["carpeta"])
        acciones, avisos = plan_traer_maestro(
            nodo,
            self.rutas.get(nid), self.rutas.get(esp),
            carpeta_copia)

        if avisos:
            messagebox.showwarning("No se puede traer el maestro",
                                   "\n".join(avisos))
            for a in avisos:
                self.log(f"  {a}")
            return
        if not acciones:
            messagebox.showinfo("Ya está al día",
                                f"{nodo['texto']}\n\nYa coincide con el maestro. "
                                "No hay nada que copiar.")
            return

        n_reemp = sum(1 for a in acciones if a[0] == "reemplazar")
        n_borrar = sum(1 for a in acciones if a[0] == "borrar")

        # Nada abierto en Excel: si un destino esta tomado, la copia falla a medias
        # y quedaria la carpeta con una parte vieja y otra nueva.
        tomados = []
        for tipo, _, destino, _ in acciones:
            if destino.exists() and self._bloqueado_para_escritura(destino):
                tomados.append(destino)
        if tomados:
            nombres = "\n".join(f"  • {t.name}" for t in tomados[:10])
            messagebox.showwarning(
                "Hay archivos en uso",
                "No se puede escribir en:\n\n" + nombres +
                "\n\nCiérralos y volvé a intentar.")
            self.log(f"  NO se trajo el maestro: {len(tomados)} archivo(s) en uso")
            for t in tomados:
                self.log(f"     en uso: {t}")
            return

        # Si la copia no existe, se copia sin preguntar nada. Solo se confirma
        # cuando se va a pisar o borrar algo que ya esta, y con una pregunta corta.
        if n_reemp or n_borrar:
            pisa = [destino.name for tipo, _, destino, _ in acciones
                    if tipo == "reemplazar"]
            borra = [destino.name for tipo, _, destino, _ in acciones
                     if tipo == "borrar"]
            if len(acciones) <= 2 and len(pisa) <= 1:
                # El caso de siempre: un archivo suelto (si cambio de nombre, se
                # borra el viejo y se copia el nuevo).
                viejo = borra[0] if borra else (pisa[0] if pisa else "")
                texto = (f"«{viejo}» ya existe.\n\n¿Seguro que desea reemplazarlo"
                         + (f" por «{pisa[0]}»" if borra and pisa and pisa[0] != viejo
                            else "") + "?")
            else:
                texto = (f"Ya existen {n_reemp + n_borrar} archivo(s) en el destino "
                         f"({n_reemp} a reemplazar, {n_borrar} a borrar).\n\n"
                         "¿Seguro que desea reemplazarlos?")
            if not messagebox.askyesno("Reemplazar", texto):
                return

        self.log("-" * 96)
        self.log(f"TRAER MAESTRO  {datetime.now():%d-%m-%Y %H:%M:%S}")
        self.log(f"  copia   : {nodo['texto']}")
        self.log(f"  maestro : {maestro['texto']}")
        self.log(f"  destino : {carpeta_copia}")

        ok, fallos = 0, []
        for tipo, origen, destino, etiqueta in acciones:
            try:
                if tipo == "borrar":
                    destino.unlink()
                    self.log(f"     borrado    {destino.name}")
                else:
                    destino.parent.mkdir(parents=True, exist_ok=True)
                    # copy2 conserva la fecha de modificacion, que es lo que el
                    # revisor compara. Con copy() a secas quedaria en amarillo.
                    shutil.copy2(str(origen), str(destino))
                    self.log(f"     {'copiado ' if tipo == 'copiar' else 'reemplazado'}"
                             f"  {destino.name}   ({fmt_fecha(mtime(destino))})")
                ok += 1
            except Exception as e:
                fallos.append((etiqueta, e))
                self.log(f"     ERROR en {etiqueta}: {e}")

        self.log(f"  {ok} de {len(acciones)} operación(es) sin problemas.")
        # Se relee para que el árbol muestre el resultado al toque.
        self.actualizar(motivo="después de traer el maestro", solo_ids={nid, esp})

        # Si salio bien no se avisa nada: queda en la bitacora y el arbol ya
        # lo muestra. Solo se avisa si algo fallo.
        if fallos:
            messagebox.showerror(
                "Terminó con errores",
                f"{ok} de {len(acciones)} operaciones salieron bien.\n\n"
                f"Falló en {len(fallos)}; el detalle está en la bitácora.")

    def _dejar_en_entregables(self, nid):
        """Planilla 3, 5 o 6 que quedo en 04 Planilla 9: deja una sola, la mas
        nueva, en 00 Entregables. Siempre pregunta antes: puede borrar."""
        if self.avisar_si_bloqueado():
            return
        if not self.actualizar(motivo="previo a dejarla solo en Entregables",
                               solo_ids={nid}):
            return
        ent, antigua = self.ubicadas[nid]
        try:
            mover, borrar = _entregables.plan(Path(self.var_base.get()), ent, antigua)
        except ValueError as e:
            messagebox.showwarning("Dejar solo en Entregables", str(e))
            return
        if not mover and not borrar:
            return                      # ya la sacaron: el arbol recien se releyo

        tomados = [r for r in (ent, antigua) if r is not None
                   and self._bloqueado_para_escritura(r)]
        if tomados:
            messagebox.showwarning(
                "El archivo está en uso",
                "Ciérralo y vuelve a intentar:\n\n"
                + "\n".join(f"{r.parent.name}\\{r.name}" for r in tomados))
            return

        def linea(r):
            return f"{r.parent.name}\\{r.name}\n    {fmt_fecha(mtime(r))}"

        queda = antigua if mover else ent
        se_borra = ent if mover else antigua      # None: solo se mueve
        texto = ((f"Se mueve a {_entregables.CARPETA_ENT}" if mover else "Queda")
                 + f":\n  {linea(queda)}"
                 + (f"\n\nSe borra:\n  {linea(se_borra)}\n\nEl borrado no se puede "
                    "deshacer." if se_borra is not None else "") + "\n\n¿Seguir?")
        if not messagebox.askyesno("Dejar solo en Entregables", texto,
                                   default="no" if se_borra is not None else "yes"):
            return

        self.log("-" * 96)
        self.log(f"DEJAR SOLO EN ENTREGABLES  {datetime.now():%d-%m-%Y %H:%M:%S}")
        try:
            _entregables.ejecutar(mover, borrar)
        except OSError as e:
            self.log(f"     ERROR: {e}")
            messagebox.showerror("No se pudo", str(e))
        else:
            if mover:
                self.log(f"     movido   {mover[0]}")
                self.log(f"     a        {mover[1]}")
            if se_borra is not None:
                self.log(f"     borrado  {se_borra}")
        self.actualizar(motivo="después de dejarla en Entregables", solo_ids={nid})

    def _exportar_cprt(self, nid="a_0_cuadros"):
        """Saca la hoja CPRT del cuadro cero a un .csv listo para mandar a pago."""
        if self.avisar_si_bloqueado():
            return
        # Se relee primero, por lo mismo que el boton de actualizar data: si
        # apareció una revisión nueva, la ruta en memoria es la vieja.
        if not self.actualizar(motivo="previo a exportar el CPRT",
                               solo_ids={nid}):
            return
        origen = self.rutas.get(nid)
        if origen is None:
            messagebox.showwarning("Falta el archivo",
                                   "No se encontró el 0_CUADROS_RELIQUIDACIÓN.")
            return

        aamm = (self.var_aamm.get() or "").strip()
        # El sufijo de revisión sale del nombre del origen, no se inventa: el csv
        # tiene que quedar rotulado con la misma revisión de la que salió.
        m = re.search(r"_(R\d{1,2}[A-Za-z])", origen.stem)
        sufijo = m.group(1).upper() if m else None
        partes = ["CPRT"] + [p for p in (aamm or None, sufijo) if p]
        destino = origen.parent / ("_".join(partes) + ".csv")
        if not m:
            self.log("  OJO: no se pudo leer la revisión del nombre del cuadro cero; "
                     f"el csv sale como {destino.name}")

        if destino.exists():
            if not messagebox.askyesno(
                    "Ya existe",
                    f"Ya hay un archivo:\n\n{destino.name}\n\n"
                    f"en {destino.parent}\n\n¿Reemplazarlo?"):
                return

        self.log("-" * 96)
        self.log(f"EXPORTAR CPRT  {datetime.now():%d-%m-%Y %H:%M:%S}")
        self.log(f"  origen  : {origen}")
        self.log(f"  destino : {destino}")
        try:
            n, con_ret = exportar_cprt(origen, destino, self.log)
        except Exception as e:
            self.log(f"  ERROR al exportar el CPRT: {e}")
            self.log(traceback.format_exc())
            messagebox.showerror("No se pudo exportar", str(e))
            return

        aviso = ""
        if con_ret:
            aviso = (f"\n\nOJO: {con_ret} fila(s) van en 0 por retención.\n"
                     "El csv lleva la columna H (Monto retenido), así que esas "
                     "empresas NO reciben pago. Confírmalo antes de mandarlo.")
        self.log(f"  Listo: {destino.name}")
        if messagebox.askyesno(
                "CPRT exportado",
                f"{n} fila(s) escritas en:\n\n{destino.name}\n\n"
                f"Carpeta: {destino.parent}{aviso}\n\n¿Abrir la carpeta?"):
            abrir_en_explorador(destino, es_archivo=True)

    def estado_verificador(self, vid, _visitados=None):
        """OK | VENCIDA | NO CUADRA | NO SE PUDO | SIN VERIFICAR.
        Propaga hacia arriba: si una verificacion previa no esta OK, esta queda
        VENCIDA aunque sus propios archivos no hayan cambiado."""
        # vigente() y no get(): si la definicion de la verificacion cambio, el
        # resultado guardado no dice nada sobre el chequeo que corre ahora.
        reg = ESTADO.vigente(vid)
        if not reg:
            return "SIN VERIFICAR"
        if reg.get("resultado") == "NO SE PUDO":
            return "NO SE PUDO"
        if self._motivos_archivos(vid, reg):
            return "VENCIDA"

        _visitados = set() if _visitados is None else _visitados
        if vid in _visitados:          # corta cualquier ciclo
            return "OK"
        _visitados.add(vid)
        for prev in VERIFICADORES[vid].get("verif_previas", []):
            if self.estado_verificador(prev, _visitados) != "OK":
                return "VENCIDA"

        if reg.get("resultado") == "OK" or _diagnostico_p4.aprobado_igual(reg):
            return "OK"
        return "NO CUADRA"

    def _motivos_archivos(self, vid, reg):
        """Razones de archivo: algo se modifico despues de haber verificado."""
        vspec = VERIFICADORES[vid]
        fecha_v = reg.get("fecha_ts", 0)
        motivos = []
        for aid in [vspec["archivo"]] + list(vspec["depende"]):
            r = self.rutas.get(aid)
            if r is None:
                motivos.append(f"falta {aid}")
                continue
            ts_ahora = mtime(r)
            ts_guard = (reg.get("mtimes") or {}).get(aid)
            if ts_guard is None:
                motivos.append(f"{r.name}: no registrado")
            elif not iguales_mtime(ts_ahora, ts_guard):
                motivos.append(f"{r.name}: modificado después")
            elif ts_ahora > fecha_v + TOL_MTIME:
                motivos.append(f"{r.name}: posterior a la verificación")
        return motivos

    def _motivos_vencida(self, vid, reg):
        """Todos los motivos: archivos modificados y verificaciones previas que
        no esten vigentes. Se usa el estado ACTUAL de la previa, no el que tenia
        guardado, para que la cadena se explique completa."""
        motivos = self._motivos_archivos(vid, reg)
        for prev in VERIFICADORES[vid].get("verif_previas", []):
            est = self.estado_verificador(prev)
            if est != "OK":
                motivos.append(f"la previa {prev} está {est}")
        return motivos

    def _revision_saltados(self, vid):
        """(registro del verificador que revisa lo saltado en ``vid``, su id). El
        registro es None si no esta aprobado y vigente."""
        otro = next((k for k, v in VERIFICADORES.items()
                     if v.get("revisa_saltados_de") == vid), None)
        if otro is None or self.estado_verificador(otro) != "OK":
            return None, otro
        return ESTADO.vigente(otro), otro

    def _actualizar_verificaciones(self):
        for vid, vspec in VERIFICADORES.items():
            w = self.filas.get(vspec["archivo"])
            if not w or "lbl_ver" not in w:
                continue
            reg = ESTADO.vigente(vid)
            lv = w["lbl_ver"]
            if "btn_saltar" in w:
                casos, ya = (reg or {}).get("casos") or [], (reg or {}).get("saltados") or {}
                w["btn_saltar"].config(
                    text=f"Saltar casos ({len(ya)}/{len(casos)})" if casos else "Saltar casos",
                    state="normal" if casos and not self.trabajando else "disabled")

            if "btn_nota" in w:
                w["btn_nota"].pack_forget()

            if not reg:
                lv.config(text=f"{vid}: SIN VERIFICAR", fg=C_GRIS, bg=C_NEUTRO)
                continue

            marca = datetime.fromtimestamp(reg.get("fecha_ts", 0)).strftime("%d-%m %H:%M")
            est = self.estado_verificador(vid)
            if est == "OK" and reg.get("resultado") != "OK":
                revision, _ = self._revision_saltados(vid)
                bien, todos = _saltados.corregidos(reg, revision)
                if todos:
                    lv.config(text=f"✔ {vid} OK, corregido",
                              fg=C_OK, bg=C_NEUTRO)
                else:
                    lv.config(text=f"✔ {vid} APROBADO MANUAL ({len(reg['casos']) - len(bien)})",
                              fg="black", bg=C_AMARILLO)
                if revision and revision.get("revision_saltados"):
                    w["btn_nota"].pack(side="left", padx=(0, 4), before=lv)
            elif est == "OK":
                lv.config(text=f"✔ {vid} OK  {marca}", fg=C_OK, bg=C_NEUTRO)
            elif est == "VENCIDA":
                # Por que vencio esta en «detalle»; en el log era ruido (Italo,
                # 2026-12-28).
                lv.config(text=f"{vid} VENCIDA ({marca})", bg=C_VENCIDA, fg="black")
            elif est == "NO SE PUDO":
                lv.config(text=f"✘ {vid} NO SE PUDO  {marca}", fg=C_FALTA, bg=C_NEUTRO)
            else:
                lv.config(text=f"✘ {vid} NO CUADRA  {marca}", fg=C_FALTA, bg=C_NEUTRO)

    def _orden_con_previas(self, vids):
        """Expande la lista con las verificaciones previas que hagan falta y
        devuelve (orden_topologico, faltantes) donde faltantes son las previas
        que no estan OK."""
        orden, faltantes, visto = [], [], set()

        def visitar(vid, pila):
            if vid in orden or vid in pila:
                return
            pila.add(vid)
            for prev in VERIFICADORES[vid].get("verif_previas", []):
                est = self.estado_verificador(prev)
                if est != "OK":
                    if prev not in faltantes:
                        faltantes.append(prev)
                    visitar(prev, pila)
            pila.discard(vid)
            if vid not in orden:
                orden.append(vid)

        for vid in vids:
            visitar(vid, set())
        return orden, faltantes

    # ----------------------------------------------------------- VERIFICAR --
    def configurar_valores(self):
        """Ventana para indicar donde esta cada valor, sin editar el codigo.
        Se guarda en config.json bajo '_valores' (compartido, no por usuario)."""
        if not self.rutas:
            self.actualizar()

        top = tk.Toplevel(self.root)
        top.title("Configurar ubicación de los valores")
        top.geometry("1080x700")

        tk.Label(top, justify="left", anchor="w", font=("Segoe UI", 8), fg="#444444",
                 text="La celda puede ser una sola (H120) o un rango a sumar (H10:H500).\n"
                      "Los combos se llenan con «Cargar hojas»; también puedes "
                      "escribir a mano.\nSe guarda en config.json y aplica para todos los "
                      "meses y usuarios."
                 ).pack(fill="x", padx=12, pady=(8, 4))

        cv = tk.Canvas(top, borderwidth=0, highlightthickness=0)
        sb = tk.Scrollbar(top, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        pie = tk.Frame(top)
        pie.pack(side="bottom", fill="x", pady=8)
        sb.pack(side="right", fill="y")
        cv.pack(side="left", fill="both", expand=True)
        cont = tk.Frame(cv)
        w_id = cv.create_window((0, 0), window=cont, anchor="nw")
        cont.bind("<Configure>", lambda e: (cv.configure(scrollregion=cv.bbox("all")),
                                            cv.itemconfig(w_id, width=cv.winfo_width())))

        campos = {}   # clave -> {campo: StringVar}
        combos = {}   # clave -> {"hoja": widget}

        for clave, spec in VALORES.items():
            ruta = self.rutas.get(spec["archivo"])
            f = tk.LabelFrame(cont, text=f"{clave}   —   {spec['etiqueta']}",
                              padx=8, pady=5)
            f.pack(fill="x", padx=12, pady=4)
            tk.Label(f, text=(ruta.name if ruta else "[archivo no encontrado]"),
                     font=("Consolas", 8), fg="blue" if ruta else C_FALTA,
                     anchor="w").pack(fill="x")

            fila = tk.Frame(f)
            fila.pack(fill="x", pady=(3, 0))
            campos[clave], combos[clave] = {}, {}

            def add_combo(etq, campo, ancho=26):
                tk.Label(fila, text=etq, font=("Segoe UI", 8)).pack(side="left")
                v = tk.StringVar(value=spec.get(campo, "") or "")
                c = ttk.Combobox(fila, textvariable=v, width=ancho, font=("Consolas", 8))
                c.pack(side="left", padx=(2, 12))
                campos[clave][campo] = v
                combos[clave][campo] = c

            def add_entry(etq, campo, ancho=16):
                tk.Label(fila, text=etq, font=("Segoe UI", 8)).pack(side="left")
                bruto = spec.get(campo, "")
                if isinstance(bruto, (list, tuple)):
                    bruto = ", ".join(str(x) for x in bruto)
                v = tk.StringVar(value="" if bruto in (None, "") else str(bruto))
                tk.Entry(fila, textvariable=v, width=ancho,
                         font=("Consolas", 8)).pack(side="left", padx=(2, 12))
                campos[clave][campo] = v

            if spec["tipo"] == "excel_col":
                add_combo("Hoja:", "hoja", 26)
                add_entry("Col. monto:", "columna", 6)
                add_entry("1ª fila datos:", "fila_inicio", 6)
                add_entry("Col. filtro:", "columna_filtro", 6)
                add_entry("Valores (coma):", "valores_filtro", 18)
            elif spec["tipo"] == "excel_etiqueta":
                add_combo("Hoja:", "hoja", 24)
                add_entry("Col. rótulo:", "columna_etiqueta", 5)
                add_entry("Texto de la fila:", "texto_fila", 16)
                add_entry("Col. valor:", "columna_valor", 5)
                add_entry("1ª fila:", "fila_inicio", 5)
            elif spec["tipo"] == "excel":
                add_combo("Hoja:", "hoja", 30)
                add_entry("Celda o rango:", "celda", 16)

        def cargar_listas():
            btn_cargar.config(state="disabled", text="Cargando...")
            top.update_idletasks()
            cache_x = {}
            for clave, spec in VALORES.items():
                ruta = self.rutas.get(spec["archivo"])
                if not ruta:
                    continue
                try:
                    if spec["tipo"] in ("excel", "excel_col", "excel_etiqueta"):
                        if ruta not in cache_x:
                            cache_x[ruta] = obtener_hojas(ruta)
                        combos[clave]["hoja"]["values"] = cache_x[ruta]
                except Exception as e:
                    self.log(f"  No se pudo leer la estructura de {ruta.name}: {e}")
            btn_cargar.config(state="normal", text="Cargar hojas")

        def guardar():
            n = 0
            for clave, cs in campos.items():
                datos = {k: v.get().strip() for k, v in cs.items()}
                guardar_valores_cfg(clave, datos)
                aplicados = dict(datos)
                if "fila_inicio" in aplicados:
                    try:
                        aplicados["fila_inicio"] = int(aplicados["fila_inicio"])
                    except Exception:
                        aplicados.pop("fila_inicio")
                if "valores_filtro" in aplicados:
                    aplicados["valores_filtro"] = [
                        x.strip() for x in aplicados["valores_filtro"].split(",") if x.strip()]
                VALORES[clave].update(aplicados)
                n += 1
            self.log(f"  Configuración de valores guardada ({n} orígenes).")
            top.destroy()
            self._actualizar_verificaciones()

        btn_cargar = tk.Button(pie, text="Cargar hojas", command=cargar_listas)
        btn_cargar.pack(side="left", padx=12)
        tk.Button(pie, text="Guardar", bg="#1a7f1a", fg="white", width=14,
                  font=("Segoe UI", 9, "bold"), command=guardar).pack(side="right", padx=12)
        tk.Button(pie, text="Cancelar", width=12,
                  command=top.destroy).pack(side="right")

    def reiniciar_mes(self):
        """Borra el estado y los valores guardados del balance ABIERTO, para
        partir limpio. Es por balance: el otro proceso del mes no se toca."""
        aamm = self.var_aamm.get().strip()
        if not re.fullmatch(r"\d{4}", aamm):
            messagebox.showwarning("Sin balance abierto",
                                   "Abre primero un balance (Ir a este balance o Examinar).")
            return
        clave = self._clave_abierta()
        carpeta = dir_config_balance(clave)
        aamm = _balance.nombre_de_clave(clave)
        archivos = [carpeta / ARCHIVO_ESTADO, carpeta / ARCHIVO_CACHE]
        existen = [a for a in archivos if a.exists()]
        if not existen:
            messagebox.showinfo("Nada que borrar",
                                f"El mes {aamm} no tiene información guardada.\n\n"
                                f"Se buscó en:\n{carpeta}")
            return
        if not messagebox.askyesno(
                f"Reiniciar el mes {aamm}",
                "Se van a borrar las verificaciones y los valores guardados de "
                f"este mes:\n\n" + "\n".join(f"  · {a.name}" for a in existen) +
                f"\n\nEn:\n{carpeta}\n\n"
                "Los archivos de la reliquidación NO se tocan.\n"
                "Después habrá que volver a correr las verificaciones.\n\n"
                "¿Continuar?"):
            return
        borrados, fallidos = [], []
        for a in existen:
            try:
                a.unlink()
                borrados.append(a.name)
            except Exception as e:
                fallidos.append(f"{a.name}: {e}")
        ESTADO.cargar(clave)
        CACHE.cargar(clave)
        CACHE_COLUMNAS.clear()
        for w in self.filas.values():
            if "lbl_ver" in w:
                w["lbl_ver"].config(text="SIN VERIFICAR", fg=C_GRIS, bg=C_NEUTRO)
        self.log(f"  Mes {aamm} reiniciado: borrado {', '.join(borrados)}")
        for f in fallidos:
            self.log(f"  ! No se pudo borrar {f}")
        self._actualizar_verificaciones()
        self.var_estado.set(f"Mes {aamm} reiniciado")
        if fallidos:
            messagebox.showerror("Quedó algo sin borrar", "\n".join(fallidos))

    def _ventana_texto(self, titulo, lineas, ancho="900x620"):
        top = tk.Toplevel(self.root)
        top.title(titulo)
        top.geometry(ancho)
        t = tk.Text(top, font=("Consolas", 9), wrap="none")
        _registro.configurar_tags_log(t)
        sy = tk.Scrollbar(top, command=t.yview)
        sx = tk.Scrollbar(top, orient="horizontal", command=t.xview)
        t.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sx.pack(side="bottom", fill="x")
        sy.pack(side="right", fill="y")
        t.pack(fill="both", expand=True)
        bloque = None
        for linea in lineas:
            bloque = _registro.poner(t, linea, bloque)
        t.config(state="disabled")
        return top

    def _lineas_saltados(self, vid, reg):
        """Los casos que se saltaron: quien, cuando y si ya se corrigieron."""
        revision, otro = self._revision_saltados(vid)
        dicho = (revision or {}).get("revision_saltados") or {}
        out = [f"Casos saltados en {vid}:"]
        for c in reg.get("casos") or []:
            quien = (reg.get("saltados") or {}).get(c["clave"])
            if quien is None:
                continue
            r = dicho.get(c["clave"])
            out += [f"  - {c['texto']}",
                    f"        Se lo saltó {quien.get('usuario')} el {quien.get('fecha')}."]
            if r is None:
                out.append(f"        ? Falta confirmar la corrección: verifica {otro}.")
            else:
                out.append(f"        {'OK' if r['ok'] else 'OJO:'} {r['texto']}"
                           f"   ({otro}, {revision.get('fecha')})")
        return out

    def ver_nota_saltados(self, vid):
        """La nota chica de la fila: que se salto y como quedo corregido."""
        reg = ESTADO.vigente(vid)
        if reg:
            self._ventana_texto(f"Casos saltados de {vid}",
                                self._lineas_saltados(vid, reg), "1150x260")

    def ver_detalle_verificacion(self, vid):
        """Totales, comprobaciones y bitácora de la última corrida."""
        v = VERIFICADORES[vid]
        reg = ESTADO.vigente(vid)
        out = [f"{vid}   {v['titulo']}", "=" * 92]
        if not reg:
            out += ["", "Este verificador todavía no se ha corrido en el mes "
                        f"{ESTADO.aamm or '(sin mes)'}.",
                    "Presiona «Verificar» para generarlo."]
            self._ventana_texto(f"Detalle {vid}", out)
            return

        out += [f"Mes            : {ESTADO.aamm}",
                f"Resultado      : {reg.get('resultado')}",
                f"Estado actual  : {self.estado_verificador(vid)}"
                + (" (APROBADO MANUAL)" if _diagnostico_p4.aprobado_igual(reg) else ""),
                f"Verificado el  : {reg.get('fecha')}",
                f"Por            : {reg.get('usuario')}", ""]

        # Se avisa aca y no en la fila: en la fila daba lo mismo y estorbaba,
        # pero aca abajo se listan hojas y rangos concretos, y si la definicion
        # cambio esos rangos pueden no ser los que se leen hoy.
        if ESTADO.firma_guardada_distinta(vid):
            out += ["Nota: este resultado se generó con una definición anterior "
                    "de este verificador,",
                    "así que las hojas y rangos de abajo pueden no ser los que se "
                    "leen ahora.",
                    "Para tenerlo con las comprobaciones actuales, aprieta "
                    "«Verificar».", ""]

        motivos = self._motivos_vencida(vid, reg)
        if motivos:
            out += ["Por qué ya no está vigente:"] + [f"  - {m}" for m in motivos] + [""]

        previas = reg.get("previas") or {}
        if previas:
            out += ["Verificaciones previas al momento de correr esta:"]
            for k, e in previas.items():
                out.append(f"  {k:<5} {e:<14} {VERIFICADORES.get(k, {}).get('titulo', '')[:60]}")
            out.append("")

        if reg.get("resumen"):
            out += reg["resumen"] + [""]
        if reg.get("saltados"):
            out += self._lineas_saltados(vid, reg) + [""]

        comps = reg.get("comprobaciones") or []
        enlaces = _registro.fallas(comps, "comp{}".format)
        if enlaces:
            out += ["Qué falló (haz clic en una línea para ir a esa parte):", *enlaces, ""]
        if comps:
            out += ["Comprobaciones:", "-" * 92]
            for i, c in enumerate(comps):
                out.append(_registro.Ancla(f"comp{i}"))
                simbolo = {"OK": "OK  ", "NO CUADRA": ">>> ", "SIN DATOS": " ?  ",
                           "DESACTIVADA": "--  "}.get(c.get("estado"), "    ")
                out.append(f"{simbolo}{c.get('desc')}"
                           + ("   (en valor absoluto)" if c.get("absoluto") else ""))
                if c["tipo"] == "igualdad" and c.get("izquierda") is not None:
                    for lado, lista in (("izq", c.get("izq_claves") or []),
                                        ("der", c.get("der_claves") or [])):
                        for k in lista:
                            bk, sg = partir_signo(k)
                            etq = VALORES.get(bk, {}).get("etiqueta", bk)
                            if sg < 0:
                                etq = "(con signo cambiado) " + etq
                            val = (reg.get("valores") or {}).get(bk)
                            if val is not None:
                                val = val * sg
                            out.append(f"        {lado}  {etq:<52}{fmt_monto(val):>20}")
                    out.append(f"        {'total izquierda':<57}{fmt_monto(c['izquierda']):>20}")
                    out.append(f"        {'total derecha':<57}{fmt_monto(c['derecha']):>20}")
                    out.append(f"        {'diferencia':<57}{fmt_monto(c['diferencia']):>20}")
                elif c["tipo"] == "cuadro":
                    out += c.get("renglones") or []
                elif c["tipo"] == "cero":
                    for k, val in (c.get("valores") or {}).items():
                        marca = "  <-- no es 0" if k in (c.get("fuera") or []) else ""
                        etq = VALORES.get(partir_signo(k)[0], {}).get(
                            "etiqueta", partir_signo(k)[0])
                        out.append(("        " if marca else "     OK ")
                                   + f"{etq:<52}{fmt_monto(val):>20}{marca}")
                elif c["tipo"] == "tabla":
                    out.append(f"        {c.get('filas_a')} fila(s) en un lado, "
                               f"{c.get('filas_b')} en el otro")
                    for e in c.get("solo_a") or []:
                        out.append(f"        solo en el primero : {e}")
                    for e in c.get("solo_b") or []:
                        out.append(f"        solo en el segundo : {e}")
                    for emp, i, va, vb in c.get("difs") or []:
                        out.append(f"        {emp[:30]:<32} col {i + 2}  "
                                   f"{fmt_monto(va):>18} vs {fmt_monto(vb):>18}")
                    if c.get("n_difs", 0) > len(c.get("difs") or []):
                        out.append(f"        ... y {c['n_difs'] - len(c['difs'])} "
                                   "diferencia(s) más")
                    for et, n, f in c.get("duplicadas") or []:
                        out.append(f"        REPETIDA en {et}: {n} (fila {f})")
                elif c["tipo"] == "formulas_cubren":
                    out.append(f"        {c.get('n_empresas')} empresa(s); "
                               f"las fórmulas deberían llegar a la fila "
                               f"{c.get('esperada')}")
                    for col, ult, n in c.get("faltan") or []:
                        out.append(f"        {col}: llega a {ult}, FALTAN {n} "
                                   "fila(s) (empresas sin calcular)")
                    for col, ult, n in c.get("sobran") or []:
                        out.append(f"        {col}: llega a {ult}, SOBRAN {n} "
                                   "fila(s) (arrastra 0 o vacío)")
                    if c.get("sin_formula"):
                        out.append("        sin ninguna fórmula: "
                                   + ", ".join(c["sin_formula"]))
                elif c["tipo"] == "suma_por_empresa":
                    out.append(f"        {c.get('n_detalle')} empresa(s) en el "
                               f"detalle, {c.get('n_resumen')} en el resumen")
                    for n in c.get("solo_detalle") or []:
                        out.append(f"        solo en el detalle: {n}")
                    for n in c.get("solo_resumen") or []:
                        out.append(f"        solo en el resumen: {n}")
                    for n in c.get("duplicadas") or []:
                        out.append(f"        REPETIDA en el resumen: {n}")
                    for nom, suma, total, dif, nfilas in c.get("difs") or []:
                        out.append(f"        {nom[:26]:<28} {fmt_monto(suma):>16} vs "
                                   f"{fmt_monto(total):>16}  dif {fmt_monto(dif):>14}"
                                   f"  ({nfilas} fila(s))")
                    if c.get("n_difs", 0) > len(c.get("difs") or []):
                        out.append(f"        ... y {c['n_difs'] - len(c['difs'])} "
                                   "empresa(s) descuadrada(s) más")
                elif c["tipo"] == "pago_por_empresa":
                    out.append(f"        {c.get('n_ok')} par(es) cuadran, "
                               f"{c.get('n_difs')} con diferencia")
                    if c.get("n_signo"):
                        out.append(f"        {c['n_signo']} con signo opuesto "
                                   "(convención de la planilla 1)")
                    if c.get("comunes"):
                        out.append("        conceptos comparados: "
                                   + ", ".join(c["comunes"]))
                    if c.get("solo_resumen"):
                        out.append("        solo en la planilla 1: "
                                   + ", ".join(c["solo_resumen"]))
                    if c.get("solo_detalle"):
                        out.append("        solo en el detalle: "
                                   + ", ".join(c["solo_detalle"]))
                    for etq, vd, vr, d in c.get("difs") or []:
                        out.append(f"        {etq}: {fmt_monto(vd)} vs "
                                   f"{fmt_monto(vr)}   dif {fmt_monto(d)}")
                    for x in c.get("faltan_resumen") or []:
                        out.append(f"        falta en la planilla 1: {x}")
                    for x in c.get("faltan_detalle") or []:
                        out.append(f"        falta en el detalle: {x}")
                elif c["tipo"] == "planilla4":
                    if c.get("estado") != "SIN DATOS":
                        out.append(f"        {c.get('n_ok')} cuadran, "
                                   f"{c.get('n_difs')} con diferencia")
                    for etq, a, b, d in c.get("difs") or []:
                        out.append(f"        {etq}: {fmt_monto(a)} vs "
                                   f"{fmt_monto(b)}   dif {fmt_monto(d)}")
                    if c.get("n_difs", 0) > len(c.get("difs") or []):
                        out.append(f"        ... y {c['n_difs'] - len(c['difs'])} más")
                elif c["tipo"] == "pago_por_concepto":
                    out.append(f"        {c.get('n_ok')} tipo(s) de pago cuadran, "
                               f"{c.get('n_difs')} con diferencia")
                    if c.get("comunes"):
                        out.append("        tipos comparados: "
                                   + ", ".join(c["comunes"]))
                    if c.get("solo_resumen"):
                        out.append("        solo en la planilla 1: "
                                   + ", ".join(c["solo_resumen"]))
                    if c.get("solo_detalle"):
                        out.append("        solo en la planilla 9: "
                                   + ", ".join(c["solo_detalle"]))
                    for etq, vd, vr, d in c.get("difs") or []:
                        out.append(f"        {etq}: {fmt_monto(vd)} vs "
                                   f"{fmt_monto(vr)}   dif {fmt_monto(d)}")
                elif c["tipo"] == "bloque_contra_origen":
                    out.append(f"        bloque {c.get('bloque')}: "
                               f"destino {c.get('n_destino')} filas / "
                               f"{fmt_monto(c.get('suma_destino'))}")
                    out.append(f"        origen : {c.get('n_origen')} filas / "
                               f"{fmt_monto(c.get('suma_origen'))}")
                    out.append(f"        diferencia: "
                               f"{fmt_monto(c.get('diferencia'))}")
                    for k in c.get("solo_origen") or []:
                        out.append(f"        solo en el origen: {k}")
                    for k in c.get("solo_destino") or []:
                        out.append(f"        solo en el destino: {k}")
                elif c["tipo"] == "retencion_coherente":
                    out.append(f"        {c.get('n_filas')} filas: "
                               f"{c.get('n_iguales')} con H=G, "
                               f"{c.get('n_retenidas')} retenidas")
                    if c.get("total_retenido"):
                        out.append(f"        retenido: "
                                   f"{fmt_monto(c['total_retenido'])}")
                    for f, g, h in c.get("raras") or []:
                        out.append(f"        fila {f}: G={fmt_monto(g)} "
                                   f"H={fmt_monto(h)}  (ni igual ni 0)")
                    for f in c.get("sin_h") or []:
                        out.append(f"        fila {f}: sin valor en H")
                    for f, g in c.get("retenidas") or []:
                        out.append(f"        fila {f}: retenido {fmt_monto(g)}")
                elif c["tipo"] == "prorrata_al_dia":
                    out.append(f"        origen  : {c.get('n_origen')} "
                               f"suministradores / {c.get('horas_origen')} horas")
                    out.append(f"        planilla: {c.get('n_destino')} "
                               f"suministradores / {c.get('horas_destino')} horas")
                    out.append(f"        {c.get('n_ok')} cuadran")
                    for k in c.get("solo_origen") or []:
                        out.append(f"        falta en la planilla: {k}")
                    for k in c.get("solo_destino") or []:
                        out.append(f"        columna que no es del origen: {k}")
                    if c.get("sobran_en_cero"):
                        out.append(f"        {c['sobran_en_cero']} columna(s) en 0 "
                                   "que no están en el origen (normal)")
                    for k, vd, vo, d in c.get("difs") or []:
                        out.append(f"        {k}: planilla {vd:.6f} vs "
                                   f"origen {vo:.6f}")
                elif c["tipo"] == "suma_fila":
                    out.append(f"        {c.get('n_filas')} fila(s)")
                    for esc, n in sorted((c.get("escalas") or {}).items()):
                        out.append(f"        {n} fila(s) suman {float(esc):g}")
                    if c.get("mezcla"):
                        out.append("        MEZCLA filas que suman 1 con filas que "
                                   "suman 100")
                    for fila_mala in c.get("malas") or []:
                        f, t = fila_mala[0], fila_mala[1]
                        bl = fila_mala[2] if len(fila_mala) > 2 else "?"
                        out.append(f"        fila {f} ({bl}): suma {t}")
                    if c.get("por_bloque"):
                        out.append("        filas malas por bloque: "
                                   + ", ".join(f"{k}: {v}" for k, v in
                                               sorted(c["por_bloque"].items())))
                    if c.get("ceros"):
                        out.append(f"        {len(c['ceros'])} fila(s) suman 0 "
                                   "(permitido): "
                                   + ", ".join(str(f) for f in c["ceros"][:20]))
                elif c["tipo"] == "centrales_en_lista":
                    out.append(f"        lista de {c.get('n_lista')}; "
                               f"{c.get('n_vistas')} vistas, "
                               f"{c.get('n_fuera')} fuera de la lista")
                    for x in c.get("fuera") or []:
                        out.append(f"        no es embalse: {x}")
                    for x in c.get("sufijo") or []:
                        out.append(f"        «-número» fuera de la lista: {x}")
                    for x in c.get("faltan") or []:
                        out.append(f"        no apareció: {x}")
                elif c["tipo"] == "matriz_al_dia":
                    out.append(f"        matriz: {c.get('n_pagan')} pagan x "
                               f"{c.get('n_reciben')} reciben")
                    for et, k in (("PAGAN falta", "faltan_pagan"),
                                  ("PAGAN sobra", "sobran_pagan"),
                                  ("RECIBEN falta", "faltan_reciben"),
                                  ("RECIBEN sobra", "sobran_reciben")):
                        for n in c.get(k) or []:
                            out.append(f"        {et}: {n}")
                    if c.get("aviso_rango"):
                        out.append(f"        {c['aviso_rango']}")
                elif c["tipo"] == "cprt_al_dia":
                    out.append(f"        CPRT: {c.get('n_cprt')} pares | "
                               f"matriz: {c.get('n_matriz')} pares")
                    for n in c.get("fantasmas") or []:
                        out.append(f"        en el CPRT y no en la matriz: {n}")
                    for n in c.get("perdidos") or []:
                        out.append(f"        en la matriz y no en el CPRT: {n}")
                    for a, b, x, y in c.get("difs") or []:
                        out.append(f"        {a} -> {b}: CPRT {fmt_monto(x)} "
                                   f"vs matriz {fmt_monto(y)}")
                elif c["tipo"] == "mismas_empresas":
                    out.append(f"        {c.get('n_a')} en {c.get('nombre_a')}, "
                               f"{c.get('n_b')} en {c.get('nombre_b')}")
                    for n in c.get("solo_a") or []:
                        out.append(f"        FALTA en {c.get('nombre_b')}: {n}")
                    for n in c.get("solo_b") or []:
                        out.append(f"        SOBRA en {c.get('nombre_b')}: {n}")
                    for et, n, f in c.get("duplicadas") or []:
                        out.append(f"        REPETIDA en {et}: {n} (fila {f})")
                elif c["tipo"] == "pertenencia":
                    out.append(f"        {c.get('n_origen')} en origen, "
                               f"{c.get('n_destino')} en destino")
                    for e in c.get("faltan") or []:
                        out.append(f"        no encontrada: {e}")
                    for e in c.get("duplicadas") or []:
                        out.append(f"        REPETIDA en el destino: {e}")
                elif c["tipo"] == "ultimo_igual":
                    out.append(f"        {c.get('a')} = {str(c.get('valor_a'))[:40]!r}")
                    out.append(f"        {c.get('b')} = {str(c.get('valor_b'))[:40]!r}")
                elif c["tipo"] == "marcas":
                    if not c.get("conteo"):
                        out.append("        sin errores ni textos prohibidos")
                    for motivo, n in (c.get("conteo") or {}).items():
                        out.append(f"        {n} celda(s) con {motivo}")
                    for celda, motivo, val in (c.get("marcas") or []):
                        out.append(f"          {celda:<9} {motivo:<18} {val}")
                out.append("")

        if reg.get("errores"):
            out += ["Problemas al leer los datos:"]
            out += [f"  - {e}" for e in reg["errores"]] + [""]

        mt = reg.get("mtimes") or {}
        if mt:
            out += ["Fechas de modificación al momento de verificar:", "-" * 92]
            for aid, ts in mt.items():
                nodo = NODO_POR_ID.get(aid, {})
                actual = mtime(self.rutas.get(aid)) if self.rutas.get(aid) else None
                estado = "sin cambios" if iguales_mtime(ts, actual) else ">>> CAMBIÓ DESPUÉS"
                out.append(f"  {nodo.get('texto', aid)[:44]:<46}{fmt_fecha(ts)}   {estado}")
            out.append("")

        out += ["Bitácora de la corrida:", "-" * 92] + (reg.get("log") or ["(no guardada)"])
        self._ventana_texto(f"Detalle {vid} — {reg.get('resultado')}", out)

    def ver_estado_mes(self):
        """Abre el estado guardado del balance elegido en las casillas."""
        aamm, proceso, _ = self._seleccion()
        if not aamm:
            messagebox.showwarning("Falta el balance", "Elige el año y el mes.")
            return
        clave = _balance.clave_balance(aamm, proceso)
        carpeta = dir_config_balance(clave)
        data = leer_estado_mes(clave)
        aamm = _balance.nombre_de_clave(clave)
        if data is None:
            messagebox.showinfo(
                "No existe",
                f"No existe estado guardado para el mes {aamm}.\n\n"
                f"Se buscó en:\n{carpeta / ARCHIVO_ESTADO}\n\n"
                "Se creará la primera vez que corras una verificación de ese mes.")
            self.log(f"  No existe estado para el mes {aamm}.")
            return

        out = [f"Estado guardado del mes {aamm}",
               f"{carpeta / ARCHIVO_ESTADO}", "=" * 92, ""]
        if not data:
            out.append("El archivo existe pero está vacío o ilegible.")
        for vid in VERIFICADORES:
            reg = data.get(vid)
            titulo = VERIFICADORES[vid]["titulo"]
            if not reg:
                out += [f"{vid}  SIN VERIFICAR", f"      {titulo}", ""]
                continue
            nota = (f", APROBADO MANUAL con {len(reg['casos'])} caso(s) saltado(s)"
                    if _diagnostico_p4.aprobado_igual(reg) else "")
            out += [f"{vid}  {reg.get('resultado')}{nota}   ({reg.get('fecha')}"
                    f"  por {reg.get('usuario')})",
                    f"      {titulo}"]
            if reg.get("izquierda") is not None:
                out.append(f"      izq {fmt_monto(reg['izquierda'])}   "
                           f"der {fmt_monto(reg['derecha'])}   "
                           f"dif {fmt_monto(reg['diferencia'])}")
            for c in reg.get("comprobaciones") or []:
                simbolo = {"OK": "ok ", "NO CUADRA": ">> ",
                           "SIN DATOS": " ? "}.get(c.get("estado"), "   ")
                linea = f"      {simbolo}{c.get('desc')}"
                if c.get("diferencia") is not None:
                    linea += f"   (dif {fmt_monto(c['diferencia'])})"
                out.append(linea)
            for e in reg.get("errores") or []:
                out.append(f"      ! {e}")
            out.append("")
        extra = [k for k in data if k not in VERIFICADORES]
        if extra:
            out += ["Verificadores guardados que ya no existen en el script: "
                    + ", ".join(extra), ""]
        self._ventana_texto(f"Estado del mes {aamm}", out)

    def verificar(self, vid):
        self._lanzar([vid])

    def verificar_todo(self):
        self._lanzar(list(VERIFICADORES.keys()))

    def _lanzar(self, vids, preguntar_previas=True):
        if self.trabajando:
            return

        # Se relee el disco ANTES de nada. Va primero que el calculo de las
        # previas a proposito: si un archivo cambio desde la ultima vez, recien
        # aca las verificaciones que dependian de el pasan a VENCIDA, y entonces
        # el aviso de "faltan previas" se arma con la realidad de ahora y no con
        # una foto vieja.
        etiqueta = vids[0] if len(vids) == 1 else f"{len(vids)} verificaciones"
        # Solo se relee lo que estas verificaciones leen. Verificar todo termina
        # pidiendo casi todo, y ahi la relectura completa sale igual de rapida.
        necesarios = ids_de_verificaciones(vids)
        if not self.actualizar(motivo=f"previo a verificar {etiqueta}",
                               solo_ids=necesarios):
            return

        # --- verificaciones previas: si faltan, ofrecer correrlas antes
        if preguntar_previas:
            orden, faltantes = self._orden_con_previas(vids)
            if faltantes:
                pedidos = [v for v in vids]
                detalle = "\n".join(
                    f"   · {f}  ({self.estado_verificador(f)})\n"
                    f"       {VERIFICADORES[f]['titulo']}" for f in faltantes)
                r = messagebox.askyesnocancel(
                    "Faltan verificaciones previas",
                    f"{', '.join(pedidos)} depende de verificaciones que no están "
                    f"al día:\n\n{detalle}\n\n"
                    "¿Correr primero las que faltan y después las que pediste?\n\n"
                    "Sí = correr todo en orden\n"
                    "No = correr solo lo que pediste\n"
                    "Cancelar = no hacer nada")
                if r is None:
                    return
                if r:
                    vids = orden
                    self.log("  Orden de verificación: " + " -> ".join(vids))
                else:
                    self.log("  Se corre sin las verificaciones previas: "
                             + ", ".join(faltantes))
        if not ESTADO.aamm:
            if not messagebox.askyesno(
                    "Sin mes definido",
                    "No hay un AAMM definido, así que el resultado no se va a "
                    "guardar en 00_Salidas.\n\n¿Verificar igual?"):
                return
        self.trabajando = True
        self._bloquear(True)
        self.timer["on"] = True
        self.timer["t0"] = time.time()
        self._tick()
        self.var_estado.set("Verificando...")
        threading.Thread(target=self._worker, args=(vids,), daemon=True).start()

    def _worker(self, vids):
        resumen = None
        usar_cache = not self.var_releer.get()
        if not usar_cache:
            CACHE_COLUMNAS.clear()
            _planilla4.limpiar_cache()
            CACHE.descartar()
            self.cola.put(("log", "  (releyendo todo: se descartó lo ya calculado)"))
        try:
            try:
                import pythoncom
                pythoncom.CoInitialize()
            except Exception:
                pass
            corridas, corrida = [], f"m{time.time_ns()}"
            for i, vid in enumerate(vids, start=1):
                # Los lugares del log a los que salta el resumen del final.
                ancla = f"{corrida}_{vid}_{{}}".format
                self.cola.put(("log", _registro.Ancla(ancla("inicio"))))
                reg = None
                try:
                    reg = self._correr_verificacion(vid, usar_cache, ancla)
                except Exception as e:
                    self.cola.put(("log", f"  ERROR en {vid}: {e}"))
                    self.cola.put(("log", traceback.format_exc()))
                corridas.append((vid, reg, bool(reg) and _diagnostico_p4.aprobado_igual(reg),
                                 ancla))
                self.cola.put(("prog", i))
            self.cola.put(("log", _registro.Ancla(f"{corrida}_resumen")))
            for linea in _registro.resumen_final(corridas):
                self.cola.put(("log", linea))
            resumen = f"{corrida}_resumen"
        finally:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self.cola.put(("fin", resumen))

    def _correr_verificacion(self, vid, usar_cache, ancla):
        """Corre un verificador y devuelve su registro. ancla(i): el nombre del
        lugar del log donde empieza la comprobacion i."""
        v = VERIFICADORES[vid]
        lineas = []

        def L(m=""):
            lineas.append(str(m))
            self.cola.put(("log", m))

        L("-" * 96)
        L(f"{vid}  {v['titulo']}")
        ts_inicio = time.time()

        # --- estado de los verificadores previos (informativo en el registro)
        previas = {}
        for prev in v.get("verif_previas", []):
            previas[prev] = self.estado_verificador(prev)
        pendientes = [k for k, e in previas.items() if e != "OK"]
        if pendientes:
            L("  Aviso: verificaciones previas no vigentes -> "
              + ", ".join(f"{k}: {previas[k]}" for k in pendientes))

        # --- leer todos los valores que se necesitan
        claves, a_la_vista = [], set()
        for c in v["comprobaciones"]:
            if not c.get("activa", True):
                continue
            claves += _verificaciones.claves_de(c)
            if c["tipo"] == "cuadro" or c.get("breve"):
                a_la_vista.update(_verificaciones.claves_de(c))
        valores, errores = {}, []
        for clave in claves:
            if clave in valores:
                continue
            # Los montos de un cuadro o de una igualdad breve salen ahi mismo:
            # la lectura solo se cuenta si fallo.
            leido = []
            val, err = obtener_valor(clave, self.rutas,
                                     leido.append if clave in a_la_vista else L,
                                     usar_cache=usar_cache)
            if err or val is None:
                for linea in leido:
                    L(linea)
            valores[clave] = val
            if err:
                errores.append(err)


        # --- correr las comprobaciones
        ok_total = True
        detalle = []
        seccion = None
        # Los renglones de una hoja que se resume se guardan hasta terminarla.
        espera, desde = [], 0
        comps = v["comprobaciones"]
        for n, c in enumerate(comps):
            if c.get("seccion"):
                if c["seccion"] != seccion:
                    L("")
                    L(f"  {c['seccion']}:")
                elif c["tipo"] == "cuadro":
                    L("")
                seccion = c["seccion"]
            if not c.get("activa", True):
                L(f"  -- {c.get('desc')}   (desactivada)")
                detalle.append({"tipo": c["tipo"], "desc": c.get("desc"),
                                "estado": "DESACTIVADA"})
                continue
            if c.get("modo") == "cuadro1":
                # Los duenos saltados en V14 se corrigen en el cuadro de pago
                # (Italo, 2026-12-26): esa diferencia con la 4 es la esperada.
                c = dict(c, saltados=_diagnostico_p4.cambios_saltados(ESTADO.get("V14")))
            lugar = _registro.Ancla(ancla(len(detalle)))
            if seccion in RESUMEN_SECCION:
                if not espera:
                    desde = len(detalle)
                espera.append(lugar)
                r = self._comprobar(c, valores, espera.append)
            else:
                self.cola.put(("log", lugar))
                r = self._comprobar(c, valores, L)
            detalle.append(r)
            if espera and (n + 1 == len(comps) or comps[n + 1].get("seccion") != seccion):
                for x in _verificaciones.resumir_seccion(
                        RESUMEN_SECCION[seccion], detalle[desde:], espera):
                    if isinstance(x, str):
                        L(x)
                    else:
                        self.cola.put(("log", x))
                espera = []
            if r["estado"] not in ("OK", "DESACTIVADA"):
                ok_total = False

        if any(r["estado"] == "SIN DATOS" for r in detalle) or errores:
            for e in errores:
                L(f"  ! {e}")
            resultado = "NO SE PUDO"
        else:
            resultado = "OK" if ok_total else "NO CUADRA"

        L(f"  RESULTADO {vid}: " + {"OK": "CUADRA", "NO CUADRA": "NO CUADRA",
                                    "NO SE PUDO": "NO SE PUDO VERIFICAR"}[resultado])

        # El resumen es una ayuda: si falla, el resultado de arriba vale igual.
        resumen, casos, impide = [], [], []
        if resultado != "OK":
            try:
                resumen, casos, impide = _diagnostico_p4.diagnosticar(
                    v["comprobaciones"], detalle, self.rutas)
            except Exception as e:
                L(f"  ! No se pudo armar el resumen: {type(e).__name__}: {e}")
        if resumen:
            L("")
            for linea in resumen:
                L(f"  {linea}" if linea else "")
        # Lo que ya se habia saltado sigue saltado mientras el caso sea igual.
        saltados = _diagnostico_p4.heredar_saltados(casos, ESTADO.get(vid))
        if casos:
            L("")
            L(f"  Casos que puedes saltarte con «Saltar casos»: {len(casos)} "
              f"({len(saltados)} ya saltado(s)).")

        revision = {}
        if v.get("revisa_saltados_de"):
            self.cola.put(("log", _registro.Ancla(ancla("saltados"))))
            revision = self._revisar_saltados(v["revisa_saltados_de"], vid, resultado, L)

        mtimes = {}
        for aid in [v["archivo"]] + list(v["depende"]):
            r = self.rutas.get(aid)
            mtimes[aid] = mtime(r) if r else None

        registro = {
            "fecha_ts": ts_inicio,
            "fecha": datetime.fromtimestamp(ts_inicio).strftime("%Y-%m-%d %H:%M:%S"),
            "usuario": get_usuario(),
            "resultado": resultado,
            "errores": errores,
            "valores": valores,
            "mtimes": mtimes,
            "comprobaciones": detalle,
            "resumen": resumen,
            "casos": casos,
            "impide": impide,
            "saltados": saltados,
            "revision_saltados": revision,
            "previas": previas,
            "log": lineas,
        }
        self.cola.put(("ver_guardar", (vid, registro)))
        return registro

    def _revisar_saltados(self, origen, vid, resultado, L):
        """Si lo que se salto en ``origen`` quedo corregido en el cuadro 0:
        {clave del caso: {"ok", "texto"}}. No cambia el resultado de ``vid``."""
        cambios = _diagnostico_p4.cambios_saltados(ESTADO.get(origen))
        if not cambios:
            return {}
        L("")
        L(f"  .. casos que te saltaste en {origen}")
        comps = [c for c in VERIFICADORES[origen]["comprobaciones"]
                 if c.get("modo") == "resumen"]
        tipos = [t for c in comps for b in c["bloques"] for t in b.get("suma") or (b["tipo"],)]
        try:
            revision = _saltados.revisar(
                self.rutas["a_0_cuadros"], self.rutas["a_1_cuadros"], self.rutas["a_4_rem"],
                cambios, tipos, TOL_PAGO_EMPRESA, L)
        except Exception as e:
            L(f"  ! No se pudo revisar lo saltado: {type(e).__name__}: {e}")
            return {}
        for s in cambios:
            for k, texto in zip(s["claves"], s["textos"]):
                r = revision[k]
                L(f"        {'OK' if r['ok'] else 'OJO:'} {texto}: {r['texto']}")
        if all(r["ok"] for r in revision.values()):
            L(f"        {origen} pasa a verde" + ("." if resultado == "OK" else
                                                  f" cuando {vid} quede aprobada."))
        return revision

    def saltar_casos(self, vid):
        """Ventana para saltarse, central por central, los cambios de dueno que
        se corrigen en la planilla final. Nada viene marcado de fabrica: solo lo
        que la persona ya habia saltado. El resultado guardado no se toca."""
        reg = ESTADO.vigente(vid)
        casos = (reg or {}).get("casos") or []
        if self.trabajando or not casos:
            return
        antes = reg.get("saltados") or {}
        win = tk.Toplevel(self.root)
        win.title(f"Saltar casos de {vid}")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        tk.Label(win, text="Marca los casos que quieres pasar igual.\n"
                           "Quedan anotados para corregirlos en la planilla final.",
                 font=("Segoe UI", 9, "bold"), justify="left").pack(
                     anchor="w", padx=12, pady=(10, 6))
        marcas = []
        for c in casos:
            var = tk.BooleanVar(value=c["clave"] in antes)
            marcas.append((c, var))
            tk.Checkbutton(win, text=c["texto"], variable=var, anchor="w",
                           justify="left", wraplength=760,
                           font=("Segoe UI", 9)).pack(anchor="w", padx=12)
        if reg.get("impide"):
            tk.Label(win, text=f"Aunque los saltes todos, {vid} sigue sin aprobar por:\n"
                     + "\n".join(f"  - {t}" for t in reg["impide"]),
                     font=("Segoe UI", 9), fg=C_FALTA, justify="left").pack(
                         anchor="w", padx=12, pady=(8, 0))

        def guardar():
            # Si mientras tanto se cambio de mes o se volvio a verificar, estos
            # casos ya no son los del registro guardado.
            if ESTADO.vigente(vid) is not reg:
                messagebox.showwarning("Cambió la verificación",
                                       "Cierra esta ventana y ábrela de nuevo.", parent=win)
                return
            ahora = {"usuario": get_usuario(),
                     "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
            nuevos = {c["clave"]: antes.get(c["clave"], ahora)
                      for c, v in marcas if v.get()}
            reg["saltados"] = nuevos
            if not ESTADO.guardar():
                reg["saltados"] = antes
                messagebox.showerror("No se pudo guardar",
                                     "Revisa los permisos de escritura.", parent=win)
                return
            win.destroy()
            self.log(f"  {vid}: {len(nuevos)} de {len(casos)} caso(s) saltado(s) por "
                     f"{get_usuario()}."
                     + (" APROBADO MANUAL, falta corregirlos en la planilla final."
                        if _diagnostico_p4.aprobado_igual(reg) else ""))
            self._actualizar_verificaciones()

        fb = tk.Frame(win)
        fb.pack(fill="x", padx=12, pady=10)
        tk.Button(fb, text="Guardar", bg="#2d7a2d", fg="white", width=12,
                  command=guardar).pack(side="left")
        tk.Button(fb, text="Marcar todos",
                  command=lambda: [v.set(True) for _, v in marcas]).pack(side="left", padx=8)
        tk.Button(fb, text="Cerrar", command=win.destroy).pack(side="left")

    def _preguntar_embalses(self, pendientes):
        """Ventana para decidir, central por central, si una "-numero" que no
        esta en la lista es un embalse nuevo (se agrega) o no (no se vuelve a
        avisar). Lo que se deja en "Después" se vuelve a preguntar la proxima
        vez. pendientes: [(nombre, vid, desc)]."""
        win = tk.Toplevel(self.root)
        win.title("¿Centrales de embalse nuevas?")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        tk.Label(win, text="Estas centrales terminan en «-número» y no están en la "
                           "lista de embalses.\n¿Son unidades de embalse?",
                 font=("Segoe UI", 9, "bold"), justify="left").pack(anchor="w",
                                                                    padx=12, pady=(10, 6))
        fr = tk.Frame(win)
        fr.pack(fill="x", padx=12)
        decis = []
        for i, (nom, vid, desc) in enumerate(pendientes):
            var = tk.StringVar(value="despues")
            decis.append((nom, var))
            tk.Label(fr, text=nom, font=("Segoe UI", 9, "bold"), anchor="w").grid(
                row=i, column=0, sticky="w", padx=(0, 10), pady=1)
            for j, (val, txt) in enumerate((("si", "Sí, agregar"),
                                            ("no", "No, no avisar más"),
                                            ("despues", "Después"))):
                tk.Radiobutton(fr, text=txt, variable=var, value=val,
                               font=("Segoe UI", 8)).grid(row=i, column=1 + j, sticky="w")
            tk.Label(fr, text=f"{vid} · {desc.split(':')[0]}", font=("Segoe UI", 7),
                     fg="#666666",
                     anchor="w").grid(row=i, column=4, sticky="w", padx=(8, 0))

        def guardar():
            si = [n for n, v in decis if v.get() == "si"]
            no = [n for n, v in decis if v.get() == "no"]
            if (si or no) and not _embalses.guardar(si, no):
                messagebox.showerror("No se pudo guardar",
                                     f"No se pudo escribir {_embalses.RUTA}.", parent=win)
                return
            for n in si:
                if clave_central(n) not in {clave_central(x) for x in CENTRALES_EMBALSE}:
                    CENTRALES_EMBALSE.append(n)
                CENTRALES_IGNORADAS.discard(clave_central(n))
            for n in no:
                CENTRALES_IGNORADAS.add(clave_central(n))
            win.destroy()
            if si:
                self.log(f"Embalses agregados: {', '.join(si)}")
            if no:
                self.log(f"No son embalses (no se vuelve a avisar): {', '.join(no)}")
            if si or no:
                messagebox.showinfo(
                    "Guardado",
                    ("Agregadas a los embalses: " + ", ".join(si) + ".\n"
                     "Corre «Actualizar data» de la planilla 5 (SC y CO) para "
                     "traerlas.\n\n" if si else "")
                    + "Vuelve a verificar para que el resultado se actualice.")

        fb = tk.Frame(win)
        fb.pack(fill="x", padx=12, pady=10)
        tk.Button(fb, text="Guardar", bg="#2d7a2d", fg="white", width=12,
                  command=guardar).pack(side="left")
        tk.Button(fb, text="Cerrar", command=win.destroy).pack(side="left", padx=8)

    def _comprobar(self, c, valores, L):
        return _verificaciones.comprobar(self, c, valores, L)

    def _bombear_cola(self):
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self.log(dato)
                elif tipo == "prog":
                    pass        # sin barra de progreso: solo corre el tiempo
                elif tipo == "ver_guardar":
                    vid, reg = dato
                    for r in reg.get("comprobaciones", []):
                        for nom in r.get("sufijo_nombres", []):
                            self.sufijo_pendientes.setdefault(
                                clave_central(nom), (nom, vid, r.get("desc", "")))
                    if not ESTADO.set(vid, reg):
                        self.log(f"  ! No se pudo guardar el estado de {vid} en "
                                 f"{DIR_SALIDAS}. Revisa permisos de escritura.")
                elif tipo == "ver_fallo":
                    w = self.filas.get(VERIFICADORES[dato]["archivo"])
                    if w and "lbl_ver" in w:
                        w["lbl_ver"].config(text="NO SE PUDO VERIFICAR", fg=C_FALTA,
                                            bg=C_NEUTRO)
                elif tipo == "fin":
                    self.trabajando = False
                    self.timer["on"] = False
                    self._bloquear(False)
                    self._actualizar_verificaciones()
                    if dato:
                        self.txt_log.yview(dato)    # que quede a la vista lo que falló
                    self.var_estado.set(f"Verificación terminada {datetime.now():%H:%M:%S}")
                    if self.sufijo_pendientes:
                        pendientes = list(self.sufijo_pendientes.values())
                        self.sufijo_pendientes = {}
                        self.root.after(100, lambda p=pendientes: self._preguntar_embalses(p))
        except queue.Empty:
            pass
        self.root.after(250, self._bombear_cola)


def main():
    aplicar_valores_cfg()          # sobrescribe VALORES con lo guardado en config.json
    agregadas = _embalses.ampliar(CENTRALES_EMBALSE)
    CENTRALES_IGNORADAS.update(_embalses.claves_ignoradas())
    root = tk.Tk()
    app = Revisor(root)
    if agregadas:
        app.log(f"Embalses agregados desde el Revisor: {', '.join(agregadas)}")
    legado = _sal.carpetas_legado(DIR_SALIDAS)
    if legado:
        nombres = ", ".join(p.name for p in legado)
        app.log(f"OJO: hay {len(legado)} carpeta(s) con el formato viejo en "
                f"00_Salidas ({nombres}).")
        app.log("     La estructura nueva es 00_Salidas/AAAA/MM Mes "
                "(ej: 2024/07 Julio).")
        app.log("     Mové el contenido a mano; desde acá no se lee ni se escribe "
                "en ellas.")
    faltan = [k for k, v in VALORES.items()
              if (v["tipo"] == "excel" and not (v.get("hoja") and v.get("celda")))
              or (v["tipo"] == "excel_col" and not (v.get("hoja") and v.get("columna")))
              or (v["tipo"] == "excel_etiqueta" and not (v.get("hoja")
                  and v.get("texto_fila") and v.get("columna_valor")))]
    if faltan:
        app.log("Pendientes de configurar: " + ", ".join(faltan))
    root.mainloop()


if __name__ == "__main__":
    main()
