# -*- coding: utf-8 -*-
"""
Revisor de entregables - CASO RELIQUIDACION
===========================================
Ventana que replica la estructura de carpetas de "02 CASO RELIQUIDACION" y permite:

  * ACTUALIZAR  -> ubica todos los archivos, compara copias contra su maestro por
                   fecha y hora de modificacion (pinta AMARILLO las copias
                   desactualizadas, ROJO lo que falta) y revisa la vigencia de
                   las verificaciones de valores.
  * VERIFICAR   -> boton por archivo que compara sumas de sobrecostos entre
                   archivos (.xlsm / .mdb) y deja registrada la verificacion
                   con su fecha y las fechas de modificacion de sus dependencias.

Requisitos:  pip install xlwings openpyxl pyodbc
Para .mdb se necesita el "Microsoft Access Driver (*.mdb, *.accdb)" con la misma
arquitectura (32/64 bits) que el Python que ejecuta el script.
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
# en __Horario__/. Va PRIMERO en sys.path: las dos versiones tienen un paquete
# "revisor", y en un PC actualizado puede quedar ademas el viejo al lado.
DIR_VERSION = Path(__file__).resolve().parent / "__Horario__"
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

# Diferencia maxima aceptada en UNA fila al recalcular el sobrecosto desde sus
# componentes. No es lo mismo que TOLERANCIA: aca se comparan dos formas de
# calcular el MISMO numero, asi que la unica diferencia legitima es el redondeo
# con que quedo guardada la columna del resultado. Si algun mes sale ruidoso,
# este es el numero a subir.
TOL_SOBRECOSTO_FILA = 1.0

# Diferencia maxima aceptada al comparar el pago por empresa y concepto entre la
# planilla 1 y la 9 (o la 4). Son dos calculos PARALELOS del mismo numero, asi que
# la diferencia legitima es solo arrastre de redondeo. En 2409 la peor fue de 58
# pesos sobre 664 pares.
TOL_PAGO_EMPRESA = 150.0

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
#  (columna U de Calculo_SobrecostosSSCC / columna D de Calculo_CO).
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
# TOL_MTIME (2 s, tolerancia al comparar fechas de modificacion) vive en
# revisor/archivos.py, que es quien lo usa, y se importa mas abajo. NO
# redefinirlo aca: el import lo pisaria y el cambio no haria nada.

VALORES = {
    # --- totales que son una COLUMNA completa bajo un encabezado -----------
    #   columna      : letra de la columna de montos
    #   fila_inicio  : primera fila CON DATOS (la del encabezado + 1)
    #   columna_filtro / valores_filtro : para sumar solo ciertos tipos
    "TOTAL_SSCC": {
        "tipo": "excel_col", "archivo": "a_calc_sscc_01",
        "hoja": "SOBRECOSTOS TOTAL", "columna": "F", "fila_inicio": 5,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Total sobrecosto SSCC (Calculo_SobrecostosSSCC, 01 Sobrecostos)",
    },
    "TOTAL_CO": {
        "tipo": "excel_col", "archivo": "a_calc_co",
        "hoja": "CO TOTAL", "columna": "F", "fila_inicio": 5,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Total costo de oportunidad (Calculo_CO)",
    },
    "TOTAL_CCA": {
        "tipo": "excel_col", "archivo": "a_cons_cca",
        "hoja": "CCA", "columna": "BC", "fila_inicio": 3,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Total costo combustible adicional (Consolidado_CCA)",
    },
    "TOTAL_SCMT": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "AE", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCMT"],
        "etiqueta": "Total sobrecosto SCMT (02 Consolidado_Tabulado)",
    },
    "TOTAL_SCPC": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "AE", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCPC"],
        "etiqueta": "Total sobrecosto SCPC (02 Consolidado_Tabulado)",
    },
    "TOTAL_SCAGC": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "AE", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCAGC"],
        "etiqueta": "Total sobrecosto SCAGC (02 Consolidado_Tabulado)",
    },
    "TOTAL_CONSOLIDADO": {
        "tipo": "excel_col", "archivo": "a_consolidado",
        "hoja": "Sobrecostos", "columna": "E", "fila_inicio": 2,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Total sobrecostos (Consolidado_AAMM)",
    },

    # --- Columnas de control del Consolidado_AAMM contra su origen ------------
    # El Consolidado se arma pegando del 02 Consolidado_Tabulado:
    #     origen A:G + I:J + H   ->   destino A:J
    # o sea que las columnas quedan asi:
    #     origen G (Generacion) -> destino G
    #     origen I (CV)         -> destino H
    #     origen J (CMg)        -> destino I     <- ojo, CV y CMg quedan corridas
    # Comparar las tres sumas caza que el pegado se haya corrido de columna, que
    # es lo que el total de la E sola no detecta.
    #
    # El lado del ORIGEN se filtra por SCMT + SCPC (columna AB), porque el
    # Consolidado solo lleva esos dos tipos. El lado del DESTINO no se filtra: no
    # tiene columna de tipo, justamente porque la AB del origen no se copia.
    #
    # Sumar el CMg es raro (es un precio, no un monto) pero como suma de control
    # sirve igual: si las dos sumas coinciden, la columna es la misma.
    "TAB_GENERACION": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "G", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCMT", "SCPC"],
        "etiqueta": "Generación, col. G del 02 Consolidado_Tabulado (SCMT+SCPC)",
    },
    "TAB_CV": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "I", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCMT", "SCPC"],
        "etiqueta": "CV, col. I del 02 Consolidado_Tabulado (SCMT+SCPC)",
    },
    "TAB_CMG": {
        "tipo": "excel_col", "archivo": "a_cons_tab",
        "hoja": "Sobrecostos", "columna": "J", "fila_inicio": 3,
        "columna_filtro": "AB", "valores_filtro": ["SCMT", "SCPC"],
        "etiqueta": "CMg, col. J del 02 Consolidado_Tabulado (SCMT+SCPC)",
    },
    "CONS_GENERACION": {
        "tipo": "excel_col", "archivo": "a_consolidado",
        "hoja": "Sobrecostos", "columna": "G", "fila_inicio": 2,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "Generación, col. G del Consolidado_AAMM",
    },
    "CONS_CV": {
        "tipo": "excel_col", "archivo": "a_consolidado",
        "hoja": "Sobrecostos", "columna": "H", "fila_inicio": 2,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "CV, col. H del Consolidado_AAMM",
    },
    "CONS_CMG": {
        "tipo": "excel_col", "archivo": "a_consolidado",
        "hoja": "Sobrecostos", "columna": "I", "fila_inicio": 2,
        "columna_filtro": "", "valores_filtro": [],
        "etiqueta": "CMg, col. I del Consolidado_AAMM",
    },

    # --- celdas puntuales --------------------------------------------------
    "PAGO_L5": {
        "tipo": "excel", "archivo": "a_pago", "hoja": "VERIFICADORES", "celda": "L5",
        "etiqueta": "Pago_Sobrecostos  VERIFICADORES!L5",
    },
    "PAGO_M5": {
        "tipo": "excel", "archivo": "a_pago", "hoja": "VERIFICADORES", "celda": "M5",
        "etiqueta": "Pago_Sobrecostos  VERIFICADORES!M5",
    },
    "SSCC_EE6": {
        "tipo": "excel", "archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS", "celda": "EE6",
        "etiqueta": "Calculo_SobrecostosSSCC  SOBRECOSTOS!EE6",
    },
    "SSCC_H1": {
        "tipo": "excel", "archivo": "a_calc_sscc_01",
        "hoja": "SOBRECOSTOS TOTAL", "celda": "H1",
        "etiqueta": "Calculo_SobrecostosSSCC  'SOBRECOSTOS TOTAL'!H1",
    },

    # 3_REMUNERACION_SUBASTAS_E_ID  (maestro en 04 Planilla 9)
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

    # 9_Pagos_Retiros y 4_REMUNERACION_SC_CO_CCA  (en 00 Entregables)
    # La tabla de la planilla 9 cambia de largo, asi que el total NO se busca en
    # una celda fija sino en la fila rotulada "Total general".
    "P9_TOTAL_B": {"tipo": "excel_etiqueta", "archivo": "a_9_pagos",
                   "hoja": "VERIFICADORES", "fila_inicio": 1,
                   "columna_etiqueta": "A", "texto_fila": "Total general",
                   "columna_valor": "B",
                   "etiqueta": "Planilla 9  total general (rótulo en A, valor en B)"},
    "P9_TOTAL_E": {"tipo": "excel_etiqueta", "archivo": "a_9_pagos",
                   "hoja": "VERIFICADORES", "fila_inicio": 1,
                   "columna_etiqueta": "D", "texto_fila": "Total general",
                   "columna_valor": "E",
                   "etiqueta": "Planilla 9  total general (rótulo en D, valor en E)"},
    "P4_K6": {"tipo": "excel", "archivo": "a_4_rem", "hoja": "VERIFICADORES",
              "celda": "K6", "etiqueta": "Planilla 4  VERIFICADORES!K6"},
    "P4_L6": {"tipo": "excel", "archivo": "a_4_rem", "hoja": "VERIFICADORES",
              "celda": "L6", "etiqueta": "Planilla 4  VERIFICADORES!L6"},

    # 1_CUADROS_PAGO_SSCC, hoja RESUMEN
    "P1_C10": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C10",
               "etiqueta": "1_CUADROS_PAGO  C10"},
    "P1_C11": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C11",
               "etiqueta": "1_CUADROS_PAGO  C11"},
    "P1_C12": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C12",
               "etiqueta": "1_CUADROS_PAGO  C12"},
    "P1_C13": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C13",
               "etiqueta": "1_CUADROS_PAGO  C13"},
    "P1_C14": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C14",
               "etiqueta": "1_CUADROS_PAGO  C14"},
    "P1_C15": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN", "celda": "C15",
               "etiqueta": "1_CUADROS_PAGO  C15"},
    "P1_C17_C25": {"tipo": "excel", "archivo": "a_1_cuadros", "hoja": "RESUMEN",
                   "celda": "C17:C25", "etiqueta": "1_CUADROS_PAGO  suma C17:C25"},

    # --- totales desde bases Access ----------------------------------------
    # columna_tipo: si se indica, el log muestra el desglose por tipo (informativo)
    "MDB_SSCC_TOTAL": {
        "tipo": "mdb", "archivo": "a_mdb_sscc",
        "tabla": "Sobrecostos", "columna": "Sobrecosto", "where": "",
        "columna_tipo": "Tipo_sobrecosto",
        "etiqueta": "Suma sobrecostos (03b ENTRADA_SOB_SSCC.mdb)",
    },
    "MDB_SOB_TOTAL": {
        "tipo": "mdb", "archivo": "a_mdb_sob",
        "tabla": "Sobrecostos", "columna": "Sobrecosto", "where": "",
        "columna_tipo": "Tipo_sobrecosto",
        "etiqueta": "Suma sobrecostos (03b ENTRADA_SOB.mdb)",
    },
    "MDB_OCUPAR_TOTAL": {
        "tipo": "mdb", "archivo": "a_ocupar",
        "tabla": "Sobrecostos", "columna": "Sobrecosto", "where": "",
        "columna_tipo": "Tipo_sobrecosto",
        "etiqueta": "Suma sobrecostos (Ocupar_este_para_Reliquidacion.mdb)",
    },
}


# =============================================================================
#  Verificadores
#  Cada uno se dibuja como boton al lado de su archivo y corre una lista de
#  comprobaciones. Tipos de comprobacion:
#
#   igualdad  izq / der : listas de claves de VALORES; se suma cada lado y se
#                         comparan con TOLERANCIA. Una clave con '-' delante
#                         entra con signo cambiado: der=["-P4_L6"] es K6 = -L6
#                         "absoluto": True compara sin importar el signo. Usarlo
#                         solo donde el signo sea una convencion del archivo, NO
#                         donde el signo sea justamente lo que se verifica.
#   cero      claves    : todas deben valer 0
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
#   Cualquier comprobacion acepta "activa": False para apagarla sin borrarla.
#
#   depende       : archivos cuya fecha de modificacion invalida la verificacion
#   verif_previas : verificadores que deberian estar OK antes de este
# =============================================================================

VERIFICADORES = {
    "V8": {
        # La hoja SOBRECOSTOS de este archivo se llena DESDE el 02 Consolidado_
        # Tabulado ("Traer Consolidado" de Actualiza_datos.py), asi que V17 va
        # primero: si el tabulado tiene el sobrecosto mal calculado, todo lo que
        # sale de aca hereda el error y las comparaciones de totales cuadran igual.
        # Por esta arista V17 entra en la cadena del cuadro cero:
        #     V16 -> V15 -> V14 -> V4 -> V8 -> V17
        "archivo": "a_calc_sscc_01",
        "titulo": "Calculo_SobrecostosSSCC (maestro): SOBRECOSTOS!EE6 = SCAGC, 'SOBRECOSTOS TOTAL'!H1 = 0 y marcas",
        "depende": ["a_cons_tab"],
        "verif_previas": ["V17"],
        "comprobaciones": [
            {"tipo": "igualdad",
             "desc": "SOBRECOSTOS!EE6 = total SCAGC del 02 Consolidado_Tabulado",
             "izq": ["SSCC_EE6"], "der": ["TOTAL_SCAGC"]},
            {"tipo": "cero", "desc": "'SOBRECOSTOS TOTAL'!H1 = 0",
             "claves": ["SSCC_H1"]},
            {"tipo": "marcas", "activa": True,
             "desc": "sin #N/D ni textos REVISAR en las columnas de control",
             "archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS", "fila_inicio": 7,
             "reglas": [
                 {"rangos": ["CF:CI"], "errores": True, "textos": ["REVISAR"]},
                 {"rangos": ["CD", "CE", "CS"], "errores": False, "textos": ["REVISAR"]},
             ]},
        ],
    },
    "V9": {
        "archivo": "a_3_p9",
        "titulo": "Planilla 3 (maestro): RESUMEN, RESUMEN_DESGLOSADO y la prorrata",
        "depende": ["a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "RESUMEN  D7 = E7",
             "izq": ["P3_RES_D7"], "der": ["P3_RES_E7"]},
            {"tipo": "igualdad", "desc": "RESUMEN  L7 = M7",
             "izq": ["P3_RES_L7"], "der": ["P3_RES_M7"]},
            {"tipo": "igualdad", "desc": "RESUMEN  U7 = V7",
             "izq": ["P3_RES_U7"], "der": ["P3_RES_V7"]},
            {"tipo": "igualdad", "desc": "RESUMEN  U7 = D7 + L7",
             "izq": ["P3_RES_U7"], "der": ["P3_RES_D7", "P3_RES_L7"]},
            {"tipo": "igualdad", "desc": "RESUMEN  V7 = E7 + M7",
             "izq": ["P3_RES_V7"], "der": ["P3_RES_E7", "P3_RES_M7"]},
            {"tipo": "cero", "desc": "RESUMEN  F7 = N7 = W7 = 0",
             "claves": ["P3_RES_F7", "P3_RES_N7", "P3_RES_W7"]},
            {"tipo": "igualdad", "desc": "RESUMEN_DESGLOSADO  D7 = E7",
             "izq": ["P3_DES_D7"], "der": ["P3_DES_E7"]},
            {"tipo": "igualdad", "desc": "RESUMEN_DESGLOSADO  K7 = L7",
             "izq": ["P3_DES_K7"], "der": ["P3_DES_L7"]},
            {"tipo": "cero", "desc": "RESUMEN_DESGLOSADO  F7 = M7 = 0",
             "claves": ["P3_DES_F7", "P3_DES_M7"]},
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata de PRORRATA_RETIROS es la de este mes",
             "archivo": "a_3_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "PRORRATA_HORARIA_TABULAR", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    "V10": {
        "archivo": "a_5_p9",
        "titulo": 'Planilla 5 (maestro): RESUMEN, la hoja "SC y CO" y la prorrata',
        "depende": ["a_calc_sscc_01", "a_calc_co", "a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "RESUMEN  D7 = E7",
             "izq": ["P5_D7"], "der": ["P5_E7"]},
            {"tipo": "cero", "desc": "RESUMEN  F7 = 0", "claves": ["P5_F7"]},

            # --- la hoja "SC y CO" -------------------------------------------
            # Cada fila de prorrata reparte el 100% entre los suministradores, asi
            # que tiene que sumar 1 (o 100). Es la comprobacion que caza una
            # prorrata pegada a medias o corrida de columna.
            # Lo unico que dice si los datos son los de ESTE mes: se compara cada
            # bloque contra su origen, por separado, para poder decir cual traer.
            {"tipo": "bloque_contra_origen",
             "desc": "SC: filas y monto de la planilla 5 = origen (embalses)",
             "destino": {"archivo": "a_5_p9", "hoja": "SC y CO", "fila_inicio": 9,
                         "col_tipo": "D", "tipo": "SCCF", "col_monto": "G",
                         "col_central": "E"},
             "origen": {"archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS",
                        "fila_inicio": 7, "col_central": "U", "col_monto": "W"}},
            {"tipo": "bloque_contra_origen",
             "desc": "CO: filas y monto de la planilla 5 = origen (embalses)",
             "destino": {"archivo": "a_5_p9", "hoja": "SC y CO", "fila_inicio": 9,
                         "col_tipo": "D", "tipo": "CO", "col_monto": "G",
                         "col_central": "E"},
             "origen": {"archivo": "a_calc_co", "hoja": "PRORRATA CO",
                        "fila_inicio": 7, "col_central": "D", "col_monto": "G"}},

            {"tipo": "suma_fila",
             "desc": 'SC y CO: cada fila de I:X suma el 100%',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             "rango": "I:X", "fila_inicio": 9, "col_referencia": "E",
             "col_tipo": "D"},

            # Solo pueden estar los embalses de la lista.
            {"tipo": "centrales_en_lista",
             "desc": 'SC y CO: en E9:E solo hay centrales de embalse',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             "columna": "E", "fila_inicio": 9, "exigir": True},

            # Las formulas de Y:AF tienen que cubrir exactamente las filas que hay.
            {"tipo": "formulas_cubren",
             "desc": 'SC y CO: las fórmulas de Y:AB y AD:AF cubren todas las filas',
             "archivo": "a_5_p9", "hoja": "SC y CO",
             # La AC queda AFUERA: no lleva formula.
             "cols": ["Y:AB", "AD:AF"], "fila_inicio": 9,
             "referencia": {"archivo": "a_5_p9", "hoja": "SC y CO",
                            "col": "E", "fila_inicio": 9}},

            # En el ORIGEN: si aparece una central "-numero" que no esta en la
            # lista, puede ser una unidad de embalse nueva y estaria quedando fuera.
            {"tipo": "centrales_en_lista",
             "desc": "origen SC: no quedó fuera ninguna central «-número»",
             "archivo": "a_calc_sscc_01", "hoja": "SOBRECOSTOS",
             "columna": "U", "fila_inicio": 7, "avisar_sufijo": True},
            {"tipo": "centrales_en_lista",
             "desc": "origen CO: no quedó fuera ninguna central «-número»",
             "archivo": "a_calc_co", "hoja": "PRORRATA CO",
             "columna": "D", "fila_inicio": 7, "avisar_sufijo": True},
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata de PRORRATA_RETIROS es la de este mes",
             "archivo": "a_5_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "PRORRATA_HORARIA_TABULAR", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    "V11": {
        "archivo": "a_6_p9",
        "titulo": "Planilla 6 (maestro): RESUMEN y la prorrata",
        "depende": ["a_prorrata"],
        "verif_previas": [],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "RESUMEN  E7 = F7",
             "izq": ["P6_E7"], "der": ["P6_F7"]},
            {"tipo": "igualdad", "desc": "RESUMEN  L7 = M7",
             "izq": ["P6_L7"], "der": ["P6_M7"]},
            {"tipo": "cero", "desc": "RESUMEN  G7 = N7 = 0",
             "claves": ["P6_G7", "P6_N7"]},
            # La prorrata pegada en esta planilla tiene que ser la del
            # Prorrata_Retiros de ESTE mes. Es facil olvidarse de actualizarla y
            # nada mas la delata: los totales del RESUMEN cuadran igual.
            {"tipo": "prorrata_al_dia",
             "desc": "la prorrata de PRORRATA_RETIROS es la de este mes",
             "archivo": "a_6_p9", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B",
             "origen": {"archivo": "a_prorrata",
                        "hoja": "PRORRATA_HORARIA_TABULAR", "fila_inicio": 2,
                        "col_hora": "A", "col_suministrador": "B",
                        "col_valor": "C"},
             "tolerancia": TOL_PRORRATA_SUMA},

        ],
    },
    "V4": {
        "archivo": "a_mdb_sscc",
        "titulo": "03b ENTRADA_SOB_SSCC vs Calculo SSCC + Calculo CO + Consolidado CCA",
        "depende": ["a_calc_sscc_01", "a_calc_co", "a_cons_cca"],
        "verif_previas": ["V8"],
        "comprobaciones": [
            {"tipo": "igualdad",
             "desc": "suma del .mdb = SSCC + CO + CCA",
             "izq": ["MDB_SSCC_TOTAL"],
             "der": ["TOTAL_SSCC", "TOTAL_CO", "TOTAL_CCA"]},
        ],
    },
    "V5": {
        "archivo": "a_mdb_sob",
        "titulo": "03b ENTRADA_SOB vs SCMT + SCPC (02 Consolidado_Tabulado)",
        "depende": ["a_cons_tab"],
        # La suma con la que se compara sale del tabulado: si el tabulado esta mal
        # cuadra igual, y las dos puntas quedan mal.
        "verif_previas": ["V17"],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "suma del .mdb = SCMT + SCPC",
             "izq": ["MDB_SOB_TOTAL"], "der": ["TOTAL_SCMT", "TOTAL_SCPC"]},
        ],
    },
    "V6": {
        "archivo": "a_consolidado",
        "titulo": "Consolidado_AAMM vs SCMT + SCPC (02 Consolidado_Tabulado)",
        "depende": ["a_cons_tab"],
        # Idem V5: las cuatro comprobaciones comparan contra el tabulado.
        "verif_previas": ["V17"],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "total del Consolidado = SCMT + SCPC",
             "izq": ["TOTAL_CONSOLIDADO"], "der": ["TOTAL_SCMT", "TOTAL_SCPC"]},
            # Las tres columnas de control. Van con el corrimiento del pegado:
            # G->G, I->H, J->I.
            {"tipo": "igualdad",
             "desc": "Generación: col. G del Consolidado = col. G del tabulado",
             "izq": ["CONS_GENERACION"], "der": ["TAB_GENERACION"]},
            {"tipo": "igualdad",
             "desc": "CV: col. H del Consolidado = col. I del tabulado",
             "izq": ["CONS_CV"], "der": ["TAB_CV"]},
            {"tipo": "igualdad",
             "desc": "CMg: col. I del Consolidado = col. J del tabulado",
             "izq": ["CONS_CMG"], "der": ["TAB_CMG"]},
        ],
    },
    "V7": {
        "archivo": "a_pago",
        "titulo": "Pago_Sobrecostos: VERIFICADORES!L5 vs 03b ENTRADA_SOB.mdb y M5 = 0",
        "depende": ["a_mdb_sob"],
        "verif_previas": ["V5"],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "VERIFICADORES!L5 = suma del ENTRADA_SOB.mdb",
             "izq": ["PAGO_L5"], "der": ["MDB_SOB_TOTAL"]},
            {"tipo": "cero", "desc": "VERIFICADORES!M5 = 0", "claves": ["PAGO_M5"]},
        ],
    },
    "V12": {
        "archivo": "a_ocupar",
        "titulo": "Ocupar_este_para_Reliquidacion vs Subastas + CRA + REA + CO-ERNC",
        "depende": ["a_3_p9", "a_5_p9", "a_6_p9"],
        "verif_previas": ["V9", "V10", "V11"],
        "comprobaciones": [
            {"tipo": "igualdad",
             "desc": "suma del .mdb = U7 (Subastas) + D7 (CRA) + E7 (REA) + L7 (CO-ERNC)",
             "izq": ["MDB_OCUPAR_TOTAL"],
             "der": ["P3_RES_U7", "P5_D7", "P6_E7", "P6_L7"]},

            # Toda central con plata tiene que tener dueño. Una central SIN dueño
            # no es error por si misma (en CONSUMOS_PROPIOS las hay a proposito);
            # lo que no puede pasar es que tenga monto y no se sepa a quien
            # pagarle o cobrarle.
            {"tipo": "centrales_sin_dueno",
             "desc": "toda central con monto tiene dueño en Central_Empresa",
             "archivo": "a_ocupar",
             "tabla_montos": "Sobrecostos", "tabla_duenos": "Central_Empresa"},
        ],
    },
    "V13": {
        "archivo": "a_9_pagos",
        "titulo": "Planilla 9: total general (A/B) = total general (D/E) = suma de Ocupar_este.mdb",
        "depende": ["a_ocupar"],
        "verif_previas": ["V12"],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "total general de A/B = total general de D/E",
             "izq": ["P9_TOTAL_B"], "der": ["P9_TOTAL_E"]},
            {"tipo": "igualdad", "desc": "total general = suma del Ocupar_este.mdb",
             "izq": ["P9_TOTAL_B"], "der": ["MDB_OCUPAR_TOTAL"]},
        ],
    },
    "V14": {
        "archivo": "a_4_rem",
        "titulo": "Planilla 4: K6 = -L6 y L6 = suma de 03b ENTRADA_SOB_SSCC.mdb",
        "depende": ["a_mdb_sscc"],
        "verif_previas": ["V4"],
        "comprobaciones": [
            {"tipo": "igualdad", "desc": "K6 = -L6",
             "izq": ["P4_K6"], "der": ["-P4_L6"]},
            # La planilla 4 guarda un lado en negativo y el .mdb en positivo,
            # asi que aca el signo es convencion del archivo: se compara en
            # valor absoluto. En la comprobacion de arriba NO, porque ahi el
            # signo opuesto es justamente lo que se verifica.
            {"tipo": "igualdad", "desc": "L6 = suma del ENTRADA_SOB_SSCC.mdb",
             "absoluto": True,
             "izq": ["P4_L6"], "der": ["MDB_SSCC_TOTAL"]},

        ],
    },
    "V15": {
        "archivo": "a_1_cuadros",
        "titulo": "1_CUADROS_PAGO: totales y pago por empresa contra planillas 4 y 9",
        "depende": ["a_4_rem", "a_9_pagos"],
        "verif_previas": ["V14", "V13"],
        "comprobaciones": [
            {"tipo": "igualdad", "absoluto": True,
             "desc": "C10 + C11 + C13 = planilla 4 (L6)",
             "izq": ["P1_C10", "P1_C11", "P1_C13"], "der": ["P4_L6"]},
            {"tipo": "igualdad", "absoluto": True,
             "desc": "C12 + C14 + C15 + suma(C17:C25) = total general de planilla 9",
             "izq": ["P1_C12", "P1_C14", "P1_C15", "P1_C17_C25"], "der": ["P9_TOTAL_B"]},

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
            # V15 depende de a_4_rem y a_9_pagos, y arrastra V13 y V14 como
            # previas.
            {"tipo": "pago_por_empresa",
             "desc": "pago por empresa y concepto: planilla 9 = planilla 1",
             "detalle": {"archivo": "a_9_pagos", "hoja": "PAGO_RETIRO",
                         "fila_inicio": 2, "nombre": "P9",
                         "col_concepto": "A", "col_empresa": "G",
                         "col_monto": "H"},
             "resumen": {"archivo": "a_1_cuadros",
                         "hoja": "01.SSCC_Recurso_Técnico",
                         "fila_inicio": 9, "nombre": "P1",
                         "col_concepto": "B", "col_empresa": "C",
                         # La E es PAGA. La D (RECIBE) no corresponde: verificado
                         # en 2409, contra PAGA cuadran los 664 pares y contra
                         # RECIBE solo 41.
                         "col_monto": "E"},
             "tolerancia": TOL_PAGO_EMPRESA},
            {"tipo": "pago_por_empresa",
             "desc": "pago por empresa y concepto: planilla 4 = planilla 1",
             "detalle": {"archivo": "a_4_rem", "hoja": "PAGO_RETIRO",
                         "fila_inicio": 2, "nombre": "P4",
                         "col_concepto": "A", "col_empresa": "G",
                         "col_monto": "H"},
             "resumen": {"archivo": "a_1_cuadros",
                         "hoja": "01.SSCC_Recurso_Técnico",
                         "fila_inicio": 9, "nombre": "P1",
                         "col_concepto": "B", "col_empresa": "C",
                         "col_monto": "E"},
             "tolerancia": TOL_PAGO_EMPRESA},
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

    # -------------------------------------------------------------------------
    # V17 - EL CONSOLIDADO TABULADO, que es el origen de casi todo lo demas.
    #
    # El sobrecosto llega ya calculado en la columna E, pero tambien llegan sus
    # componentes por separado. Recalcularlo es la unica verificacion de la cadena
    # que NO depende de que el archivo se copie bien: comprueba que el numero sea
    # correcto, no que coincida con otra copia de si mismo.
    #
    # Todas las columnas tienen el encabezado en la fila 2, asi que los datos
    # arrancan en la 3.
    # -------------------------------------------------------------------------
    "V17": {
        "archivo": "a_cons_tab",
        "titulo": "02 Consolidado_Tabulado: el sobrecosto recalculado desde sus componentes",
        "depende": [],
        "verif_previas": [],
        "comprobaciones": [
            {"tipo": "sobrecosto_por_fila",
             "desc": "(CV − CMg) × Generación × USD = Sobrecosto (col. E)",
             "archivo": "a_cons_tab", "hoja": "Sobrecostos", "fila_inicio": 3,
             "columnas": {"cv": "I", "cmg": "J", "gen": "G", "usd": "W",
                          "resultado": "E"},
             "tolerancia_fila": TOL_SOBRECOSTO_FILA},
        ],
    },
}

# =============================================================================
#  Definicion del arbol de carpetas / archivos
#  tipo: "carpeta" | "archivo" | "diarios"
#  espejo: id del archivo maestro con el que se compara la fecha de modificacion
# =============================================================================

XL = (".xlsm", ".xlsx", ".xlsb")
DB = (".mdb", ".accdb")

# La carpeta de detalles se llama distinto segun el modulo ("Detalles diarios"
# en Sobrecostos, "Detalle diario" en CO y CCA). Se prueban todas las variantes.
DD = ("Detalles diarios", "Detalle diario", "Detalle diarios", "Detalles diario")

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
    dict(id="d_ent_sob", tipo="diarios", pref="│   │   ├── ", texto="Detalles diarios/  (Detalle Sobrecostos AAAAMMDD)",
         carpeta=["00 Entregables", "01 Sobrecostos", DD],
         patron=r"^detalle sobrecostos (\d{8})", ext=XL, espejo="d_sob"),
    dict(id="a_calc_sscc_ent", tipo="archivo", pref="│   │   └── ", texto="Cálculo_SobrecostosSSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables", "01 Sobrecostos"],
         patron=r"^calculo_sobrecostossscc_", ext=XL, espejo="a_calc_sscc_01"),

    dict(id="c_ent_co", tipo="carpeta", pref="│   ├── ", texto="02 Costo de Oportunidad/"),
    dict(id="d_ent_co", tipo="diarios", pref="│   │   ├── ", texto="Detalle diario/  (Detalle Costo de Oportunidad AAAAMMDD)",
         carpeta=["00 Entregables", "02 Costo de Oportunidad", DD],
         patron=r"^detalle costo de oportunidad (\d{8})", ext=XL, espejo=None),
    dict(id="a_calc_co", tipo="archivo", pref="│   │   └── ", texto="Cálculo_CO_AAMM_*.xlsm",
         carpeta=["00 Entregables", "02 Costo de Oportunidad"],
         patron=r"^calculo_co_", ext=XL, espejo=None),

    dict(id="c_ent_cca", tipo="carpeta", pref="│   ├── ", texto="03 Costo de Combustible Adicional/"),
    dict(id="d_ent_cca", tipo="diarios", pref="│   │   ├── ", texto="Detalle diario/  (Detalle CCA AAAAMMDD)",
         carpeta=["00 Entregables", "03 Costo de Combustible Adicional", DD],
         patron=r"^detalle cca (\d{8})", ext=XL, espejo=None),
    dict(id="a_cons_cca", tipo="archivo", pref="│   │   └── ", texto="Consolidado_CCA_AAMM_*.xlsm",
         carpeta=["00 Entregables", "03 Costo de Combustible Adicional"],
         patron=r"^consolidado_cca_", ext=XL, espejo=None),

    dict(id="a_0_cuadros", tipo="archivo", pref="│   ├── ", texto="0_CUADROS_RELIQUIDACIÓN SSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^0_cuadros", ext=XL, espejo=None),
    dict(id="a_1_cuadros", tipo="archivo", pref="│   ├── ", texto="1_CUADROS_PAGO_SSCC_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^1_cuadros", ext=XL, espejo=None),
    dict(id="a_3_ent", tipo="archivo", pref="│   ├── ", texto="3_REMUNERACIÓN_SUBASTAS_E_ID_AAMM_*.xlsm",
         carpeta=["00 Entregables"], patron=r"^3_remuneracion_subastas", ext=XL, espejo="a_3_p9"),
    dict(id="a_4_rem", tipo="archivo", pref="│   ├── ", texto="4_REMUNERACIÓN_SC_CO_CCA_Y_Pagos_Retiros_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^4_remuneracion_sc", ext=XL, espejo=None),
    dict(id="a_5_ent", tipo="archivo", pref="│   ├── ", texto="5_REMUNERACIÓN_CRA_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^5_remuneracion_cra", ext=XL, espejo="a_5_p9"),
    dict(id="a_6_ent", tipo="archivo", pref="│   ├── ", texto="6_REMUNERACIÓN_REA_Y_CO_ERNC_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^6_remuneracion_rea", ext=XL, espejo="a_6_p9"),
    dict(id="a_9_pagos", tipo="archivo", pref="│   └── ", texto="9_Pagos_Retiros_CRA_REA_CO_ERNC_Subastas_AAMM_*.xlsx",
         carpeta=["00 Entregables"], patron=r"^9_pagos_retiros", ext=XL, espejo=None),

    dict(id="c_sob", tipo="carpeta", pref="├── ", texto="01 Sobrecostos/          « MAESTRO »"),
    dict(id="d_sob", tipo="diarios", pref="│   ├── ", texto="Detalles diarios/  (maestro)",
         carpeta=["01 Sobrecostos", DD],
         patron=r"^detalle sobrecostos (\d{8})", ext=XL, espejo=None),
    dict(id="a_cons_tab", tipo="archivo", pref="│   │   └── ", texto="02 Consolidado_Tabulado_AAMM_*.xlsm   (en Detalles diarios)",
         carpeta=["01 Sobrecostos", DD], patron=r"^02 consolidado_tabulado", ext=XL, espejo=None),
    dict(id="a_mdb_sscc", tipo="archivo", pref="│   ├── ", texto="03b ENTRADA_SOB_SSCC_AAMM_*.mdb",
         carpeta=["01 Sobrecostos"], patron=r"^03b entrada_sob_sscc", ext=DB, espejo=None),
    dict(id="a_calc_sscc_01", tipo="archivo", pref="│   └── ", texto="Cálculo_SobrecostosSSCC_AAMM_*.xlsm  (maestro)",
         carpeta=["01 Sobrecostos"], patron=r"^calculo_sobrecostossscc_", ext=XL, espejo=None),

    dict(id="c_sobe", tipo="carpeta", pref="├── ", texto="01.a Sobrecostos de Energia/"),
    dict(id="d_sobe", tipo="diarios", pref="│   ├── ", texto="Detalles diarios/  (Detalle Sobrecostos AAAAMMDD)",
         carpeta=["01.a Sobrecostos de Energia", DD],
         patron=r"^detalle sobrecostos (\d{8})", ext=XL, espejo="d_sob"),
    dict(id="a_mdb_sob", tipo="archivo", pref="│   ├── ", texto="03b ENTRADA_SOB_AAMM_*.mdb",
         carpeta=["01.a Sobrecostos de Energia"], patron=r"^03b entrada_sob_(?!sscc)", ext=DB, espejo=None),
    dict(id="a_consolidado", tipo="archivo", pref="│   ├── ", texto="Consolidado_AAMM_*.xlsm",
         carpeta=["01.a Sobrecostos de Energia"], patron=r"^consolidado_(?!cca)", ext=XL, espejo=None),
    dict(id="a_pago", tipo="archivo", pref="│   └── ", texto="Pago_Sobrecostos_AAMM_*.xlsx",
         carpeta=["01.a Sobrecostos de Energia"], patron=r"^pago_sobrecostos", ext=XL, espejo=None),

    dict(id="c_p9", tipo="carpeta", pref="└── ", texto="04 Planilla 9/          « MAESTRO de 3_ / 5_ / 6_ »"),
    dict(id="a_3_p9", tipo="archivo", pref="    ├── ", texto="3_REMUNERACIÓN_SUBASTAS_E_ID_AAMM_*.xlsm  (maestro)",
         carpeta=["04 Planilla 9"], patron=r"^3_remuneracion_subastas", ext=XL, espejo=None),
    dict(id="a_5_p9", tipo="archivo", pref="    ├── ", texto="5_REMUNERACIÓN_CRA_AAMM_*.xlsx  (maestro)",
         carpeta=["04 Planilla 9"], patron=r"^5_remuneracion_cra", ext=XL, espejo=None),
    dict(id="a_6_p9", tipo="archivo", pref="    ├── ", texto="6_REMUNERACIÓN_REA_Y_CO_ERNC_AAMM_*.xlsx  (maestro)",
         carpeta=["04 Planilla 9"], patron=r"^6_remuneracion_rea", ext=XL, espejo=None),
    dict(id="a_ocupar", tipo="archivo", pref="    ├── ", texto="Ocupar_este_para_Reliquidacion_AAMM_*.mdb",
         carpeta=["04 Planilla 9"], patron=r"^ocupar_este", ext=DB, espejo=None),
    dict(id="a_prorrata", tipo="archivo", pref="    ├── ", texto="Prorrata_Retiros_AAMM_*.xlsx",
         carpeta=["04 Planilla 9"], patron=r"^prorrata_retiros", ext=XL, espejo=None),
    # Origen de la carga a SQL Server. No se verifica su contenido: es un parquet,
    # no un Excel. Solo se muestra el nombre y la fecha, y desde aca se lanza la
    # carga. Lo que valida la carga es el propio script, contra el servidor.
    dict(id="a_retiros_parq", tipo="archivo", pref="    └── ",
         texto="Retiros_h.parquet   (se carga a SQL Server)",
         carpeta=["04 Planilla 9"], patron=r"^retiros", ext=(".parquet",),
         espejo=None, solo_info=True,
         estado_info="origen de la carga a SQL"),
]

NODO_POR_ID = {n["id"]: n for n in NODOS}


def _base_de(base, nodo):
    """Carpeta desde la que se resuelve un nodo. Casi todos bajan desde la raiz
    del caso; los marcados con "sube" (la carpeta FD) cuelgan un nivel arriba."""
    return Path(base).parent if nodo.get("sube") else Path(base)


def _texto_carpeta(nodo):
    """Ruta del nodo en texto, para la bitacora. Cada parte puede ser una tupla
    de alternativas (por ejemplo "Detalles diarios" / "Detalle diario"), asi que
    no se puede hacer un join directo."""
    partes = []
    for p in nodo["carpeta"]:
        partes.append(p if isinstance(p, str) else " | ".join(p))
    if nodo.get("sube"):
        partes.insert(0, "..")
    return "/".join(partes)


# =============================================================================
#  Botón "Actualizar data": qué script lanza cada archivo maestro
# =============================================================================
# Solo va en los MAESTROS, que son los que el usuario edita. Las copias de
# "00 Entregables" se actualizan copiando el maestro, no corriendo un script.
#   script   : ruta relativa a la carpeta del revisor. Puede traer subcarpeta.
#   planilla : para Actualiza_datos.py, cual radio preseleccionar.
#   texto    : rotulo del boton (por omision "Actualizar data").
# El valor es una LISTA porque una fila puede tener mas de un actualizador: el
# cuadro cero tiene dos, los reemplazos y los pasos del cuadro.
ACTUALIZADORES = {
    "a_calc_sscc_01": [dict(script="actualizadores/Actualiza_datos.py", planilla="sc")],
    "a_3_p9":         [dict(script="actualizadores/Actualiza_datos.py", planilla="p3")],
    # Escribe en SQL Server, no en un Excel. Va como actualizador igual: abre su
    # ventana, recibe la ruta por el JSON y el revisor no queda dueno del proceso.
    "a_retiros_parq": [dict(script="actualizadores/Carga_Retiros.py", texto="Cargar retiros")],

    # El .mdb de la planilla 9 se arma desde las planillas 3, 5, 6 (y 11).
    "a_ocupar":       [dict(script="actualizadores/Actualiza_Access_P9.py",
                            texto="Actualizar data"),
                       # Prorratear va en los TRES .mdb: sirve cualquiera.
                       dict(script="actualizadores/Prorratear.py", texto="Prorratear")],
    "a_5_p9": [
        dict(script="actualizadores/Actualiza_datos.py", planilla="p5"),
        # La hoja "SC y CO" no la toca Actualiza_datos.py: va aparte.
        dict(script="actualizadores/Actualiza_SC_CO.py", texto='Actualizar "SC y CO"'),
    ],
    "a_6_p9":         [dict(script="actualizadores/Actualiza_datos.py", planilla="p6")],
    "a_mdb_sscc":     [dict(script="actualizadores/Actualiza_Data_Access.py"),
                       dict(script="actualizadores/Prorratear.py", texto="Prorratear")],
    # Los dos de Energia abren la MISMA ventana, con los dos casilleros en
    # blanco: desde ahi se elige actualizar el Access, el Consolidado o los dos.
    "a_mdb_sob":      [dict(script="actualizadores/Actualiza_Energia.py"),
                       dict(script="actualizadores/Prorratear.py", texto="Prorratear")],
    "a_consolidado":  [dict(script="actualizadores/Actualiza_Energia.py")],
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
    "a_cons_tab":       "consolidado_tabulado",
    "a_prorrata":       "prorrata_retiros",
    "a_calc_sscc_01":   "calculo_sscc_maestro",
    "a_calc_co":        "calculo_co",
    "a_cons_cca":       "consolidado_cca",
    "a_3_p9":           "p3",
    "a_5_p9":           "p5",
    "a_6_p9":           "p6",
    "a_mdb_sscc":       "mdb_sscc",
    "a_mdb_sob":        "mdb_sob",
    "a_consolidado":    "consolidado_energia",
    "a_0_cuadros":      "cuadro_0",
    "a_1_cuadros":      "cuadro_1",
    "a_retiros_parq":   "retiros_parquet",
    "a_ocupar":         "mdb_ocupar",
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
# Primer año que ofrece la casilla de año del balance.
ANO_INICIAL_HORARIO = 2020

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


def leer_config():
    return _cfg.leer(CONFIG_PATH)


def _modificar_config(mutador):
    return _cfg.modificar(CONFIG_PATH, mutador)


def guardar_config(data):
    return _cfg.guardar(CONFIG_PATH, data)


def leer_valores_cfg():
    """La ubicacion de los valores es estructural, no por usuario: va en la
    clave compartida '_valores' de config.json."""
    try:
        if CONFIG_PATH.exists():
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f).get("_valores", {})
    except Exception:
        pass
    return {}


def guardar_valores_cfg(clave, campos):
    return _modificar_config(
        lambda todo: todo.setdefault("_valores", {}).setdefault(clave, {}).update(campos))


def aplicar_valores_cfg():
    guardado = leer_valores_cfg()
    permitidos = ("hoja", "celda", "tabla", "columna", "where", "columna_tipo",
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
        listar_diarios, mtime, resolver_carpeta, tamano,
    )
except ImportError as e:
    _morir_import(
        "No se pudo cargar la carpeta 'revisor/', que va adentro de\n"
        "Revisor_Relq/__Horario__, al lado de Revisor_Reliquidacion.py.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta actual: {DIR_VERSION}\n\nDetalle: {e}",
        titulo="Falta la carpeta revisor/")


# =============================================================================
#  Estado de verificaciones (se guarda dentro de la carpeta del caso)
# =============================================================================

def detectar_aamm(rutas, diarios):
    """Deduce el AAMM reliquidado. Primero del sufijo _AAMM_ de los nombres de
    archivo (se queda con el mas repetido); si no, de las fechas AAAAMMDD de
    los detalles diarios. Devuelve (aamm, motivo) o (None, motivo)."""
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

    votos = {}
    for mapa in diarios.values():
        for fecha in mapa:                      # AAAAMMDD
            if len(fecha) == 8:
                k = fecha[2:6]                  # AAMM
                votos[k] = votos.get(k, 0) + 1
    if votos:
        top = max(votos.items(), key=lambda kv: kv[1])
        return top[0], "de las fechas de los detalles diarios"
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
except ImportError as e:
    _morir_import(
        "No se pudo cargar la carpeta 'revisor/', que va adentro de\n"
        "Revisor_Relq/__Horario__, al lado de Revisor_Reliquidacion.py.\n"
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
                         ",".join(spec.get("valores_filtro") or [])])
    if t == "excel":
        return "|".join(["celda", str(spec.get("hoja", "")), str(spec.get("celda", ""))])
    if t == "excel_etiqueta":
        return "|".join(["etq", str(spec.get("hoja", "")),
                         str(spec.get("columna_etiqueta", "")),
                         str(spec.get("texto_fila", "")),
                         str(spec.get("columna_valor", "")),
                         str(spec.get("fila_inicio", ""))])
    if t == "mdb":
        return "|".join(["mdb", str(spec.get("tabla", "")), str(spec.get("columna", "")),
                         str(spec.get("where", ""))])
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
#  Coloreado del log y del detalle
# =============================================================================
# Los mensajes ya vienen rotulados: ">>" es fallo, "OK" es bien, "?" es sin
# datos y ".." es "trabajando". Pero las lineas de detalle van indentadas y sin
# rotulo, asi que el color se HEREDA del bloque al que pertenecen: todo lo que
# cuelga de un ">>" se pinta igual que el ">>".
C_LOG_MALO = "#c00000"      # rojo: algo no cuadra
C_LOG_DUDA = "#b45309"      # ambar: aviso, o no se pudo comprobar
C_LOG_BIEN = "#1d6b1d"      # verde: cuadra

# Palabras que pintan la linea sin importar el bloque en que caiga.
_PALABRAS_MALO = (
    "FALTA ", "FALTA EL ARCHIVO", "NO CUADRA", "NO SE LANZÓ", "NO SE LANZO",
    "ERROR", "REPETIDA", "VENCIDA", "SOBRAN", "FALTAN", "descuadrada",
    "no encontrada:", "sin ninguna fórmula",
)
# Ojo: aca NO van "omitidas" ni "descartadas". Aparecen en toda corrida sana
# (siempre hay una fila vacia al final de una tabla), y pintar de ambar algo que
# sale siempre le ensena al usuario a ignorar el ambar.
_PALABRAS_DUDA = (
    "OJO", "AMARILLO", "ADVERTENCIA", "SIN DATOS", "desactualizado",
    "no se pudo", "No se pudo", "ya no está vigente",
    "Problemas al leer", "sin verificar",
)


def configurar_tags_log(widget):
    """Deja el widget listo para recibir lineas con color."""
    widget.tag_config("malo", foreground=C_LOG_MALO)
    widget.tag_config("duda", foreground=C_LOG_DUDA)
    widget.tag_config("bien", foreground=C_LOG_BIEN)


def clasificar_linea(linea, bloque=None):
    """(tag, bloque_nuevo) para una linea del log.

    bloque recuerda si venimos de un ">>" o de un "OK", para que las lineas
    indentadas que siguen hereden el color. Devolver el bloque permite pintar
    de a una linea (log en vivo) o una lista entera (ventana de detalle).
    """
    txt = str(linea)
    pelado = txt.strip()
    if not pelado:
        return None, bloque

    # Separadores y encabezados cierran el bloque anterior.
    if set(pelado) <= set("=-_") and len(pelado) > 3:
        return None, None

    if pelado.startswith(">>"):
        return "malo", "malo"
    if pelado.startswith("OK"):
        return "bien", "bien"
    if pelado.startswith("?"):
        return "duda", "duda"
    if pelado.startswith(".."):
        # "trabajando en esto": todavia no se sabe, no cambia el bloque.
        return None, bloque

    indentada = txt[:1].isspace()

    # "Resumen: 3 archivo(s) faltante(s)" tiene que decidir por si misma y no
    # heredar el color del bloque anterior, que puede ser cualquiera.
    m_res = re.search(r"Resumen:\s*(\d+)\s*archivo", txt)
    if m_res:
        return ("malo" if int(m_res.group(1)) else None), None

    # Una palabra fuerte manda por sobre la herencia.
    for p in _PALABRAS_MALO:
        if p in txt:
            return "malo", (bloque if indentada else "malo")
    for p in _PALABRAS_DUDA:
        if p in txt:
            return "duda", (bloque if indentada else "duda")

    if indentada and bloque in ("malo", "duda"):
        # Detalle de un bloque que fallo: se pinta igual que el bloque.
        return bloque, bloque
    if indentada:
        # Detalle de un bloque bueno: sin color, para que el rojo resalte.
        return None, bloque
    return None, None


def insertar_con_color(widget, lineas, bloque=None):
    """Inserta lineas ya coloreadas. Devuelve el bloque en que quedo."""
    for l in lineas:
        tag, bloque = clasificar_linea(l, bloque)
        widget.insert("end", str(l) + "\n", (tag,) if tag else ())
    return bloque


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
# Las copias de "00 Entregables" (y los diarios de Sobrecostos de Energia) no se
# generan con un script: se copian del maestro a mano. Este boton hace eso mismo.
#
# CLAVE: se copia con shutil.copy2, que CONSERVA la fecha de modificacion. Si se
# copiara con copy() a secas, la copia quedaria con la fecha de ahora y el revisor
# la seguiria marcando en amarillo, porque compara justamente por fecha.


def plan_traer_maestro(nodo, ruta_copia, ruta_maestro, diarios_copia, diarios_maestro,
                       carpeta_copia):
    """Arma la lista de operaciones, sin tocar el disco.

    Devuelve (acciones, avisos). Cada accion es
        ("copiar"|"reemplazar"|"borrar", origen_o_None, destino, etiqueta)

    Se separa del ejecutor a proposito: asi se puede mostrar al usuario exactamente
    que se va a hacer ANTES de hacerlo, y se puede probar sin borrar nada.
    """
    acciones, avisos = [], []

    if nodo["tipo"] == "diarios":
        if carpeta_copia is None:
            avisos.append("No existe la carpeta de destino.")
            return [], avisos
        if not diarios_maestro:
            avisos.append("El maestro no tiene ningun archivo: no hay nada que traer.")
            return [], avisos
        for fecha in sorted(set(diarios_maestro) | set(diarios_copia)):
            pm = diarios_maestro.get(fecha)
            pp = diarios_copia.get(fecha)
            if pm and not pp:
                acciones.append(("copiar", pm, carpeta_copia / pm.name, fecha))
            elif pm and pp:
                if iguales_mtime(mtime(pm), mtime(pp)):
                    continue                      # ya esta al dia
                # Si el nombre cambio, primero se borra el viejo: si no quedarian
                # los dos y el revisor veria un archivo que sobra.
                if pp.name != pm.name:
                    acciones.append(("borrar", None, pp, fecha))
                acciones.append(("reemplazar", pm, carpeta_copia / pm.name, fecha))
            elif pp and not pm:
                acciones.append(("borrar", None, pp, fecha))
        return acciones, avisos

    # --- archivo suelto ---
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

    Se usa para releer del disco SOLO lo que hace falta antes de verificar. La
    lectura completa recorre todas las carpetas de diarios, que en un disco de
    red es lo que se lleva el tiempo, y para verificar un archivo no aporta nada.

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
        claves = []
        if c["tipo"] == "igualdad":
            claves = list(c.get("izq", [])) + list(c.get("der", []))
        elif c["tipo"] == "cero":
            claves = list(c.get("claves", []))
        elif c["tipo"] == "umbral":
            claves = [c["clave"]]
        for k in claves:
            spec = VALORES.get(partir_signo(k)[0])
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


def conexion_mdb(ruta):
    return _lectores.conexion_mdb(ruta)


def listar_tablas_mdb(ruta, log):
    return _lectores.listar_tablas_mdb(ruta, log)


def obtener_tablas_columnas(ruta):
    return _lectores.obtener_tablas_columnas(ruta)


def desglose_por_tipo(ruta, tabla, columna, columna_tipo, where, log):
    return _lectores.desglose_por_tipo(ruta, tabla, columna, columna_tipo, where, log)


def leer_valor_mdb(ruta, tabla, columna, where, log):
    return _lectores.leer_valor_mdb(ruta, tabla, columna, where, log)


def obtener_valor(clave, rutas, log, usar_cache=True):
    return _lectores.obtener_valor(clave, rutas, log, usar_cache)


try:
    from revisor import verificaciones as _verificaciones
    from revisor import lanzamiento as _lanzamiento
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
        self.diarios = {}        # id -> {fecha: Path}
        self.detalle_diarios = {}  # id -> lista de strings con el detalle
        self.filas = {}          # id -> dict de widgets
        self.cola = queue.Queue()
        self.trabajando = False
        self.timer = {"on": False, "t0": 0.0}

        root.title("Revisor de entregables — CASO RELIQUIDACION")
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

        # 2) log fijo abajo
        marco_log = tk.LabelFrame(root, text="Bitácora")
        marco_log.pack(side="bottom", fill="x", padx=12, pady=(0, 4))
        self.txt_log = tk.Text(marco_log, height=9, font=("Consolas", 9), wrap="none")
        configurar_tags_log(self.txt_log)
        self._bloque_log = None
        sb_log = tk.Scrollbar(marco_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb_log.set)
        sb_log.pack(side="right", fill="y")
        self.txt_log.pack(side="left", fill="both", expand=True)

        self.progress = ttk.Progressbar(root, mode="determinate", length=400)
        self.progress.pack(side="bottom", fill="x", padx=12, pady=(0, 4))

        # 3) canvas con scroll
        canvas = tk.Canvas(root, borderwidth=0, highlightthickness=0)
        scroll = tk.Scrollbar(root, orient="vertical", command=canvas.yview)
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

        if nodo["tipo"] == "diarios":
            b = tk.Button(fr, text="detalle", font=("Segoe UI", 7),
                          command=lambda i=nodo["id"]: self._ver_detalle(i))
            b.pack(side="left", padx=3)
            widgets["btn_detalle"] = b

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

        self.filas[nodo["id"]] = widgets

    # ------------------------------------------------------------- helpers --
    def log(self, msg=""):
        # El bloque se guarda entre llamadas porque el log llega de a una linea:
        # asi las lineas indentadas heredan el color del ">>" que las encabeza.
        tag, self._bloque_log = clasificar_linea(msg, getattr(self, "_bloque_log", None))
        self.txt_log.insert("end", str(msg) + "\n", (tag,) if tag else ())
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
        # En el horario se reliquidan meses de antes de 2025, que es donde parte
        # la lista del 15 min.
        anos_vistos += range(ANO_INICIAL_HORARIO, _balance.ANO_INICIAL)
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

    # ---------------------------------------------------------- ACTUALIZAR --
    def actualizar(self, motivo=None, solo_ids=None):
        """Relee la carpeta: reubica los archivos, repinta fechas y recalcula la
        vigencia de las verificaciones. Devuelve True si pudo.

        solo_ids: si viene, se releen SOLO esos nodos del arbol y se salta el
        listado de las carpetas de diarios, que es lo que se lleva el tiempo en
        un disco de red. El resto de las rutas queda como estaba en memoria. Con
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

        self.log("=" * 96)
        self.log(f"ACTUALIZAR  {datetime.now():%d-%m-%Y %H:%M:%S}"
                 + (f"   ({motivo})" if motivo else "")
                 + f"   ->  {base}")
        if parcial:
            self.log(f"  Relectura parcial: {len(solo_ids)} archivo(s), "
                     "sin recorrer las carpetas de diarios.")

        # Todo el trabajo de disco va dentro del cache de directorios: cada
        # carpeta se recorre UNA vez en vez de una por nodo. Se apaga al salir del
        # with, asi que lo que venga despues (comprobar si una verificacion vencio)
        # vuelve a leer del disco y no arrastra datos viejos.
        cd = cache_directorios()
        with cd:
            faltantes = self._releer(base, parcial, solo_ids)
        n_scans, n_hits = cd.stats
        if n_hits:
            self.log(f"  {n_scans} carpeta(s) recorrida(s), "
                     f"{n_hits} lectura(s) servida(s) del caché "
                     f"(antes serían {n_scans + n_hits})")

        self._informar_cache()
        if parcial:
            self.log(f"  Releídos {len(solo_ids)} archivo(s); "
                     f"{faltantes} faltante(s) entre ellos.")
        else:
            self.log(f"  Resumen: {faltantes} archivo(s) faltante(s).")
        self.var_estado.set(f"Actualizado {datetime.now():%H:%M:%S}")
        return True

    def _releer(self, base, parcial, solo_ids):
        """El trabajo de disco de actualizar(): ubicar los archivos y pintar el
        arbol. Separado para poder envolverlo en el cache de directorios.
        Devuelve la cantidad de archivos faltantes."""
        # 1) ubicar archivos y carpetas
        if not parcial:
            self.rutas, self.diarios = {}, {}
        faltantes = 0
        for nodo in NODOS:
            if nodo["tipo"] == "carpeta":
                continue
            if parcial and nodo["id"] not in solo_ids:
                continue
            carp = resolver_carpeta(_base_de(base, nodo), nodo["carpeta"])
            if nodo["tipo"] == "diarios":
                self.diarios[nodo["id"]] = listar_diarios(carp, nodo["patron"], nodo["ext"])
                self.rutas[nodo["id"]] = carp
            else:
                self.rutas[nodo["id"]] = buscar_archivo(carp, nodo["patron"], nodo["ext"])

        # 1b) deducir el mes reliquidado y cargar el estado de ese mes.
        # En una relectura PARCIAL todo esto se salta: el mes no cambia por
        # releer un archivo, y recargar el estado desde el disco no aporta nada.
        if parcial:
            aamm = (self.var_aamm.get() or "").strip()
        else:
            aamm, det = detectar_aamm(self.rutas, self.diarios)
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
                habia = ESTADO.cargar(clave)
                CACHE.cargar(clave)
                self.log(f"  Balance {_balance.nombre_de_clave(clave)} — estado en "
                         f"{dir_config_balance(clave) / ARCHIVO_ESTADO}"
                         + ("" if habia else "   (aún no existe, se crea al verificar)"))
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

            if nodo["tipo"] == "diarios":
                self._actualizar_diarios(nodo, w)
                continue

            r = self.rutas[nodo["id"]]
            if r is None:
                w["fecha"].config(text="—", fg=C_GRIS)
                w["lbl"].config(text=nodo["pref"] + nodo["texto"], fg=C_FALTA)
                w["estado"].config(text="FALTA EL ARCHIVO", fg=C_FALTA)
                self.log(f"  FALTA  {nodo['texto']}  ({_texto_carpeta(nodo)})")
                faltantes += 1
                for b in w.get("btn_act_data", []):
                    b.config(state="disabled")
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
                self.log(f"  AMARILLO  {r.name}")
                self.log(f"            copia   : {fmt_fecha(mtime(r))}   ({r.parent})")
                self.log(f"            maestro : {fmt_fecha(mtime(maestro))}   ({maestro.parent})")

        # 3) vigencia de verificaciones. Es en memoria, no toca el disco.
        self._actualizar_verificaciones()
        return faltantes

    def _actualizar_diarios(self, nodo, w):
        carp = self.rutas.get(nodo["id"])
        propios = self.diarios.get(nodo["id"], {})
        detalle = []
        if carp is None:
            w["fecha"].config(text="—", fg=C_GRIS)
            w["lbl"].config(fg=C_FALTA)
            w["estado"].config(text="FALTA LA CARPETA", fg=C_FALTA)
            self.detalle_diarios[nodo["id"]] = ["No se encontró la carpeta."]
            return

        etiqueta = nodo["texto"].split("/")[0]
        w["lbl"].config(text=f"{nodo['pref']}{carp.name}/   ({etiqueta})"
                        if normalizar(carp.name) != normalizar(etiqueta)
                        else f"{nodo['pref']}{carp.name}/")
        w["fecha"].config(text=f"{len(propios)} archivo(s)", fg="black")
        esp = nodo.get("espejo")
        if not esp:
            w["estado"].config(text="maestro", fg=C_OK)
            detalle = [f"{f}  {fmt_fecha(mtime(p))}" for f, p in sorted(propios.items())]
            self.detalle_diarios[nodo["id"]] = detalle
            return

        maestros = self.diarios.get(esp, {})
        problemas = 0
        for fecha in sorted(set(maestros) | set(propios)):
            pm, pp = maestros.get(fecha), propios.get(fecha)
            if pm and not pp:
                detalle.append(f"{fecha}  FALTA en esta carpeta   (maestro {fmt_fecha(mtime(pm))})")
                problemas += 1
            elif pp and not pm:
                detalle.append(f"{fecha}  SOBRA: no existe en el maestro")
                problemas += 1
            elif iguales_mtime(mtime(pm), mtime(pp)):
                detalle.append(f"{fecha}  ok   {fmt_fecha(mtime(pp))}")
            else:
                detalle.append(f"{fecha}  DISTINTO   copia {fmt_fecha(mtime(pp))} | "
                               f"maestro {fmt_fecha(mtime(pm))}")
                problemas += 1
        self.detalle_diarios[nodo["id"]] = detalle or ["Sin archivos."]

        if problemas:
            w["lbl"].config(bg=C_AMARILLO)
            w["estado"].config(text=f"DESACTUALIZADO ({problemas})", bg=C_AMARILLO, fg="black")
            self.log(f"  AMARILLO  {_texto_carpeta(nodo)}: {problemas} día(s) con diferencia.")
            for d in detalle:
                if " ok " not in d:
                    self.log(f"            {d}")
        else:
            w["estado"].config(text=f"{len(propios)} día(s) al día", fg=C_OK)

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
            self.diarios.get(nid, {}), self.diarios.get(esp, {}),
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

        n_copiar = sum(1 for a in acciones if a[0] == "copiar")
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

        detalle = []
        for tipo, origen, destino, etiqueta in acciones[:14]:
            verbo = {"copiar": "copiar", "reemplazar": "REEMPLAZAR",
                     "borrar": "BORRAR"}[tipo]
            detalle.append(f"  {verbo}  {etiqueta}")
        if len(acciones) > 14:
            detalle.append(f"  ... y {len(acciones) - 14} más")

        resumen = ", ".join(p for p in (
            f"{n_copiar} a copiar" if n_copiar else "",
            f"{n_reemp} a reemplazar" if n_reemp else "",
            f"{n_borrar} a BORRAR" if n_borrar else "") if p)

        if not messagebox.askyesno(
                "Traer el maestro",
                f"Destino:\n{carpeta_copia}\n\n"
                f"Maestro:\n{maestro['texto']}\n\n"
                f"{resumen}\n\n" + "\n".join(detalle) +
                "\n\nLo que haya en el destino se pierde. ¿Seguir?"):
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

        if fallos:
            messagebox.showerror(
                "Terminó con errores",
                f"{ok} de {len(acciones)} operaciones salieron bien.\n\n"
                f"Falló en {len(fallos)}; el detalle está en la bitácora.")
        else:
            messagebox.showinfo("Listo",
                                f"{ok} operación(es).\n\nLa copia quedó igual "
                                "que el maestro.")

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

    def _ver_detalle(self, nid):
        top = tk.Toplevel(self.root)
        top.title("Detalle diario — " + NODO_POR_ID[nid]["texto"])
        top.geometry("640x480")
        t = tk.Text(top, font=("Consolas", 9))
        sb = tk.Scrollbar(top, command=t.yview)
        t.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        t.pack(fill="both", expand=True)
        for linea in self.detalle_diarios.get(nid, ["(sin datos: presiona ACTUALIZAR)"]):
            t.insert("end", linea + "\n")
        t.config(state="disabled")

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

        return "OK" if reg.get("resultado") == "OK" else "NO CUADRA"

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

    def _actualizar_verificaciones(self):
        for vid, vspec in VERIFICADORES.items():
            w = self.filas.get(vspec["archivo"])
            if not w or "lbl_ver" not in w:
                continue
            reg = ESTADO.vigente(vid)
            lv = w["lbl_ver"]

            if not reg:
                lv.config(text=f"{vid}: SIN VERIFICAR", fg=C_GRIS, bg=C_NEUTRO)
                continue

            marca = datetime.fromtimestamp(reg.get("fecha_ts", 0)).strftime("%d-%m %H:%M")
            est = self.estado_verificador(vid)
            if est == "OK":
                lv.config(text=f"✔ {vid} OK  {marca}", fg=C_OK, bg=C_NEUTRO)
            elif est == "VENCIDA":
                lv.config(text=f"{vid} VENCIDA ({marca})", bg=C_VENCIDA, fg="black")
                self.log(f"  VERIFICACIÓN VENCIDA  {vid}: "
                         + "; ".join(self._motivos_vencida(vid, reg)))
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
                      "Los combos se llenan con «Cargar hojas y tablas»; también puedes "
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
        combos = {}   # clave -> {"hoja": widget} / {"tabla":.., "columna":..}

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
            else:
                add_combo("Tabla:", "tabla", 24)
                add_combo("Columna monto:", "columna", 20)
                add_entry("WHERE:", "where", 26)
                add_entry("Col. tipo:", "columna_tipo", 16)

        def cargar_listas():
            btn_cargar.config(state="disabled", text="Cargando...")
            top.update_idletasks()
            cache_x, cache_m = {}, {}
            for clave, spec in VALORES.items():
                ruta = self.rutas.get(spec["archivo"])
                if not ruta:
                    continue
                try:
                    if spec["tipo"] in ("excel", "excel_col", "excel_etiqueta"):
                        if ruta not in cache_x:
                            cache_x[ruta] = obtener_hojas(ruta)
                        combos[clave]["hoja"]["values"] = cache_x[ruta]
                    else:
                        if ruta not in cache_m:
                            cache_m[ruta] = obtener_tablas_columnas(ruta)
                        tc = cache_m[ruta]
                        combos[clave]["tabla"]["values"] = list(tc.keys())
                        t = campos[clave]["tabla"].get()
                        combos[clave]["columna"]["values"] = tc.get(
                            t, sorted({c for cols in tc.values() for c in cols}))
                except Exception as e:
                    self.log(f"  No se pudo leer la estructura de {ruta.name}: {e}")
            btn_cargar.config(state="normal", text="Cargar hojas y tablas")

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

        btn_cargar = tk.Button(pie, text="Cargar hojas y tablas", command=cargar_listas)
        btn_cargar.pack(side="left", padx=12)
        tk.Button(pie, text="Guardar", bg="#1a7f1a", fg="white", width=14,
                  font=("Segoe UI", 9, "bold"), command=guardar).pack(side="right", padx=12)
        tk.Button(pie, text="Cancelar", width=12,
                  command=top.destroy).pack(side="right")

    def _informar_cache(self):
        """Dice que valores siguen vigentes y cuales habra que volver a leer."""
        if not CACHE.aamm:
            return
        vigentes, caducos = [], []
        for clave, spec in VALORES.items():
            ruta = self.rutas.get(spec["archivo"])
            if ruta is None:
                continue
            if CACHE.obtener(clave, ruta, huella_spec(spec)) is not None:
                vigentes.append(clave)
            elif clave in CACHE.data:
                caducos.append(clave)
        if vigentes:
            self.log(f"  Ya calculado y vigente ({len(vigentes)}): "
                     + ", ".join(vigentes))
        if caducos:
            self.log(f"  Se volverá a leer ({len(caducos)}): " + ", ".join(caducos))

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
        configurar_tags_log(t)
        sy = tk.Scrollbar(top, command=t.yview)
        sx = tk.Scrollbar(top, orient="horizontal", command=t.xview)
        t.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sx.pack(side="bottom", fill="x")
        sy.pack(side="right", fill="y")
        t.pack(fill="both", expand=True)
        insertar_con_color(t, lineas)
        t.config(state="disabled")
        return top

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
                f"Estado actual  : {self.estado_verificador(vid)}",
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

        comps = reg.get("comprobaciones") or []
        if comps:
            out += ["Comprobaciones:", "-" * 92]
            for c in comps:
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
                elif c["tipo"] == "cero":
                    for k, val in (c.get("valores") or {}).items():
                        marca = "  <-- no es 0" if k in (c.get("fuera") or []) else ""
                        etq = VALORES.get(partir_signo(k)[0], {}).get(
                            "etiqueta", partir_signo(k)[0])
                        out.append(f"        {etq:<52}{fmt_monto(val):>20}{marca}")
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
                elif c["tipo"] == "sobrecosto_por_fila":
                    out.append(f"        {c.get('n_filas')} fila(s), "
                               f"{c.get('n_ok')} cuadran fila a fila")
                    out.append(f"        recalculado: {fmt_monto(c.get('suma_calculada'))}")
                    out.append(f"        columna E  : {fmt_monto(c.get('suma_esperada'))}")
                    out.append(f"        diferencia : {fmt_monto(c.get('diferencia'))}")
                    for f, ca, es, d in c.get("difs") or []:
                        out.append(f"        fila {f}: recalc {fmt_monto(ca)} vs "
                                   f"{fmt_monto(es)}  dif {fmt_monto(d)}")
                    if c.get("n_difs", 0) > len(c.get("difs") or []):
                        out.append(f"        ... y {c['n_difs'] - len(c['difs'])} "
                                   "fila(s) más")
                    for f, e, x in c.get("incompletas") or []:
                        out.append(f"        fila {f}: falta {x}"
                                   + (f" (trae {fmt_monto(e)})" if e is not None else ""))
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
            out += [f"{vid}  {reg.get('resultado')}   ({reg.get('fecha')}"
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
        self.progress.config(maximum=len(vids), value=0)
        self.var_estado.set("Verificando...")
        threading.Thread(target=self._worker, args=(vids,), daemon=True).start()

    def _worker(self, vids):
        usar_cache = not self.var_releer.get()
        if not usar_cache:
            CACHE_COLUMNAS.clear()
            CACHE.descartar()
            self.cola.put(("log", "  (releyendo todo: se descartó lo ya calculado)"))
        try:
            try:
                import pythoncom
                pythoncom.CoInitialize()
            except Exception:
                pass
            for i, vid in enumerate(vids, start=1):
                try:
                    self._correr_verificacion(vid, usar_cache)
                except Exception as e:
                    self.cola.put(("log", f"  ERROR en {vid}: {e}"))
                    self.cola.put(("log", traceback.format_exc()))
                self.cola.put(("prog", i))
        finally:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self.cola.put(("fin", None))

    def _correr_verificacion(self, vid, usar_cache=True):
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
        claves = []
        for c in v["comprobaciones"]:
            if not c.get("activa", True):
                continue
            if c["tipo"] == "igualdad":
                claves += [partir_signo(k)[0] for k in c["izq"] + c["der"]]
            elif c["tipo"] == "cero":
                claves += [partir_signo(k)[0] for k in c["claves"]]
            elif c["tipo"] == "umbral":
                claves.append(c["clave"])
        valores, errores = {}, []
        for clave in claves:
            if clave in valores:
                continue
            val, err = obtener_valor(clave, self.rutas, L, usar_cache=usar_cache)
            valores[clave] = val
            if err:
                errores.append(err)


        # --- correr las comprobaciones
        ok_total = True
        detalle = []
        for c in v["comprobaciones"]:
            if not c.get("activa", True):
                L(f"  -- {c.get('desc')}   (desactivada)")
                detalle.append({"tipo": c["tipo"], "desc": c.get("desc"),
                                "estado": "DESACTIVADA"})
                continue
            r = self._comprobar(c, valores, L)
            detalle.append(r)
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
            "previas": previas,
            "log": lineas,
        }
        self.cola.put(("ver_guardar", (vid, registro)))

    def _comprobar(self, c, valores, L):
        return _verificaciones.comprobar(self, c, valores, L)

    def _bombear_cola(self):
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self.log(dato)
                elif tipo == "prog":
                    self.progress.config(value=dato)
                elif tipo == "ver_guardar":
                    vid, reg = dato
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
                    self.var_estado.set(f"Verificación terminada {datetime.now():%H:%M:%S}")
        except queue.Empty:
            pass
        self.root.after(250, self._bombear_cola)


def main():
    aplicar_valores_cfg()          # sobrescribe VALORES con lo guardado en config.json
    root = tk.Tk()
    app = Revisor(root)
    app.log("Revisor de entregables — CASO RELIQUIDACION")
    app.log("1) Elige Año _ Mes _ Proceso y «Ir a este balance» (o «Examinar» la carpeta "
            "02 CASO RELIQUIDACION)   2) ACTUALIZAR   3) Verificar")
    app.log("Si a un verificador le falta saber la hoja/celda, usa «Configurar valores...»:")
    app.log("ahí eliges la hoja de una lista y escribes la celda o el rango a sumar.")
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
                  and v.get("texto_fila") and v.get("columna_valor")))
              or (v["tipo"] == "mdb" and not (v.get("tabla") and v.get("columna")))]
    if faltan:
        app.log("Pendientes de configurar: " + ", ".join(faltan))
    root.mainloop()


if __name__ == "__main__":
    main()
