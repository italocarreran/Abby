# -*- coding: utf-8 -*-
"""Pruebas de la bitácora (modo 15 minutos): qué se pinta y qué falló al final."""

from pathlib import Path
import re
import sys
import unittest

RAIZ = Path(__file__).resolve().parents[2]
REVISOR = Path(__file__).resolve().parents[1]
for carpeta in (RAIZ, REVISOR):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))

from revisor import registro as reg


def colores(texto):
    out, bloque = [], None
    for linea in texto.strip("\n").splitlines():
        tag, bloque = reg.clasificar_linea(linea, bloque)
        out.append(tag)
    return out


class ColorTests(unittest.TestCase):
    def test_lo_que_cuadra_no_se_pinta_despues_de_una_falla(self):
        """El caso de Italo: V15 de junio, la 4 contra la 1 con todo en 0,00."""
        self.assertEqual(colores("""
  >> total por tipo de pago: planilla 9 = planilla 1   (en valor absoluto)
        >> CO         P9     100,00  vs  P1     300,00   dif -200,00
        OK CPF(-)     P9     100,00  vs  P1     100,36   dif -0,36
        >> CRA        P9     100,00  vs  P1     300,00   dif -200,00
  .. recibe y paga por empresa y tipo: planilla 4 = planilla 1
           RECIBE BESS      P4     100,00  vs  P1     100,00   dif 0,00
        >> RECIBE CO        P4     100,00  vs  P1     300,00   dif -200,00
           RECIBE CO_ERNC   P4     100,00  vs  P1     100,00   dif 0,00
  >> recibe y paga por empresa y tipo: planilla 4 = planilla 1
        1 diferencia(s):
          RECIBE CO / EMP_A                 100,00 vs     300,00   dif -200,00
  OK otra
        100,00  vs  100,00   dif 0,00
  RESULTADO V15: NO CUADRA
  RESUMEN: qué pasó y qué hacer
"""), ["malo", "malo", None, "malo", None, None, "malo", None, "malo", "malo", "malo",
       "bien", None, "malo", None])

    def test_vencida_es_aviso_y_no_falla(self):
        self.assertEqual(colores("  VERIFICACIÓN VENCIDA  V12: x.csv: modificado después"),
                         ["duda"])

    def test_puntos_suspensivos_siguen_siendo_detalle(self):
        self.assertEqual(colores("  >> algo\n          ... y 3 más"), ["malo", "malo"])

    def test_detalle_que_cuadra_o_describe(self):
        self.assertEqual(colores("""
>>> algo
        964 par(es) cuadran dentro de 150,00
        izq  1_CUADROS_PAGO  C10          100,00
        diferencia                        -50,00
     OK otra celda                          0,00
"""), ["malo", None, None, "malo", None])


class ResumenTests(unittest.TestCase):
    def corrida(self, vid, *comps, manual=False):
        mal = any(c["estado"] != "OK" for c in comps)
        return (vid, {"resultado": "NO CUADRA" if mal else "OK",
                      "comprobaciones": list(comps)}, manual, f"{vid}_{{}}".format)

    def test_lista_solo_lo_que_fallo_y_enlaza(self):
        out = reg.resumen_final([
            self.corrida("V12", {"estado": "OK", "desc": "bien"}),
            self.corrida("V15", {"estado": "OK", "desc": "bien"},
                         {"estado": "NO CUADRA", "desc": "total", "tipo": "igualdad",
                          "diferencia": -191020304.51},
                         {"estado": "NO CUADRA", "desc": "por tipo",
                          "tipo": "pago_por_concepto", "n_difs": 2,
                          "difs": [("CO", 1, 2, -1.0), ("CRA", 9, 2, 7.0)]},
                         {"estado": "SIN DATOS", "desc": "sin archivo"})])
        enlaces = [x for x in out if isinstance(x, reg.Enlace)]
        self.assertEqual([e.destino for e in enlaces], ["V15_1", "V15_2", "V15_3"])
        self.assertIn("-191.020.304,51", enlaces[0].texto)
        self.assertIn("2 diferencia(s); la mayor, CRA: 7,00", enlaces[1].texto)
        self.assertIn("no se pudo revisar", enlaces[2].texto)
        self.assertEqual(out[-1], "  OK V12")

    def test_todo_ok_no_anuncia_fallas(self):
        out = reg.resumen_final([self.corrida("V12", {"estado": "OK", "desc": "x"})])
        self.assertEqual(out[1:], ["  OK V12"])

    def test_aprobado_manual_no_es_falla(self):
        out = reg.resumen_final([self.corrida(
            "V14", {"estado": "NO CUADRA", "desc": "x"}, manual=True)])
        self.assertFalse(any("QUÉ FALLÓ" in str(x) for x in out))
        self.assertNotIn(">>", out[-1].texto)

    def test_verificador_que_se_cayo(self):
        out = reg.resumen_final([("V9", None, False, "V9_{}".format)])
        self.assertEqual(out[-1].destino, "V9_inicio")


class _TextoFalso:
    """Lo justo de un Text para ``ir_a``: renglones y marcas (nombre -> renglon)."""

    def __init__(self):
        self.lineas, self.marcas, self.destacado = [], {"insert": 0}, None

    def mark_names(self):
        return tuple(self.marcas)

    def mark_set(self, nombre, _donde):
        self.marcas[nombre] = len(self.lineas)

    def mark_gravity(self, *_a):
        pass

    def insert(self, _donde, texto, *_tags):
        self.lineas.append(texto)

    def mark_next(self, marca):
        orden = sorted(self.marcas, key=self.marcas.get)
        resto = orden[orden.index(marca) + 1:]
        return resto[0] if resto else None

    def compare(self, a, _mayor, b):
        return self.marcas[a] > self.marcas[b]

    def search(self, patron, desde, stopindex, regexp):
        hasta = len(self.lineas) if stopindex == "end" else self.marcas[stopindex]
        for i in range(self.marcas[desde], hasta):
            if re.search(patron, self.lineas[i]):
                return f"{i}"
        return ""

    def tag_remove(self, *_a):
        pass

    def tag_add(self, _tag, desde, _hasta):
        donde = desde.split()[0]
        self.destacado = self.lineas[self.marcas[donde] if donde in self.marcas
                                     else int(donde)].strip()

    def yview(self, _donde):
        pass


class SaltoTests(unittest.TestCase):
    def test_salta_al_titulo_y_no_se_pasa_a_la_siguiente(self):
        t = _TextoFalso()
        for item in [reg.Ancla("V16_0"), "  .. suma", "  ! no se pudo leer",
                     reg.Ancla("V16_1"), "  .. umbral", "  OK umbral"]:
            reg.poner(t, item)
        reg.ir_a(t, "V16_0")
        self.assertEqual(t.destacado, ".. suma")
        reg.ir_a(t, "V16_1")
        self.assertEqual(t.destacado, "OK umbral")


if __name__ == "__main__":
    unittest.main()
