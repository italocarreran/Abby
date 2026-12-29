# -*- coding: utf-8 -*-
"""Pruebas de los cuadros Recibe / Paga / Neto (V9) y del renglón breve."""

from pathlib import Path
import sys
import unittest
from unittest import mock

RAIZ = Path(__file__).resolve().parents[2]
REVISOR = Path(__file__).resolve().parents[1]
for carpeta in (RAIZ, REVISOR):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))

from revisor import registro as reg
from revisor import verificaciones as ver

CELDAS = {k: {"celda": k, "etiqueta": f"Dato {k}"} for k in ("D7", "E7", "F7", "L7", "M7", "U7", "V7", "W7")}
CUADRO = {"tipo": "cuadro", "titulo": "Cuadro N° 1: Resumen", "desc": "RESUMEN, Cuadro N° 1",
          "recibe": "D7", "paga": "E7", "neto": "F7"}
TOTAL = {"tipo": "cuadro", "titulo": "Cuadro N° 3: Totalizador", "desc": "RESUMEN, Cuadro N° 3",
         "recibe": "U7", "paga": "V7", "neto": "W7",
         "suma_recibe": ["D7", "L7"], "suma_paga": ["E7", "M7"]}
BIEN = {"D7": 610565216.77, "E7": 610565216.77, "F7": -0.0, "L7": 0.0, "M7": 0.0,
        "U7": 610565216.77, "V7": 610565216.77, "W7": -0.0}


def correr(c, **cambios):
    lineas = []
    with mock.patch.multiple(ver, create=True, VALORES=CELDAS, TOLERANCIA=1.0,
                             partir_signo=lambda k: (k, 1.0), fmt_monto=str):
        r = ver.comprobar(None, c, dict(BIEN, **cambios), lineas.append)
    return r, lineas


def colores(lineas):
    out, bloque = [], None
    for linea in lineas:
        tag, bloque = reg.clasificar_linea(linea, bloque)
        out.append(tag)
    return out


class CuadroTests(unittest.TestCase):
    def test_cuando_cuadra_sale_como_lo_pidio_italo(self):
        r, lineas = correr(CUADRO)
        self.assertEqual(r["estado"], "OK")
        self.assertEqual(lineas, ["    Cuadro N° 1: Resumen",
                                  "      Total Recibe = 610,565,217 CLP",
                                  "      Total Paga   = 610,565,217 CLP",
                                  "      Neto         = 0 CLP"])
        self.assertEqual(colores(lineas), [None, None, None, "bien"])

    def test_recibe_distinto_de_paga_no_nombra_celdas(self):
        r, lineas = correr(CUADRO, E7=610565000.0, F7=216.77)
        self.assertEqual(r["estado"], "NO CUADRA")
        self.assertAlmostEqual(r["diferencia"], 216.77, places=2)
        self.assertEqual(colores(lineas)[3], "malo")
        self.assertNotRegex("\n".join(lineas), r"\b[A-Z]{1,2}\d+\b")

    def test_neto_en_cero_no_tapa_un_recibe_distinto(self):
        r, lineas = correr(CUADRO, E7=610565000.0)
        self.assertEqual(r["estado"], "NO CUADRA")
        self.assertIn("distinto del Neto", lineas[-1])

    def test_totalizador_es_la_suma_de_los_otros_dos(self):
        r, lineas = correr(TOTAL)
        self.assertEqual((r["estado"], colores(lineas)[-1]), ("OK", "bien"))
        r, lineas = correr(TOTAL, L7=500.0)
        self.assertEqual(r["estado"], "NO CUADRA")
        self.assertAlmostEqual(r["diferencia"], -500.0)
        self.assertIn("Recibe: Cuadro 1 + Cuadro 2 da", lineas[-1])
        # El neto esta bien: lo rojo es la suma.
        self.assertEqual(colores(lineas)[3:], ["bien", "malo", "malo"])

    def test_celda_que_no_se_leyo(self):
        r, lineas = correr(CUADRO, F7=None)
        self.assertEqual((r["estado"], colores(lineas)), ("SIN DATOS", [None, "duda"]))

    def test_el_cuadro_siguiente_no_hereda_el_rojo(self):
        malo = correr(CUADRO, F7=50.0)[1]
        lineas = malo + ["", "  Hoja RESUMEN_DESGLOSADO:"] + correr(CUADRO)[1]
        self.assertEqual(colores(lineas)[len(malo):],
                         [None, None, None, None, None, "bien"])


class BreveTests(unittest.TestCase):
    """La prorrata: un renglón si cuadra, completa si hay algo que mirar."""

    def correr(self, planilla, **extra):
        ruta = Path("x.xlsx")
        origen = {"A": {2: 1, 3: 2}, "B": {2: "EMP", 3: "EMP"}, "C": {2: 0.4, 3: 0.6}}
        yo = type("Yo", (), {"rutas": {"p3": ruta, "pr": Path("pr.xlsx")}})()
        c = {"tipo": "prorrata_al_dia", "desc": "la prorrata es la de este mes",
             "breve": True, "archivo": "p3", "hoja": "PRORRATA_RETIROS",
             "fila_encabezado": 8, "col_inicio": "B", "tolerancia": 1e-6,
             "origen": {"archivo": "pr", "hoja": "h", "fila_inicio": 2, "col_hora": "A",
                        "col_suministrador": "B", "col_valor": "C"}, **extra}
        lineas = []
        with mock.patch.multiple(
                ver, create=True, TOL_PRORRATA_SUMA=1e-6,
                normalizar=lambda x: str(x).lower(),
                col_letra_a_num=lambda x: ord(x) - 64,
                columnas_de_fila=lambda *a: sorted(planilla),
                leer_columnas_rapido=lambda r, *a: planilla if r == ruta else origen):
            return ver.comprobar(yo, c, {}, lineas.append), lineas

    def test_cuadra(self):
        r, lineas = self.correr({"B": {8: "Hora", 9: 1, 10: 2}, "C": {8: "EMP", 9: .4, 10: .6}})
        self.assertEqual(r["estado"], "OK")
        self.assertEqual(lineas, ["  OK la prorrata es la de este mes   (1 suministradores)"])

    def test_no_cuadra_sale_completa(self):
        r, lineas = self.correr({"B": {8: "Hora", 9: 1, 10: 2}, "C": {8: "EMP", 9: .4, 10: .1}})
        self.assertEqual(r["estado"], "NO CUADRA")
        self.assertTrue(any("NO es la del" in x for x in lineas))

    def test_columnas_de_montos_solo_se_avisan_si_se_pide(self):
        planilla = {"B": {8: "Hora", 9: 1, 10: 2}, "C": {8: "EMP", 9: .4, 10: .6},
                    "D": {8: "TOTAL", 9: 500.0}}
        self.assertEqual(len(self.correr(planilla)[1]), 1)
        self.assertTrue(any("no son del origen" in x
                            for x in self.correr(planilla, avisar_sobrantes=True)[1]))

    def test_igualdad_breve(self):
        c = {"tipo": "igualdad", "desc": "x", "breve": True, "izq": ["D7", "L7"], "der": ["U7"]}
        self.assertEqual(correr(c)[1], ["  OK x   610,565,217 CLP"])
        r, lineas = correr(c, U7=1.0)
        self.assertEqual((r["estado"], lineas[0]), ("NO CUADRA", "  >> x"))

    def test_igualdad_breve_dice_el_redondeo(self):
        c = {"tipo": "igualdad", "desc": "x", "breve": True, "tolerancia": 1000.0,
             "izq": ["D7"], "der": ["U7"]}
        self.assertEqual(correr(c, D7=1445.0, U7=1000.0)[1],
                         ["  OK x   1,445 CLP   (dif 445 CLP, por redondeo)"])

    def test_breve_que_falla_deja_solo_lo_malo(self):
        lineas = ["  .. x", "        PAGA   CO        P4  1,00  vs  P1  1,00   dif 0,01",
                  "        >> PAGA   CRA       P4  5,00  vs  P1  9,00   dif -4,00",
                  "  >> x", "        1 diferencia(s):"]
        salida = ver.solo_lo_que_falla(lineas, "planilla4")
        self.assertEqual(salida, ["  >> x", "  .. x", lineas[2], lineas[4]])
        salida = ver.solo_lo_que_falla(
            ["  .. x", "        P1: 3 fila(s) -> 3 par(es)", "        solo en P1: EDAC", "  >> x",
             "        OK CO  P9  1,00  vs  P1  1,00   dif 0,00", lineas[2]], "pago_por_concepto")
        self.assertEqual(salida, ["  >> x", "        OJO, solo en P1: EDAC", lineas[2]])

    def test_horas_distintas_no_se_callan(self):
        r, lineas = self.correr({"B": {8: "Hora", 9: 1}, "C": {8: "EMP", 9: 1.0}})
        self.assertEqual(r["estado"], "OK")
        self.assertTrue(any("las horas no coinciden" in x for x in lineas))


class RetencionTests(unittest.TestCase):
    def test_lo_retenido_se_dice_por_empresa_aunque_cuadre(self):
        datos = {"A": {7: "X", 8: "X", 9: "X"}, "E": {7: "EMP B", 8: "EMP C", 9: "EMP C"},
                 "G": {7: 700.0, 8: 100.0, 9: 200.0}, "H": {7: 700.0, 8: 0.0, 9: 0.0}}
        c = {"tipo": "retencion_coherente", "breve": True, "desc": "x", "archivo": "p",
             "hoja": "CPRT", "fila_inicio": 7, "col_g": "G", "col_h": "H",
             "col_referencia": "A", "col_acreedor": "E"}
        lineas = []
        with mock.patch.multiple(ver, create=True, TOLERANCIA=1.0, fmt_monto=str,
                                 leer_columnas_rapido=lambda *_: datos):
            r = ver.comprobar(mock.Mock(rutas={"p": Path("x")}), c, {}, lineas.append)
        self.assertEqual((r["estado"], r["retenidas"]), ("OK", [("EMP C", 300.0)]))
        self.assertEqual(lineas, [
            "  OK x", "        OJO: 300 CLP retenido en total. Estas empresas NO reciben ese pago:",
            "             EMP C: 300 CLP"])


class SeccionTests(unittest.TestCase):
    """La hoja SC y CO: un renglón si cuadra; si no, en rojo solo la causa."""

    BIEN = [{"estado": "OK", "desc": "SC: filas", "bloque": "SCCF", "n_destino": 2,
             "suma_destino": 150.4}, {"estado": "OK", "desc": "fórmulas"}]

    def test_todo_cuadra(self):
        ancla = reg.Ancla("a0")
        self.assertEqual(ver.resumir_seccion("al día", self.BIEN, [ancla, "  OK SC", "  OK x"]),
                         [ancla, "  OK al día   (SC: 2 filas, 150 CLP)"])

    def test_una_falla_y_salen_todas(self):
        renglones = [reg.Ancla("a0"), "  OK SC", "  >> x"]
        malos = [self.BIEN[0], {"estado": "NO CUADRA", "desc": "x"}]
        self.assertEqual(ver.resumir_seccion("al día", malos, renglones), renglones)

    def test_el_rotulo_no_hereda_el_color(self):
        self.assertEqual(colores(["  >> algo", "  Total por tipo de pago:",
                                  "  Pago por suministrador (con la prorrata):"]),
                         ["malo", None, None])

    def test_en_rojo_solo_lo_que_esta_mal(self):
        self.assertEqual(colores("""  >> cada fila suma el 100%
        2 fila(s) revisadas
        1 fila(s) suman 1
          fila 10 (SCCF): suma 0.6
  >> las fórmulas cubren todas las filas
        2 fila(s) con datos
        debería llegar hasta la fila 10
          Residuo: llega a la fila 9, FALTAN 1 -> hay empresas sin calcular
  >> solo hay centrales de embalse
        centrales: 1 de la lista, 1 fuera de la lista
          fila 10: «OTRA-9» no es una central de embalse""".splitlines()),
            ["malo", None, None, "malo", "malo", None, None, "malo", "malo", None, "malo"])


if __name__ == "__main__":
    unittest.main()
