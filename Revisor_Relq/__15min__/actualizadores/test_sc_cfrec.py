"""Pruebas de Reorganiza_SC_Cfrec.py (solo biblioteca estandar).

Arma un SC_CfrecSinFD minimo con columnas A..Z y comprueba el mapeo, la union
de los bloques con generacion en J, la busqueda en 01 Sobrecostos y que una
entrada mala no pisa la salida anterior. tkinter se falsea como en
test_pagos_varios.py.

    python Revisor_Relq/__15min__/actualizadores/test_sc_cfrec.py
"""

import csv
import importlib.util
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
import test_pagos_varios  # noqa: E402,F401  (falsea tkinter)

_spec = importlib.util.spec_from_file_location("sc_cfrec", AQUI / "Reorganiza_SC_Cfrec.py")
sc = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(sc)

LETRAS = [chr(c) for c in range(ord("A"), ord("Z") + 1)]
# Estructura del script original (una columna "extra" en C, antes de Fecha).
ENC = {"A": "FECHA_HORA", "B": "Bloque_15min", "C": "Extra", "D": "Fecha", "E": "Hora", "F": "CONFIGURACION",
       "G": "UNIDAD GENERADORA", "I": "GENERACION", "J": "GEN TG+TV", "K": "CV",
       "L": "CMg[USD/MWh]", "M": "Embalse", "N": "CPF(+)", "O": "CPF(-)",
       "P": "CSF(+)", "Q": "CSF(-)", "R": "CTF(+)", "S": "CTF(-)", "X": "Dolar",
       "Y": "Sobrecosto", "Z": "Tipo"}


def fila(**v):
    return [str(v.get(l, "")) for l in LETRAS]


class ScCfrec(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.tmp)
        self.sob = self.tmp / "01 Sobrecostos"
        self.sob.mkdir()
        self.entrada = self.sob / "SC_CfrecSinFD_2601.csv"
        filas = [
            [ENC.get(l, l) for l in LETRAS],
            # normal, no embalse: Central = F
            fila(A="k1", B=1, D="01-01-2026", E=1, F="CONF1", G="U1", I=10, J=0,
                 K=5, L=7, M=0, N=1, X=900, Y=3.5, Z="SC"),
            # embalse: Central = G, H mantiene F
            fila(A="k1", B=1, D="01-01-2026", E=1, F="EMB", G="U_EMB", I=4, J=0,
                 M=1, Q=1, Y=1, Z="SC"),
            # dos filas con J != 0, misma config y cuarto de hora: se unen
            fila(A="k2", B=2, D="01-01-2026", E=1, F="CC", G="TG1", I=2, J=5,
                 M=0, Y=1.5, Z="SC"),
            [""] * 26,
            fila(A="k2", B=2, D="01-01-2026", E=1, F="CC", G="TV1", I=3, J=5,
                 M=0, S=1, Y=2.25, Z="SC"),
        ]
        with self.entrada.open("w", encoding="cp1252", newline="") as g:
            csv.writer(g).writerows(filas)

    def test_reorganiza(self):
        sal, n_in, n_out, n_gr = sc.procesar(self.entrada, log=lambda *_: None)
        self.assertEqual(sal.name, "SC_CfrecSinFD_2601_para_coyailen.csv")
        self.assertEqual((n_in, n_out, n_gr), (4, 3, 1))
        self.assertTrue(sal.read_bytes().startswith(b"\xef\xbb\xbf"))
        leido = list(csv.reader(sal.read_text(encoding="utf-8-sig").splitlines()))
        self.assertEqual(leido[0][:8], ["Fecha", "Hora", "Tipo", "Central", "Sobrecosto",
                                        "UNIDAD GENERADORA", "GENERACION", "Configuración"])
        self.assertEqual(leido[0][10:], ["CPF(+)", "CPF(-)", "CSF(+)", "CTF(+)", "CSF(-)",
                                         "CTF(-)", "Dolar", "Bloque_15min"])
        self.assertEqual(leido[1], ["01-01-2026", "1", "SC", "CONF1", "3.5", "U1", "10",
                                    "CONF1", "5", "7", "CPF(+)", "", "", "", "", "", "900",
                                    "1"])
        self.assertEqual(leido[2][3], "U_EMB")
        self.assertEqual(leido[2][7], "EMB")
        self.assertEqual(leido[2][14], "CSF(-)")
        self.assertEqual(leido[3][3:7], ["CC", "3.75", "TG1", "5.0"])
        self.assertEqual(leido[3][15], "CTF(-)")

    def test_estructura_de_marzo_da_lo_mismo(self):
        """SC_CfrecSinFD_2603: una columna menos antes de Fecha y mas columnas al
        final. Por encabezado tiene que salir exactamente lo mismo."""
        esperado = sc.procesar(self.entrada, log=lambda *_: None)[0].read_bytes()
        texto = self.entrada.read_text(encoding="cp1252")
        filas = list(csv.reader(texto.splitlines()))
        # sacar la C y renombrar el encabezado como viene en marzo
        marzo_enc = ("FECHA_HORA,Bloque_15min,Fecha,Hora,CONFIGURACION,UNIDAD GENERADORA,"
                     "CONSIGNAS,GENERACION,GEN TG+TV,CV,CMg[USD/MWh],Embalse,CPF(+),CPF(-),"
                     "CSF(+),CSF(-),CTF(+),CTF(-),Barra Cmg,MT Bloque,PMIN_BL,PMAX_BL,Dolar,"
                     "Sobrecosto,Tipo,CMg-CV,Regla especial,FA,ERNC").split(",")
        sin_c = [f[:2] + f[3:] + (["x", "y", "z", "w"] if any(f) else [""] * 4)
                 for f in filas]
        self.assertEqual(len(sin_c[0]), len(marzo_enc))
        sin_c[0] = marzo_enc
        marzo = self.sob / "SC_CfrecSinFD_2603.csv"
        with marzo.open("w", encoding="utf-8", newline="") as g:
            csv.writer(g).writerows(sin_c)
        sal, n_in, n_out, n_gr = sc.procesar(marzo, log=lambda *_: None)
        self.assertEqual((n_in, n_out, n_gr), (4, 3, 1))
        self.assertEqual(sal.read_bytes(), esperado)

    def test_fa_sin_sscc_se_descarta(self):
        """FA = 1 sin banderas se descarta; FA = 1 con servicio se mantiene; sin
        columna FA no se descarta nada."""
        enc = ["FECHA_HORA", "Bloque_15min", "Fecha", "Hora", "CONFIGURACION",
               "UNIDAD GENERADORA", "GENERACION", "GEN TG+TV", "CV", "CMg[USD/MWh]",
               "Embalse", "CPF(+)", "CPF(-)", "CSF(+)", "CSF(-)", "CTF(+)", "CTF(-)",
               "Dolar", "Sobrecosto", "Tipo", "FA"]

        def f(conf, uni, csf_menos, fa, sc_):
            return ["2026-01-14 23:00:00", "93", "14-01-2026", "23", conf, uni, "74.9",
                    "0", "60", "50", "0", "0", "0", "0", str(csf_menos), "0", "0",
                    "900", str(sc_), "C.Frec", str(fa)]
        filas = [enc,
                 f("NUEVARENCA_TG1+TV1_GNL_A", "NUEVARENCA", 1, 0, 990030.8),
                 f("NUEVARENCA_TG1+TV1+FA1_GNL_A", "NUEVARENCA-FA", 0, 1, 1652079.0),
                 f("NUEVARENCA_TG1+TV1+FA1_GNL_B", "NUEVARENCA-FA", 1, 1, 5.0)]
        ent = self.sob / "SC_CfrecSinFD_2601.csv"
        with ent.open("w", encoding="utf-8", newline="") as g:
            csv.writer(g).writerows(filas)
        mensajes = []
        sal, n_in, n_out, n_gr = sc.procesar(ent, log=mensajes.append)
        self.assertEqual((n_in, n_out, n_gr), (3, 2, 0))
        leido = list(csv.reader(sal.read_text(encoding="utf-8-sig").splitlines()))
        self.assertEqual([r[3] for r in leido[1:]],
                         ["NUEVARENCA_TG1+TV1_GNL_A", "NUEVARENCA_TG1+TV1+FA1_GNL_B"])
        self.assertTrue(any("1 filas de fuegos adicionales" in m for m in mensajes))

        sin_fa = [r[:-1] for r in filas]
        with ent.open("w", encoding="utf-8", newline="") as g:
            csv.writer(g).writerows(sin_fa)
        self.assertEqual(sc.procesar(ent, log=lambda *_: None)[1:], (3, 3, 0))

    def test_falta_una_columna_dice_cual(self):
        self.entrada.write_text("FECHA_HORA,Bloque_15min,Fecha\n1,2,3\n", encoding="utf-8")
        with self.assertRaises(ValueError) as e:
            sc.procesar(self.entrada, log=lambda *_: None)
        self.assertIn("Embalse", str(e.exception))
        self.assertIn("Sobrecosto", str(e.exception))

    def test_busca_en_01_sobrecostos_sin_la_salida(self):
        sc.procesar(self.entrada, log=lambda *_: None)
        self.assertEqual(sc.buscar_entrada(self.tmp), self.entrada)
        self.assertIsNone(sc.buscar_entrada(self.sob))

    def test_entrada_mala_no_pisa(self):
        sal = sc.ruta_salida(self.entrada)
        sal.write_text("anterior", encoding="utf-8")
        self.entrada.write_text("a,b,c\n1,2,3\n", encoding="utf-8")
        with self.assertRaises(ValueError):
            sc.procesar(self.entrada, log=lambda *_: None)
        self.assertEqual(sal.read_text(encoding="utf-8"), "anterior")
        self.assertEqual(sorted(p.name for p in self.sob.iterdir()),
                         [self.entrada.name, sal.name])


if __name__ == "__main__":
    unittest.main()
