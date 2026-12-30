"""Pruebas de «Actualizar nombres».

    python Revisor_Relq/__15min__/revisor/test_nombres.py
"""

from pathlib import Path
import sys
import tempfile
import unittest

_AQUI = Path(__file__).resolve()
for _p in (_AQUI.parents[2], _AQUI.parents[1]):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from revisor import nombres as N


class NombreTests(unittest.TestCase):
    def ver(self, viejo, nuevo, proceso="R01D", procesos=("R01P", "R01D")):
        self.assertEqual(N.nombre_nuevo(viejo, proceso, procesos), nuevo)
        self.assertEqual(N.nombre_nuevo(nuevo, proceso, procesos), nuevo)

    def test_reemplaza(self):
        self.ver("3_REMUNERACIÓN_SUBASTAS_E_ID_2603_R01P.xlsm",
                 "3_REMUNERACIÓN_SUBASTAS_E_ID_2603_R01D.xlsm")
        self.ver("5_REMUNERACIÓN_CRA_R01P.xlsx", "5_REMUNERACIÓN_CRA_R01D.xlsx")
        self.ver("8_REMUNERACIÓN_CONTROL_CONTINGENCIAS_mar26_pre.xlsx",
                 "8_REMUNERACIÓN_CONTROL_CONTINGENCIAS_mar26_R01D.xlsx")
        self.ver("6_REMUNERACIÓN_2603_def_v2.xlsx", "6_REMUNERACIÓN_2603_R01D_v2.xlsx")
        self.ver("0_CUADROS SSCC_2603_r01pv2.xlsm", "0_CUADROS SSCC_2603_R01Dv2.xlsm")
        self.ver("Cálculo_SobrecostosSSCC_2603_15min_R01P.xlsm",
                 "Cálculo_SobrecostosSSCC_2603_15min_R02D.xlsm", "R02D")
        self.ver("1_CUADROS_PAGO_SSCC_2603_pre.xlsm",
                 "1_CUADROS_PAGO_SSCC_2603_def.xlsm", "def")

    def test_proceso_de_dos_palabras(self):
        self.ver("1_CUADROS_2603_Definitivo 2.xlsm", "1_CUADROS_2603_R01D.xlsm",
                 procesos=("R01P", "Definitivo", "Definitivo 2"))

    def test_agrega(self):
        self.ver("9_Pagos_Retiros_2603.csv", "9_Pagos_Retiros_2603_R01D.csv")
        self.ver("9_Pagos_Retiros_2603_v2.csv", "9_Pagos_Retiros_2603_R01D_v2.csv")

    def test_no_toca(self):
        for n in ("4_REMUNERACIÓN_2603_R01D.xlsx", "Notas por defecto.xlsx", "leeme.txt"):
            self.ver(n, n)


class CarpetaTests(unittest.TestCase):
    def test_planear_y_renombrar(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            ent, sob = base / "00 Entregables", base / "00 Entregables/01 Sobrecostos"
            p9 = base / "04 Planilla 9"
            sob.mkdir(parents=True)
            p9.mkdir()
            for d, n in ((ent, "0_CUADROS_2603_R01P.xlsm"), (ent, "1_CUADROS_2603_R01D.xlsm"),
                         (ent, "3_REM_2603_R01P.xlsm"), (ent, "3_REM_2603_R01D.xlsm"),
                         (ent, "4_REM_2603_pre.xlsx"), (ent, "4_REM_2603_def.xlsx"),
                         (ent, "~$0_CUADROS_2603_R01P.xlsm"),
                         (ent, "0_CUADROS_2603_R01P - copia.xlsm"),
                         (ent, "Balance SSCC marzo 2026 - Reliquidación 01 - Preliminar.zip"),
                         (sob, "Cálculo_SobrecostosSSCC_2603_R01P.xlsm"),
                         (p9, "Prorrata_Retiros_2603_R01P.xlsx")):
                (d / n).write_text(n)
            cambios, repetidos = N.planear(base, "R01D", ("R01P", "R01D"))
            self.assertEqual([n for _p, n in cambios],
                             ["0_CUADROS_2603_R01D.xlsm",
                              "Cálculo_SobrecostosSSCC_2603_R01D.xlsm"])
            self.assertEqual(sorted(p.name for p, _n in repetidos),
                             ["3_REM_2603_R01P.xlsm", "4_REM_2603_def.xlsx",
                              "4_REM_2603_pre.xlsx"])
            antes = cambios[0][0].stat().st_mtime
            (sob / cambios[1][1]).write_text("aparecio despues")
            hechos, fallidos = N.renombrar(cambios)
            self.assertEqual((len(hechos), len(fallidos)), (1, 1))
            self.assertEqual((ent / cambios[0][1]).stat().st_mtime, antes)
            self.assertEqual((sob / cambios[1][1]).read_text(), "aparecio despues")
            self.assertTrue(cambios[1][0].exists())
            self.assertTrue((p9 / "Prorrata_Retiros_2603_R01P.xlsx").exists())


if __name__ == "__main__":
    unittest.main()
