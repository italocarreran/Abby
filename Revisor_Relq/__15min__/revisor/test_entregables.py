"""Prueba de que los entregables se buscan solo en 00 Entregables.

    python Revisor_Relq/__15min__/revisor/test_entregables.py
"""

import os
from pathlib import Path
import sys
import tempfile
import unittest

_AQUI = Path(__file__).resolve()
for _p in (_AQUI.parents[2], _AQUI.parents[1]):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from revisor import entregables as E

P3 = r"^3_remuneracion_subastas"
NOMBRE = "3_REMUNERACIÓN_SUBASTAS_E_ID_2601_R01D.xlsm"


class EntregablesTests(unittest.TestCase):
    def test_solo_en_entregables(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            sc = "Cálculo_SobrecostosSSCC_2601_15min_R01P.xlsm"
            for carpeta, nombre in (("04 Planilla 9", NOMBRE), ("01 Sobrecostos", sc)):
                (base / carpeta).mkdir()
                (base / carpeta / nombre).write_text("x", encoding="utf-8")
            patron_sc = r"^calculo_sobrecostossscc_"
            (base / "00 Entregables" / "01 Sobrecostos").mkdir(parents=True)
            self.assertIsNone(E.buscar(base, E.PLANILLAS, P3))
            self.assertIsNone(E.buscar(base, E.SOBRECOSTOS, patron_sc))

            p3 = base / "00 Entregables" / NOMBRE
            calc = base / "00 Entregables" / "01 Sobrecostos" / sc
            for r in (p3, calc):
                r.write_text("x", encoding="utf-8")
                os.utime(r, (1000, 1000))        # mas viejos que los de afuera
            self.assertEqual(E.buscar(base, E.PLANILLAS, P3), p3)
            self.assertEqual(E.buscar(base, E.SOBRECOSTOS, patron_sc), calc)


if __name__ == "__main__":
    unittest.main()
