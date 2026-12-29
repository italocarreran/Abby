"""Pruebas de donde se buscan los entregables y de «Traer».

    python Revisor_Relq/__15min__/revisor/test_entregables.py
"""

import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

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

    def test_por_traer_solo_si_afuera_es_mas_nuevo(self):
        with tempfile.TemporaryDirectory() as tmp:
            ent, afuera = Path(tmp, "a.xlsm"), Path(tmp, "b.xlsm")
            copia = Path(tmp, "b - copia.xlsm")
            for r in (ent, afuera, copia):
                r.write_text("x", encoding="utf-8")
            os.utime(ent, (2000, 2000))
            os.utime(copia, (9000, 9000))
            for fecha, sale in ((1000, False), (2000, False), (2001, False), (3000, True)):
                os.utime(afuera, (fecha, fecha))
                self.assertEqual(E.por_traer(ent, afuera), afuera if sale else None)
            self.assertEqual(E.por_traer(None, afuera), afuera)
            self.assertIsNone(E.por_traer(ent, None))
            self.assertIsNone(E.por_traer(ent, copia))

    def test_traer(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            (base / "01 Sobrecostos").mkdir()
            origen = base / "01 Sobrecostos" / "Calculo_2601_R01D.xlsm"
            origen.write_text("nuevo", encoding="utf-8")
            os.utime(origen, (3000, 3000))
            with self.assertRaises(ValueError):
                E.traer(base, E.SOBRECOSTOS, origen)
            (base / "00 Entregables").mkdir()
            carpeta = base / "00 Entregables" / "01 Sobrecostos"
            destino = E.traer(base, E.SOBRECOSTOS, origen)      # crea la subcarpeta
            self.assertEqual(destino, carpeta / origen.name)
            self.assertIsNone(E.por_traer(destino, origen))     # quedan iguales
            self.assertTrue(origen.exists())

            viejo = destino.rename(carpeta / "Calculo_2601_R01P.xlsm")
            with mock.patch.object(E.shutil, "copy2", side_effect=OSError("red")):
                with self.assertRaises(OSError):
                    E.traer(base, E.SOBRECOSTOS, origen, viejo)
            self.assertEqual(list(carpeta.iterdir()), [viejo])
            E.traer(base, E.SOBRECOSTOS, origen, viejo)
            self.assertEqual(list(carpeta.iterdir()), [destino])


if __name__ == "__main__":
    unittest.main()
