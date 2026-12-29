"""Pruebas de donde se buscan las planillas 3, 5 y 6.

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
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.base = Path(self._tmp.name)
        self.ent = self.base / E.CARPETA_ENT
        self.p9 = self.base / E.PLANILLAS[1][0]
        self.ent.mkdir()
        self.p9.mkdir()

    def tearDown(self):
        self._tmp.cleanup()

    def crear(self, carpeta, fecha, nombre=NOMBRE):
        r = carpeta / nombre
        r.write_text(f"{carpeta.name} {fecha}", encoding="utf-8")
        os.utime(r, (fecha, fecha))
        return r

    def test_mes_nuevo_solo_en_entregables(self):
        r = self.crear(self.ent, 1000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertIsNone(E.aviso(*E.ubicar(self.base, E.PLANILLAS, P3)))

    def test_falta(self):
        self.assertIsNone(E.buscar(self.base, E.PLANILLAS, P3))
        self.assertIsNone(E.aviso(None, None))

    def test_solo_en_planilla_9_se_sigue_usando(self):
        r = self.crear(self.p9, 1000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertEqual(E.aviso(None, r), "SIGUE EN 04 Planilla 9")

    def test_mas_nueva_en_planilla_9(self):
        ent = self.crear(self.ent, 1000)
        r = self.crear(self.p9, 2000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertEqual(E.aviso(ent, r), "MÁS NUEVO EN 04 Planilla 9")

    def test_igual_o_mas_vieja_en_planilla_9_manda_entregables(self):
        for fecha_p9 in (1000, 1999, 2001):          # 2001: dentro de la tolerancia
            r = self.crear(self.ent, 2000)
            antigua = self.crear(self.p9, fecha_p9)
            self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
            self.assertEqual(E.aviso(r, antigua), "REPETIDO EN 04 Planilla 9")

    def test_una_copia_de_windows_no_le_gana_al_original(self):
        copia = NOMBRE.replace(".xlsm", " - copia.xlsm")
        for con_copia, con_original in ((self.ent, self.p9), (self.p9, self.ent)):
            c = self.crear(con_copia, 2000, copia)
            r = self.crear(con_original, 1000)
            self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
            c.unlink()
            r.unlink()

    def test_sobrecostos(self):
        antigua = self.base / "01 Sobrecostos"
        antigua.mkdir()
        nombre = "Cálculo_SobrecostosSSCC_2601_15min_R01P.xlsm"
        patron = r"^calculo_sobrecostossscc_"
        r = self.crear(antigua, 1000, nombre)
        self.assertEqual(E.buscar(self.base, E.SOBRECOSTOS, patron), r)
        self.assertEqual(E.aviso(None, r), "SIGUE EN 01 Sobrecostos")
        nueva = self.ent / "01 Sobrecostos"
        nueva.mkdir()
        n = self.crear(nueva, 2000, nombre)
        self.assertEqual(E.ubicar(self.base, E.SOBRECOSTOS, patron), (n, r))
        self.assertEqual(E.buscar(self.base, E.SOBRECOSTOS, patron), n)


if __name__ == "__main__":
    unittest.main()
