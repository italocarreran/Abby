"""Pruebas de donde se buscan las planillas 3, 5 y 6 y de como se deja una sola.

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
VIEJO = "3_REMUNERACIÓN_SUBASTAS_E_ID_2601_R01P.xlsm"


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

    def dejar_una(self):
        E.ejecutar(*E.plan(self.base, E.PLANILLAS, *E.ubicar(self.base, E.PLANILLAS, P3)))
        return sorted(p.relative_to(self.base) for p in self.base.rglob("*.xls*"))

    def test_mes_nuevo_solo_en_entregables(self):
        r = self.crear(self.ent, 1000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertIsNone(E.aviso(*E.ubicar(self.base, E.PLANILLAS, P3)))
        self.assertEqual(E.plan(self.base, E.PLANILLAS, r, None), (None, []))

    def test_falta(self):
        self.assertIsNone(E.buscar(self.base, E.PLANILLAS, P3))
        self.assertIsNone(E.aviso(None, None))

    def test_solo_en_planilla_9_se_sigue_usando_y_se_mueve(self):
        r = self.crear(self.p9, 1000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertEqual(E.aviso(None, r), "SIGUE EN 04 Planilla 9")
        self.assertEqual(self.dejar_una(), [Path(E.CARPETA_ENT, NOMBRE)])
        self.assertEqual((self.ent / NOMBRE).stat().st_mtime, 1000)

    def test_mas_nueva_en_planilla_9_reemplaza_a_la_copia_vieja(self):
        self.crear(self.ent, 1000)
        r = self.crear(self.p9, 2000)
        self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
        self.assertEqual(self.dejar_una(), [Path(E.CARPETA_ENT, NOMBRE)])
        self.assertIn("Planilla 9 2000", (self.ent / NOMBRE).read_text(encoding="utf-8"))

    def test_mas_nueva_con_otro_nombre_borra_la_vieja(self):
        self.crear(self.ent, 1000, VIEJO)
        self.crear(self.p9, 2000)
        self.assertEqual(self.dejar_una(), [Path(E.CARPETA_ENT, NOMBRE)])

    def test_igual_o_mas_vieja_en_planilla_9_manda_entregables(self):
        for fecha_p9 in (1000, 1999, 2001):          # 2001: dentro de la tolerancia
            r = self.crear(self.ent, 2000)
            self.crear(self.p9, fecha_p9)
            self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
            self.assertEqual(self.dejar_una(), [Path(E.CARPETA_ENT, NOMBRE)])
            self.assertIn("Entregables", (self.ent / NOMBRE).read_text(encoding="utf-8"))

    def test_una_copia_de_windows_no_le_gana_al_original(self):
        copia = NOMBRE.replace(".xlsm", " - copia.xlsm")
        for con_copia, con_original in ((self.ent, self.p9), (self.p9, self.ent)):
            c = self.crear(con_copia, 2000, copia)
            r = self.crear(con_original, 1000)
            self.assertEqual(E.buscar(self.base, E.PLANILLAS, P3), r)
            self.assertEqual(self.dejar_una(), sorted(
                [Path(E.CARPETA_ENT, NOMBRE), c.relative_to(self.base)]))
            c.unlink()
            (self.ent / NOMBRE).unlink()

    def test_sobrecostos_se_mueve_y_los_csv_quedan(self):
        antigua = self.base / "01 Sobrecostos"
        antigua.mkdir()
        nombre = "Cálculo_SobrecostosSSCC_2601_15min_R01P.xlsm"
        r = self.crear(antigua, 1000, nombre)
        csv = self.crear(antigua, 1000, "SC_CfrecSinFD_2601.csv")
        patron = r"^calculo_sobrecostossscc_"
        self.assertEqual(E.buscar(self.base, E.SOBRECOSTOS, patron), r)
        par = E.ubicar(self.base, E.SOBRECOSTOS, patron)
        self.assertEqual(E.aviso(*par), "SIGUE EN 01 Sobrecostos")
        # 00 Entregables/01 Sobrecostos no existe: se crea.
        E.ejecutar(*E.plan(self.base, E.SOBRECOSTOS, *par))
        nuevo = self.ent / "01 Sobrecostos" / nombre
        self.assertEqual(E.ubicar(self.base, E.SOBRECOSTOS, patron), (nuevo, None))
        self.assertTrue(csv.exists())

    def test_sin_carpeta_entregables_no_se_mueve(self):
        self.ent.rmdir()
        r = self.crear(self.p9, 1000)
        with self.assertRaises(ValueError):
            E.plan(self.base, E.PLANILLAS, None, r)
        self.assertTrue(r.exists())

    def test_si_falla_el_movimiento_no_se_borra_nada(self):
        viejo = self.crear(self.ent, 1000, VIEJO)
        self.crear(self.p9, 2000)
        mover, borrar = E.plan(self.base, E.PLANILLAS, *E.ubicar(self.base, E.PLANILLAS, P3))
        mover[0].unlink()
        with self.assertRaises(OSError):
            E.ejecutar(mover, borrar)
        self.assertTrue(viejo.exists())


if __name__ == "__main__":
    unittest.main()
