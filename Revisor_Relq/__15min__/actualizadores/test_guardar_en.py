"""Pruebas de «Guardar en otra carpeta» de Actualiza_datos.py, con un xlwings
falso: sin Excel.

    python Revisor_Relq/__15min__/actualizadores/test_guardar_en.py
"""

import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
import test_pagos_varios  # noqa: E402,F401  (falsea tkinter)

_spec = importlib.util.spec_from_file_location("act_datos_g", AQUI / "Actualiza_datos.py")
ad = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(ad)


class GuardarEnTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.rutas = {}
        for clave, nombre in (("p3", "3_x.xlsm"), ("sscc_desempeno", "SSCC.xlsx")):
            (self.dir / nombre).write_text("x")
            self.rutas[clave] = str(self.dir / nombre)
        self.log = []

    def correr(self, guardar_en=None, falla=None):
        self.app, self.destino, origen = (mock.MagicMock() for _ in range(3))
        self.app.books.open.side_effect = [self.destino, origen]
        self.destino.save.side_effect = falla
        xw = mock.MagicMock()
        xw.App.return_value = self.app
        with mock.patch.dict(sys.modules, xlwings=xw), mock.patch.object(ad, "aplicar_mapeo"):
            return ad.ejecutar_actualizacion(self.dir, "p3", True, False, self.log.append,
                                             rutas=self.rutas, guardar_en=guardar_en)

    def solo_lectura(self):
        return self.app.books.open.call_args_list[0].kwargs["read_only"]

    def test_en_su_lugar(self):
        self.assertEqual(self.correr(), (True, [self.dir / "3_x.xlsm"]))
        self.destino.save.assert_called_once_with(None)
        self.assertFalse(self.solo_lectura())

    def test_en_otra_carpeta_no_toca_el_original(self):
        otra = self.dir / "local" / "3_x.xlsm"
        self.assertEqual(self.correr(otra), (True, [otra]))
        self.destino.save.assert_called_once_with(str(otra))
        self.assertTrue(self.solo_lectura())

    def test_si_no_se_pudo_guardar_queda_abierto(self):
        r = self.correr(falla=OSError("se cortó"))
        self.assertEqual(r, (False, [self.dir / "3_x.xlsm"]))
        self.destino.close.assert_not_called()
        self.app.quit.assert_not_called()
        self.assertTrue(self.app.api.Visible)
        self.assertIn("Guardar como", "\n".join(self.log))


if __name__ == "__main__":
    unittest.main()
