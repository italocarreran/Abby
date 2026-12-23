# -*- coding: utf-8 -*-
"""Pruebas de revisor/cambio_hora.py (aviso del recuadro «Balance del caso»
del Revisor 15 min)."""

from pathlib import Path
import sys
import unittest

REVISOR = Path(__file__).resolve().parents[1]
if str(REVISOR) not in sys.path:
    sys.path.insert(0, str(REVISOR))

from revisor import cambio_hora as CH


class CambioHoraTests(unittest.TestCase):
    def test_bloques_del_mes(self):
        self.assertEqual(CH.bloques_del_mes("2601"), 31 * 96)
        self.assertEqual(CH.bloques_del_mes("2602"), 28 * 96)
        self.assertEqual(CH.bloques_del_mes("2604"), 30 * 96 + 4)
        self.assertEqual(CH.bloques_del_mes("2609"), 30 * 96 - 4)

    def test_descripcion(self):
        self.assertIn("Sin cambio de hora", CH.describir_periodo("2601"))
        self.assertIn("se atrasa la hora", CH.describir_periodo("2604"))
        self.assertIn("se adelanta la hora", CH.describir_periodo("2609"))

    def test_regla_sin_tzdata_da_lo_mismo(self):
        for mes in (4, 9):
            regla = CH._cambios_por_regla(2026, mes)
            real = CH.cambios_de_hora(2026, mes)
            self.assertEqual([c.fecha for c in regla], [c.fecha for c in real])


if __name__ == "__main__":
    unittest.main()
