"""Pruebas de «Comprimir entregables».

    python Revisor_Relq/__15min__/revisor/test_comprimir.py
"""

from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock
import zipfile

_AQUI = Path(__file__).resolve()
for _p in (_AQUI.parents[2], _AQUI.parents[1]):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from revisor import comprimir as C


class ComprimirTests(unittest.TestCase):
    def test_nombre(self):
        for aamm, proceso, espera in (
                ("2605", "R01P", "mayo 2026 - Reliquidación 01 - Preliminar"),
                ("2604", "R01D", "abril 2026 - Reliquidación 01 - Definitivo"),
                ("2701", "R02D", "enero 2027 - Reliquidación 02 - Definitivo"),
                ("2605", "def", "mayo 2026 - Definitivo"),
                ("2605", "Especial", "mayo 2026 - Especial")):
            self.assertEqual(C.nombre_zip(aamm, proceso), f"Balance SSCC {espera}.zip")
        for aamm, proceso in (("", "R01P"), ("2605", "")):
            self.assertRaises(ValueError, C.nombre_zip, aamm, proceso)

    def test_contenido_y_versiones(self):
        with tempfile.TemporaryDirectory() as tmp:
            ent = Path(tmp) / "00 Entregables"
            for n in ("9_Pagos.csv", "0_CUADROS.xlsm", "~$0_CUADROS.xlsm", "x.tmp",
                      "01 Sobrecostos/Cálculo.xlsm", "02 Costo de Oportunidad/sub/co.csv",
                      "Antecedentes Sobrecostos y Costo de Oportunidad.zip",
                      "Balance SSCC mayo 2026 - Preliminar V1.zip"):
                (ent / n).parent.mkdir(parents=True, exist_ok=True)
                (ent / n).write_text(n * 50, encoding="utf-8")
            van = ["01 Sobrecostos/Cálculo.xlsm", "02 Costo de Oportunidad/sub/co.csv",
                   "0_CUADROS.xlsm", "9_Pagos.csv",
                   "Antecedentes Sobrecostos y Costo de Oportunidad.zip"]
            zip_ = ent / C.nombre_zip("2605", "R01P")
            self.assertEqual(C.comprimir(ent, zip_), (5, None))
            with zipfile.ZipFile(zip_) as z:
                self.assertIsNone(z.testzip())
                self.assertEqual(sorted(z.namelist()), van)

            primero = zip_.read_bytes()
            (ent / "9_Pagos.csv").write_text("corregido")
            n, v1 = C.comprimir(ent, zip_)
            self.assertEqual((n, v1.name), (5, f"{zip_.stem} - v1.zip"))
            self.assertEqual(v1.read_bytes(), primero)
            with zipfile.ZipFile(zip_) as z:
                self.assertEqual(sorted(z.namelist()), van)
                self.assertEqual(z.read("9_Pagos.csv"), b"corregido")
            self.assertEqual(C.comprimir(ent, zip_)[1].name, f"{zip_.stem} - v2.zip")

            antes = sorted(p.name for p in ent.iterdir())
            contenido = zip_.read_bytes()
            with mock.patch.object(zipfile.ZipFile, "write", side_effect=PermissionError):
                with self.assertRaisesRegex(OSError, "Cálculo.xlsm"):
                    C.comprimir(ent, zip_)
            self.assertEqual(zip_.read_bytes(), contenido)
            self.assertEqual(sorted(p.name for p in ent.iterdir()), antes)


if __name__ == "__main__":
    unittest.main()
