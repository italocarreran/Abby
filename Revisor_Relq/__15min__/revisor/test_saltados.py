# -*- coding: utf-8 -*-
"""Pruebas de la revisión de lo saltado en V14 contra el cuadro 0 (V16)."""

from pathlib import Path
import sys
import tempfile
import unittest

RAIZ = Path(__file__).resolve().parents[2]
REVISOR = Path(__file__).resolve().parents[1]
for carpeta in (RAIZ, REVISOR):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))

import openpyxl

from revisor import diagnostico_planilla4 as diag
from revisor import planilla4 as p4
from revisor import saltados

HOJA = "01.SSCC_Recurso_Técnico"
TIPOS = ["CRA", "REA"]


class SaltadosTests(unittest.TestCase):
    def setUp(self):
        p4.limpiar_cache()
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def guardar(self, nombre, hojas):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for hoja, celdas in hojas.items():
            ws = wb.create_sheet(hoja)
            for celda, v in celdas.items():
                ws[celda] = v
        wb.save(self.dir / nombre)
        return self.dir / nombre

    def revisar(self, casos, pagos, en_1=None, reemplazos=(), tabla=()):
        """pagos y en_1: {tipo: {empresa: (recibe, paga)}}. reemplazos: la A y la
        C del cuadro 0; tabla: EMPRESAS!H:I."""
        hojas = {}
        for t, emps in pagos.items():
            c = {"B1": t, "B2": "RECIBE", "C2": "PAGA"}
            for f, (e, (r, p)) in enumerate(emps.items(), start=3):
                c.update({f"A{f}": e, f"B{f}": r, f"C{f}": p})
            hojas[f"PAGO_EMPRESAS_{t}"] = c
        uno, f = {}, 9
        for t, emps in (en_1 or pagos).items():
            for e, (r, p) in emps.items():
                uno.update({f"B{f}": t, f"C{f}": e, f"D{f}": r, f"E{f}": -p})
                f += 1
        cero, emp = {}, {"H1": "Reemplazada", "I1": "Reemplazante"}
        for f, (a, b) in enumerate(reemplazos, start=9):
            cero.update({f"A{f}": a, f"C{f}": b})
        for f, (a, b) in enumerate(tabla, start=2):
            emp.update({f"H{f}": a, f"I{f}": b})
        reg = {"casos": casos, "saltados": {c["clave"]: {} for c in casos}}
        r = saltados.revisar(
            self.guardar("0.xlsx", {HOJA: cero, "EMPRESAS": emp}),
            self.guardar("1.xlsx", {HOJA: uno}), self.guardar("4.xlsx", hojas),
            diag.cambios_saltados(reg), TIPOS, 150.0, lambda *_: None)
        self.assertEqual(set(r), {c["clave"] for c in casos})
        self.corregidos = saltados.corregidos(reg, {"revision_saltados": r})
        return [r[c["clave"]] for c in casos]

    CASO = diag._caso("RECIBE", "CRA", "P5", "AES_GENER", "Eléctrica Ventanas", 5000.0, "U1")
    PAGOS = {"CRA": {"AES_GENER": (5000.0, 0.0), "OTRA": (0.0, 5000.0)}}
    PASA = [("AES_GENER", "Eléctrica Ventanas"), ("OTRA", "OTRA")]

    def test_el_reemplazo_del_cuadro_0_lo_corrige(self):
        r, = self.revisar([self.CASO], self.PAGOS, reemplazos=self.PASA)
        self.assertTrue(r["ok"], r)
        self.assertIn("AES_GENER pasa a Eléctrica Ventanas", r["texto"])
        self.assertTrue(self.corregidos[1])

    def test_las_dos_empresas_terminan_en_una_tercera(self):
        r, = self.revisar([self.CASO], self.PAGOS, reemplazos=[("AES_GENER", "NUEVA")],
                          tabla=[("Eléctrica Ventanas", "NUEVA")])
        self.assertTrue(r["ok"], r)

    def test_sin_reemplazo_sigue_pendiente(self):
        r, = self.revisar([self.CASO], self.PAGOS, reemplazos=[("AES_GENER", "AES_GENER")])
        self.assertFalse(r["ok"])
        self.assertIn("no reemplaza a AES_GENER", r["texto"])
        self.assertFalse(self.corregidos[1])

    def test_reemplazo_a_otra_empresa(self):
        r, = self.revisar([self.CASO], self.PAGOS, reemplazos=[("AES_GENER", "NUEVA")])
        self.assertFalse(r["ok"])
        self.assertIn("a NUEVA, que no es", r["texto"])

    def test_no_vale_si_arrastra_plata_que_no_se_salto(self):
        # Otra central de AES_GENER, o lo que paga como suministrador.
        for pagos in ({"CRA": {"AES_GENER": (7000.0, 0.0)}},
                      {"CRA": {"AES_GENER": (5000.0, 0.0)}, "REA": {"AES_GENER": (0.0, 2000.0)}}):
            r, = self.revisar([self.CASO], pagos, reemplazos=self.PASA)
            self.assertFalse(r["ok"])
            self.assertIn("mueve también $2.000,00", r["texto"])

    def test_avisa_los_tipos_que_v14_no_compara(self):
        r, = self.revisar([self.CASO], dict(self.PAGOS, CO={"AES_GENER": (900.0, 0.0)}),
                          reemplazos=self.PASA)
        self.assertTrue(r["ok"])
        self.assertIn("$900,00 más", r["texto"])

    def test_corregido_en_la_planilla_1(self):
        r, = self.revisar([self.CASO], self.PAGOS, reemplazos=[("OTRA", "OTRA")],
                          en_1={"CRA": {"Eléctrica Ventanas": (5000.0, 0.0),
                                        "OTRA": (0.0, 5000.0)}})
        self.assertEqual(r, {"ok": True, "texto": "corregido en la planilla 1"})

    def test_dos_centrales_y_un_pago_de_la_misma_empresa(self):
        casos = [diag._caso("RECIBE", "CRA", "P5", "AES_GENER", "Eléctrica Ventanas", m, u)
                 for m, u in ((3000.0, "U1"), (2000.0, "U2"))]
        casos.append(diag._caso("PAGA", "REA", "P6", "AES_GENER", "Eléctrica Ventanas", 800.0))
        pagos = {"CRA": {"AES_GENER": (5000.0, 0.0)}, "REA": {"AES_GENER": (0.0, 800.0)}}
        self.assertTrue(all(r["ok"] for r in self.revisar(casos, pagos, reemplazos=self.PASA)))
        # Uno solo saltado: el reemplazo se llevaria tambien los otros.
        self.assertFalse(self.revisar(casos[:1], pagos, reemplazos=self.PASA)[0]["ok"])

    def test_sin_revision_vigente_no_hay_corregidos(self):
        reg = {"saltados": {"x": {}}}
        self.assertEqual(saltados.corregidos(reg, None), ([], False))
        self.assertEqual(saltados.corregidos({}, None), ([], False))


if __name__ == "__main__":
    unittest.main()
