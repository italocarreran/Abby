# -*- coding: utf-8 -*-
"""El log no nombra celdas ni columnas, sino el dato (Italo, 2026-12-28)."""

import ast
from pathlib import Path
import re
import unittest

FUENTE = Path(__file__).resolve().parents[2] / "Revisor_Reliquidacion_15min.py"
# «C10», «E9:E», «AA:AC», «(J)». Las V9 a V16 son nombres de verificaciones.
CELDA = re.compile(r"\b(?!V\d)[A-Z]{1,2}\d+\b|\b[A-Z]{1,2}\d*:[A-Z]{1,2}\b|\([A-Z]\)")
# Falta que Italo diga como llamar a las tablas del cuadro 0.
PENDIENTES = {"V16"}


def textos(nodo):
    """Los textos fijos que se muestran, de cualquier dict o llamada."""
    for n in ast.walk(nodo):
        if isinstance(n, ast.Dict):
            for k, v in zip(n.keys, n.values):
                if getattr(k, "value", None) in ("desc", "titulo", "etiqueta", "seccion"):
                    yield from (x.value for x in ast.walk(v)
                                if isinstance(x, ast.Constant) and isinstance(x.value, str))
        elif isinstance(n, ast.Call) and getattr(n.func, "id", "") in ("_p4", "_cuadro"):
            indice = 1 if n.func.id == "_p4" else 2
            yield from (x.value for x in ast.walk(n.args[indice])
                        if isinstance(x, ast.Constant) and isinstance(x.value, str))


class TextosTests(unittest.TestCase):
    def test_sin_celdas(self):
        dicts = {n.targets[0].id: n.value
                 for n in ast.parse(FUENTE.read_text(encoding="utf-8")).body
                 if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "")
                 in ("VALORES", "VERIFICADORES")}
        revisados = [dicts["VALORES"]] + [
            v for k, v in zip(dicts["VERIFICADORES"].keys, dicts["VERIFICADORES"].values)
            if k.value not in PENDIENTES]
        todos = [t for nodo in revisados for t in textos(nodo)]
        self.assertGreater(len(todos), 50)
        self.assertEqual([t for t in todos if CELDA.search(t)], [])


if __name__ == "__main__":
    unittest.main()
