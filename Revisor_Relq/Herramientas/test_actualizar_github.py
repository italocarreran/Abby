# -*- coding: utf-8 -*-
"""Actualizar_desde_GitHub.py: que trae, que deja fuera y las casillas."""

import importlib.util
import io
import tempfile
import time
import tkinter as tk
import unittest
import zipfile
from pathlib import Path
from unittest import mock

AQUI = Path(__file__).resolve().parent


def _modulo():
    spec = importlib.util.spec_from_file_location(
        "actualizar_github", AQUI / "Actualizar_desde_GitHub.py")
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo


def _hay_ventana():
    try:
        tk.Tk().destroy()
        return True
    except tk.TclError:
        return False


def _zip(archivos):
    datos = io.BytesIO()
    with zipfile.ZipFile(datos, "w") as z:
        for ruta, contenido in archivos.items():
            z.writestr(f"Abby-main/{ruta}", contenido)
    return datos.getvalue()


REUC = "Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py"
REVISOR_15 = "Revisor_Relq/Revisor_Reliquidacion_15min.py"
LECTORES = "Revisor_Relq/__15min__/revisor/lectores.py"

REMOTOS = {
    REVISOR_15: b"nuevo\n",
    LECTORES: b"nuevo\n",
    REUC: b"nuevo\n",
    "Revisor_Relq/__comun__/config.py": b"igual\n",
    "README.md": b"no va",
    "generar_interfaces.py": b"no va",
    "Revisor_Relq/README.md": b"no va",
    "Revisor_Relq/__Horario__/revisor/test_estado.py": b"no va",
    "docs/a.md": b"no va",
    "__config__/config.json": b"nunca",
}

LOCALES = {
    REVISOR_15: b"viejo\n",
    REUC: b"viejo\n",
    "Revisor_Relq/__comun__/config.py": b"igual\r\n",
    "__config__/config.json": b"mio",
}


def _carpeta_local(base):
    for ruta, contenido in LOCALES.items():
        (base / ruta).parent.mkdir(parents=True, exist_ok=True)
        (base / ruta).write_bytes(contenido)


class TestComparar(unittest.TestCase):

    def test_apunta_a_este_repositorio(self):
        m = _modulo()
        self.assertEqual((m.DUENO, m.REPO, m.RAMA_POR_DEFECTO),
                         ("italocarreran", "Abby", "main"))
        self.assertEqual(m.AQUI, AQUI.parents[1])

    def test_encuentra_la_carpeta_del_proyecto(self):
        m = _modulo()
        base = Path("proyecto")
        for esta in (base / "Revisor_Relq" / "Herramientas",
                     base / "Herramientas", base):
            self.assertEqual(m.carpeta_proyecto(esta), base, esta)

    def test_config_adentro_o_la_de_antes(self):
        m = _modulo()
        with tempfile.TemporaryDirectory() as carpeta:
            base = Path(carpeta)
            with mock.patch.object(m, "AQUI", base):
                nueva = base / "Revisor_Relq" / "__config__"
                self.assertEqual(m.carpeta_config(), nueva)
                (base / "__config__").mkdir()
                self.assertEqual(m.carpeta_config(), base / "__config__")
                nueva.mkdir(parents=True)
                self.assertEqual(m.carpeta_config(), nueva)

    def test_solo_lo_que_se_ocupa_para_correr(self):
        m = _modulo()
        for dentro in (REVISOR_15, LECTORES, REUC, "Revisor_Relq/__comun__/config.py",
                       "Revisor_Relq/Herramientas/Comparador_Etapas.py",
                       "Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py"):
            self.assertTrue(m.en_alcance(dentro), dentro)
        for fuera in ("README.md", "BITACORA.md", "generar_interfaces.py",
                      "docs/a.md", "scripts/verificar.sh",
                      "Revisor_Relq/Herramientas/README.md",
                      "Revisor_Relq/__comun__/test_config.py",
                      "Revisor_Relq/.vscode/settings.json",
                      "Revisor_Relq/__pycache__/a.pyc",
                      "__config__/config.json", "00_Salidas/a.xlsx"):
            self.assertFalse(m.en_alcance(fuera), fuera)

    def test_no_queda_fuera_ningun_programa_del_repositorio(self):
        """Un .py nuevo que no sea prueba ni utilidad de desarrollo tiene que
        viajar: si se crea otra carpeta de programas, sumarla al alcance."""
        m = _modulo()
        raiz = AQUI.parents[1]
        fuera = set()
        for ruta in raiz.rglob("*.py"):
            relativa = ruta.relative_to(raiz).as_posix()
            if ({"__config__", "00_Salidas", ".venv", "venv", ".git"}
                    & set(relativa.split("/")) or ruta.name.startswith("test_")):
                continue
            if not m.en_alcance(relativa):
                fuera.add(relativa)
        self.assertEqual(fuera - {"generar_interfaces.py"}, set())

    def test_compara_y_aplica(self):
        m = _modulo()
        remotos = m.archivos_del_zip(_zip(REMOTOS))
        with tempfile.TemporaryDirectory() as carpeta:
            base = Path(carpeta)
            _carpeta_local(base)
            # config.py solo difiere en el fin de linea: no es un cambio.
            self.assertEqual(m.comparar(remotos, base), {
                REVISOR_15: "Modificado", LECTORES: "Nuevo", REUC: "Modificado"})
            m.aplicar(remotos, [LECTORES, REUC], base)
            self.assertEqual((base / LECTORES).read_bytes(), b"nuevo\n")
            self.assertEqual((base / REUC).read_bytes(), b"nuevo\n")
            self.assertEqual((base / REVISOR_15).read_bytes(), b"viejo\n")
            self.assertEqual((base / "__config__/config.json").read_bytes(), b"mio")


@unittest.skipUnless(_hay_ventana(), "sin pantalla")
class TestVentana(unittest.TestCase):

    def setUp(self):
        self.m = _modulo()
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        _carpeta_local(self.base)
        for nombre, valor in (("AQUI", self.base),
                              ("bajar_zip", lambda rama: _zip(REMOTOS)),
                              ("listar_ramas", lambda: ["main", "claude/una-rama"])):
            parche = mock.patch.object(self.m, nombre, valor)
            parche.start()
            self.addCleanup(parche.stop)
        self.root = tk.Tk()
        self.addCleanup(self.root.destroy)
        self.v = self.m.Ventana(self.root)
        # Al abrir solo carga las ramas; no revisa hasta elegir una.
        self._esperar(lambda: "claude/una-rama" in self.v.combo.cget("values"))
        self.assertEqual(self.v.cambios, {})
        self.v.combo.event_generate("<<ComboboxSelected>>")
        self._esperar(lambda: self.v.cambios)

    def _esperar(self, condicion, segundos=5):
        fin = time.time() + segundos
        while time.time() < fin:
            self.root.update()
            if condicion():
                return
            time.sleep(0.02)
        self.fail("no se cumplio a tiempo")

    def test_todo_marcado_y_las_carpetas_marcan_lo_de_adentro(self):
        v, m = self.v, self.m
        carpeta = v.item_de["Revisor_Relq/__15min__"]
        self.assertEqual(v.marcados, {REVISOR_15, LECTORES, REUC})
        self.assertFalse(v.arbol.item(carpeta, "open"))
        # Una carpeta marca solo lo suyo, no lo de la otra version.
        v.alternar("Revisor_Relq/__Horario__/")
        self.assertEqual(v.marcados, {REVISOR_15, LECTORES})
        v.alternar(LECTORES)
        self.assertTrue(v.arbol.item(carpeta, "text").startswith(m.VACIO))
        self.assertTrue(v.arbol.item(v.item_de["Revisor_Relq"], "text")
                        .startswith(m.PARCIAL))

    def test_actualizar_escribe_solo_lo_marcado(self):
        self.v.alternar(REVISOR_15)
        with mock.patch.object(self.m.messagebox, "askyesno", return_value=True):
            self.v.actualizar()
            self._esperar(lambda: not self.v.ocupado)
        self.assertEqual((self.base / LECTORES).read_bytes(), b"nuevo\n")
        self.assertEqual((self.base / REVISOR_15).read_bytes(), b"viejo\n")
        self.assertEqual(set(self.v.cambios), {REVISOR_15})

    def test_si_falla_la_revision_no_queda_marcada_la_anterior(self):
        def sin_red(rama):
            raise OSError("sin red")
        with mock.patch.object(self.m, "bajar_zip", sin_red), \
                mock.patch.object(self.m.messagebox, "showerror"):
            self.v.revisar()
            self._esperar(lambda: not self.v.ocupado)
        self.assertEqual(self.v.marcados, set())
        self.assertEqual(str(self.v.btn_aplicar.cget("state")), "disabled")


if __name__ == "__main__":
    unittest.main()
