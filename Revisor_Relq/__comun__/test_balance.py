# -*- coding: utf-8 -*-
"""Pruebas de __comun__/balance.py (recuadro «Balance del caso» de los dos
Revisores)."""

from pathlib import Path
import sys
import tempfile
import unittest

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

from __comun__ import balance as B
from __comun__ import salidas as _sal

RPRE, RDEF = "R01P", "R01D"
VIEJO_PRE, VIEJO_DEF = "Reliquidación Preliminar", "Reliquidación Definitiva"


class NombresTests(unittest.TestCase):
    def test_aamm_ida_y_vuelta(self):
        self.assertEqual(B.aamm_de("2026", "Enero"), "2601")
        self.assertEqual(B.aamm_de("2025", "Diciembre"), "2512")
        self.assertEqual(B.ano_mes_de("2601"), ("2026", "Enero"))
        self.assertEqual(B.aamm_de("", "Enero"), "")
        self.assertEqual(B.ano_mes_de("2613"), ("", ""))
        self.assertEqual(B.ano_mes_de(None), ("", ""))

    def test_nombre_y_clave(self):
        self.assertEqual(B.nombre_balance("2026", "Enero", "Definitivo"),
                         "2026_Enero_Definitivo")
        self.assertEqual(B.clave_balance("2601", "Definitivo"), "2601_Definitivo")
        self.assertEqual(B.clave_balance("2601", ""), "2601")
        self.assertEqual(B.partir_clave("2601_R01P"), ("2601", "R01P"))
        self.assertEqual(B.partir_clave("2601"), ("2601", ""))
        self.assertEqual(B.nombre_de_clave("2601_R01P"), "2026_Enero_R01P")

    def test_anos_incluyen_los_recordados(self):
        self.assertEqual(B.anos_disponibles(2026), ["2025", "2026"])
        self.assertEqual(B.anos_disponibles(2026, extra=["2024"]),
                         ["2024", "2025", "2026"])

    def test_procesos(self):
        self.assertEqual(B.procesos_de({}), [RPRE, RDEF])
        cfg = {"procesos": ["R02P", "r02p", " mal   nombre_! ", ""]}
        self.assertEqual(B.procesos_de(cfg), [RPRE, RDEF, "R02P", "mal nombre"])
        self.assertEqual(B.con_proceso_nuevo({}, " Definitivo "),
                         ("Definitivo", ["Definitivo"]))
        self.assertEqual(B.con_proceso_nuevo(cfg, "r01d"), (RDEF, None))
        self.assertEqual(B.con_proceso_nuevo(cfg, "reliquidación definitiva"),
                         (RDEF, None))
        self.assertEqual(B.con_proceso_nuevo({}, "  "), ("", None))

    def test_un_proceso_con_balance_guardado_sigue_en_la_lista(self):
        # Los del 15 min de antes: «Definitivo» dejo de ser fijo.
        cfg = {"carpetas_por_balance": {"2601_Definitivo": "X"},
               "proceso": "Preliminar"}
        self.assertEqual(B.procesos_de(cfg), [RPRE, RDEF, "Definitivo", "Preliminar"])

    def test_clave_con_espacios_ida_y_vuelta(self):
        clave = B.clave_balance("2601", "Definitivo 2")
        self.assertEqual(B.partir_clave(clave), ("2601", "Definitivo 2"))
        self.assertEqual(B.limpiar_proceso("Definitivo 2"), "Definitivo 2")

    def test_proceso_en_el_nombre(self):
        self.assertEqual(
            B.proceso_en_el_nombre("T:/2601_r01d/02 CASO"), RDEF)
        self.assertEqual(B.proceso_en_el_nombre("T:/2601/02 CASO RELIQUIDACION"), "")
        self.assertEqual(
            B.proceso_en_el_nombre("T:/Definitivo 2", ["Definitivo", "Definitivo 2"]),
            "Definitivo 2")
        self.assertEqual(B.proceso_en_el_nombre(f"T:/{RPRE} y {RDEF}"), "")


class CarpetasTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)
        self.pre = self.d / "2601 Preliminar" / "02 CASO RELIQUIDACION"
        self.dfn = self.d / "2601 Definitivo" / "02 CASO RELIQUIDACION"
        self.pre.mkdir(parents=True)
        self.dfn.mkdir(parents=True)

    def tearDown(self):
        self.tmp.cleanup()

    def test_carpeta_por_balance(self):
        cfg = {"carpetas_por_balance": {"2601_Preliminar": str(self.pre)}}
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", "Preliminar"), str(self.pre))
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", "Definitivo"), "")

    def test_carpeta_vieja_por_mes_si_el_nombre_dice_el_proceso(self):
        cfg = {"carpetas_por_mes": {"2601": str(self.dfn)}, "procesos": ["Definitivo"]}
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", "Definitivo"), str(self.dfn))
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", RPRE), "")
        self.assertEqual(B.carpeta_sin_proceso(cfg, "2601"), "")

    def test_carpeta_vieja_sin_proceso_se_ofrece_hasta_que_tiene_balance(self):
        cfg = {"carpetas_por_mes": {"2601": str(self.dfn)}}
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", RDEF), "")
        self.assertEqual(B.carpeta_sin_proceso(cfg, "2601"), str(self.dfn))
        self.assertEqual(B.carpeta_sin_proceso(cfg, "2602"), "")
        cfg["carpetas_por_balance"] = {f"2601_{RDEF}": str(self.dfn)}
        self.assertEqual(B.carpeta_sin_proceso(cfg, "2601"), "")

    def test_origen_del_estado(self):
        dfn, pre = str(self.dfn), str(self.pre)
        cfg = {"carpetas_por_mes": {"2601": dfn}}
        self.assertEqual(B.origen_del_estado(cfg, f"2601_{RDEF}", dfn), "2601")
        self.assertEqual(B.origen_del_estado(cfg, f"2601_{RPRE}", pre), "")
        # Ya anotado: no se hereda de nuevo (si no, «Reiniciar» reviviria).
        cfg["carpetas_por_balance"] = {f"2601_{RDEF}": dfn}
        self.assertEqual(B.origen_del_estado(cfg, f"2601_{RDEF}", dfn), "")
        # La carpeta pasa de un proceso a otro del mismo mes.
        cfg["carpetas_por_balance"] = {"2601_Definitivo": dfn}
        self.assertEqual(B.origen_del_estado(cfg, f"2601_{RDEF}", dfn), "2601_Definitivo")
        self.assertEqual(B.origen_del_estado(cfg, f"2602_{RDEF}", dfn), "")

    def test_carpeta_que_ya_no_existe(self):
        cfg = {"carpetas_por_balance": {"2601_Preliminar": str(self.d / "no")}}
        self.assertEqual(B.carpeta_del_balance(cfg, "2601", "Preliminar"), "")

    def test_una_carpeta_es_de_un_solo_balance(self):
        cfg = {"carpetas_por_balance": {"2601_Preliminar": str(self.pre),
                                        "2512_Definitivo": "X"}}
        self.assertEqual(B.balance_de_la_carpeta(cfg, self.pre), "2601_Preliminar")
        nuevas = B.carpetas_con(cfg, "2601_Definitivo", str(self.pre))
        self.assertEqual(nuevas, {"2601_Definitivo": str(self.pre),
                                  "2512_Definitivo": "X"})


class EstadoPorBalanceTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.raiz = Path(self.tmp.name)
        self.dir_mes = lambda aamm, crear=False: _sal.carpeta_mes(self.raiz, aamm, crear=crear)

    def tearDown(self):
        self.tmp.cleanup()

    def test_ruta_del_estado(self):
        mes = self.raiz / "2026" / "01 Enero"
        self.assertEqual(B.dir_balance(self.dir_mes, "2601"), mes)
        self.assertEqual(B.dir_balance(self.dir_mes, "2601_Definitivo"),
                         mes / "Definitivo")
        self.assertFalse((mes / "Definitivo").exists())
        B.dir_balance(self.dir_mes, "2601_Definitivo", crear=True)
        self.assertTrue((mes / "Definitivo").is_dir())

    def test_hereda_copiando_sin_pisar(self):
        mes = self.dir_mes("2601", crear=True)
        (mes / "a.json").write_text("viejo", encoding="utf-8")
        (mes / "b.json").write_text("viejo", encoding="utf-8")
        destino = B.dir_balance(self.dir_mes, "2601_Definitivo", crear=True)
        (destino / "b.json").write_text("nuevo", encoding="utf-8")
        copiados = B.heredar_estado(
            self.dir_mes, "2601_Definitivo", "2601", ["a.json", "b.json", "c.json"])
        self.assertEqual(copiados, ["a.json"])
        self.assertEqual((destino / "a.json").read_text(encoding="utf-8"), "viejo")
        self.assertEqual((destino / "b.json").read_text(encoding="utf-8"), "nuevo")
        self.assertTrue((mes / "a.json").exists())        # no se movio
        self.assertEqual(B.heredar_estado(self.dir_mes, "2601_X", "", ["a.json"]), [])


class RenombrarProcesosTests(unittest.TestCase):
    """Lo guardado con los nombres largos pasa a R01P / R01D sin perderse."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.raiz = Path(self.tmp.name)
        self.dir_mes = lambda aamm, crear=False: _sal.carpeta_mes(self.raiz, aamm, crear=crear)

    def tearDown(self):
        self.tmp.cleanup()

    def _estado(self, clave, texto=None):
        ruta = B.dir_balance(self.dir_mes, clave, crear=texto is not None) / "a.json"
        if texto is not None:
            ruta.write_text(texto, encoding="utf-8")
        return ruta.read_text(encoding="utf-8") if ruta.exists() else None

    def test_pasa_carpetas_abierto_lista_y_estado(self):
        self._estado(f"2601_{VIEJO_DEF}", "def")
        self._estado(f"2512_{VIEJO_PRE}", "pre")
        cfg = {"proceso": VIEJO_PRE, "ultimo_mes": "2512",
               "procesos": ["Definitivo", VIEJO_DEF],
               "carpetas_por_balance": {f"2601_{VIEJO_DEF}": "X", "2601_Definitivo": "Y"}}
        cambios = B.renombrar_procesos(cfg, self.dir_mes, ["a.json"])
        self.assertEqual(cambios, {
            "proceso": RPRE, "procesos": ["Definitivo"],
            "carpetas_por_balance": {"2601_R01D": "X", "2601_Definitivo": "Y"}})
        self.assertEqual(self._estado("2601_R01D"), "def")
        self.assertEqual(self._estado("2512_R01P"), "pre")
        self.assertEqual(self._estado(f"2601_{VIEJO_DEF}"), "def")   # no se borra
        cfg.update(cambios)
        self.assertEqual(B.procesos_de(cfg), [RPRE, RDEF, "Definitivo"])
        self.assertEqual(B.renombrar_procesos(cfg, self.dir_mes, ["a.json"]), {})

    def test_con_los_dos_nombres_no_pisa(self):
        cfg = {"proceso": VIEJO_DEF, "ultimo_mes": "2601",
               "carpetas_por_balance": {f"2601_{VIEJO_DEF}": "X", "2601_R01D": "Y"}}
        self.assertEqual(B.renombrar_procesos(cfg, self.dir_mes, ["a.json"]), {})

    def test_sin_nada_guardado(self):
        self.assertEqual(B.renombrar_procesos({}, self.dir_mes, ["a.json"]), {})
        self.assertEqual(list(self.raiz.iterdir()), [])


class BloqueoTests(unittest.TestCase):
    def test_bloquear_y_desbloquear(self):
        with tempfile.TemporaryDirectory() as d:
            self.assertIsNone(B.info_bloqueo(d))
            B.bloquear(d, "PC_usuaria")
            info = B.info_bloqueo(d)
            self.assertEqual(info["quien"], "PC_usuaria")
            self.assertTrue(info["cuando"])
            self.assertTrue(B.desbloquear(d))
            self.assertIsNone(B.info_bloqueo(d))
            self.assertFalse(B.desbloquear(d))
        self.assertIsNone(B.info_bloqueo(""))


if __name__ == "__main__":
    unittest.main()
