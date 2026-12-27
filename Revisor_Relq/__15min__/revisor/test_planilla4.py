# -*- coding: utf-8 -*-
"""Pruebas de V14 (modo 15 minutos): la planilla 4 contra sus orígenes."""

import ast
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

SUB = list(p4.SUBASTAS)
# {tipo: {empresa: (recibe, paga)}}
PAGOS = {
    "SC_SSCC": {"EMP_A": (1000.0, 400.0), "EMP_B": (0.0, 600.0)},
    "CO": {"EMP_A": (300.0, 300.0), "EMP_B": (500.0, 500.0)},
    "BESS": {"EMP_A": (0.0, 700.0), "EMP_B": (900.0, 200.0)},
    "CPF(+)": {"EMP_A": (1000.0, 0.0), "EMP_B": (0.0, 1000.0)},
    "CTF(-)": {"EMP_A": (500.0, 250.0), "EMP_B": (0.0, 250.0)},
    "CRA": {"EMP_A": (800.0, 300.0), "EMP_B": (0.0, 500.0)},
    "REA": {"EMP_A": (0.0, 450.0), "EMP_B": (450.0, 0.0)},
    "CO_ERNC": {"EMP_A": (640.0, 320.0), "EMP_B": (0.0, 320.0)},
}


def guardar(ruta, hojas):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nombre, celdas in hojas.items():
        ws = wb.create_sheet(nombre)
        for (f, c), v in celdas.items():
            ws.cell(f, c, v)
    wb.save(ruta)


def bloque(fila, col, tabla, tipo=None, titulos=("RECIBE", "PAGA", "NETO")):
    """Tabla empresa/recibe/paga/neto como la de los RESUMEN (col = recibe)."""
    c = {(fila, col - 1): "Empresa"}
    c.update({(fila, col + i): t for i, t in enumerate(titulos)})
    for i, (emp, (r, p)) in enumerate(sorted(tabla.items()), start=1):
        if tipo:
            c[(fila + i, col - 2)] = tipo
        c.update({(fila + i, col - 1): emp, (fila + i, col): r,
                  (fila + i, col + 1): p, (fila + i, col + 2): r - p})
    # El total de la fila 7, arriba de los encabezados.
    c[(fila - 1, col)] = sum(r for r, _ in tabla.values())
    c[(fila - 1, col + 1)] = sum(p for _, p in tabla.values())
    return c


class Base(unittest.TestCase):
    def setUp(self):
        p4.limpiar_cache()
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.log = []
        self.rutas = {}
        self.planilla4()

    def ruta(self, nombre):
        return Path(self.tmp.name, nombre)

    def planilla4(self, mes=2606, pagos=PAGOS, retiro_extra=()):
        hojas = {}
        for tipo, emps in pagos.items():
            c = {(1, 1): "Empresa", (1, 2): tipo, (2, 2): "RECIBE", (2, 3): "PAGA",
                 (2, 4): "Paga+Recibe"}
            filas = sorted(emps.items())
            filas.append(("TOTAL", (sum(v[0] for v in emps.values()),
                                    sum(v[1] for v in emps.values()))))
            for f, (emp, (r, p)) in enumerate(filas, start=3):
                c.update({(f, 1): emp, (f, 2): r, (f, 3): p, (f, 4): r - p})
            hojas[f"PAGO_EMPRESAS_{tipo}"] = c
        enc = ["Clave_Anio_Mes", "nombre_barra", "tension", "nombre_barra_cmg",
               "Suministrador", "Retiro", "clave", "Tipo_pago", "Tipo_ret", "pago"]
        ret = {(1, i): t for i, t in enumerate(enc, start=1)}
        filas = [(mes, emp, tipo, p / 2) for tipo, emps in pagos.items()
                 for emp, (_, p) in emps.items() if p for _ in range(2)]
        for f, (m, emp, tipo, v) in enumerate(filas + list(retiro_extra), start=2):
            ret.update({(f, 1): m, (f, 5): emp, (f, 8): tipo, (f, 10): v})
        hojas["PAGO_RETIRO"] = ret
        # EMP_A tiene dos centrales: el nombre va solo en la primera (combinada).
        hojas["PAGO_Configuracion"] = {
            (1, 1): "Bloque_15min", (1, 2): "EMP_A", (1, 4): "EMP_B",
            (2, 2): "C1", (2, 3): "C2", (2, 4): "C3",
            (3, 1): 1, (3, 2): 1000.0, (3, 3): 0, (3, 4): 200.0,
            (4, 1): 2, (4, 2): 0, (4, 3): 300.0, (4, 4): 300.0}
        hojas["Configuracion Empresa"] = {
            (1, 1): "Central", (1, 2): "Empresa", (2, 1): "C1", (2, 2): "EMP_A",
            (3, 1): "C3", (3, 2): "EMP_B"}
        self.rutas["p4"] = self.ruta("4_REMUNERACION_SC_CO_Y_Pagos_Retiros_2606_R01D.xlsx")
        guardar(self.rutas["p4"], hojas)
        p4.limpiar_cache()

    def correr(self, modo, **extra):
        c = {"modo": modo, "desc": modo, "archivo": "p4", "nombre": "X",
             "tolerancia": 150.0, "tolerancia_rel": 1e-7, **extra}
        return p4.comprobar(c, self.rutas, self.log.append)


class Planilla4Tests(Base):
    # --- la planilla 4 consigo misma ---------------------------------------
    def test_interna_cuadra(self):
        for modo in ("mes", "totales", "retiros", "configuracion"):
            with self.subTest(modo):
                self.assertEqual(self.correr(modo)["estado"], "OK", self.log)

    def test_retiros_de_otro_mes(self):
        self.planilla4(mes=2611)
        r = self.correr("mes")
        self.assertEqual(r["estado"], "NO CUADRA")
        self.assertIn("2611 en vez de 2606", r["difs"][0][0])

    def test_mes_anterior_solo_para_bess(self):
        self.planilla4(retiro_extra=[(2605, "EMP_A", "BESS", 1.0)])
        self.assertEqual(self.correr("mes")["estado"], "OK")
        self.planilla4(retiro_extra=[(2605, "EMP_A", "CRA", 1.0)])
        self.assertEqual(self.correr("mes")["estado"], "NO CUADRA")

    def test_mes_anterior_cruza_el_ano(self):
        self.assertEqual(p4.mes_anterior("2601"), "2512")

    def test_paga_distinta_en_retiros(self):
        self.planilla4(retiro_extra=[(2606, "EMP_B", "CRA", 200.0)])
        r = self.correr("retiros")
        self.assertEqual([d[0] for d in r["difs"]], ["PAGA CRA / EMP_B"])

    def test_recibe_distinta_de_paga(self):
        pagos = dict(PAGOS, CRA={"EMP_A": (800.0, 300.0), "EMP_B": (0.0, 100.0)})
        self.planilla4(pagos=pagos)
        self.assertEqual(self.correr("totales")["difs"][0][0], "CRA: RECIBE vs PAGA")

    # --- contra las otras planillas ----------------------------------------
    def planilla9(self, cambio=0.0):
        lineas = ["Clave_Anio_Mes,b,t,c,Suministrador,Retiro,clave,Tipo_pago,Tipo_ret,pago"]
        for tipo, emps in PAGOS.items():
            nombre = "C.Frec" if tipo == "SC_SSCC" else tipo
            lineas += [f"2606,B,1,B,{e},R,K,{nombre},R,{p + (cambio if tipo == 'BESS' else 0)}"
                       for e, (_, p) in emps.items()]
        lineas.append("2606,B,1,B,EMP_A,R,K,SCMT,R,9999")
        self.rutas["p9"] = self.ruta("9_Pagos_Retiros_2606.csv")
        self.rutas["p9"].write_text("\n".join(lineas), encoding="utf-8")

    def test_planilla9_con_cfrec_y_sin_scmt(self):
        self.planilla9()
        r = self.correr("retiros", archivo_b="p9", excluir=["SCMT", "OTRO"])
        self.assertEqual(r["estado"], "OK", self.log)

    def test_planilla9_descuadrada(self):
        self.planilla9(cambio=200.0)
        r = self.correr("retiros", archivo_b="p9", excluir=["SCMT", "OTRO"])
        self.assertEqual(r["n_difs"], 2)

    def subastas(self):
        t = {}
        for tipo in ("CPF(+)", "CTF(-)"):
            for e, (r, p) in PAGOS[tipo].items():
                a = t.get(e, (0.0, 0.0))
                t[e] = (a[0] + r, a[1] + p)
        return t

    def test_planilla3_elige_la_tabla_del_total(self):
        nada = {"EMP_A": (1.0, 1.0)}
        self.rutas["p3"] = self.ruta("3.xlsx")
        guardar(self.rutas["p3"], {"RESUMEN": {
            **bloque(8, 4, nada), **bloque(8, 12, nada), **bloque(8, 21, self.subastas())}})
        r = self.correr("resumen", archivo_b="p3", hoja="RESUMEN",
                        bloques=[{"tipo": "Subastas", "col": "U", "suma": SUB}])
        self.assertEqual(r["estado"], "OK", self.log)

    def p6(self, **k):
        self.rutas["p6"] = self.ruta("6.xlsx")
        guardar(self.rutas["p6"], {"RESUMEN": {
            **bloque(8, 5, k.get("rea", PAGOS["REA"]), "REA"),
            **bloque(8, 12, PAGOS["CO_ERNC"], "CO_ERNC")}})
        return self.correr("resumen", archivo_b="p6", hoja="RESUMEN",
                           bloques=[{"tipo": "REA", "col": "E"},
                                    {"tipo": "CO_ERNC", "col": "L"}])

    def test_planilla6_dos_tablas(self):
        self.assertEqual(self.p6()["estado"], "OK", self.log)

    def test_planilla6_una_empresa_distinta(self):
        r = self.p6(rea={"EMP_A": (0.0, 0.0), "EMP_B": (450.0, 450.0)})
        self.assertEqual(sorted(d[0] for d in r["difs"]),
                         ["PAGA REA / EMP_A", "PAGA REA / EMP_B"])

    def test_empresa_que_falta_en_la_4(self):
        r = self.p6(rea=dict(PAGOS["REA"], EMP_NUEVA=(300.0, 0.0)))
        self.assertEqual([d[0] for d in r["difs"]], ["RECIBE REA / EMP_NUEVA"])

    def test_planilla11_con_unidad_y_sin_columna_fija(self):
        self.rutas["p11"] = self.ruta("11.xlsx")
        guardar(self.rutas["p11"], {"Resumen": bloque(
            3, 3, PAGOS["BESS"], titulos=("RECIBE [$]", "PAGA [$]", "NETO [$]"))})
        r = self.correr("resumen", archivo_b="p11", hoja="Resumen",
                        bloques=[{"tipo": "BESS"}])
        self.assertEqual(r["estado"], "OK", self.log)

    def test_planilla11_antigua_sin_encabezados_reconocibles(self):
        self.rutas["p11"] = self.ruta("11.xlsm")
        c = bloque(8, 15, PAGOS["BESS"], titulos=("Acreedor", "Deudor", "Neto"))
        c.update({(8, 2): "BESS PARAMETRO", (9, 2): "BESS UNO", (9, 3): 5.0})
        guardar(self.rutas["p11"], {"Resumen": c})
        fija = {"empresa": "N", "recibe": "O", "paga": "P", "fila": 9}
        r = self.correr("resumen", archivo_b="p11", hoja="Resumen",
                        bloques=[{"tipo": "BESS", "fija": fija}])
        self.assertEqual(r["estado"], "OK", self.log)

    def test_resumen_que_no_se_reconoce_no_aprueba(self):
        self.rutas["p5"] = self.ruta("5.xlsx")
        guardar(self.rutas["p5"], {"RESUMEN": {(7, 4): 800.0, (7, 5): 800.0}})
        r = self.correr("resumen", archivo_b="p5", hoja="RESUMEN",
                        bloques=[{"tipo": "CRA", "col": "D"}])
        self.assertEqual(r["estado"], "SIN DATOS")

    def varios(self, texto):
        self.rutas["pv"] = self.ruta("pagos_varios_2606.csv")
        self.rutas["pv"].write_text(
            "Fecha_Hora,CONFIGURACION,Central,Pago,Tipo_pago,Bloque_15min\n" + texto,
            encoding="utf-8")
        return self.correr("centrales", archivo_b="pv", tipos=["CRA", "REA"])

    def test_centrales_por_empresa(self):
        base = "x,,C1,800,CRA,1\nx,,C3,450,REA,1\n"
        self.assertEqual(self.varios(base)["estado"], "OK", self.log)
        r = self.varios(base + "x,,C9,5,CRA,1\n")
        self.assertIn("C9", r["difs"][0][0])

    def test_planilla1_sin_los_edac(self):
        c, f = {}, 9
        for tipo, emps in PAGOS.items():
            for e, (r, p) in emps.items():
                c.update({(f, 2): tipo, (f, 3): e, (f, 4): r, (f, 5): -p})
                f += 1
        c.update({(f, 2): "EDAC-BF", (f, 3): "EMP_A", (f, 5): 777.0})
        self.rutas["p1"] = self.ruta("1.xlsx")
        guardar(self.rutas["p1"], {"01.SSCC_Recurso_Técnico": c})
        self.assertEqual(self.correr("cuadro1", archivo_b="p1")["estado"], "OK", self.log)

    def test_falta_un_archivo(self):
        r = self.correr("retiros", archivo_b="p9")
        self.assertEqual(r["estado"], "SIN DATOS")


class DiagnosticoTests(Base):
    """El resumen en palabras. Una sola planilla de origen (CRA, la 5)."""

    def resumen(self, cra=PAGOS["CRA"], varios="x,,C1,800,CRA,1\n", centrales=()):
        self.rutas["p5"] = self.ruta("5.xlsx")
        guardar(self.rutas["p5"], {"RESUMEN": bloque(8, 4, cra)})
        self.rutas["pv"] = self.ruta("pagos_varios_2606.csv")
        self.rutas["pv"].write_text(
            "Fecha_Hora,CONFIGURACION,Central,Pago,Tipo_pago,Bloque_15min\n" + varios,
            encoding="utf-8")
        if centrales:
            wb = openpyxl.load_workbook(self.rutas["p4"])
            for fila in centrales:
                wb["Configuracion Empresa"].append(fila)
            wb.save(self.rutas["p4"])
        base = {"tipo": "planilla4", "archivo": "p4", "tolerancia": 150.0,
                "tolerancia_rel": 1e-7}
        comps = [dict(base, modo="mes", desc="mes"),
                 dict(base, modo="centrales", desc="varios", nombre="pv", archivo_b="pv",
                      tipos=["CRA"]),
                 dict(base, modo="resumen", desc="CRA", nombre="P5", archivo_b="p5",
                      hoja="RESUMEN", bloques=[{"tipo": "CRA", "col": "D"}])]
        p4.limpiar_cache()
        detalle = [p4.comprobar(c, self.rutas, self.log.append) for c in comps]
        self.diag = diag.diagnosticar(comps, detalle, self.rutas)
        return "\n".join(self.diag.lineas)

    def test_si_todo_cuadra_no_hay_resumen(self):
        self.assertEqual(self.resumen(), "")

    def test_otro_mes_y_otro_reparto(self):
        self.planilla4(mes=2611)
        t = self.resumen(cra={"EMP_A": (800.0, 800.0), "EMP_B": (0.0, 0.0)})
        self.assertIn("retiros de otro mes: 2611", t)
        self.assertIn("EMP_B: $500 en la 4 y $0 en las otras (más $500)", t)
        self.assertIn("Pagan solo en la 4: EMP_B", t)
        self.assertIn("Calza con el punto 1", t)

    def test_otro_reparto_sin_otro_mes(self):
        t = self.resumen(cra={"EMP_A": (800.0, 700.0), "EMP_B": (0.0, 100.0)})
        self.assertNotIn("punto 1", t)
        self.assertIn("No cuadra con ninguna", t)

    def test_cambio_de_dueno_dice_la_central(self):
        cra = {"EMP_A": (300.0, 300.0), "EMP_B": (0.0, 500.0), "EMP_N": (500.0, 0.0)}
        t = self.resumen(
            cra=cra, varios="x,,C1,300,CRA,1\nx,,TER ANDINA U1,500,CRA,1\n",
            centrales=[("TER ANDINA U1", "EMP_A"), ("ANDINA-CTA_CAR", "EMP_N")])
        self.assertIn("$500 de CRA: la 4 se lo da a EMP_A y la planilla 5 a EMP_N", t)
        self.assertIn("Central TER ANDINA U1 (fila 4 de", t)
        self.assertIn("ANDINA-CTA_CAR (fila 5) con EMP_N", t)
        self.assertNotIn("Sin explicar", t)

    def test_dos_centrales_posibles_no_se_adivina(self):
        cra = {"EMP_A": (400.0, 300.0), "EMP_B": (0.0, 500.0), "EMP_N": (400.0, 0.0)}
        t = self.resumen(cra=cra, varios="x,,C1,400,CRA,1\nx,,C2,400,CRA,1\n",
                         centrales=[("C2", "EMP_A")])
        self.assertIn("No se pudo saber qué central", t)

    def registro(self, **k):
        return dict({"resultado": "NO CUADRA", "casos": self.diag.casos,
                     "impide": self.diag.impide, "saltados": {}}, **k)

    def test_nada_se_aprueba_solo(self):
        self.resumen(cra={"EMP_A": (300.0, 300.0), "EMP_B": (0.0, 500.0),
                          "EMP_N": (500.0, 0.0)},
                     varios="x,,C1,300,CRA,1\nx,,U1,500,CRA,1\n",
                     centrales=[("U1", "EMP_A")])
        self.assertEqual(len(self.diag.casos), 1)
        self.assertEqual(self.diag.impide, [])
        self.assertFalse(diag.aprobado_igual(self.registro()))
        self.assertFalse(diag.aprobado_igual({"resultado": "NO CUADRA"}))
        todos = {c["clave"]: {} for c in self.diag.casos}
        self.assertTrue(diag.aprobado_igual(self.registro(saltados=todos)))
        self.assertFalse(diag.aprobado_igual(
            self.registro(saltados=todos, resultado="NO SE PUDO")))

    def test_un_caso_por_central_y_hay_que_saltarlos_todos(self):
        # 750 = U1 + U2; C1 queda en EMP_A.
        self.planilla4(pagos=dict(PAGOS, CRA={"EMP_A": (1000.0, 300.0),
                                             "EMP_B": (0.0, 700.0)}))
        self.resumen(cra={"EMP_A": (250.0, 300.0), "EMP_B": (0.0, 700.0),
                          "EMP_N": (750.0, 0.0)},
                     varios="x,,C1,250,CRA,1\nx,,U1,400,CRA,1\nx,,U2,350,CRA,1\n",
                     centrales=[("U1", "EMP_A"), ("U2", "EMP_A")])
        self.assertEqual([c["texto"][:8] for c in self.diag.casos],
                         ["U1: $400", "U2: $350"])
        uno = {self.diag.casos[0]["clave"]: {}}
        self.assertFalse(diag.aprobado_igual(self.registro(saltados=uno)))

    def test_otro_mes_no_se_puede_saltar(self):
        self.planilla4(mes=2611)
        self.resumen(cra={"EMP_A": (0.0, 300.0), "EMP_B": (0.0, 500.0),
                          "EMP_N": (800.0, 0.0)})
        todos = {c["clave"]: {} for c in self.diag.casos}
        self.assertTrue(todos)
        self.assertTrue(self.diag.impide)
        self.assertFalse(diag.aprobado_igual(self.registro(saltados=todos)))

    def test_lo_saltado_se_hereda_solo_si_el_caso_es_igual(self):
        casos = [{"clave": "a|100"}, {"clave": "b|200"}]
        antes = {"saltados": {"a|100": {"usuario": "x"}, "b|199": {}}}
        self.assertEqual(diag.heredar_saltados(casos, antes), {"a|100": {"usuario": "x"}})
        self.assertEqual(diag.heredar_saltados(casos, None), {})

    def cuadro_de_pago(self, mover, saltar=True):
        """V15 con U1 (500 de CRA) saltada de EMP_A a EMP_N en V14 y ``mover``
        pesos ya corregidos en la planilla 1."""
        self.resumen(cra={"EMP_A": (300.0, 300.0), "EMP_B": (0.0, 500.0),
                          "EMP_N": (500.0, 0.0)},
                     varios="x,,C1,300,CRA,1\nx,,U1,500,CRA,1\n",
                     centrales=[("U1", "EMP_A")])
        reg = self.registro(saltados={c["clave"]: {} for c in self.diag.casos}
                            if saltar else {})
        pagos = dict(PAGOS, CRA={"EMP_A": (800.0 - mover, 300.0), "EMP_B": (0.0, 500.0),
                                 "EMP_N": (mover, 0.0)})
        c, f = {}, 9
        for tipo, emps in pagos.items():
            for e, (r, p) in emps.items():
                c.update({(f, 2): tipo, (f, 3): e, (f, 4): r, (f, 5): -p})
                f += 1
        self.rutas["p1"] = self.ruta(f"1_{mover}.xlsx")
        guardar(self.rutas["p1"], {"01.SSCC_Recurso_Técnico": c})
        self.log.clear()
        return p4.comprobar({"modo": "cuadro1", "desc": "1", "archivo": "p4",
                             "archivo_b": "p1", "nombre": "P1", "tolerancia": 150.0,
                             "tolerancia_rel": 1e-7,
                             "saltados": diag.cambios_saltados(reg)},
                            self.rutas, self.log.append)["estado"]

    def test_v15_acepta_lo_saltado_ya_corregido(self):
        self.assertEqual(self.cuadro_de_pago(500.0), "OK", self.log)
        self.assertIn("ya corregido en la planilla 1: U1", "\n".join(self.log))

    def test_v15_avisa_lo_saltado_sin_corregir(self):
        self.assertEqual(self.cuadro_de_pago(0.0), "OK", self.log)
        self.assertIn("OJO, saltado en V14 y falta corregirlo", "\n".join(self.log))

    def test_si_cambian_las_partes_es_otro_caso(self):
        a, b = (diag._caso("PAGA", "CRA, REA", "P5, P6", "A", "B", 3000.0, partes=p)["clave"]
                for p in ((1000.0, 2000.0), (2000.0, 1000.0)))
        self.assertNotEqual(a, b)
        s = diag.cambios_saltados({"casos": [{"clave": a, "texto": "x"}], "saltados": {a: {}}})
        self.assertEqual((s[0]["monto"], s[0]["tipos"]), (3000.0, {"CRA", "REA"}))

    def test_v15_no_acepta_lo_que_no_se_salto(self):
        self.assertEqual(self.cuadro_de_pago(500.0, saltar=False), "NO CUADRA")
        self.assertEqual(self.cuadro_de_pago(780.0), "NO CUADRA")

    def cambio(self, **k):
        x = {"tol": 150.0, "rel": 1e-7, "empresas": 90}
        return diag.cambios_de_suministrador(dict(x, **k))

    def test_retiros_que_pasan_a_otro_suministrador(self):
        # A conserva parte de sus retiros: no es un cambio de nombre.
        uno = {"A": (9000.0, 5000.0), "B": (1000.0, 5000.0)}
        self.assertEqual(self.cambio(difs=uno), [("A", "B", 4000.0)])
        dos = {"A": (9000.0, 5000.0), "B": (0.0, 3000.0), "C": (100.0, 1100.0)}
        self.assertEqual(self.cambio(difs=dos), [("A", "B + C", 4000.0)])

    def test_otra_prorrata_no_es_cambio_de_suministrador(self):
        uno = {"A": (9000.0, 5000.0), "B": (1000.0, 5000.0)}
        self.assertIsNone(self.cambio(difs=uno, empresas=7))
        muchas = {f"E{i}": (1000.0 * i, 1000.0 * i + (-1) ** i * (500 + 200 * i))
                  for i in range(1, 11)}
        self.assertIsNone(self.cambio(difs=muchas))
        self.assertIsNone(self.cambio(difs={"A": (9000.0, 5000.0), "B": (0.0, 1000.0)}))

    def test_central_sola_o_combinada_no_se_adivina(self):
        self.assertEqual(diag.centrales_del_monto({"A": 1000, "B": 600, "C": 400}, 1000), [])
        self.assertEqual(diag.centrales_del_monto({"A": 1000, "B": 600, "C": 300}, 900),
                         ["B", "C"])

    def test_planilla_con_otro_total_no_se_da_por_buena(self):
        self.resumen(cra={"EMP_A": (800.0, 700.0), "EMP_B": (0.0, 100.0)})
        base = {"tipo": "planilla4", "archivo": "p4", "tolerancia": 150.0,
                "tolerancia_rel": 1e-7, "modo": "resumen", "hoja": "RESUMEN"}

        def texto(rea):
            self.rutas["p6"] = self.ruta(f"6_{rea}.xlsx")
            guardar(self.rutas["p6"], {"RESUMEN": bloque(
                8, 5, {"EMP_A": (0.0, rea), "EMP_B": (rea, 0.0)})})
            comps = [dict(base, desc="5", nombre="P5", archivo_b="p5",
                          bloques=[{"tipo": "CRA", "col": "D"}]),
                     dict(base, desc="6", nombre="P6", archivo_b="p6",
                          bloques=[{"tipo": "REA", "col": "E"}])]
            detalle = [p4.comprobar(c, self.rutas, self.log.append) for c in comps]
            return "\n".join(diag.diagnosticar(comps, detalle, self.rutas).lineas)

        self.assertIn("Con la planilla 6 sí cuadra", texto(450.0))
        self.assertNotIn("sí cuadra", texto(2450.0))

    def test_suministrador_con_otro_nombre(self):
        t = self.resumen(cra={"EMP_A": (800.0, 300.0), "EMP_Z": (0.0, 500.0)})
        self.assertIn("$500 que PAGA EMP_B en la 4 y EMP_Z en la planilla 5", t)
        self.assertEqual([c["texto"] for c in self.diag.casos],
                         ["$500 de CRA, los paga EMP_B en la 4 y EMP_Z en la planilla 5"])
        self.assertNotIn("Cambia lo que PAGA", t)

    def test_total_distinto(self):
        t = self.resumen(cra={"EMP_A": (2000.0, 1500.0), "EMP_B": (0.0, 500.0)})
        self.assertIn("CRA, RECIBE: $800 en la 4 y $2.000 en la planilla 5", t)
        self.assertNotIn("Cambio de empresa", t)

    def test_recibe_sin_pareja_queda_sin_explicar(self):
        t = self.resumen(cra={"EMP_A": (0.0, 300.0), "EMP_B": (500.0, 500.0),
                              "EMP_N": (300.0, 0.0)})
        self.assertIn("Sin explicar", t)
        self.assertIn("CRA, EMP_A recibe $800 en la 4 y $0 en la planilla 5", t)

    def test_falta_la_planilla(self):
        self.resumen()
        del self.rutas["p5"]
        c = {"tipo": "planilla4", "archivo": "p4", "modo": "resumen", "desc": "CRA 5",
             "archivo_b": "p5", "nombre": "P5"}
        r = p4.comprobar(c, self.rutas, self.log.append)
        self.assertIn("- CRA 5", "\n".join(diag.diagnosticar([c], [r], self.rutas).lineas))


class DefinicionTests(unittest.TestCase):
    def test_las_comprobaciones_del_revisor_usan_modos_que_existen(self):
        fuente = (RAIZ / "Revisor_Reliquidacion_15min.py").read_text(encoding="utf-8")
        modos = [n.args[0].value for n in ast.walk(ast.parse(fuente))
                 if isinstance(n, ast.Call) and getattr(n.func, "id", "") == "_p4"]
        self.assertEqual(set(modos), set(p4.MODOS))


class RepartoTests(Base):
    """V12: el pagos_varios repartido con la prorrata contra el RESUMEN."""

    BLOQUES = [{"tipo": "Subastas", "col": "U", "suma": SUB, "horaria": True}]

    def armar(self, pagos, prorrata, paga, mes=2606):
        """pagos: [(fecha, bloque, monto)]; prorrata: {bloque: (EMP_A, EMP_B)}."""
        self.rutas["pv"] = self.ruta(f"pagos_varios_{mes}.csv")
        self.rutas["pv"].write_text(
            "Fecha_Hora,CONFIGURACION,Central,Pago,Tipo_pago,Bloque_15min\n"
            + "".join(f"{f},,C1,{v},CPF(+),{b}\n" for f, b, v in pagos)
            + "01/06/2026 00:00,,C1,999,CRA,1\n", encoding="utf-8-sig")
        self.rutas["p3"] = self.ruta("3_REMUNERACION_SUBASTAS.xlsx")
        # A la derecha de la prorrata, tras una vacía, van montos que no son de ella.
        c = {(8, 2): "Hora", (8, 3): "EMP_A", (8, 4): "EMP_B", (8, 6): "EMP_A"}
        for f, (b, (x, y)) in enumerate(sorted(prorrata.items()), start=9):
            c.update({(f, 2): b, (f, 3): x, (f, 4): y, (f, 6): 5000.0})
        total = sum(paga)
        guardar(self.rutas["p3"], {"PRORRATA_RETIROS": c, "RESUMEN": bloque(8, 21, {
            "EMP_A": (total, paga[0]), "EMP_B": (0.0, paga[1])})})
        p4.limpiar_cache()

    def reparto(self):
        c = {"modo": "reparto", "desc": "reparto", "archivo": "pv", "archivo_b": "p3",
             "nombre": "P3", "hoja": "RESUMEN", "bloques": self.BLOQUES,
             "tolerancia": 150.0, "tolerancia_rel": 1e-7}
        return p4.comprobar(c, self.rutas, self.log.append)

    PRORRATA = {1: (1.0, 0.0), 2: (0.5, 0.5), 3: (0.5, 0.5), 4: (0.0, 1.0)}

    def test_hora_repartida_en_sus_cuartos_cuadra(self):
        self.armar([("01/06/2026 00:00", b, 1000.0) for b in (1, 2, 3, 4)],
                   self.PRORRATA, (2000.0, 2000.0))
        self.assertEqual(self.reparto()["estado"], "OK")

    def test_hora_en_el_primer_cuarto_no_cuadra_aunque_el_total_calce(self):
        self.armar([("01/06/2026 00:00", 1, 4000.0)], self.PRORRATA, (2000.0, 2000.0))
        r = self.reparto()
        self.assertEqual((r["estado"], r["n_difs"]), ("NO CUADRA", 2))
        self.assertTrue(any("primer cuarto" in x for x in self.log))

    def test_pago_en_un_bloque_sin_prorrata(self):
        self.armar([("01/06/2026 00:00", b, 1000.0) for b in (1, 2, 3, 9)],
                   self.PRORRATA, (2000.0, 1000.0))
        self.assertIn("sin prorrata", self.reparto()["difs"][0][0])

    def test_septiembre_descuenta_la_hora_que_no_existe(self):
        # El 06/09/2026 parte a la 01:00: su primer cuarto es el 481, no el 485.
        self.armar([("06/09/2026 01:00", 485, 4000.0)],
                   {481: (1.0, 0.0), 485: (0.0, 1.0)}, (4000.0, 0.0), mes=2609)
        self.assertEqual(self.reparto()["estado"], "OK")

    def test_sin_prorrata_pegada(self):
        self.armar([("01/06/2026 00:00", 1, 1.0)], self.PRORRATA, (1.0, 0.0))
        guardar(self.rutas["p3"], {"PRORRATA_RETIROS": {(1, 1): "x"}})
        p4.limpiar_cache()
        self.assertEqual(self.reparto()["estado"], "SIN DATOS")


if __name__ == "__main__":
    unittest.main()
