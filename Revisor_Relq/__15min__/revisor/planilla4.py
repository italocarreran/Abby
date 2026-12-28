# -*- coding: utf-8 -*-
"""V14 (modo 15 minutos): la planilla 4 contra las planillas de donde sale.
Tambien el reparto por suministrador del pagos_varios (V12, ver ``_reparto``).

La planilla 4 de 15 minutos no se parece a la horaria: no tiene la hoja
VERIFICADORES. Trae

  PAGO_EMPRESAS_<tipo>   B1 tipo; A3:D empresa, RECIBE, PAGA, neto; fila TOTAL
  PAGO_RETIRO            una fila por retiro: A mes, E suministrador, H tipo, J pago
  PAGO_Configuracion     bloque x (empresa, central) de SC_SSCC + CO
  Configuracion Empresa  A central, B empresa

y la arma el prorrateador (Balance_SSCC, desarrollo/prorrateo_externo). Aca se
compara por empresa y tipo de pago: lo que RECIBE cada empresa y lo que PAGA
cada suministrador. No conoce la ventana: recibe las rutas y devuelve datos.

Una tabla de pagos es ``{(clave_tipo, clave_empresa): monto}``; los nombres tal
como vienen se guardan aparte para los mensajes.
"""

import datetime
from pathlib import Path
import re

from __comun__ import excel_xml as _excel_xml
from __comun__.texto import clave_mayusculas as clave
from __comun__.texto import suave
from revisor import cambio_hora as _cambio_hora
from revisor.archivos import fmt_monto, mtime
from revisor.lectores import (
    col_letra, col_letra_a_num, leer_columnas_rapido, ubicar_hoja_xml,
)

PREFIJO_EMPRESAS = "PAGO_EMPRESA"
HOJA_RETIRO = "PAGO_RETIRO"
HOJA_CONFIG = "PAGO_Configuracion"
HOJA_PRORRATA = "PRORRATA_RETIROS"
HOJA_CENTRALES = "Configuracion Empresa"
# El mismo pago se llama C.Frec en la 9 y SC_SSCC en la 4.
RENOMBRES = {"C.FREC": "SC_SSCC"}
SUBASTAS = ("CPF(+)", "CPF(-)", "CSF(+)", "CSF(-)", "CTF(+)", "CTF(-)")

_CACHE = {}         # (que, ruta, mtime) -> lectura; se comparte entre comprobaciones


class SinDatos(Exception):
    """No se pudo leer lo que hace falta: la comprobacion queda SIN DATOS."""


def limpiar_cache():
    _CACHE.clear()


def _recordar(que, ruta, leer):
    k = (que, str(ruta), mtime(ruta))
    if k not in _CACHE:
        _CACHE[k] = leer()
    return _CACHE[k]


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _texto(v):
    return isinstance(v, str) and bool(v.strip())


def _es_total(v):
    return suave(v).startswith("total")


def clave_tipo(tipo):
    k = clave(tipo)
    return clave(RENOMBRES.get(k, k))


class Pagos:
    """Montos por (tipo, empresa), con los nombres originales."""

    def __init__(self):
        self.montos, self.tipos, self.empresas = {}, {}, {}

    def sumar(self, tipo, empresa, monto):
        t, e = clave_tipo(tipo), clave(empresa)
        self.tipos.setdefault(t, RENOMBRES.get(clave(tipo), str(tipo).strip()))
        self.empresas.setdefault(e, str(empresa).strip())
        self.montos[(t, e)] = self.montos.get((t, e), 0.0) + float(monto)

    def solo(self, tipos, juntar=None):
        """Los de esos tipos. Con ``juntar`` quedan todos bajo ese nombre."""
        ks = {clave_tipo(t) for t in tipos}
        r = Pagos()
        r.tipos, r.empresas = dict(self.tipos), dict(self.empresas)
        if juntar:
            r.tipos[clave_tipo(juntar)] = juntar
        for (t, e), v in self.montos.items():
            if t in ks:
                k = (clave_tipo(juntar) if juntar else t, e)
                r.montos[k] = r.montos.get(k, 0.0) + v
        return r


# =============================================================================
#  LECTURA
# =============================================================================
def _columnas(ruta, hoja, cols, fila, log):
    d = leer_columnas_rapido(ruta, hoja, cols, fila, log)
    if d is None:
        raise SinDatos(f"no se pudo leer {hoja} de {Path(ruta).name}")
    return d


def _hojas(ruta):
    import zipfile
    try:
        with zipfile.ZipFile(str(ruta)) as z:
            return ubicar_hoja_xml(z, "#1")[1]
    except (OSError, zipfile.BadZipFile) as e:
        raise SinDatos(f"no se pudo abrir {Path(ruta).name}: {e}")


def leer_empresas(ruta, log):
    """(recibe, paga, totales) de las hojas PAGO_EMPRESAS_*.
    totales: {tipo: (recibe, paga)} de la fila TOTAL."""
    def leer():
        recibe, paga, totales = Pagos(), Pagos(), {}
        hojas = [h for h in _hojas(ruta) if h.upper().startswith(PREFIJO_EMPRESAS)]
        if not hojas:
            raise SinDatos(f"{Path(ruta).name} no tiene hojas {PREFIJO_EMPRESAS}S_*")
        for h in hojas:
            d = _columnas(ruta, h, ["A", "B", "C"], 1, log)
            tipo = d["B"].get(1)
            if not _texto(tipo):
                raise SinDatos(f"la hoja {h} no tiene el tipo de pago en B1")
            if clave(d["B"].get(2)) != "RECIBE" or clave(d["C"].get(2)) != "PAGA":
                raise SinDatos(f"la hoja {h} no tiene RECIBE en B2 y PAGA en C2")
            for f in sorted(x for x in d["A"] if x >= 3):
                emp, r, p = d["A"][f], d["B"].get(f, 0.0), d["C"].get(f, 0.0)
                if not _texto(emp) or not _num(r) or not _num(p):
                    continue
                if _es_total(emp):
                    totales[clave_tipo(tipo)] = (float(r), float(p))
                    continue
                recibe.sumar(tipo, emp, r)
                paga.sumar(tipo, emp, p)
        return recibe, paga, totales
    return _recordar("empresas", ruta, leer)


def leer_retiros(ruta, log):
    """(paga, meses) de PAGO_RETIRO (planilla 4) o del csv de la planilla 9:
    las dos tienen las mismas columnas. meses: {(mes, clave_tipo): n filas}."""
    def leer():
        d = _columnas(ruta, HOJA_RETIRO, ["A", "E", "H", "J"], 1, log)
        if (clave(d["E"].get(1)), clave(d["H"].get(1)), clave(d["J"].get(1))) != (
                "SUMINISTRADOR", "TIPOPAGO", "PAGO"):
            raise SinDatos(f"{Path(ruta).name}: se esperaba Suministrador en E, "
                           "Tipo_pago en H y pago en J")
        paga, meses = Pagos(), {}
        for f, tipo in d["H"].items():
            emp, v = d["E"].get(f), d["J"].get(f)
            if f == 1 or not _texto(tipo) or emp is None or not _num(v):
                continue
            paga.sumar(tipo, emp, v)
            mes = d["A"].get(f)
            mes = str(int(mes)) if _num(mes) else str(mes or "(vacío)").strip()
            k = (mes, clave_tipo(tipo))
            meses[k] = meses.get(k, 0) + 1
        if not paga.montos:
            raise SinDatos(f"{Path(ruta).name} no trae pagos por retiro")
        return paga, meses
    return _recordar("retiros", ruta, leer)


def leer_configuracion(ruta, log):
    """{clave_empresa: monto} de PAGO_Configuracion (SC_SSCC + CO). La fila 1
    trae la empresa, combinada sobre todas sus centrales."""
    def leer():
        enc = _excel_xml.leer_columnas_rapido(
            ruta, HOJA_CONFIG, _excel_xml.expandir_columnas("B:ZZ"), 1, log, fila_fin=2)
        if enc is None:
            raise SinDatos(f"no se pudo leer {HOJA_CONFIG} de {Path(ruta).name}")
        dueno, actual = {}, None
        for n in range(2, 1 + max((col_letra_a_num(c) for c in enc if enc[c]), default=0)):
            c = col_letra(n)
            actual = enc[c].get(1, actual)
            if 2 in enc[c] and actual is not None:
                dueno[c] = actual
        if not dueno:
            raise SinDatos(f"{HOJA_CONFIG} no trae empresas en la fila 1")
        d = _columnas(ruta, HOJA_CONFIG, list(dueno), 3, log)
        suma = {}
        for c, emp in dueno.items():
            suma[clave(emp)] = (suma.get(clave(emp), 0.0)
                                + sum(v for v in d[c].values() if _num(v)))
        return suma
    return _recordar("configuracion", ruta, leer)


def leer_filas_central(ruta, log):
    """[(fila, central, empresa)] de «Configuracion Empresa» de la planilla 4."""
    def leer():
        d = _columnas(ruta, HOJA_CENTRALES, ["A", "B"], 2, log)
        return [(f, c, d["B"][f]) for f, c in sorted(d["A"].items())
                if _texto(c) and _texto(d["B"].get(f))]
    return _recordar("centrales", ruta, leer)


def leer_montos_central(ruta, log):
    """{(clave_tipo, central): monto} del pagos_varios."""
    return {k: v for k, (_, v) in _leer_varios(ruta, log).items()}


def _leer_varios(ruta, log):
    """{(clave_tipo, central): (tipo, monto)} del pagos_varios."""
    def leer():
        d = _columnas(ruta, "(csv)", ["C", "D", "E"], 1, log)
        if (clave(d["C"].get(1)), clave(d["D"].get(1)), clave(d["E"].get(1))) != (
                "CENTRAL", "PAGO", "TIPOPAGO"):
            raise SinDatos(f"{Path(ruta).name}: se esperaba Central, Pago y Tipo_pago en C:E")
        suma = {}
        for f, v in d["D"].items():
            cen, tipo = d["C"].get(f), d["E"].get(f)
            if not _num(v) or cen is None or not _texto(tipo):
                continue
            k = (clave_tipo(tipo), str(cen))
            suma[k] = (suma.get(k, (tipo,))[0], suma.get(k, (tipo, 0.0))[1] + v)
        return suma
    return _recordar("varios", ruta, leer)


def leer_por_central(ruta, ruta_p4, log):
    """(recibe, sin_dueno) del pagos_varios: cada central se pasa a su empresa
    con «Configuracion Empresa» de la planilla 4. sin_dueno: {central: monto}."""
    dueno = {clave(c): e for _, c, e in leer_filas_central(ruta_p4, log)}
    recibe, sin_dueno = Pagos(), {}
    for (_, cen), (tipo, v) in _leer_varios(ruta, log).items():
        emp = dueno.get(clave(cen))
        if emp is None:
            sin_dueno[cen] = sin_dueno.get(cen, 0.0) + v
        else:
            recibe.sumar(tipo, emp, v)
    return recibe, sin_dueno


def ubicar_tablas(d, fila_max=20):
    """Las tablas RECIBE/PAGA de una hoja, de izquierda a derecha:
    [{"fila", "empresa", "recibe", "paga"}] (letras de columna).

    El encabezado puede llevar la unidad («RECIBE [$]»). La empresa es la
    columna con texto mas cercana a la izquierda. «Paga+Recibe» es el neto."""
    enc = {}
    for c, filas in d.items():
        for f, v in filas.items():
            if f <= fila_max and _texto(v) and "+" not in v:
                m = re.match(r"(RECIBE|PAGA)\b", suave(v).upper())
                if m:
                    enc[(f, col_letra_a_num(c))] = m.group(1)
    tablas, usadas = [], set()
    for (f, n), que in sorted(enc.items()):
        if (f, n) in usadas:
            continue
        otro = next((n + k for k in (1, 2) if enc.get((f, n + k)) not in (None, que)),
                    None)
        if otro is None:
            continue
        for m in range(n - 1, 0, -1):
            col = d.get(col_letra(m), {})
            if sum(1 for x, v in col.items() if x > f and _texto(v)) >= 1:
                usadas |= {(f, n), (f, otro)}
                rec, pag = (n, otro) if que == "RECIBE" else (otro, n)
                tablas.append({"fila": f, "empresa": col_letra(m),
                               "recibe": col_letra(rec), "paga": col_letra(pag)})
                break
    return sorted(tablas, key=lambda t: col_letra_a_num(t["recibe"]))


def leer_resumen(ruta, hoja, bloques, log):
    """``_leer_resumen`` una sola vez por archivo: el diagnostico lo vuelve a
    pedir. Los avisos se repiten siempre en el log."""
    def leer():
        avisos = []
        return (*_leer_resumen(ruta, hoja, bloques, avisos.append), avisos)
    recibe, paga, avisos = _recordar(("resumen", hoja, str(bloques)), ruta, leer)
    for a in avisos:
        log(a)
    return recibe, paga


def _leer_resumen(ruta, hoja, bloques, log):
    """(recibe, paga) por empresa del RESUMEN de las planillas 3, 5, 6 y 11.

    bloques: [{"tipo": "REA", "col": "E"}]. ``col`` es la columna del total
    (fila 7) que ya usan V9, V10 y V11 y dice cual de las tablas es; sin
    ``col``, la hoja tiene que traer una sola.
    ``fija``: donde esta la tabla si los encabezados no alcanzan para ubicarla,
    {"empresa", "recibe", "paga", "fila"} con la fila de la primera empresa."""
    d = _columnas(ruta, hoja, _excel_xml.expandir_columnas("A:AZ"), 1, log)
    tablas = ubicar_tablas(d)
    recibe, paga = Pagos(), Pagos()
    for b in bloques:
        col = b.get("col")
        calzan = [t for t in tablas if not col or col in (t["recibe"], t["paga"])]
        fija = b.get("fija")
        if len(calzan) != 1 and fija and any(
                f >= fija["fila"] and _texto(v) and _num(d[fija["recibe"]].get(f))
                and _num(d[fija["paga"]].get(f))
                for f, v in d[fija["empresa"]].items()):
            calzan = [dict(fija, fila=fija["fila"] - 1)]
        if len(calzan) != 1:
            vistas = ", ".join(f"{t['recibe']}/{t['paga']} (fila {t['fila']})"
                               for t in tablas) or "ninguna"
            raise SinDatos(
                f"{Path(ruta).name}, {hoja}: no se ubicó la tabla de {b['tipo']}"
                + (f" en la columna {col}" if col else "")
                + f". Tablas RECIBE/PAGA encontradas: {vistas}")
        t = calzan[0]
        n = 0
        for f in sorted(x for x in d[t["empresa"]] if x > t["fila"]):
            emp = d[t["empresa"]][f]
            if not _texto(emp) or _es_total(emp):
                continue
            r, p = d[t["recibe"]].get(f), d[t["paga"]].get(f)
            if not _num(r) and not _num(p):
                continue
            recibe.sumar(b["tipo"], emp, r if _num(r) else 0.0)
            paga.sumar(b["tipo"], emp, p if _num(p) else 0.0)
            n += 1
        if not n:
            raise SinDatos(f"{Path(ruta).name}, {hoja}: la tabla de {b['tipo']} "
                           f"({t['recibe']}/{t['paga']}) no trae montos por empresa")
        log(f"        {b['tipo']}: empresa {t['empresa']}, recibe {t['recibe']}, "
            f"paga {t['paga']}, {n} fila(s)")
    return recibe, paga


def leer_cuadro1(ruta, log):
    """(recibe, paga) de 01.SSCC_Recurso_Técnico: B tipo, C empresa, D y E."""
    d = _columnas(ruta, "01.SSCC_Recurso_Técnico", ["B", "C", "D", "E"], 9, log)
    recibe, paga = Pagos(), Pagos()
    for f, tipo in d["B"].items():
        emp = d["C"].get(f)
        if not _texto(tipo) or not _texto(emp):
            continue
        for pagos, col in ((recibe, "D"), (paga, "E")):
            v = d[col].get(f, 0.0)
            pagos.sumar(tipo, emp, v if _num(v) else 0.0)
    return recibe, paga


# =============================================================================
#  COMPARACION
# =============================================================================
def se_pasa(a, b, tol, tol_rel):
    """True si a y b difieren en mas que la tolerancia (pesos o relativa)."""
    return abs(a - b) > max(tol, tol_rel * max(abs(a), abs(b)))


def comparar(p4, otro, que, nombre, tol, tol_rel, log, mio="P4"):
    """Compara dos ``Pagos`` empresa por empresa y tipo por tipo, en magnitud.
    Lo que esta en un solo lado cuenta como 0 en el otro. Devuelve (n_ok, difs),
    con difs = [(tipo / empresa, planilla 4, otro, diferencia)]."""
    n_ok, difs = 0, []
    por_tipo = {}
    for k in set(p4.montos) | set(otro.montos):
        a, b = p4.montos.get(k, 0.0), otro.montos.get(k, 0.0)
        dif = abs(a) - abs(b)
        t = por_tipo.setdefault(k[0], [0.0, 0.0, 0])
        t[0] += a
        t[1] += b
        if se_pasa(abs(a), abs(b), tol, tol_rel):
            tipo = p4.tipos.get(k[0]) or otro.tipos.get(k[0], k[0])
            emp = p4.empresas.get(k[1]) or otro.empresas.get(k[1], k[1])
            difs.append((f"{que} {tipo} / {emp}", a, b, dif))
            t[2] += 1
        else:
            n_ok += 1
    for t, (a, b, malos) in sorted(por_tipo.items()):
        log(f"        {'>>' if malos else '  '} {que:<6} {p4.tipos.get(t, otro.tipos.get(t, t)):<9}"
            f" {mio} {fmt_monto(a):>18}  vs  {nombre} {fmt_monto(b):>18}"
            f"   dif {fmt_monto(a - b)}" + (f"   ({malos} empresa(s))" if malos else ""))
    difs.sort(key=lambda x: -abs(x[3]))
    return n_ok, difs


def mes_del_nombre(ruta):
    m = re.search(r"_(\d{4})(?=_|$)", Path(ruta).stem)
    return m.group(1) if m else None


def mes_anterior(aamm):
    a, m = int(aamm[:2]), int(aamm[2:])
    return f"{a:02d}{m - 1:02d}" if m > 1 else f"{(a - 1) % 100:02d}12"


def meses_ajenos(ruta, esperado, log):
    """{mes: filas} de PAGO_RETIRO que no son del mes del archivo. La ventana 0
    del BESS puede traer retiros del mes anterior (v12 del prorrateador)."""
    malos = {}
    for (mes, tipo), n in leer_retiros(ruta, log)[1].items():
        if mes != esperado and not (mes == mes_anterior(esperado) and tipo == "BESS"):
            malos[mes] = malos.get(mes, 0) + n
    return malos


def _mes(c, ruta, _otra, log):
    esperado = mes_del_nombre(ruta)
    if esperado is None:
        raise SinDatos(f"{Path(ruta).name} no dice el mes (_AAMM_)")
    _, meses = leer_retiros(ruta, log)
    por_mes = {}
    for (mes, _tipo), n in meses.items():
        por_mes[mes] = por_mes.get(mes, 0) + n
    malos = meses_ajenos(ruta, esperado, log)
    log("        Clave_Anio_Mes de PAGO_RETIRO: "
        + ", ".join(f"{m} ({n} filas)" for m, n in sorted(por_mes.items())))
    if malos:
        log(f"        El archivo es de {esperado}. La clave viene de los retiros con "
            "que se prorrateó: revisar que no sean los de otro mes.")
    return sum(por_mes.values()) - sum(malos.values()), [
        (f"filas con Clave_Anio_Mes {m} en vez de {esperado}", float(n), 0.0, float(n))
        for m, n in sorted(malos.items())]


def _totales(c, ruta, _otra, log):
    recibe, paga, totales = leer_empresas(ruta, log)
    tol, rel = c["tolerancia"], c["tolerancia_rel"]
    n_ok, difs = 0, []
    for t, nombre in recibe.tipos.items():
        r = sum(v for k, v in recibe.montos.items() if k[0] == t)
        p = sum(v for k, v in paga.montos.items() if k[0] == t)
        pares = [("RECIBE vs PAGA", r, p)]
        if t in totales:
            pares += [("RECIBE vs fila TOTAL", r, totales[t][0]),
                      ("PAGA vs fila TOTAL", p, totales[t][1])]
        for que, a, b in pares:
            if se_pasa(a, b, tol, rel):
                difs.append((f"{nombre}: {que}", a, b, a - b))
            else:
                n_ok += 1
        log(f"        {nombre:<9} recibe {fmt_monto(r):>18}   paga {fmt_monto(p):>18}")
    return n_ok, difs


def _retiros(c, ruta, otra, log):
    """PAGA por suministrador contra PAGO_RETIRO (la misma 4) o la planilla 9."""
    _, paga, _ = leer_empresas(ruta, log)
    detalle, _ = leer_retiros(otra or ruta, log)
    # SCMT y OTRO van en el Pago_Sobrecostos, no en la planilla 4.
    fuera = {clave_tipo(t) for t in c.get("excluir", ())}
    detalle = detalle.solo([t for k, t in detalle.tipos.items() if k not in fuera])
    return comparar(paga, detalle, "PAGA", c["nombre"], c["tolerancia"],
                    c["tolerancia_rel"], log)


def _configuracion(c, ruta, _otra, log):
    recibe, _, _ = leer_empresas(ruta, log)
    otro = Pagos()
    for emp, v in leer_configuracion(ruta, log).items():
        otro.sumar("SC_SSCC + CO", emp, v)
    return comparar(recibe.solo(("SC_SSCC", "CO"), juntar="SC_SSCC + CO"), otro,
                    "RECIBE", c["nombre"], c["tolerancia"], c["tolerancia_rel"], log)


def _centrales(c, ruta, otra, log):
    recibe, _, _ = leer_empresas(ruta, log)
    otro, sin_dueno = leer_por_central(otra, ruta, log)
    n_ok, difs = comparar(recibe.solo(c["tipos"]), otro, "RECIBE", c["nombre"],
                          c["tolerancia"], c["tolerancia_rel"], log)
    return n_ok, [(f"central sin empresa en la planilla 4: {k}", 0.0, v, -v)
                  for k, v in sorted(sin_dueno.items())] + difs


def pares_resumen(c, ruta, otra, log):
    """(RECIBE o PAGA, bloque, planilla 4, la otra), ya filtrados por tipo."""
    recibe, paga, _ = leer_empresas(ruta, log)
    o_recibe, o_paga = leer_resumen(otra, c["hoja"], c["bloques"], log)
    for que, mio, suyo in (("RECIBE", recibe, o_recibe), ("PAGA", paga, o_paga)):
        for b in c["bloques"]:
            # «suma»: la tabla junta varios tipos de la planilla 4 (Subastas).
            a = (mio.solo(b["suma"], juntar=b["tipo"]) if b.get("suma")
                 else mio.solo((b["tipo"],)))
            yield que, b, a, suyo.solo((b["tipo"],))


def _resumen(c, ruta, otra, log):
    n_ok, difs = 0, []
    for que, _b, a, suyo in pares_resumen(c, ruta, otra, log):
        n, d = comparar(a, suyo, que, c["nombre"], c["tolerancia"],
                        c["tolerancia_rel"], log)
        n_ok += n
        difs += d
    return n_ok, difs


def copia_para_mover(mio, suyo):
    """Copia de ``mio`` para ``mover_corregido``, con los nombres de los dos."""
    r = Pagos()
    r.tipos, r.montos = dict(mio.tipos), dict(mio.montos)
    r.empresas = {**suyo.empresas, **mio.empresas}
    return r


def mover_corregido(s, r, suyo, tol):
    """Mueve en ``r``, de la empresa vieja a la nueva, lo del cambio ``s`` que en
    la planilla 1 (``suyo``) ya cambio, por tipo. Devuelve cuanto movio, o None
    si alla cambio mas de lo que se salto (y entonces no mueve nada)."""
    movidos = {}
    for t in s["tipos"]:
        a, b = (t, s["a"]), (t, s["b"])
        sobra = abs(r.montos.get(a, 0.0)) - abs(suyo.montos.get(a, 0.0))
        falta = abs(suyo.montos.get(b, 0.0)) - abs(r.montos.get(b, 0.0))
        if falta > tol and sobra >= falta - tol:
            movidos[t] = min(sobra, falta)
    total = sum(movidos.values())
    if total > s["monto"] + tol * max(1, len(s["tipos"])):
        return None
    for t, m in movidos.items():
        a, b = (t, s["a"]), (t, s["b"])
        signo = -1.0 if r.montos[a] < 0 else 1.0
        r.montos[a] -= signo * m
        r.montos[b] = r.montos.get(b, 0.0) + signo * m
    return total


def descontar_saltados(mio, suyo, que, saltados, tol, log):
    """La planilla 4 con los cambios de dueno que se saltaron en V14 y que ya
    estan corregidos en la planilla 1; lo que falta corregir se avisa."""
    r = copia_para_mover(mio, suyo)
    for s in saltados:
        if s["que"] != que:
            continue
        textos = "; ".join(s["textos"])
        total = mover_corregido(s, r, suyo, tol)
        if total is None:
            log(f"        {textos}: en la planilla 1 cambió más de lo que "
                "se saltó en V14, no se descuenta.")
        elif s["monto"] - total > tol * max(1, len(s["tipos"])):
            falta = f" (faltan {fmt_monto(s['monto'] - total)})" if total else ""
            log(f"        OJO, saltado en V14 y sin corregir en la planilla 1{falta}: "
                f"{textos}. Si va como reemplazo, lo revisa V16.")
        else:
            log(f"        Saltado en V14 y ya corregido en la planilla 1: {textos}")
    return r


def _cuadro1(c, ruta, otra, log):
    recibe, paga, _ = leer_empresas(ruta, log)
    o_recibe, o_paga = leer_cuadro1(otra, log)
    n_ok, difs = 0, []
    # Lo que la planilla 1 trae de la 8 (EDAC-BF) no esta en la 4.
    tipos = list(recibe.tipos.values())
    for que, mio, suyo in (("RECIBE", recibe, o_recibe), ("PAGA", paga, o_paga)):
        suyo = suyo.solo(tipos)
        mio = descontar_saltados(mio, suyo, que, c.get("saltados") or (),
                                 c["tolerancia"], log)
        n, d = comparar(mio, suyo, que, c["nombre"], c["tolerancia"],
                        c["tolerancia_rel"], log)
        n_ok += n
        difs += d
    return n_ok, difs


# =============================================================================
#  V12: EL REPARTO DEL PAGOS_VARIOS
# =============================================================================
def leer_pagos_bloque(ruta, log):
    """{clave_tipo: (tipo, {bloque: monto})} del pagos_varios.

    El bloque es el de la prorrata: en septiembre no existen los 4 del dia que
    parte a la 01:00, y el prorrateador los descuenta desde la fecha."""
    def leer():
        d = _columnas(ruta, "(csv)", ["A", "D", "E", "F"], 2, log)
        cambio = None
        mes = mes_del_nombre(ruta)
        if mes and 1 <= int(mes[2:]) <= 12:
            cambio = next((x for x in _cambio_hora.cambios_del_periodo(mes)
                           if x.tipo == "adelanta"), None)
        out = {}
        for f, v in d["D"].items():
            tipo, b = d["E"].get(f), d["F"].get(f)
            if not _num(v) or not _texto(tipo) or not _num(b):
                continue
            b = int(b)
            if cambio:
                b = _bloque_septiembre(d["A"].get(f), b, cambio.fecha)
            t = out.setdefault(clave_tipo(tipo), (tipo, {}))[1]
            t[b] = t.get(b, 0.0) + v
        return out
    return _recordar("bloques", ruta, leer)


def _bloque_septiembre(fecha, bloque, dia_cambio):
    try:
        f = datetime.datetime.strptime(str(fecha), "%d/%m/%Y %H:%M")
    except ValueError:
        return bloque
    reloj = (f.day - 1) * 96 + f.hour * 4 + f.minute // 15 + 1
    return reloj - 4 if f.date() >= dia_cambio else reloj


def leer_prorrata_pegada(ruta, log):
    """{bloque: {suministrador: parte}} de PRORRATA_RETIROS: B8 «Hora» y los
    suministradores hasta la primera vacia (mas a la derecha hay montos)."""
    def leer():
        enc = _excel_xml.leer_columnas_rapido(
            ruta, HOJA_PRORRATA, _excel_xml.expandir_columnas("B:EC"), 8, log, fila_fin=8)
        nombres = {}
        for n in range(3, col_letra_a_num("EC") + 1):
            nombre = (enc or {}).get(col_letra(n), {}).get(8)
            if not _texto(nombre):
                break
            nombres[col_letra(n)] = nombre
        if not nombres:
            raise SinDatos(f"{Path(ruta).name} no trae la prorrata en {HOJA_PRORRATA}")
        d = _columnas(ruta, HOJA_PRORRATA, ["B", *nombres], 9, log)
        return {int(b): {s: d[c][f] for c, s in nombres.items()
                         if _num(d[c].get(f)) and d[c][f]}
                for f, b in d["B"].items() if _num(b)}
    return _recordar("prorrata", ruta, leer)


def _reparto(c, ruta, otra, log):
    """PAGA por suministrador: el pagos_varios repartido con la prorrata de la
    planilla contra su RESUMEN. El total no basta: un pago puesto en otro cuarto
    de hora lo deja igual y cambia lo que paga cada uno."""
    pagos, prorrata = leer_pagos_bloque(ruta, log), leer_prorrata_pegada(otra, log)
    _, o_paga = leer_resumen(otra, c["hoja"], c["bloques"], log)
    n_ok, difs = 0, []
    for b in c["bloques"]:
        calculo, perdido, bloques = Pagos(), 0.0, set()
        for t in b.get("suma") or (b["tipo"],):
            for bl, v in pagos.get(clave_tipo(t), (t, {}))[1].items():
                partes = prorrata.get(bl, {})
                suma = sum(partes.values())
                bloques.add(bl)
                if not suma:
                    perdido += v
                    continue
                for s, x in partes.items():
                    calculo.sumar(b["tipo"], s, v * x / suma)
        n, d = comparar(calculo, o_paga.solo((b["tipo"],)), "PAGA", c["nombre"],
                        c["tolerancia"], c["tolerancia_rel"], log, mio="csv")
        n_ok += n
        if perdido:
            d.insert(0, (f"{b['tipo']}: pagos en bloques sin prorrata", perdido, 0.0, perdido))
        if d and b.get("horaria") and all((x - 1) % 4 == 0 for x in bloques):
            log("        El csv trae cada hora completa en su primer cuarto. Falta "
                "actualizar pagos_varios: ahora reparte la hora en sus 4 cuartos.")
        difs += d
    return n_ok, difs


MODOS = {"reparto": _reparto, "mes": _mes, "totales": _totales, "retiros": _retiros,
         "configuracion": _configuracion, "centrales": _centrales,
         "resumen": _resumen, "cuadro1": _cuadro1}


def comprobar(c, rutas, log):
    """Corre una comprobacion ``planilla4`` y devuelve su resultado (sin
    ``tipo`` ni ``desc``, que los pone el motor)."""
    ruta, otra = rutas.get(c["archivo"]), None
    if ruta is None:
        log(f"  ? {c['desc']}: falta el archivo que se revisa")
        return {"estado": "SIN DATOS"}
    if c.get("archivo_b"):
        otra = rutas.get(c["archivo_b"])
        if otra is None:
            log(f"  ? {c['desc']}: falta el archivo de {c['nombre']}")
            return {"estado": "SIN DATOS"}
    log(f"  .. {c['desc']}")
    try:
        n_ok, difs = MODOS[c["modo"]](c, ruta, otra, log)
    except SinDatos as e:
        log(f"  ? {c['desc']}: {e}")
        return {"estado": "SIN DATOS"}
    log(f"  {'>> ' if difs else 'OK '}{c['desc']}")
    if difs:
        log(f"        {len(difs)} diferencia(s):")
    listar = c.get("listar", 20)
    for etq, a, b, dif in difs[:listar]:
        log(f"          {etq[:48]:<50} {fmt_monto(a):>16} vs {fmt_monto(b):>16}"
            f"   dif {fmt_monto(dif)}")
    if len(difs) > listar:
        log(f"          ... y {len(difs) - listar} más")
    return {"estado": "NO CUADRA" if difs else "OK", "n_ok": n_ok,
            "n_difs": len(difs), "difs": difs[:40]}
