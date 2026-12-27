# -*- coding: utf-8 -*-
"""V16 (modo 15 minutos): ¿el cuadro 0 corrige los casos que se saltaron en V14?

Un caso saltado es un pago que la planilla 4 deja en la empresa «a» y deberia
estar en la «b». Italo lo arregla al final con un reemplazo en el cuadro 0
(Italo, 2026-12-27): la hoja 01.SSCC_Recurso_Técnico trae en A la empresa como
viene de la planilla 1 y en C la que se paga, segun EMPRESAS!H:I.

El reemplazo mueve TODO lo de la empresa, no una central. Por eso no basta con
que «a» pase a «b»: si a «a» le queda en la planilla 1 plata que no se salto, el
reemplazo tambien se la lleva y el caso no se da por corregido.

Solo informa: no cambia el resultado de V16.
"""

from __comun__.texto import clave_mayusculas as clave
from revisor import planilla4 as p4
from revisor.archivos import fmt_monto

HOJA_SSCC = "01.SSCC_Recurso_Técnico"
HOJA_REEMPLAZOS = "EMPRESAS"


class Reemplazos:
    """La empresa a la que se paga cada una, segun el cuadro 0."""

    def __init__(self, cuadro0, log):
        d = p4._columnas(cuadro0, HOJA_SSCC, ["A", "C"], 9, log)
        e = p4._columnas(cuadro0, HOJA_REEMPLAZOS, ["H", "I"], 2, log)
        self._final = {}
        # Manda lo que muestra la C. La tabla sirve para las que no estan en la A.
        for origen, destino in ((d["A"], d["C"]), (e["H"], e["I"])):
            for f in sorted(origen):
                if p4._texto(origen[f]) and p4._texto(destino.get(f)):
                    self._final.setdefault(clave(origen[f]), destino[f].strip())

    def final(self, empresa):
        """El nombre final de esa clave; la misma clave si no se reemplaza."""
        return self._final.get(empresa, empresa)

    def juntas(self, claves):
        """True si todas terminan en la misma empresa."""
        return len({clave(self.final(k)) for k in claves}) == 1


def _empresas(lado):
    """Un caso de PAGA puede juntar varias: «X + Y»."""
    return [x for x in lado.split("+") if x]


def _suma(pagos, empresas, tipos):
    return sum(abs(v) for (t, e), v in pagos.montos.items()
               if e in empresas and t in tipos)


def revisar(cuadro0, cuadro1, planilla4, cambios, tipos, tol, log):
    """{clave del caso: {"ok", "texto"}}.

    cambios: los de ``diagnostico_planilla4.cambios_saltados``. tipos: los que
    V14 compara por empresa con las planillas de origen."""
    recibe, paga, _ = p4.leer_empresas(planilla4, log)
    o_recibe, o_paga = p4.leer_cuadro1(cuadro1, log)
    reemplazos = Reemplazos(cuadro0, log)
    tipos = {p4.clave_tipo(t) for t in tipos}
    en_1 = {"RECIBE": o_recibe, "PAGA": o_paga}

    # Lo que ya se arreglo en la planilla 1 no necesita reemplazo.
    movido = {"RECIBE": p4.copia_para_mover(recibe, o_recibe),
              "PAGA": p4.copia_para_mover(paga, o_paga)}
    falta = []
    for s in cambios:
        total = p4.mover_corregido(s, movido[s["que"]], en_1[s["que"]], tol)
        resta = s["monto"] - (total or 0.0)
        falta.append(resta if resta > tol * max(1, len(s["tipos"])) else 0.0)

    out = {}
    for s, resta in zip(cambios, falta):
        a, b = _empresas(s["a"]), _empresas(s["b"])
        nombres = {**recibe.empresas, **paga.empresas}
        de = " + ".join(nombres.get(x, x) for x in a)
        destino = reemplazos.final(a[0])
        if not resta:
            ok, texto = True, "corregido en la planilla 1"
        elif not reemplazos.juntas(a + b):
            ok = False
            texto = ("el cuadro 0 no reemplaza a " + de
                     if all(clave(reemplazos.final(x)) == x for x in a) else
                     f"el cuadro 0 pasa {de} a "
                     + " y ".join(dict.fromkeys(reemplazos.final(x) for x in a))
                     + ", que no es la empresa del caso")
        else:
            # Lo saltado que este mismo reemplazo arregla, por sentido.
            de_mas = 0.0
            for que, pagos in en_1.items():
                saltado = sum(r for x, r in zip(cambios, falta) if x["que"] == que
                              and set(_empresas(x["a"])) & set(a)
                              and reemplazos.juntas(a + _empresas(x["b"])))
                sobra = _suma(pagos, a, tipos) - saltado
                de_mas += sobra if sobra > tol * len(tipos) else 0.0
            ok = not de_mas
            if ok:
                texto = f"corregido en el cuadro 0: {de} pasa a {destino}"
                otros = sum(abs(v) for pagos in en_1.values()
                            for (t, e), v in pagos.montos.items()
                            if e in a and t not in tipos)
                if otros > tol:
                    texto += (f" (con ${fmt_monto(otros)} más, de tipos de pago que "
                              "V14 no compara por empresa)")
            else:
                texto = (f"el cuadro 0 pasa {de} a {destino}, pero mueve también "
                         f"${fmt_monto(de_mas)} que no te saltaste")
        for k in s["claves"]:
            out[k] = {"ok": ok, "texto": texto}
    return out


def corregidos(reg_verificado, reg_cuadro0):
    """Los casos saltados que el cuadro 0 ya revisado deja corregidos, y True si
    son todos. ``reg_cuadro0`` es el de V16, o None si no esta vigente."""
    revision = (reg_cuadro0 or {}).get("revision_saltados") or {}
    saltados = (reg_verificado or {}).get("saltados") or {}
    bien = [k for k in saltados if (revision.get(k) or {}).get("ok")]
    return bien, bool(saltados) and len(bien) == len(saltados)
