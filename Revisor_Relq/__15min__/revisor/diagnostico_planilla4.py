# -*- coding: utf-8 -*-
"""Resumen en palabras de por que no cuadra V14 (modo 15 minutos).

Son reglas fijas sobre los mismos datos que comparo ``planilla4``:

  1. retiros de otro mes en PAGO_RETIRO
  2. PAGA: el total es el mismo y cambia el reparto -> otra prorrata
  3. RECIBE: a una empresa le falta justo lo que a otra le sobra -> la central
     esta con otro dueno (o el mismo con otro nombre). La central sale del
     pagos_varios, buscando cuales suman ese monto
  4. los totales no son iguales -> la 4 se corrio con otra version del origen
  5. lo que falla dentro de la 4, con la 9 o con pagos_varios

Lo que ninguna regla explica se lista como "sin explicar". No cambia el
resultado de la verificacion: solo lo explica.

Los cambios de dueno (3) son ademas "casos" que la persona puede saltarse uno
por uno, porque los corrige en la planilla final (Italo, 2026-12-26). Nada se
salta solo, y ninguna otra causa se puede saltar.
"""

from collections import namedtuple

from itertools import combinations
import re

from __comun__.texto import clave_mayusculas as clave
from revisor import planilla4 as p4
from revisor.archivos import fmt_monto

MAX_LISTA = 5
CAMBIO_DUENO = "Cambio de empresa o de propietario"
# Los montos por central y por empresa salen de los mismos datos y calzan al
# centavo. Con mas holgura aparecen combinaciones de casualidad.
TOL_CENTRAL = 1.0
# Sufijos de combustible y prefijos de tecnologia: la misma central viene como
# «ANDINA-CTA_CAR» o «TER ANDINA U1».
_PREFIJO = re.compile(r"^(PMGD\s+)?(TER|HP|HE|PFV|PE|BESS|SAE|CSP|GEO)[\s_-]+")
_SUFIJO = re.compile(r"(_(CAR|DIESEL|COGEN|GLP|GN|GNL)(_\w+)*|\s+U\d+|\s*\(.*\))$")


# lineas: el resumen. casos: [{"clave", "texto"}], los cambios de dueno.
# impide: los titulos de las causas que no se pueden saltar.
Diagnostico = namedtuple("Diagnostico", "lineas casos impide")


def _pesos(v):
    return "$" + fmt_monto(round(abs(v))).split(",")[0]


def _planilla(nombre):
    return re.sub(r"^P(\d+)$", r"planilla \1", nombre)


def _lista(xs, n=MAX_LISTA):
    xs = list(xs)
    return ", ".join(xs[:n]) + (f" y {len(xs) - n} más" if len(xs) > n else "")


def nombre_base(central):
    """El nombre de la central sin prefijo de tecnologia ni sufijo."""
    n = _SUFIJO.sub("", _PREFIJO.sub("", str(central).strip().upper()))
    return clave(n)


def misma_central(a, b):
    """True si los dos nombres parecen la misma central: iguales sin prefijo ni
    sufijo, o uno empieza con el otro (ANDINA y ANDINA-CTA)."""
    x, y = sorted((nombre_base(a), nombre_base(b)), key=len)
    return x == y or (len(x) >= 6 and y.startswith(x))


def emparejar(difs, tol, tol_rel, solo_completas=False):
    """Junta la empresa a la que le sobra con la que le falta lo mismo.

    difs: {empresa: (planilla 4, otra)}. Devuelve ([(sobra, falta, monto)],
    resto). ``solo_completas``: cada una tiene que estar en un solo lado, que es
    lo que pasa cuando la empresa solo cambio de nombre."""
    resto, pares = dict(difs), []
    for e, (a, b) in sorted(difs.items(), key=lambda x: -abs(x[1][0] - x[1][1])):
        d = abs(a) - abs(b)
        if d <= 0 or (solo_completas and b):
            continue
        cerca = [(abs(d + abs(x) - abs(y)), o) for o, (x, y) in resto.items()
                 if o != e and not (solo_completas and x)
                 and not p4.se_pasa(d, abs(y) - abs(x), tol, tol_rel)]
        if cerca:
            o = min(cerca)[1]
            pares.append((e, o, d))
            del resto[e], resto[o]
    return pares, resto


def cambios_de_suministrador(x):
    """[(empresas en la 4, empresas en la otra, monto)] si el PAGA difiere solo
    por retiros que pasaron de un suministrador a otro; None si es otro reparto.

    Vale si cada empresa solo cambio de nombre, o si las que cambian son pocas
    (hasta un cuarto) y se compensan entre ellas. Con otra prorrata cambian
    casi todas y los montos iguales son casualidad."""
    pares, resto = emparejar(x["difs"], x["tol"], x["rel"], solo_completas=True)
    if not resto:
        return pares
    if len(x["difs"]) * 4 > x["empresas"]:
        return None
    pares, resto = emparejar(x["difs"], x["tol"], x["rel"])
    if len(resto) > 4:
        return None
    if resto:
        d = {e: abs(a) - abs(b) for e, (a, b) in resto.items()}
        suben, bajan = [sorted(e for e in d if (d[e] > 0) == s) for s in (True, False)]
        if not suben or not bajan or p4.se_pasa(
                sum(d[e] for e in suben), -sum(d[e] for e in bajan),
                x["tol"] * len(d), x["rel"]):
            return None
        pares.append((" + ".join(suben), " + ".join(bajan), sum(d[e] for e in suben)))
    return pares


def centrales_del_monto(montos, monto, tol=TOL_CENTRAL):
    """Las centrales que suman ``monto``: todas, o la unica combinacion de hasta
    tres. [] si no hay o si hay mas de una posible (no se adivina)."""
    montos = {c: v for c, v in montos.items() if abs(v) > tol}
    if montos and abs(sum(montos.values()) - monto) <= tol:
        return sorted(montos)
    # Mas de 60 centrales de una misma empresa no pasa; es un tope de tiempo.
    if len(montos) > 60:
        return []
    hay = [c for n in (1, 2, 3) for c in combinations(sorted(montos), n)
           if abs(sum(montos[x] for x in c) - monto) <= tol]
    return list(hay[0]) if len(hay) == 1 else []


def _caso(que, tipo, nombre, a, b, monto, central=None, partes=()):
    """La clave lleva el monto: si cambia, es otro caso y se vuelve a preguntar.
    partes: los montos que se juntaron en este caso, por la misma razon."""
    return {"clave": "|".join((que, tipo, nombre, clave(a), clave(b),
                               clave(central or ""), str(round(abs(monto))),
                               *(str(round(abs(m))) for m in partes))),
            "texto": (f"{central}: " if central else "")
            + f"{_pesos(monto)} de {tipo}, "
            + ("los paga " if que == "PAGA" else "")
            + f"{a} en la 4 y {b} en "
            + ", ".join(f"la {_planilla(n)}" for n in nombre.split(", "))}


def _dueno(par, filas, montos):
    """(lineas, casos) de un cambio de dueno: monto, central, fila y pista. Un
    caso por central, o uno solo si no se sabe cual es."""
    sobra, falta = par["sobra"], par["falta"]
    def caso(monto, central=None):
        return _caso("RECIBE", par["tipo"], par["nombre"], sobra, falta, monto, central)
    out = [f"- {_pesos(par['monto'])} de {par['tipo']}: la 4 se lo da a {sobra} y la "
           f"{_planilla(par['nombre'])} a {falta}."]
    if montos is None:
        return out, [caso(par["monto"])]
    centrales = centrales_del_monto(montos, par["monto"])
    if not centrales:
        out.append("    No se pudo saber qué central es con el pagos_varios.")
    for cen in centrales:
        fila = next((f for f, c, _ in filas if clave(c) == clave(cen)), None)
        out.append(f"    Central {cen}" + (f" (fila {fila} de «{p4.HOJA_CENTRALES}»)."
                                           if fila else "."))
        otras = [f"{c} (fila {f})" for f, c, e in filas
                 if clave(c) != clave(cen) and misma_central(c, cen)
                 and clave(e) == clave(falta)]
        if otras:
            out.append(f"    La misma hoja tiene {_lista(otras, 2)} con {falta}.")
    return out, [caso(montos[c], c) for c in centrales] or [caso(par["monto"])]


def _comparaciones(comps, rutas, ruta):
    """Un dict por planilla, tipo y sentido, con las empresas que difieren."""
    for c in comps:
        for que, b, mio, suyo in p4.pares_resumen(c, ruta, rutas[c["archivo_b"]],
                                                  lambda *_: None):
            t = p4.clave_tipo(b["tipo"])
            tol, rel = c["tolerancia"], c["tolerancia_rel"]
            nombres = {**suyo.empresas, **mio.empresas}
            difs = {}
            for k in set(mio.montos) | set(suyo.montos):
                x, y = mio.montos.get(k, 0.0), suyo.montos.get(k, 0.0)
                if p4.se_pasa(abs(x), abs(y), tol, rel):
                    difs[nombres.get(k[1], k[1])] = (x, y)
            a = sum(abs(v) for v in mio.montos.values())
            o = sum(abs(v) for v in suyo.montos.values())
            yield {"que": que, "tipo": b["tipo"], "nombre": c["nombre"], "clave": t,
                   "tipos": b.get("suma") or (b["tipo"],), "difs": difs,
                   "empresas": len({k for p in (mio, suyo)
                                    for k, v in p.montos.items() if v}),
                   "total": (a, o), "tol": tol, "rel": rel,
                   "otro_total": p4.se_pasa(a, o, tol, rel)}


def _parrafos(partes):
    out = []
    for n, (titulo, lineas) in enumerate(partes, start=1):
        out += ["", f"{n}. {titulo}"] + ["   " + x for x in lineas]
    return out


def diagnosticar(comprobaciones, detalle, rutas):
    """El ``Diagnostico``; vacio si todo cuadra o si no es la V14.

    comprobaciones y detalle van en el mismo orden: la definicion y su
    resultado."""
    todas = [(c, r) for c, r in zip(comprobaciones, detalle)
             if c.get("tipo") == "planilla4"]
    malas = [(c, r) for c, r in todas if r["estado"] == "NO CUADRA"]
    sin_datos = [c for c, r in todas if r["estado"] == "SIN DATOS"]
    if not any(c["modo"] == "resumen" for c, _ in todas) or not (malas or sin_datos):
        return Diagnostico([], [], [])
    ruta = rutas.get(todas[0][0]["archivo"])
    partes = []

    # 1. Retiros de otro mes
    esperado, otros = None, []
    if any(c["modo"] == "mes" for c, _ in malas):
        esperado = p4.mes_del_nombre(ruta)
        otros = sorted(p4.meses_ajenos(ruta, esperado, lambda *_: None))
        partes.append((f"La planilla 4 trae retiros de otro mes: {', '.join(otros)}", [
            f"El archivo es de {esperado}, pero PAGO_RETIRO viene con {', '.join(otros)}.",
            f"Qué hacer: correr de nuevo la prorrata con los retiros de {esperado}. "
            "Salen otra vez la 4 y la 9."]))

    revisadas = [c for c, r in todas if c["modo"] == "resumen"
                 and r["estado"] in ("OK", "NO CUADRA")]
    comp = list(_comparaciones(revisadas, rutas, ruta)) if revisadas else []

    # 2. PAGA: mismo total, otro reparto
    paga = [x for x in comp if x["que"] == "PAGA"]
    renombres, reparto = {}, []
    for x in paga:
        if x["otro_total"]:
            continue
        pares = cambios_de_suministrador(x)
        if pares is None:
            reparto.append(x)
        else:
            for a, b, monto in pares:
                renombres.setdefault((a, b), []).append((x, monto))
    if reparto:
        # Sin repetir y en el orden del verificador: 3, 5, 6 y 11.
        distintas = list(dict.fromkeys(x["nombre"] for x in reparto))
        fallan = {x["nombre"] for x in paga if x["difs"] or x["otro_total"]}
        iguales = [n for n in dict.fromkeys(x["nombre"] for x in paga)
                   if n not in fallan]
        lineas = [f"El total es el mismo, pero cada suministrador paga distinto que en "
                  f"{_lista(f'la {_planilla(n)}' for n in distintas)}."]
        suma = {}
        for x in reparto:
            for e, (a, b) in x["difs"].items():
                s = suma.setdefault(e, [0.0, 0.0])
                s[0] += abs(a)
                s[1] += abs(b)
        for e, (a, b) in sorted(suma.items(), key=lambda s: -abs(s[1][0] - s[1][1]))[:MAX_LISTA]:
            lineas.append(f"- {e}: {_pesos(a)} en la 4 y {_pesos(b)} en las otras "
                          f"({'más' if a > b else 'menos'} {_pesos(a - b)}).")
        solo4 = [e for e, (a, b) in suma.items() if a and not b]
        soloo = [e for e, (a, b) in suma.items() if b and not a]
        if solo4:
            lineas.append(f"Pagan solo en la 4: {_lista(sorted(solo4))}.")
        if soloo:
            lineas.append(f"Pagan solo en las otras: {_lista(sorted(soloo))}.")
        if otros:
            lineas.append("Calza con el punto 1: se repartió con los retiros de otro mes. "
                          "Se debería arreglar con la misma corrida.")
        elif iguales:
            lineas.append(f"Con {_lista(f'la {_planilla(n)}' for n in iguales)} sí cuadra. "
                          "Qué hacer: revisar la prorrata pegada en las que no cuadran.")
        else:
            lineas.append("No cuadra con ninguna. Qué hacer: revisar que la 4 y las otras "
                          "usen los retiros del mismo mes y de la misma versión.")
        partes.append(("Cambia lo que PAGA cada suministrador", lineas))

    # 3. RECIBE: la misma plata, en otra empresa
    filas = p4.leer_filas_central(ruta, lambda *_: None) if comp else []
    varios = next((c for c, r in todas if c["modo"] == "centrales"
                   and r["estado"] in ("OK", "NO CUADRA")), None)
    por_central = (p4.leer_montos_central(rutas[varios["archivo_b"]], lambda *_: None)
                   if varios else {})
    dueno = {clave(c): clave(e) for _, c, e in filas}
    con_varios = {p4.clave_tipo(t) for t in varios["tipos"]} if varios else set()
    lineas, casos, total, raros = [], [], 0.0, []
    for x in comp:
        if x["que"] != "RECIBE" or x["otro_total"]:
            continue
        pares, resto = emparejar(x["difs"], x["tol"], x["rel"])
        tipos = {p4.clave_tipo(t) for t in x["tipos"]}
        for sobra, falta, monto in pares:
            montos = None
            if tipos <= con_varios:
                montos = {}
                for (t, cen), v in por_central.items():
                    if t in tipos and dueno.get(clave(cen)) == clave(sobra):
                        montos[cen] = montos.get(cen, 0.0) + v
            ls, cs = _dueno(dict(x, sobra=sobra, falta=falta, monto=monto), filas, montos)
            lineas += ls
            casos += cs
            total += monto
        if resto:
            raros.append((x, resto))
    for (a, b), veces in sorted(renombres.items()):
        monto = sum(m for _, m in veces)
        # Un solo caso por cambio, aunque se repita en varias planillas.
        nombres = list(dict.fromkeys(x["nombre"] for x, _ in veces))
        casos.append(_caso("PAGA", ", ".join(dict.fromkeys(x["tipo"] for x, _ in veces)),
                           ", ".join(nombres), a, b, monto,
                           partes=[m for _, m in veces] if len(veces) > 1 else ()))
        lineas.append(f"- {_pesos(monto)} que PAGA {a} en la 4 y {b} en "
                      + _lista(f"la {_planilla(n)}"
                               for n in nombres) + ".")
        total += monto
    if lineas:
        lineas.insert(0, f"Son {_pesos(total)} que están en las dos planillas, con distinta "
                         "empresa. No falta plata.")
        lineas.append("Qué hacer: si es la misma empresa con otro nombre, o cambió el dueño, "
                      "corregirlo en la planilla final.")
        partes.append((CAMBIO_DUENO, lineas))

    # 4. Totales distintos
    lineas = []
    for x in comp:
        if x["otro_total"]:
            a, o = x["total"]
            lineas.append(f"- {x['tipo']}, {x['que']}: {_pesos(a)} en la 4 y {_pesos(o)} en "
                          f"la {_planilla(x['nombre'])} ({'más' if a > o else 'menos'} "
                          f"{_pesos(a - o)}).")
    if lineas:
        lineas.append("Qué hacer: lo más probable es que esa planilla haya cambiado después "
                      "de la prorrata. Actualizar pagos_varios o el SAE y correrla de nuevo.")
        partes.append(("El total no es el mismo", lineas))

    # 5. El resto de las comprobaciones
    for c, r in malas:
        if c["modo"] in ("mes", "resumen"):
            continue
        que = {
            "totales": "La planilla 4 no cuadra consigo misma: revisar que la prorrata "
                       "haya terminado bien.",
            "configuracion": "El RECIBE de SC_SSCC y CO no es el de PAGO_Configuracion: "
                             "alguna hoja de la 4 se cambió a mano.",
            "centrales": "La 4 no salió de este pagos_varios, o hay centrales sin empresa "
                         f"en «{p4.HOJA_CENTRALES}».",
            "retiros": ("La 4 y la 9 no son de la misma corrida." if c.get("archivo_b")
                        else "La 4 no cuadra con su propio detalle por retiro."),
        }[c["modo"]]
        partes.append((f"No cuadra: {c['desc']}", [que] + [
            f"- {etq}: {_pesos(d)} de diferencia." for etq, _, _, d in r["difs"][:MAX_LISTA]]))

    if raros:
        lineas = []
        for x, resto in raros:
            for e, (a, b) in sorted(resto.items(), key=lambda s: -abs(s[1][0] - s[1][1]))[
                    :MAX_LISTA]:
                lineas.append(f"- {x['tipo']}, {e} recibe {_pesos(a)} en la 4 y {_pesos(b)} "
                              f"en la {_planilla(x['nombre'])}.")
        partes.append(("Sin explicar: revisar a mano", lineas))
    if sin_datos:
        partes.append(("No se pudo revisar", [f"- {c['desc']}" for c in sin_datos]))
    return Diagnostico(["RESUMEN: qué pasó y qué hacer"] + _parrafos(partes), casos,
                       [t for t, _ in partes if t != CAMBIO_DUENO])


# =============================================================================
#  CASOS SALTADOS (sobre el registro guardado de la verificacion)
# =============================================================================
def heredar_saltados(casos, reg_anterior):
    """Los que ya se habian saltado y siguen iguales: {clave: {usuario, fecha}}."""
    antes = (reg_anterior or {}).get("saltados") or {}
    return {c["clave"]: antes[c["clave"]] for c in casos if c["clave"] in antes}


def cambios_saltados(reg):
    """Lo que la persona se salto, para que V15 lo descuente al comparar la 4
    con la 1: [{"que", "tipos", "a", "b", "monto", "textos", "claves"}], uno por
    par de empresas. a y b son claves; sale todo de la clave del caso."""
    juntos = {}
    for c in (reg or {}).get("casos") or []:
        if c["clave"] not in ((reg or {}).get("saltados") or {}):
            continue
        que, tipo, _planillas, a, b, _central, monto = (
            c["clave"].split("|")[:7])
        tipos = {p4.clave_tipo(x) for t in tipo.split(", ")
                 for x in (p4.SUBASTAS if t == "Subastas" else (t,))}
        s = juntos.setdefault((que, a, b), {"que": que, "a": a, "b": b, "tipos": set(),
                                            "monto": 0.0, "textos": [],
                                            "claves": []})
        s["tipos"] |= tipos
        s["monto"] += float(monto)
        s["textos"].append(c["texto"])
        s["claves"].append(c["clave"])
    return list(juntos.values())


def aprobado_igual(reg):
    """True si no cuadra solo por casos que la persona se salto, todos."""
    casos = reg.get("casos") or []
    saltados = reg.get("saltados") or {}
    return (reg.get("resultado") == "NO CUADRA" and bool(casos)
            and not reg.get("impide") and not reg.get("errores")
            and all(c["clave"] in saltados for c in casos))
