# -*- coding: utf-8 -*-
"""Motor de las comprobaciones V4…V17 del Revisor.

No importa el punto de entrada para evitar ciclos. ``configurar`` recibe una vez
las constantes y adaptadores históricos que usa el motor; la ventana solo llama
a ``comprobar`` y conserva el orden observable de ejecución.
"""

import re

from revisor import planilla4 as _planilla4

_dependencias = None

def configurar(dependencias):
    """Inyecta el espacio histórico del Revisor sin importar su ventana."""
    global _dependencias
    _dependencias = dependencias
    globals().update({k: v for k, v in dependencias.items()
                      if not k.startswith("__") and k not in globals()})

def _tolerancia(c, a, b, base):
    """La tolerancia en pesos o, con ``tolerancia_rel``, la parte del monto si
    es mayor: el redondeo de la prorrata crece con el total (como en V14)."""
    return max(float(c.get("tolerancia", base)),
               float(c.get("tolerancia_rel", 0.0)) * max(abs(a), abs(b)))


def claves_de(c):
    """Las claves de VALORES que usa una comprobacion, sin el signo."""
    tipo = c["tipo"]
    if tipo == "igualdad":
        claves = [*c["izq"], *c["der"]]
    elif tipo == "cero":
        claves = c["claves"]
    elif tipo == "umbral":
        claves = [c["clave"]]
    elif tipo == "cuadro":
        claves = [c["recibe"], c["paga"], c["neto"],
                  *c.get("suma_recibe", []), *c.get("suma_paga", [])]
    else:
        claves = []
    return [str(k).removeprefix("-") for k in claves]


def fmt_clp(valor):
    """610565216.77 -> '610,565,217 CLP', como lo pidio Italo (2026-12-28)."""
    return f"{round(valor):,} CLP"


def _filas_y_monto(r):
    return f"{r['n_destino']} filas, {fmt_clp(r['suma_destino'])}"


def resumir_seccion(texto, resultados, renglones):
    """Lo que se escribe de una hoja: un renglon si todo cuadra; si no, los
    ``renglones`` de cada una. Los que no son texto (anclas) van siempre."""
    if any(r["estado"] != "OK" for r in resultados):
        return renglones
    bloques = "; ".join(f"{r['desc'].split(':')[0]}: {_filas_y_monto(r)}"
                        for r in resultados if r.get("bloque"))
    return ([x for x in renglones if not isinstance(x, str)]
            + [f"  OK {texto}" + (f"   ({bloques})" if bloques else "")])


def _comprobar_cuadro(c, valores, L, base):
    """Total Recibe, Total Paga y Neto de un cuadro."""
    faltan = [VALORES[k]["etiqueta"] for k in claves_de(c) if valores.get(k) is None]
    L(f"    {c['titulo']}")
    if faltan:
        L(f"      ? sin datos en {', '.join(faltan)}")
        return dict(base, estado="SIN DATOS")
    recibe, paga, neto = (valores[c[k]] for k in ("recibe", "paga", "neto"))
    resta = recibe - paga
    ok = abs(neto) <= TOLERANCIA and abs(resta) <= TOLERANCIA
    diferencia = max(neto, resta, key=abs)
    r = [f"      Total Recibe = {fmt_clp(recibe)}",
         f"      Total Paga   = {fmt_clp(paga)}",
         f"      Neto         = {fmt_clp(neto)}" + ("" if ok else "   NO CUADRA")]
    if not ok:
        if abs(resta - neto) > TOLERANCIA:
            r.append(f"        Recibe menos Paga da {fmt_clp(resta)}, distinto del Neto "
                     f"de la planilla")
    if c.get("suma_recibe"):
        malas = []
        for lado, total, partes in (("Recibe", recibe, c["suma_recibe"]),
                                    ("Paga", paga, c["suma_paga"])):
            suma = sum(valores[k] for k in partes)
            if abs(total - suma) > TOLERANCIA:
                malas.append(f"        {lado}: Cuadro 1 + Cuadro 2 da "
                             f"{fmt_clp(suma)} y el total es {fmt_clp(total)}")
                diferencia = max(diferencia, total - suma, key=abs)
        r.append("      Cuadro 1 + Cuadro 2 = Totalizador"
                 + ("   NO CUADRA" if malas else ""))
        r += malas
        ok = ok and not malas
    for renglon in r:
        L(renglon)
    return dict(base, estado="OK" if ok else "NO CUADRA",
                diferencia=diferencia, renglones=r)


# El detalle de estas trae un renglon por tipo de pago o el conteo de filas.
_CON_TABLA = ("planilla4", "pago_por_empresa", "pago_por_concepto", "tabla",
              "mismas_empresas", "suma_por_empresa", "matriz_al_dia", "cprt_al_dia",
              "retencion_coherente")
# Lo que se dice al lado de una que cuadra, con las claves de su resultado.
_DATO_BREVE = {
    "pago_por_empresa": "{n_ok} pagos revisados", "pago_por_concepto": "{n_ok} tipos",
    "tabla": "{filas_a} empresas", "pertenencia": "{n_destino} empresas",
    "mismas_empresas": "{n_a} empresas", "suma_por_empresa": "{n_resumen} empresas",
    "matriz_al_dia": "{n_pagan} pagan, {n_reciben} reciben", "cprt_al_dia": "{n_cprt} pagos",
}
# Un renglon de esa tabla que cuadra (el que no, parte con ">>").
_RE_FILA_BIEN = re.compile(r"^ {8,}(OK|RECIBE|PAGA)\b.*  vs  ")


def _tipos_que_faltan(lineas):
    """El aviso de los tipos de pago que estan en un solo lado."""
    return [f"        OJO, {x.strip()}" for x in lineas if x.strip().startswith("solo en")]


def solo_lo_que_falla(lineas, tipo):
    """El titulo primero y, abajo, solo lo que no cuadra o hay que mirar."""
    n = next(i for i, x in enumerate(lineas) if x.startswith("  >> "))
    antes = lineas[:n]
    if tipo != "planilla4":
        # Un tipo que falta entero lo avisa solo el total por tipo.
        antes = _tipos_que_faltan(antes) if tipo == "pago_por_concepto" else []
    return [lineas[n], *(x for x in antes + lineas[n + 1:] if not _RE_FILA_BIEN.match(x))]


def comprobar(self, c, valores, L):
    """Corre una comprobacion y devuelve un dict con su resultado."""
    if c.get("breve"):
        lineas = []
        r = comprobar(self, dict(c, breve=False), valores, lineas.append)
        # Con algo que mirar (horas distintas, columnas con valor que no son
        # del origen) sale completo aunque cuadre.
        sobran = c.get("avisar_sobrantes") and r.get("solo_destino")
        if (r["estado"] == "OK" and not sobran
                and r.get("horas_origen") == r.get("horas_destino")):
            dato = ""
            if c["tipo"] == "prorrata_al_dia":
                dato = f"   ({r['n_ok']} suministradores)"
            elif c["tipo"] == "bloque_contra_origen":
                dato = f"   ({_filas_y_monto(r)})"
            elif c["tipo"] == "igualdad":
                dato = f"   {fmt_clp(r['izquierda'])}"
                if abs(r["diferencia"]) > TOLERANCIA:
                    dato += f"   (dif {fmt_clp(r['diferencia'])}, por redondeo)"
            elif c["tipo"] == "umbral":
                dato = f"   {fmt_clp(r['valor'])}   (se acepta hasta {fmt_clp(r['maximo'])})"
            elif c["tipo"] in _DATO_BREVE:
                dato = f"   ({_DATO_BREVE[c['tipo']].format(**r)})"
            avisos = _tipos_que_faltan(lineas) if c["tipo"] == "pago_por_concepto" else []
            if c["tipo"] == "retencion_coherente" and r["n_retenidas"]:
                # Plata que no se paga: se dice aunque la formula este bien.
                avisos = lineas[next(i for i, x in enumerate(lineas) if "OJO" in x):]
            lineas = [f"  OK {c['desc']}{dato}", *avisos]
        elif r["estado"] == "NO CUADRA" and c["tipo"] in _CON_TABLA:
            lineas = solo_lo_que_falla(lineas, c["tipo"])
        for linea in lineas:
            # El ".." anuncia lo que viene, y aca ya viene pegado.
            if not linea.startswith("  .. "):
                L(linea)
        return r
    tipo = c["tipo"]
    base = {"tipo": tipo, "desc": c.get("desc", tipo)}

    if tipo == "igualdad":
        faltan = [k for k in c["izq"] + c["der"]
                  if valores.get(partir_signo(k)[0]) is None]
        if faltan:
            nombres = [VALORES[partir_signo(k)[0]]["etiqueta"] for k in faltan]
            L(f"  ? {c['desc']}: sin datos ({'; '.join(nombres)})")
            return dict(base, estado="SIN DATOS")
        izq = sum(valores[k] * sg for k, sg in map(partir_signo, c["izq"]))
        der = sum(valores[k] * sg for k, sg in map(partir_signo, c["der"]))
        absoluto = bool(c.get("absoluto"))
        if absoluto:
            izq, der = abs(izq), abs(der)
        dif = izq - der
        tol = _tolerancia(c, izq, der, TOLERANCIA)
        ok = abs(dif) <= tol
        L(f"  {'OK ' if ok else '>> '}{c['desc']}"
          + ("   (en valor absoluto)" if absoluto else ""))
        L(f"        {fmt_monto(izq)}  vs  {fmt_monto(der)}"
          f"   dif {fmt_monto(dif)}"
          + (f"   (redondeo aceptado {fmt_monto(tol)})" if tol > TOLERANCIA else ""))
        # Si al cambiarle el signo a un lado la diferencia se hace mucho mas
        # chica, lo que falla es el signo y no los montos. Se avisa para no
        # dejar a la vista un descuadre gigante que en realidad no lo es.
        suma = izq + der
        if not ok and not absoluto and abs(suma) < abs(dif) / 2:
            L(f"        OJO: parece un problema de signo. Con un lado "
              f"invertido la diferencia sería {fmt_monto(suma)}.")
            if abs(suma) <= TOLERANCIA:
                L("        Los dos montos son iguales y de signo opuesto: "
                  "seguramente falta un '-' delante de una clave.")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    izquierda=izq, derecha=der, diferencia=dif,
                    dif_invertida=suma, absoluto=absoluto,
                    izq_claves=list(c["izq"]), der_claves=list(c["der"]))

    if tipo == "cuadro":
        return _comprobar_cuadro(c, valores, L, base)

    if tipo == "umbral":
        # |valor| <= maximo. Para residuos de redondeo, donde exigir 0 seria
        # irreal pero un numero grande delata un problema de verdad.
        clave = c["clave"]
        val = valores.get(clave)
        if val is None:
            L(f"  ? {c['desc']}: sin datos ({clave})")
            return dict(base, estado="SIN DATOS")
        tope = c.get("maximo", UMBRAL_DESCUADRE_CPRT)
        ok = abs(val) <= tope
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {VALORES[clave]['etiqueta']}")
        L(f"        vale {fmt_monto(val)}   (máximo aceptado {fmt_monto(tope)})")
        if not ok:
            L("        Un descuadre grande suele ser que el Cuadro de pagos se armó")
            L("        con una tabla distinta de la que quedó, o que faltó apretar")
            L("        «Actualiza Rango» antes de refrescar la tabla dinámica.")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    valor=val, maximo=tope)

    if tipo == "cero":
        faltan = [k for k in c["claves"]
                  if valores.get(partir_signo(k)[0]) is None]
        if faltan:
            L(f"  ? {c['desc']}: sin datos ({', '.join(faltan)})")
            return dict(base, estado="SIN DATOS")
        malos = {}
        for k in c["claves"]:
            bk, sg = partir_signo(k)
            if abs(valores[bk] * sg) > TOLERANCIA:
                malos[k] = valores[bk] * sg
        ok = not malos
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        for k, val in malos.items():
            L(f"        {VALORES[partir_signo(k)[0]]['etiqueta']} debería ser 0 "
              f"y vale {fmt_monto(val)}")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    valores={k: valores[partir_signo(k)[0]] * partir_signo(k)[1]
                             for k in c["claves"]},
                    fuera=list(malos))

    if tipo == "marcas":
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        res = buscar_marcas_rapido(ruta, c["hoja"], c["fila_inicio"],
                                   c["reglas"], L)
        if res is None:
            return dict(base, estado="SIN DATOS")
        ok = not res["conteo"]
        rangos = ", ".join(r for regla in c["reglas"] for r in regla["rangos"])
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {rangos}, desde la fila {c['fila_inicio']}")
        if ok:
            L("        sin errores ni textos prohibidos")
        for motivo, n in res["conteo"].items():
            L(f"        {n} celda(s) con {motivo}")
        for celda, motivo, val in res["marcas"]:
            L(f"          {celda:<9} {motivo:<18} {val}")
        total = sum(res["conteo"].values())
        if total > len(res["marcas"]):
            L(f"          ... y {total - len(res['marcas'])} más")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    conteo=res["conteo"], marcas=res["marcas"])

    if tipo == "tabla":
        ra = self.rutas.get(c["archivo_a"])
        rb = self.rutas.get(c["archivo_b"])
        if ra is None or rb is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        da = leer_columnas_rapido(ra, c["hoja_a"], c["cols_a"], c["fila_a"], L)
        db = leer_columnas_rapido(rb, c["hoja_b"], c["cols_b"], c["fila_b"], L)
        if da is None or db is None:
            return dict(base, estado="SIN DATOS")
        info_a, info_b = {}, {}
        ta = armar_tabla(da, c["cols_a"][0], c["cols_a"][1:], L,
                         c.get("nombre_a", "A"), info=info_a)
        tb = armar_tabla(db, c["cols_b"][0], c["cols_b"][1:], L,
                         c.get("nombre_b", "B"), info=info_b)
        solo_a = [ta[k][0] for k in ta if k not in tb]
        solo_b = [tb[k][0] for k in tb if k not in ta]
        difs = []
        for k in ta:
            if k not in tb:
                continue
            for i, (va, vb) in enumerate(zip(ta[k][1], tb[k][1])):
                na = va if isinstance(va, (int, float)) else None
                nb = vb if isinstance(vb, (int, float)) else None
                if na is None and nb is None:
                    continue
                if na is None or nb is None or abs(na - nb) > TOLERANCIA:
                    difs.append((ta[k][0], i, va, vb))
        # Las empresas repetidas son un fallo, no un aviso: la tabla se pega
        # copiada y una empresa dos veces significa que a alguien se le paga
        # o se le cobra dos veces.
        dups = []
        if c.get("sin_duplicados"):
            dups = ([(c.get("nombre_a", "A"), n, f) for n, f in info_a["duplicadas"]]
                    + [(c.get("nombre_b", "B"), n, f) for n, f in info_b["duplicadas"]])
        ok = not (solo_a or solo_b or difs or dups)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        for et, n, f in dups[:10]:
            L(f"        REPETIDA en {et}: {n[:34]} (fila {f})")
        if len(dups) > 10:
            L(f"        ... y {len(dups) - 10} repetición(es) más")
        if solo_a:
            L(f"        {len(solo_a)} empresa(s) solo en {c.get('nombre_a')}: "
              f"{', '.join(sorted(solo_a)[:10])}")
        if solo_b:
            L(f"        {len(solo_b)} empresa(s) solo en {c.get('nombre_b')}: "
              f"{', '.join(sorted(solo_b)[:10])}")
        if difs:
            nombres = c.get("nombres_valor") or ["valor 1", "valor 2"]
            L(f"        {len(difs)} diferencia(s) de monto:")
            for emp, i, va, vb in difs[:20]:
                et = nombres[i] if i < len(nombres) else f"col {i + 2}"
                dif = (va - vb) if isinstance(va, (int, float)) and isinstance(vb, (int, float)) else None
                L(f"          {emp[:28]:<30} {et:<12} {fmt_monto(va):>18} vs "
                  f"{fmt_monto(vb):>18}   dif {fmt_monto(dif)}")
            if len(difs) > 20:
                L(f"          ... y {len(difs) - 20} más")
        if ok:
            L(f"        las {len(ta)} empresas y sus montos coinciden")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    solo_a=solo_a, solo_b=solo_b, n_difs=len(difs),
                    difs=[(e, i, va, vb) for e, i, va, vb in difs[:40]],
                    duplicadas=[(et, n, f) for et, n, f in dups[:40]],
                    nombres_valor=c.get("nombres_valor"), filas_a=len(ta), filas_b=len(tb))

    if tipo == "formulas_cubren":
        # Las formulas de unas columnas tienen que llegar exactamente hasta
        # la ultima empresa: ni cortarse antes (empresa sin calcular) ni
        # seguir despues (arrastra 0 o vacio y ensucia los totales).
        ruta = self.rutas.get(c["archivo"])
        ref = c["referencia"]
        ruta_ref = self.rutas.get(ref["archivo"])
        if ruta is None or ruta_ref is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        cols = []
        for r in c["cols"]:
            cols.extend(expandir_columnas(r))
        f_ini = int(c["fila_inicio"])
        f_ini_ref = int(ref.get("fila_inicio", 1))

        datos_ref = leer_columnas_rapido(ruta_ref, ref["hoja"], [ref["col"]],
                                         f_ini_ref, L)
        if datos_ref is None:
            return dict(base, estado="SIN DATOS")
        # Ultima fila con una empresa de verdad en la columna de referencia.
        filas_emp = [f for f, v in datos_ref.get(ref["col"], {}).items()
                     if isinstance(v, str) and v.strip()
                     and normalizar(v) not in ("", "0")
                     and not v.startswith("#")]
        if not filas_emp:
            L(f"  ? {c['desc']}: no hay filas con datos")
            return dict(base, estado="SIN DATOS")
        ultima_ref = max(filas_emp)
        n_emp = len(filas_emp)
        # Las filas pueden estar corridas entre hojas (K desde 5, A desde 9).
        desfase = f_ini - f_ini_ref
        esperada = ultima_ref + desfase

        formulas = leer_formulas_rapido(ruta, c["hoja"], cols, f_ini, L)
        if formulas is None:
            return dict(base, estado="SIN DATOS")
        # Tambien se mira hasta donde hay VALOR, no solo formula. Motivos:
        #  - un 0 arrastrado por una formula que sobra es un valor, y hay que
        #    cazarlo aunque la formula este "bien" puesta;
        #  - si la columna trae valores pegados a mano en vez de formulas,
        #    igual hay que revisar que no sobren filas.
        valores_col = leer_columnas_rapido(ruta, c["hoja"], cols, f_ini, L)
        if valores_col is None:
            valores_col = {}

        faltan, sobran, sin_formula = [], [], []
        for col in cols:
            fs = formulas.get(col, set())
            vs = set(valores_col.get(col, {}))
            if not fs:
                sin_formula.append(col)
            alcance = max(fs | vs) if (fs or vs) else None
            if alcance is None:
                faltan.append((col, 0, esperada - f_ini + 1))
                continue
            if alcance < esperada:
                faltan.append((col, alcance, esperada - alcance))
            elif alcance > esperada:
                sobran.append((col, alcance, alcance - esperada))
        # Que una columna traiga valores pegados en vez de formulas no es un
        # error por si mismo: se avisa, pero lo que decide es el alcance.
        # Con solo_faltan, que las formulas sigan mas abajo NO es un error.
        # Hace falta para la H del CPRT: ahi el bloque de datos lo genera una
        # tabla dinamica que crece y se encoge, la formula esta arrastrada bien
        # abajo a proposito, y el exportador corta por la columna A. Lo unico
        # que importa es que no se quede corta.
        if c.get("solo_faltan"):
            sobran = []
        ok = not (faltan or sobran)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        nombres = c.get("nombres", {})
        L(f"        {n_emp} fila(s) con datos"
          + (f"   (las fórmulas van corridas {desfase:+d} fila(s))" if desfase else ""))
        L(f"        debería llegar hasta la fila {esperada}")
        def juntas(cols_mal):
            """Las que llegan a la misma fila, en un solo renglon."""
            por_fila = {}
            for col, ult, n in cols_mal:
                por_fila.setdefault((ult, n), []).append(nombres.get(col, col))
            return [(", ".join(x), *k) for k, x in por_fila.items()]

        for quienes, ult, n in juntas(faltan):
            L(f"          {quienes}: llega a la fila {ult}, FALTAN {n} "
              f"-> hay empresas sin calcular")
        for quienes, ult, n in juntas(sobran):
            L(f"          {quienes}: llega a la fila {ult}, SOBRAN {n} "
              f"-> arrastra 0 o vacío por debajo de la última empresa")
        if sin_formula:
            L(f"        (sin fórmulas, con valores escritos: "
              f"{', '.join(nombres.get(x, x) for x in sin_formula)})")
        if ok:
            L(f"        las {len(cols)} columna(s) llegan justo a la fila {esperada}")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    esperada=esperada, n_empresas=n_emp,
                    faltan=[(nombres.get(x, x), *y) for x, *y in faltan[:40]],
                    sobran=[(nombres.get(x, x), *y) for x, *y in sobran[:40]],
                    sin_formula=[nombres.get(x, x) for x in sin_formula])

    if tipo == "suma_por_empresa":
        # La columna de detalle trae la empresa repetida (una fila por
        # reemplazo). Se suma por empresa y se compara contra el total de la
        # tabla resumen. Todo dentro del mismo archivo y la misma hoja.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        cols_res = list(c["cols_resumen"])          # [empresa, val1, val2, ...]
        necesarias = [c["col_empresa"], c["col_monto"]] + cols_res
        datos = leer_columnas_rapido(ruta, c["hoja"], necesarias,
                                     c["fila_inicio"], L)
        if datos is None:
            return dict(base, estado="SIN DATOS")

        # 1) detalle: sumar el monto agrupando por empresa
        detalle, sin_empresa = {}, 0
        col_e, col_m = c["col_empresa"], c["col_monto"]
        for f in sorted(datos.get(col_e, {})):
            nombre = datos[col_e][f]
            if not isinstance(nombre, str) or not nombre.strip():
                continue
            k = normalizar(nombre)
            if k in ("", "0"):
                continue
            v = datos.get(col_m, {}).get(f)
            if not isinstance(v, (int, float)):
                if v is not None:
                    sin_empresa += 1
                continue
            acum, nom, filas = detalle.get(k, (0.0, nombre.strip(), 0))
            detalle[k] = (acum + float(v), nom, filas + 1)

        # 2) resumen: la tabla de totales
        info = {}
        resumen = armar_tabla(datos, cols_res[0], cols_res[1:], L,
                              c.get("nombre_resumen", "resumen"), info=info)

        difs, solo_det, solo_res = [], [], []
        for k, (suma, nom, nfilas) in detalle.items():
            if k not in resumen:
                solo_det.append(nom)
                continue
            vals = [v for v in resumen[k][1] if isinstance(v, (int, float))]
            total = sum(vals)
            if abs(suma - total) > TOLERANCIA:
                difs.append((nom, suma, total, suma - total, nfilas))
        for k in resumen:
            if k not in detalle:
                solo_res.append(resumen[k][0])

        dups = [n for n, _ in info.get("duplicadas", [])]
        ok = not (difs or solo_det or solo_res or dups)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {len(detalle)} empresa(s) en el detalle, {len(resumen)} en el resumen")
        if sin_empresa:
            L(f"        {sin_empresa} fila(s) con empresa pero sin monto numérico")
        for n in solo_det[:15]:
            L(f"          en el detalle y NO en el resumen: {n[:40]}")
        for n in solo_res[:15]:
            L(f"          en el resumen y NO en el detalle: {n[:40]}")
        for n in dups[:10]:
            L(f"          REPETIDA en el resumen: {n[:40]}")
        if difs:
            L(f"        {len(difs)} empresa(s) descuadrada(s) "
              f"(detalle  vs  resumen):")
            for nom, suma, total, dif, nfilas in sorted(
                    difs, key=lambda x: -abs(x[3]))[:20]:
                L(f"          {nom[:26]:<28} {fmt_monto(suma):>16} vs "
                  f"{fmt_monto(total):>16}  dif {fmt_monto(dif):>14}"
                  f"  ({nfilas} fila(s))")
            if len(difs) > 20:
                L(f"          ... y {len(difs) - 20} más")
            # Si invirtiendo el signo cuadra, el problema es de convencion.
            invertidos = sum(1 for _, s, t, _, _ in difs
                             if abs(s + t) <= TOLERANCIA)
            if invertidos:
                L(f"        OJO: en {invertidos} de esas empresas cuadraría "
                  f"con el signo invertido. Puede que el neto se calcule "
                  f"como recibe - paga y no como paga + recibe.")
        if ok:
            L(f"        las {len(detalle)} empresas cuadran una por una")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_detalle=len(detalle), n_resumen=len(resumen),
                    difs=[(n, s, t, d, nf) for n, s, t, d, nf in
                          sorted(difs, key=lambda x: -abs(x[3]))[:40]],
                    n_difs=len(difs), solo_detalle=solo_det[:40],
                    solo_resumen=solo_res[:40], duplicadas=dups[:40])

    if tipo == "suma_calculada":
        # Recalcula un monto FILA POR FILA a partir de sus componentes y lo
        # compara contra la columna que ya lo trae calculado.
        #   valor_fila = (suma de "terminos", con su signo) * (los "factores")
        # En el tabulado: (CV - CMg) * Generacion * USD  contra la columna E.
        #
        # Se compara el TOTAL, que es lo que se pidio, pero tambien se cuenta
        # cuantas filas fallan por su cuenta: en un total, dos errores de
        # signo contrario se cancelan y no se ven. Y saber si falla UNA fila o
        # TODAS distingue un dato malo de un problema de redondeo.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")

        terminos = [(t.lstrip("+-").upper(), -1.0 if t.startswith("-") else 1.0)
                    for t in c["terminos"]]
        factores = [f.upper() for f in c.get("factores", [])]
        contra = c["contra"].upper()
        cols = sorted({t for t, _ in terminos} | set(factores) | {contra})
        f_ini = int(c["fila_inicio"])

        datos = leer_columnas_rapido(ruta, c["hoja"], cols, f_ini, L)
        if datos is None:
            return dict(base, estado="SIN DATOS")

        def num(col, fila):
            v = datos.get(col, {}).get(fila)
            return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None

        filas = sorted({f for col in cols for f in datos.get(col, {})
                        if f >= f_ini})
        tol_fila = float(c.get("tolerancia_fila", 0.5))
        suma_calc = suma_real = 0.0
        n_usadas = n_sin_datos = 0
        malas = []
        for f in filas:
            comps = {col: num(col, f) for col in cols}
            real = comps[contra]
            # Una fila sin ningun dato es el relleno del final: se ignora.
            if real is None and all(comps[col] is None for col, _ in terminos):
                continue
            if any(comps[col] is None for col, _ in terminos) or \
               any(comps[col] is None for col in factores):
                n_sin_datos += 1
                continue
            calc = sum(comps[col] * sg for col, sg in terminos)
            for col in factores:
                calc *= comps[col]
            real = real if real is not None else 0.0
            suma_calc += calc
            suma_real += real
            n_usadas += 1
            if abs(calc - real) > tol_fila:
                malas.append((f, calc, real, calc - real))

        if not n_usadas:
            L(f"  ? {c['desc']}: no hubo ninguna fila con todos los datos")
            return dict(base, estado="SIN DATOS")

        formula = " ".join(
            (("- " if sg < 0 else ("+ " if i else "")) + col)
            for i, (col, sg) in enumerate(terminos))
        if factores:
            formula = f"({formula}) * " + " * ".join(factores)
        dif = suma_calc - suma_real
        tol = float(c.get("tolerancia", TOLERANCIA))
        ok = abs(dif) <= tol
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {n_usadas} fila(s) usadas, desde la {f_ini}"
          + (f"; {n_sin_datos} omitida(s) por falta de algún componente"
             if n_sin_datos else ""))
        L(f"        {formula}  =  {fmt_monto(suma_calc)}")
        L(f"        columna {contra}          =  {fmt_monto(suma_real)}")
        L(f"        diferencia            =  {fmt_monto(dif)}"
          f"   (máximo aceptado {fmt_monto(tol)})")
        if suma_real:
            L(f"        en proporción         =  {dif / suma_real:.2%}")
        if malas:
            L(f"        {len(malas)} de {n_usadas} fila(s) no cuadran por su "
              f"cuenta (más de {fmt_monto(tol_fila)} de diferencia):")
            for f, calc, real, d in sorted(malas, key=lambda x: -abs(x[3]))[:12]:
                L(f"          fila {f}: calculado {fmt_monto(calc)} vs "
                  f"{contra}{f} {fmt_monto(real)}   dif {fmt_monto(d)}")
            if len(malas) > 12:
                L(f"          ... y {len(malas) - 12} fila(s) más")
            if len(malas) == n_usadas:
                L("        Fallan TODAS las filas: mirá si es redondeo o si "
                  "alguna columna no es la que se cree.")
        elif ok:
            L(f"        las {n_usadas} filas cuadran una por una")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    suma_calculada=suma_calc, suma_real=suma_real,
                    diferencia=dif, tolerancia=tol, formula=formula,
                    n_filas=n_usadas, n_sin_datos=n_sin_datos,
                    n_malas=len(malas),
                    malas=[(f, a, b, d) for f, a, b, d in
                           sorted(malas, key=lambda x: -abs(x[3]))[:40]])

    if tipo == "retencion_coherente":
        # La H del CPRT es la G con las retenciones puestas en 0:
        #     H = SI(CONTAR.SI(retenciones; acreedor)<>0; 0; 1) * G
        # O sea que en cada fila la H solo puede ser IGUAL a la G, o CERO.
        # Cualquier otro valor significa que la formula de la H esta mal, y eso
        # SI es un error, porque el csv se arma con la H.
        # Que haya filas en 0 no es un error: es una retencion de verdad. Pero
        # se avisa con el monto, porque es plata que no se paga.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        cg, ch, cref = c["col_g"], c["col_h"], c["col_referencia"]
        ca = c.get("col_acreedor", cref)
        d = leer_columnas_rapido(ruta, c["hoja"], sorted({cg, ch, cref, ca}),
                                 c["fila_inicio"], L)
        if d is None:
            return dict(base, estado="SIN DATOS")
        filas = [f for f, v in d.get(cref.upper(), {}).items()
                 if isinstance(v, str) and v.strip()]
        iguales, retenidas, raras, sin_h = 0, [], [], []
        total_ret = 0.0
        for f in sorted(filas):
            g = d.get(cg.upper(), {}).get(f)
            h = d.get(ch.upper(), {}).get(f)
            if not isinstance(g, (int, float)) or isinstance(g, bool):
                continue
            if not isinstance(h, (int, float)) or isinstance(h, bool):
                sin_h.append(f)      # la formula de la H no llega hasta aca
                continue
            if abs(h - g) <= TOLERANCIA:
                iguales += 1
            elif abs(h) <= TOLERANCIA:
                retenidas.append((f, float(g)))
                total_ret += float(g)
            else:
                raras.append((f, float(g), float(h)))
        por_empresa = {}
        for f, g in retenidas:
            nombre = str(d.get(ca.upper(), {}).get(f) or f"fila {f}").strip()
            por_empresa[nombre] = por_empresa.get(nombre, 0.0) + g
        por_empresa = sorted(por_empresa.items(), key=lambda x: -x[1])
        ok = not raras and not sin_h
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {len(filas)} fila(s): {iguales} se pagan completas, "
          f"{len(retenidas)} retenida(s) en 0")
        if sin_h:
            L(f"        {len(sin_h)} fila(s) SIN monto a pagar: la fórmula no "
              f"llega hasta abajo. El csv saldría con el monto vacío.")
            for f in sin_h[:10]:
                L(f"             fila {f}")
        if raras:
            L(f"        {len(raras)} fila(s) con un monto a pagar que no es el de la "
              f"matriz ni 0: la fórmula está mal.")
            for f, g, h in sorted(raras, key=lambda x: -abs(x[1] - x[2]))[:10]:
                L(f"             fila {f}: matriz {fmt_monto(g)}, "
                  f"a pagar {fmt_monto(h)}")
        if retenidas:
            L(f"        OJO: {fmt_clp(total_ret)} retenido en total. Estas empresas "
              f"NO reciben ese pago:")
            for nombre, g in por_empresa[:10]:
                L(f"             {nombre}: {fmt_clp(g)}")
            if len(por_empresa) > 10:
                L(f"             ... y {len(por_empresa) - 10} más")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_filas=len(filas), n_iguales=iguales,
                    n_retenidas=len(retenidas), total_retenido=total_ret,
                    retenidas=por_empresa[:40],
                    raras=[(f, g, h) for f, g, h in raras[:40]],
                    sin_h=sin_h[:40])

    if tipo == "prorrata_al_dia":
        # La hoja PRORRATA_RETIROS de las planillas 3, 5 y 6 es el pivote de
        # la tabla larga del Prorrata_Retiros: mismos numeros, otra forma.
        #     origen  ("Prorrata 15min", desde la fila 2; en el modo horario
        #             era PRORRATA_HORARIA_TABULAR):
        #             A Hora | B Suministrador | C Prorrata_horaria
        #     destino (PRORRATA_RETIROS): B8="Hora", C8.. suministradores,
        #             B9.. las horas, el resto los valores (0 si falta)
        #
        # Como son los MISMOS numeros reordenados, la suma por suministrador
        # tiene que coincidir exactamente. Eso caza el olvido de actualizar:
        # otro mes trae otros totales y casi siempre otros suministradores.
        r_dest = self.rutas.get(c["archivo"])
        r_orig = self.rutas.get(c["origen"]["archivo"])
        if r_dest is None or r_orig is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")

        # --- origen: tabla larga -> suma por suministrador ---
        o = c["origen"]
        do = leer_columnas_rapido(
            r_orig, o["hoja"], [o["col_hora"], o["col_suministrador"],
                                o["col_valor"]], o["fila_inicio"], L)
        if do is None:
            return dict(base, estado="SIN DATOS")
        ch, cs, cv = (x.upper() for x in (o["col_hora"],
                                          o["col_suministrador"],
                                          o["col_valor"]))
        suma_orig, horas_orig, n_orig = {}, set(), 0
        for f in sorted(do.get(cs, {})):
            sumi = do[cs].get(f)
            if not isinstance(sumi, str) or not sumi.strip():
                continue
            v = do.get(cv, {}).get(f)
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            k = normalizar(sumi)
            suma_orig[k] = suma_orig.get(k, 0.0) + float(v)
            h = do.get(ch, {}).get(f)
            if h is not None:
                horas_orig.add(str(h).strip())
            n_orig += 1
        L(f"        origen : {n_orig} fila(s), {len(suma_orig)} "
          f"suministrador(es), {len(horas_orig)} hora(s)")

        # --- destino: la matriz ---
        fila_enc = int(c["fila_encabezado"])
        cols = columnas_de_fila(r_dest, c["hoja"], fila_enc, L)
        if cols is None:
            return dict(base, estado="SIN DATOS")
        n_ini = col_letra_a_num(c["col_inicio"])
        cols = [x for x in cols if col_letra_a_num(x) >= n_ini]
        if not cols:
            L(f"  >> {c['desc']}")
            L(f"        la hoja {c['hoja']} está VACÍA: la prorrata nunca se pegó.")
            return dict(base, estado="NO CUADRA", n_origen=len(suma_orig),
                        n_destino=0, difs=[], solo_origen=[], solo_destino=[])
        datos = leer_columnas_rapido(r_dest, c["hoja"], cols, fila_enc, L)
        if datos is None:
            return dict(base, estado="SIN DATOS")
        # La primera columna es "Hora"; de la segunda en adelante, un
        # suministrador por columna.
        #
        # OJO con dos cosas de estas hojas:
        #  - A la DERECHA del bloque de prorrata puede haber mas columnas con
        #    los MISMOS nombres de suministrador pero con MONTOS (las
        #    planillas 5 y 6 los tienen), y columnas de total. Por eso se toma
        #    solo la PRIMERA columna de cada nombre: el bloque pegado empieza
        #    en B8, asi que es el de mas a la izquierda. Sumar las dos daba
        #    numeros de millones contra prorratas de dos digitos.
        #  - En la planilla 3 puede haber centrales pegadas a mano que quedan
        #    en 0%. Esas no estan en el origen y no son un error.
        col_hora = cols[0]
        filas_dato = sorted(f for f in datos.get(col_hora, {})
                            if f > fila_enc)
        n_filas_dest = len(filas_dato)
        suma_dest, vistos, repetidas = {}, set(), []
        for col in cols[1:]:
            nom = datos.get(col, {}).get(fila_enc)
            if not isinstance(nom, str) or not nom.strip():
                continue
            k = normalizar(nom)
            if k in vistos:
                repetidas.append(nom.strip())
                continue
            vistos.add(k)
            tot = 0.0
            for f in filas_dato:
                v = datos.get(col, {}).get(f)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    tot += float(v)
            suma_dest[k] = tot
        L(f"        destino: {n_filas_dest} fila(s) de hora, "
          f"{len(suma_dest)} columna(s) con nombre")
        if repetidas:
            L(f"        {len(repetidas)} columna(s) con un nombre ya visto "
              f"(bloques de montos a la derecha): se usa la primera de cada "
              f"una")

        # --- comparacion ---
        # La exigencia es ASIMETRICA a proposito: todo suministrador del
        # ORIGEN tiene que estar en la planilla con la misma suma. Lo que
        # sobra en la planilla solo se informa, porque hay dos motivos
        # legitimos: centrales pegadas a mano que quedan en 0% (planilla 3) y
        # columnas de totales o de montos que son parte de la hoja
        # (planillas 5 y 6).
        tol = c.get("tolerancia", TOL_PRORRATA_SUMA)
        solo_o = sorted(k for k in suma_orig if k not in suma_dest)
        sobran = sorted(k for k in suma_dest if k not in suma_orig)
        # De lo que sobra, solo se nombra lo que tiene algo distinto de cero:
        # una central en 0% no aporta nada y no vale la pena listarla.
        sobran_con_valor = [k for k in sobran if abs(suma_dest[k]) > tol]
        sobran_en_cero = [k for k in sobran if abs(suma_dest[k]) <= tol]
        difs = []
        n_ok = 0
        for k, v in suma_orig.items():
            if k not in suma_dest:
                continue
            d = suma_dest[k] - v
            if abs(d) > tol:
                difs.append((k, suma_dest[k], v, d))
            else:
                n_ok += 1
        # Las horas: solo se avisa. La hoja puede tener filas de mas abajo
        # que no son parte de la matriz.
        dif_horas = bool(horas_orig) and len(horas_orig) != n_filas_dest
        ok = not (difs or solo_o)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {n_ok} de {len(suma_orig)} suministrador(es) del origen "
          f"cuadran")
        if dif_horas:
            L(f"        (las horas no coinciden: {len(horas_orig)} en el "
              f"origen y {n_filas_dest} filas en la planilla)")
        for k in solo_o[:10]:
            L(f"          FALTA en la planilla: {k[:40]} "
              f"(origen {suma_orig[k]:.6f})")
        if len(solo_o) > 10:
            L(f"          ... y {len(solo_o) - 10} más")
        for k, vd, vo, d in sorted(difs, key=lambda x: -abs(x[3]))[:10]:
            L(f"          {k[:34]:<36} planilla {vd:.6f} vs origen {vo:.6f}")
        if len(difs) > 10:
            L(f"          ... y {len(difs) - 10} más")
        if sobran_en_cero:
            L(f"        {len(sobran_en_cero)} columna(s) de la planilla en 0 "
              f"que no están en el origen (normal): "
              + ", ".join(x[:20] for x in sobran_en_cero[:6])
              + (" ..." if len(sobran_en_cero) > 6 else ""))
        if sobran_con_valor:
            L(f"        {len(sobran_con_valor)} columna(s) de la planilla que "
              f"no son del origen (totales, montos): "
              + ", ".join(x[:22] for x in sobran_con_valor[:6])
              + (" ..." if len(sobran_con_valor) > 6 else ""))
        if not ok:
            L("        La prorrata de esta planilla NO es la del "
              "Prorrata_Retiros de este mes.")
            L("        Hay que correr «Actualizar data» y marcar Prorrata.")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_origen=len(suma_orig), n_destino=len(suma_dest),
                    n_ok=n_ok, horas_origen=len(horas_orig),
                    horas_destino=n_filas_dest,
                    solo_origen=solo_o[:40],
                    solo_destino=sobran_con_valor[:40],
                    sobran_en_cero=len(sobran_en_cero),
                    difs=[(k, vd, vo, d) for k, vd, vo, d in
                          sorted(difs, key=lambda x: -abs(x[3]))[:40]])

    if tipo == "pago_por_empresa":
        # La planilla 1 y la 9 (o la 4) son dos calculos PARALELOS del mismo
        # pago: la 1 lo saca por empresa y concepto directo, la 9 lo saca
        # prorrateando por retiros y despues lo agrupa. Tienen que dar lo
        # mismo, y hasta ahora nadie lo comparaba.
        #
        # Detalles que importan:
        #  - Los nombres de concepto NO se escriben igual: la 1 dice
        #    "CO ERNC" y la 9 "CO_ERNC". Por eso clave_concepto().
        #  - El monto de la 9 corresponde a la columna PAGA de la 1, no a
        #    RECIBE. Verificado en 2409: contra PAGA los 664 pares cuadran
        #    (peor diferencia 58 pesos); contra RECIBE solo 41 de 664.
        #  - La 1 tiene conceptos que la 9 no (los "ID", y CCA/CO/SC_SSCC que
        #    viven en la planilla 4). Solo se comparan los que estan en las
        #    DOS; los que sobran de un lado se informan, no fallan.
        det, res = c["detalle"], c["resumen"]
        # Conceptos que no se comparan aunque esten en los dos lados (en 15
        # minutos, los EDAC: estan en la planilla 1 y no en la 9).
        excluir = {clave_concepto(x) for x in c.get("excluir_conceptos", [])}
        r_det = self.rutas.get(det["archivo"])
        r_res = self.rutas.get(res["archivo"])
        if r_det is None or r_res is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")

        # --- lado detalle (la planilla 9 o 4: una fila por retiro) ---
        dd = leer_columnas_rapido(
            r_det, det["hoja"],
            [det["col_concepto"], det["col_empresa"], det["col_monto"]],
            det["fila_inicio"], L)
        if dd is None:
            return dict(base, estado="SIN DATOS")
        cc, ce, cm = (x.upper() for x in
                      (det["col_concepto"], det["col_empresa"], det["col_monto"]))
        pdet, n_det = {}, 0
        for f in sorted(dd.get(cc, {})):
            con, emp = dd[cc].get(f), dd.get(ce, {}).get(f)
            if not isinstance(con, str) or not con.strip():
                continue
            if not isinstance(emp, str) or not emp.strip():
                continue
            v = dd.get(cm, {}).get(f)
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            k = (clave_concepto(con), clave_concepto(emp))
            pdet[k] = pdet.get(k, 0.0) + float(v)
            n_det += 1
        L(f"        {det['nombre']}: {n_det} fila(s) -> {len(pdet)} par(es) "
          f"(concepto, empresa)")

        # --- lado resumen (la planilla 1: ya viene por empresa y concepto) ---
        dr = leer_columnas_rapido(
            r_res, res["hoja"],
            [res["col_concepto"], res["col_empresa"], res["col_monto"]],
            res["fila_inicio"], L)
        if dr is None:
            return dict(base, estado="SIN DATOS")
        rc, re_, rm = (x.upper() for x in
                       (res["col_concepto"], res["col_empresa"], res["col_monto"]))
        pres, n_res = {}, 0
        for f in sorted(dr.get(rc, {})):
            con, emp = dr[rc].get(f), dr.get(re_, {}).get(f)
            if not isinstance(con, str) or not con.strip():
                continue
            if not isinstance(emp, str) or not emp.strip():
                continue
            v = dr.get(rm, {}).get(f)
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            k = (clave_concepto(con), clave_concepto(emp))
            pres[k] = pres.get(k, 0.0) + float(v)
            n_res += 1
        L(f"        {res['nombre']}: {n_res} fila(s) -> {len(pres)} par(es)")

        # Solo los conceptos que estan en los dos lados (y no excluidos).
        con_det = {k[0] for k in pdet} - excluir
        con_res = {k[0] for k in pres} - excluir
        if excluir:
            L(f"        se dejan fuera: {', '.join(c.get('excluir_conceptos', []))}")
        comunes = con_det & con_res
        solo_det = sorted(con_det - con_res)
        solo_res = sorted(con_res - con_det)
        L(f"        conceptos en común: {len(comunes)}  "
          f"({', '.join(sorted(comunes))})")
        if solo_res:
            L(f"        solo en {res['nombre']}: {', '.join(solo_res)}"
              f"   (no se comparan)")
        if solo_det:
            L(f"        solo en {det['nombre']}: {', '.join(solo_det)}"
              f"   (no se comparan)")

        tol = c.get("tolerancia", TOL_PAGO_EMPRESA)
        # El signo de la columna PAGA de la planilla 1 NO es consistente: es
        # positivo para los conceptos de la planilla 9 (CPF, CSF, CTF, CRA,
        # REA, CO ERNC) y NEGATIVO para los de la planilla 4 (CCA, CO,
        # SC_SSCC). Verificado en 2409, en la misma columna E de la misma hoja.
        # Como la convencion cambia dentro del mismo archivo, no se puede
        # distinguir "convencion" de "error de signo", asi que se compara la
        # MAGNITUD y se informa aparte cuantos pares venian con signo opuesto.
        absoluto = c.get("absoluto", True)
        difs, faltan_res, faltan_det = [], [], []
        n_ok, n_signo = 0, 0
        for k, v in pdet.items():
            if k[0] not in comunes:
                continue
            if k not in pres:
                # Un par que falta con monto ~0 no es un problema: la
                # planilla 1 lista la empresa con 0 y la 9 simplemente no
                # tiene filas para ella en ese concepto.
                if abs(v) > tol:
                    faltan_res.append((k, v))
                continue
            vr = pres[k]
            if absoluto:
                if v * vr < 0:
                    n_signo += 1
                d = abs(v) - abs(vr)
            else:
                d = v - vr
            if abs(d) > tol:
                difs.append((k, v, vr, d))
            else:
                n_ok += 1
        for k, v in pres.items():
            if k[0] in comunes and k not in pdet and abs(v) > tol:
                faltan_det.append((k, v))

        ok = not (difs or faltan_res or faltan_det)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {n_ok} par(es) cuadran dentro de {fmt_monto(tol)}"
          + ("  (se compara la magnitud)" if absoluto else ""))
        if n_signo:
            L(f"        {n_signo} par(es) venían con el signo opuesto, que es "
              f"convención de la planilla 1 y no un error.")
        if difs:
            L(f"        {len(difs)} par(es) con diferencia mayor:")
            for (co, em), vd, vr, d in sorted(difs, key=lambda x: -abs(x[3]))[:15]:
                L(f"          {co:<12} {em[:24]:<26} "
                  f"{det['nombre']} {fmt_monto(vd):>16}  vs  "
                  f"{res['nombre']} {fmt_monto(vr):>16}   dif {fmt_monto(d)}")
            if len(difs) > 15:
                L(f"          ... y {len(difs) - 15} más")
        for (co, em), v in faltan_res[:10]:
            L(f"          {co} / {em[:26]}: está en {det['nombre']} "
              f"({fmt_monto(v)}) y NO en {res['nombre']}")
        if len(faltan_res) > 10:
            L(f"          ... y {len(faltan_res) - 10} más")
        for (co, em), v in faltan_det[:10]:
            L(f"          {co} / {em[:26]}: está en {res['nombre']} "
              f"({fmt_monto(v)}) y NO en {det['nombre']}")
        if len(faltan_det) > 10:
            L(f"          ... y {len(faltan_det) - 10} más")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_ok=n_ok, n_difs=len(difs), n_signo=n_signo,
                    comunes=sorted(comunes),
                    solo_detalle=solo_det, solo_resumen=solo_res,
                    difs=[(f"{co} / {em}", vd, vr, d) for (co, em), vd, vr, d in
                          sorted(difs, key=lambda x: -abs(x[3]))[:40]],
                    faltan_resumen=[f"{co} / {em}" for (co, em), _ in faltan_res[:40]],
                    faltan_detalle=[f"{co} / {em}" for (co, em), _ in faltan_det[:40]])

    if tipo == "planilla4":
        return dict(base, **_planilla4.comprobar(c, self.rutas, L))

    if tipo == "pago_por_concepto":
        # El TOTAL de cada tipo de pago: planilla 9 (una fila por retiro)
        # contra la planilla 1 (01.SSCC_Recurso_Tecnico), sumando cada lado
        # por su columna de concepto. Es la otra mitad de pago_por_empresa:
        # la 9 y la 1 reparten con prorratas distintas, asi que el monto por
        # empresa puede diferir y el total de cada tipo igual tiene que ser el
        # mismo. Nacio de la revision de 2601 (usuaria, 2026-11-23): el CRA
        # del cuadro de pago no coincidia con el de la planilla 9.
        #
        # Igual que en pago_por_empresa: los nombres se comparan con
        # clave_concepto ("CO ERNC" = "CO_ERNC"), se compara la MAGNITUD (el
        # signo de PAGA cambia segun el concepto dentro de la planilla 1) y
        # solo los tipos que estan en los dos lados; los demas se informan.
        det, res = c["detalle"], c["resumen"]
        excluir = {clave_concepto(x) for x in c.get("excluir_conceptos", [])}
        r_det = self.rutas.get(det["archivo"])
        r_res = self.rutas.get(res["archivo"])
        if r_det is None or r_res is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")

        # Tipos que en la 9 se llaman distinto que en la 1:
        # {"C.Frec": "SC_SSCC"} suma el C.Frec de la 9 contra el SC_SSCC de la 1.
        equiv = {clave_concepto(a): (clave_concepto(b), f"{a} = {b}")
                 for a, b in (c.get("equivalencias") or {}).items()}

        def por_concepto(ruta, lado, renombrar=False):
            """{clave: [suma, n_filas, nombre_tal_cual]} o None."""
            d = leer_columnas_rapido(ruta, lado["hoja"],
                                     [lado["col_concepto"], lado["col_monto"]],
                                     lado["fila_inicio"], L)
            if d is None:
                return None
            cc, cm = lado["col_concepto"].upper(), lado["col_monto"].upper()
            out = {}
            for f in sorted(d.get(cc, {})):
                con = d[cc].get(f)
                if not isinstance(con, str) or not con.strip():
                    continue
                v = d.get(cm, {}).get(f)
                if not isinstance(v, (int, float)) or isinstance(v, bool):
                    continue
                k, nom = clave_concepto(con), con.strip()
                if renombrar and k in equiv:
                    k, nom = equiv[k]
                reg = out.setdefault(k, [0.0, 0, nom])
                reg[0] += float(v)
                reg[1] += 1
            return out

        tdet = por_concepto(r_det, det, renombrar=True)
        tres = por_concepto(r_res, res)
        if tdet is None or tres is None:
            return dict(base, estado="SIN DATOS")
        if excluir:
            L(f"        se dejan fuera: {', '.join(c.get('excluir_conceptos', []))}")
        con_det = set(tdet) - excluir
        con_res = set(tres) - excluir
        comunes = sorted(con_det & con_res)
        solo_det = sorted(tdet[k][2] for k in con_det - con_res)
        solo_res = sorted(tres[k][2] for k in con_res - con_det)
        if solo_res:
            L(f"        solo en {res['nombre']}: {', '.join(solo_res)}"
              f"   (no se comparan)")
        if solo_det:
            L(f"        solo en {det['nombre']}: {', '.join(solo_det)}"
              f"   (no se comparan)")

        filas, n_ok = [], 0
        for k in comunes:
            vd, vr = tdet[k][0], tres[k][0]
            d = abs(vd) - abs(vr)
            bien = abs(d) <= _tolerancia(c, vd, vr, TOLERANCIA)
            n_ok += bien
            filas.append((tdet[k][2], vd, vr, d, bien))
        ok = bool(comunes) and n_ok == len(comunes)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}   (en valor absoluto)")
        for nom, vd, vr, d, bien in filas:
            L(f"        {'OK' if bien else '>>'} {nom:<10} "
              f"{det['nombre']} {fmt_monto(vd):>18}  vs  "
              f"{res['nombre']} {fmt_monto(vr):>18}   dif {fmt_monto(d)}")
        if not comunes:
            L("        ningún tipo de pago en común: revisar las columnas")
        return dict(base, estado=("OK" if ok else
                                  "NO CUADRA" if comunes else "SIN DATOS"),
                    n_ok=n_ok, n_difs=len(comunes) - n_ok,
                    comunes=[tdet[k][2] for k in comunes],
                    solo_detalle=solo_det, solo_resumen=solo_res,
                    difs=[(nom, vd, vr, d) for nom, vd, vr, d, bien in filas
                          if not bien])

    if tipo == "bloque_contra_origen":
        # Compara UN bloque del destino (SC o CO) contra su origen filtrado por
        # embalses: cantidad de filas y suma del monto. Es lo unico que dice si
        # los datos pegados son los de este mes; el resto de V10 solo mira que
        # el destino sea coherente consigo mismo.
        # Se hace por bloque separado a proposito, para poder decir CUAL de los
        # dos hay que volver a traer y no actualizar los dos al azar.
        de, org = c["destino"], c["origen"]
        r_dest = self.rutas.get(de["archivo"])
        r_orig = self.rutas.get(org["archivo"])
        if r_dest is None or r_orig is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        permitidas = {clave_central(x) for x in CENTRALES_EMBALSE}

        # --- destino: solo las filas de este tipo ---
        dd = leer_columnas_rapido(
            r_dest, de["hoja"],
            [de["col_tipo"], de["col_monto"], de["col_central"]],
            de["fila_inicio"], L)
        if dd is None:
            return dict(base, estado="SIN DATOS")
        objetivo = normalizar(de["tipo"])
        n_dest, suma_dest, cent_dest = 0, 0.0, set()
        for f in sorted(dd.get(de["col_tipo"].upper(), {})):
            if normalizar(dd[de["col_tipo"].upper()][f]) != objetivo:
                continue
            n_dest += 1
            v = dd.get(de["col_monto"].upper(), {}).get(f)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                suma_dest += float(v)
            nom = dd.get(de["col_central"].upper(), {}).get(f)
            if isinstance(nom, str) and nom.strip():
                cent_dest.add(clave_central(nom))

        # --- origen: solo los embalses ---
        do = leer_columnas_rapido(
            r_orig, org["hoja"], [org["col_central"], org["col_monto"]],
            org["fila_inicio"], L)
        if do is None:
            return dict(base, estado="SIN DATOS")
        n_orig, suma_orig, cent_orig = 0, 0.0, set()
        for f in sorted(do.get(org["col_central"].upper(), {})):
            nom = do[org["col_central"].upper()][f]
            if not isinstance(nom, str) or not nom.strip():
                continue
            k = clave_central(nom)
            if k not in permitidas:
                continue
            n_orig += 1
            cent_orig.add(k)
            v = do.get(org["col_monto"].upper(), {}).get(f)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                suma_orig += float(v)

        dif = suma_dest - suma_orig
        ok_filas = n_dest == n_orig
        ok_monto = abs(dif) <= TOLERANCIA
        solo_d = sorted(cent_dest - cent_orig)
        solo_o = sorted(cent_orig - cent_dest)
        ok = ok_filas and ok_monto and not solo_d and not solo_o
        etq = de["tipo"]
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        destino ({etq}): {n_dest} fila(s), "
          f"{fmt_monto(suma_dest)}   [{de['hoja']}]")
        L(f"        origen  : {n_orig} fila(s), {fmt_monto(suma_orig)}   "
          f"[{Path(r_orig).name}]")
        if not ok_filas:
            L(f"        FALTAN o SOBRAN filas: {n_dest - n_orig:+d}")
        if not ok_monto:
            L(f"        diferencia de monto: {fmt_monto(dif)}")
        for k in solo_o[:10]:
            L(f"          está en el origen y NO en el destino: {k}")
        for k in solo_d[:10]:
            L(f"          está en el destino y NO en el origen: {k}")
        if not ok:
            L(f"        >>> HAY QUE VOLVER A TRAER LOS {etq} <<<")
            L(f"            (no hace falta tocar el otro bloque)")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    bloque=etq, n_destino=n_dest, n_origen=n_orig,
                    suma_destino=suma_dest, suma_origen=suma_orig,
                    diferencia=dif, solo_destino=solo_d[:40],
                    solo_origen=solo_o[:40])

    if tipo == "suma_fila":
        # Cada fila del bloque de prorrata tiene que sumar el 100%: escrito
        # como 1 o como 100, segun la planilla. Se aceptan los dos, pero se
        # avisa si un mismo archivo mezcla, porque eso ya es un error.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        cols = expandir_columnas(c["rango"])
        f_ini = int(c["fila_inicio"])
        datos = leer_columnas_rapido(ruta, c["hoja"], cols, f_ini, L)
        if datos is None:
            return dict(base, estado="SIN DATOS")
        # Se usa una columna de referencia para saber cuales filas EXISTEN:
        # una fila sin prorrata no es lo mismo que una fila que no existe.
        # Con col_tipo se puede decir si la fila mala es de SC o de CO, que es
        # lo que hace falta para saber cual bloque volver a traer.
        col_tipo = c.get("col_tipo")
        tipos = {}
        if col_tipo:
            dt = leer_columnas_rapido(ruta, c["hoja"], [col_tipo], f_ini, L)
            if dt is not None:
                tipos = {f: (str(v).strip() if isinstance(v, str) else v)
                         for f, v in dt.get(col_tipo.upper(), {}).items()}

        def de_quien(f):
            t = tipos.get(f)
            return str(t) if t else "?"

        col_ref = c.get("col_referencia")
        filas_ref = None
        if col_ref:
            dref = leer_columnas_rapido(ruta, c["hoja"], [col_ref], f_ini, L)
            if dref is not None:
                filas_ref = {f for f, v in dref.get(col_ref.upper(), {}).items()
                             if isinstance(v, str) and v.strip()
                             and clave_central(v) not in ("", "0")}
        if filas_ref is None:
            filas_ref = set()
            for col in cols:
                filas_ref |= set(datos.get(col, {}))
            filas_ref = {f for f in filas_ref if f >= f_ini}

        malas, ceros, escalas = [], [], {}
        for f in sorted(filas_ref):
            vals = [datos.get(col, {}).get(f) for col in cols]
            nums = [float(v) for v in vals
                    if isinstance(v, (int, float)) and not isinstance(v, bool)]
            total = sum(nums)
            # Una fila que suma 0 es VALIDA: no reparte nada. Se cuenta para
            # dejarlo a la vista, pero no hace fallar. Y no entra en la
            # deteccion de escala, porque el 0 no dice si la planilla trabaja
            # en 1 o en 100.
            if not nums or abs(total) <= TOL_PRORRATA:
                ceros.append(f)
                continue
            # ¿1 o 100? se acepta el que quede mas cerca.
            cerca = min(TOTALES_PRORRATA, key=lambda t: abs(total - t))
            tol = TOL_PRORRATA * max(1.0, cerca)
            if abs(total - cerca) <= tol:
                escalas[cerca] = escalas.get(cerca, 0) + 1
            else:
                malas.append((f, total))

        mezcla = len(escalas) > 1
        ok = not malas and not mezcla
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {len(filas_ref)} fila(s) revisadas")
        for esc, n in sorted(escalas.items()):
            L(f"        {n} fila(s) suman {esc:g}")
        if mezcla:
            L("        OJO: el archivo MEZCLA filas que suman 1 con filas que")
            L("             suman 100. Una de las dos está mal.")
        # Se agrupa por bloque para poder decir cual hay que volver a traer.
        por_bloque = {}
        for f, t in malas:
            por_bloque.setdefault(de_quien(f), []).append((f, t))
        for f, t in malas[:15]:
            L(f"          fila {f} ({de_quien(f)}): suma {t!r}")
        if len(malas) > 15:
            L(f"          ... y {len(malas) - 15} fila(s) más")
        if malas and col_tipo:
            resumen = ", ".join(f"{len(v)} de {k}"
                                for k, v in sorted(por_bloque.items()))
            L(f"        las filas malas son: {resumen}")
            solo = [k for k in por_bloque if k != "?"]
            if len(solo) == 1:
                L(f"        >>> HAY QUE VOLVER A TRAER LOS {solo[0]} <<<")
                L(f"            (no hace falta tocar el otro bloque)")
        if ceros:
            L(f"        {len(ceros)} fila(s) suman 0 (no reparten nada, "
              f"está permitido)")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_filas=len(filas_ref), escalas=dict(escalas),
                    malas=[(f, t, de_quien(f)) for f, t in malas[:40]],
                    ceros=ceros[:40], mezcla=mezcla,
                    por_bloque={k: len(v) for k, v in por_bloque.items()})

    if tipo == "centrales_en_lista":
        # Dos cosas, segun los flags:
        #   exigir  -> toda central de la columna tiene que estar en la lista
        #   sufijo  -> avisar de las "-numero" que NO estan en la lista, que es
        #              la senal de que apareció una unidad de embalse nueva
        lista = CENTRALES_EMBALSE
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        permitidas = {clave_central(x) for x in lista}
        col = c["columna"].upper()
        datos = leer_columnas_rapido(ruta, c["hoja"], [col],
                                     c["fila_inicio"], L)
        if datos is None:
            return dict(base, estado="SIN DATOS")
        vistas, fuera, sospechosas, ignoradas = {}, {}, {}, 0
        for f in sorted(datos.get(col, {})):
            v = datos[col][f]
            if not isinstance(v, str) or not v.strip() or v.startswith("#"):
                continue
            nom = v.strip()
            k = clave_central(nom)
            if k in ("", "0"):
                continue
            if k in permitidas:
                vistas[k] = nom
            else:
                fuera.setdefault(k, (nom, f))
                if RE_UNIDAD_CENTRAL.search(nom):
                    # Las que la usuaria ya dijo que NO son embalse no se avisan.
                    if k in CENTRALES_IGNORADAS:
                        ignoradas += 1
                    else:
                        sospechosas.setdefault(k, (nom, f))

        malos = []
        if c.get("exigir"):
            malos = list(fuera.values())
        avisar = list(sospechosas.values()) if c.get("avisar_sufijo") else []
        faltan = [x for x in lista if clave_central(x) not in vistas] \
            if c.get("exigir_todas") else []

        ok = not (malos or avisar or faltan)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        lista: {len(lista)} central(es) de embalse")
        L(f"        centrales: "
          f"{len(vistas)} de la lista, {len(fuera)} fuera de la lista")
        for nom, f in malos[:15]:
            L(f"          fila {f}: «{nom[:34]}» no es una central de embalse")
        if len(malos) > 15:
            L(f"          ... y {len(malos) - 15} más")
        for nom, f in avisar[:15]:
            L(f"          fila {f}: «{nom[:34]}» termina en «-número» y NO está")
            L(f"                   en la lista. ¿Es una unidad nueva?")
        if len(avisar) > 15:
            L(f"          ... y {len(avisar) - 15} más")
        if avisar:
            L("          (al terminar se abre una ventana para decidir si son embalses)")
        if ignoradas and c.get("avisar_sufijo"):
            L(f"        {ignoradas} «-número» ya marcada(s) como NO embalse: no se avisan")
        for x in faltan[:15]:
            L(f"          falta: {x} no aparece en ninguna fila")
        if len(faltan) > 15:
            L(f"          ... y {len(faltan) - 15} más")
        if ok:
            L("        todas las centrales cuadran con la lista")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_lista=len(lista), n_vistas=len(vistas), n_fuera=len(fuera),
                    fuera=[f"{n} (fila {fi})" for n, fi in malos[:40]],
                    sufijo=[f"{n} (fila {fi})" for n, fi in avisar[:40]],
                    sufijo_nombres=[n for n, _ in avisar],
                    faltan=faltan[:40])

    if tipo == "matriz_al_dia":
        # La matriz tiene que estar armada con las empresas de AHORA. Si se
        # actualizaron los datos y no se corrio CuadroPago, la matriz queda
        # con las del mes anterior y nadie lo nota: sigue mostrando numeros.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        m = leer_matriz_pago(ruta, c["hoja"], L)
        if m is None or not m["pagan"] or not m["reciben"]:
            L(f"  >> {c['desc']}")
            L("        no se pudo leer la matriz, o está vacía. "
              "Seguramente falta correr «Cuadro de pagos».")
            return dict(base, estado="NO CUADRA", n_pagan=0, n_reciben=0)
        L(f"        matriz: {len(m['pagan'])} que pagan x "
          f"{len(m['reciben'])} que reciben, "
          f"{len(m['montos'])} par(es) con monto")

        # La verdad de quien paga y quien recibe esta en la tabla I:K.
        datos = leer_columnas_rapido(ruta, c["hoja"], ["I", "J", "K"],
                                     c["fila_tabla"], L)
        if datos is None:
            return dict(base, estado="SIN DATOS")
        esp_pagan, esp_reciben = {}, {}
        for f in sorted(datos.get("I", {})):
            nom = datos["I"][f]
            if not isinstance(nom, str) or not nom.strip():
                continue
            k = normalizar(nom)
            if k in ("", "0"):
                continue
            j = datos.get("J", {}).get(f)
            kk = datos.get("K", {}).get(f)
            if isinstance(j, (int, float)) and not isinstance(j, bool):
                esp_pagan[k] = nom.strip()
            if isinstance(kk, (int, float)) and not isinstance(kk, bool):
                esp_reciben[k] = nom.strip()
        L(f"        resumen por empresa: {len(esp_pagan)} pagan, "
          f"{len(esp_reciben)} reciben")

        hay_pagan = {normalizar(x) for x in m["pagan"]}
        hay_reciben = {normalizar(x) for x in m["reciben"]}
        faltan_p = [esp_pagan[k] for k in esp_pagan if k not in hay_pagan]
        sobran_p = [x for x in m["pagan"] if normalizar(x) not in esp_pagan]
        faltan_r = [esp_reciben[k] for k in esp_reciben if k not in hay_reciben]
        sobran_r = [x for x in m["reciben"] if normalizar(x) not in esp_reciben]

        # Y el nombre definido tiene que cubrir justo esa matriz, si no la
        # consulta lee de mas o de menos (falto apretar Actualiza Rango).
        nombre = c.get("nombre_definido")
        aviso_rango, rango_ok = None, True
        if nombre:
            crudo = leer_nombre_definido(ruta, nombre)
            fin = celdas_de_rango(crudo)
            # El rango excluye la fila y columna de totales: por eso -1 no,
            # sino que termina justo en la ultima empresa.
            if fin is None:
                aviso_rango = f"no se pudo leer el rango de la matriz ({nombre})"
                rango_ok = False
            elif (fin[0], fin[1]) != (m["ultima_fila"], m["ultima_col"]):
                aviso_rango = (
                    f"el rango de la matriz ({nombre}) no la cubre justo. "
                    "Falta apretar «Actualiza Rango».")
                rango_ok = False
            else:
                aviso_rango = f"el rango ({nombre}) cubre justo la matriz"

        ok = not (faltan_p or sobran_p or faltan_r or sobran_r) and rango_ok
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        for et, lista in (("PAGAN, falta en la matriz", faltan_p),
                          ("PAGAN, sobra en la matriz", sobran_p),
                          ("RECIBEN, falta en la matriz", faltan_r),
                          ("RECIBEN, sobra en la matriz", sobran_r)):
            for n in sorted(lista)[:10]:
                L(f"          {et}: {n[:40]}")
            if len(lista) > 10:
                L(f"          ... y {len(lista) - 10} mas ({et})")
        if aviso_rango:
            L(f"        {aviso_rango}")
        if not ok and (faltan_p or sobran_p or faltan_r or sobran_r):
            L("        La matriz no corresponde a los datos de ahora: "
              "falta correr «Cuadro de pagos».")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_pagan=len(m["pagan"]), n_reciben=len(m["reciben"]),
                    faltan_pagan=faltan_p[:40], sobran_pagan=sobran_p[:40],
                    faltan_reciben=faltan_r[:40], sobran_reciben=sobran_r[:40],
                    aviso_rango=aviso_rango)

    if tipo == "cprt_al_dia":
        # El CPRT sale de la dinamica. Si no se refresco, sus pares son los
        # del mes anterior aunque la matriz ya este bien.
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")
        m = leer_matriz_pago(ruta, c["hoja_matriz"], L)
        if m is None or not m["montos"]:
            L("  >> no se pudo leer la matriz; sin ella no hay con que "
              "comparar el CPRT.")
            return dict(base, estado="SIN DATOS")
        d = leer_columnas_rapido(ruta, c["hoja_cprt"],
                                 ["B", "E", "G"], c["fila_cprt"], L)
        if d is None:
            return dict(base, estado="SIN DATOS")
        pares_cprt = {}
        for f in sorted(d.get("B", {})):
            deu, acr = d["B"].get(f), d.get("E", {}).get(f)
            if not (isinstance(deu, str) and deu.strip()):
                continue
            if not (isinstance(acr, str) and acr.strip()):
                continue
            monto = d.get("G", {}).get(f)
            pares_cprt[(normalizar(deu), normalizar(acr))] = (
                deu.strip(), acr.strip(),
                float(monto) if isinstance(monto, (int, float)) else None)
        L(f"        CPRT: {len(pares_cprt)} par(es)   |   "
          f"matriz: {len(m['montos'])} par(es) con monto")

        # Direccion 1: todo par del CPRT tiene que existir en la matriz, y
        # con el mismo monto redondeado. Esto caza los pares viejos que
        # quedaron de un refresco anterior.
        fantasmas, difs = [], []
        for k, (deu, acr, monto) in pares_cprt.items():
            if k not in m["montos"]:
                fantasmas.append(f"{deu} -> {acr}")
                continue
            if monto is not None and abs(round(m["montos"][k]) - round(monto)) > 1:
                difs.append((deu, acr, monto, m["montos"][k]))
        # Direccion 2: solo se exigen los pares CLARAMENTE grandes. El CPRT
        # descarta los montos chicos, y el corte exacto no esta documentado
        # (en 2312 los excluidos llegaban a 8,7 y el menor incluido era 22,3).
        # Pedir los grandes caza un refresco viejo sin inventar el umbral.
        perdidos = [f"{p} -> {r}" for (p, r), v in m["montos"].items()
                    if abs(v) >= UMBRAL_PAR_SEGURO and (p, r) not in pares_cprt]
        ok = not (fantasmas or difs or perdidos)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        for n in sorted(fantasmas)[:10]:
            L(f"          en el CPRT y NO en la matriz: {n[:52]}")
        if len(fantasmas) > 10:
            L(f"          ... y {len(fantasmas) - 10} mas")
        for n in sorted(perdidos)[:10]:
            L(f"          en la matriz y NO en el CPRT: {n[:52]}")
        if len(perdidos) > 10:
            L(f"          ... y {len(perdidos) - 10} mas")
        for deu, acr, mc, mm in sorted(difs, key=lambda x: -abs(x[2] - x[3]))[:10]:
            L(f"          {deu[:18]} -> {acr[:18]}: CPRT {fmt_monto(mc)} "
              f"vs matriz {fmt_monto(mm)}")
        if len(difs) > 10:
            L(f"          ... y {len(difs) - 10} diferencia(s) mas")
        if not ok:
            L("        El CPRT no corresponde a la matriz de ahora: "
              "falta refrescar la tabla dinámica.")
        else:
            L(f"        los {len(pares_cprt)} pares del CPRT calzan con la matriz")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    n_cprt=len(pares_cprt), n_matriz=len(m["montos"]),
                    fantasmas=fantasmas[:40], perdidos=perdidos[:40],
                    difs=[(a, b, x, y) for a, b, x, y in difs[:40]])

    if tipo == "mismas_empresas":
        # Los dos lados tienen que traer EXACTAMENTE las mismas empresas: ni
        # una de mas ni una de menos. Los 0 y los vacios se descartan porque
        # son lo que arrastra una formula que sobra, y eso esta permitido.
        # Se compara el conjunto, no el largo ni la ultima: asi da igual el
        # orden y da igual que una columna tenga cola de ceros.
        la, lb = c["lado_a"], c["lado_b"]
        ra = self.rutas.get(la["archivo"])
        rb = self.rutas.get(lb["archivo"])
        if ra is None or rb is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        L(f"  .. {c['desc']}")

        def leer_lado(ruta, esp):
            d = leer_columnas_rapido(ruta, esp["hoja"], [esp["col"]],
                                     esp.get("fila_inicio", 1), L)
            if d is None:
                return None
            col = esp["col"].upper()
            out, dups, basura = {}, [], 0
            for f in sorted(d.get(col, {})):
                v = d[col][f]
                if isinstance(v, str) and v.startswith("#"):
                    basura += 1          # error de formula
                    continue
                if not isinstance(v, str) or not v.strip():
                    basura += 1          # numero (0) o vacio
                    continue
                k = normalizar(v)
                if k in ("", "0"):
                    basura += 1
                    continue
                if k in out:
                    dups.append((v.strip(), f))
                    continue
                out[k] = (v.strip(), f)
            nombre = esp.get("nombre", f"{esp['hoja']} {col}")
            L(f"        {nombre}: {len(out)} empresa(s)"
              + (f", {basura} fila(s) con 0/vacío descartadas" if basura else ""))
            return {"emp": out, "dups": dups, "nombre": nombre}

        a = leer_lado(ra, la)
        b = leer_lado(rb, lb)
        if a is None or b is None:
            return dict(base, estado="SIN DATOS")

        solo_a = [a["emp"][k][0] for k in a["emp"] if k not in b["emp"]]
        solo_b = [b["emp"][k][0] for k in b["emp"] if k not in a["emp"]]
        dups = []
        if c.get("sin_duplicados", True):
            dups = ([(a["nombre"], n, f) for n, f in a["dups"]]
                    + [(b["nombre"], n, f) for n, f in b["dups"]])
        ok = not (solo_a or solo_b or dups)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        if solo_a:
            L(f"        {len(solo_a)} empresa(s) en {a['nombre']} que FALTAN "
              f"en {b['nombre']}:")
            for n in sorted(solo_a)[:15]:
                L(f"          {n[:44]}")
            if len(solo_a) > 15:
                L(f"          ... y {len(solo_a) - 15} más")
        if solo_b:
            L(f"        {len(solo_b)} empresa(s) en {b['nombre']} que SOBRAN "
              f"(no están en {a['nombre']}):")
            for n in sorted(solo_b)[:15]:
                L(f"          {n[:44]}")
            if len(solo_b) > 15:
                L(f"          ... y {len(solo_b) - 15} más")
        for et, n, f in dups[:10]:
            L(f"        REPETIDA en {et}: {n[:36]} (fila {f})")
        if len(dups) > 10:
            L(f"        ... y {len(dups) - 10} repetición(es) más")
        if ok:
            L(f"        las {len(a['emp'])} empresas son las mismas en los dos lados")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    solo_a=solo_a[:40], solo_b=solo_b[:40],
                    duplicadas=[(et, n, f) for et, n, f in dups[:40]],
                    n_a=len(a["emp"]), n_b=len(b["emp"]),
                    nombre_a=a["nombre"], nombre_b=b["nombre"])

    if tipo == "pertenencia":
        ruta = self.rutas.get(c["archivo"])
        if ruta is None:
            L(f"  ? {c['desc']}: falta el archivo")
            return dict(base, estado="SIN DATOS")
        datos = leer_columnas_rapido(
            ruta, c["hoja"], list(c["origen"]) + list(c["destino"]),
            c.get("fila_inicio", 1), L)
        if datos is None:
            return dict(base, estado="SIN DATOS")

        def textos(cols, recolectar_dups=False):
            """{clave: (nombre, col, fila)}. Descarta vacios, errores y los
            "0" que aparecen cuando sobran formulas."""
            out, dups = {}, []
            for col in cols:
                for f in sorted(datos.get(col, {})):
                    v = datos[col][f]
                    if not isinstance(v, str) or not v.strip() or v.startswith("#"):
                        continue
                    k = normalizar(v)
                    if k in ("", "0"):
                        continue
                    if k in out:
                        if recolectar_dups:
                            dups.append((v.strip(), col, f))
                        continue
                    out[k] = (v.strip(), col, f)
            return (out, dups) if recolectar_dups else out

        orig = textos(c["origen"])
        dest, dups = textos(c["destino"], recolectar_dups=True)
        if not c.get("sin_duplicados_destino"):
            dups = []
        faltan = [orig[k] for k in orig if k not in dest]
        ok = not (faltan or dups)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        nombres = c.get("nombres", {})
        L(f"        {len(orig)} empresa(s) distintas en "
          f"{' y '.join(nombres.get(x, x) for x in c['origen'])}; {len(dest)} en "
          f"{' y '.join(nombres.get(x, x) for x in c['destino'])}")
        for nombre, col, f in faltan[:20]:
            L(f"          falta: {nombre[:34]:<36} (está en {nombres.get(col, col)}, fila {f})")
        if len(faltan) > 20:
            L(f"          ... y {len(faltan) - 20} más")
        for nombre, col, f in dups[:20]:
            L(f"          REPETIDA en {nombres.get(col, col)}, fila {f}: {nombre[:34]}")
        if len(dups) > 20:
            L(f"          ... y {len(dups) - 20} repetición(es) más")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    faltan=[n for n, _, _ in faltan[:40]],
                    duplicadas=[f"{n} (fila {f})" for n, col, f in dups[:40]],
                    n_origen=len(orig), n_destino=len(dest))

    if tipo == "ultimo_igual":
        ra = self.rutas.get(c["archivo_a"])
        rb = self.rutas.get(c["archivo_b"])
        if ra is None or rb is None:
            L(f"  ? {c['desc']}: falta uno de los archivos")
            return dict(base, estado="SIN DATOS")
        da = leer_columnas_rapido(ra, c["hoja_a"], [c["col_a"]],
                                  c.get("fila_a", 1), L)
        db = (da if (ra == rb and c["hoja_a"] == c["hoja_b"])
              else leer_columnas_rapido(rb, c["hoja_b"], [c["col_b"]],
                                        c.get("fila_b", 1), L))
        if da is None or db is None:
            return dict(base, estado="SIN DATOS")
        if ra == rb and c["hoja_a"] == c["hoja_b"] and c["col_b"] not in da:
            da2 = leer_columnas_rapido(ra, c["hoja_a"], [c["col_a"], c["col_b"]],
                                       c.get("fila_a", 1), L)
            da = db = da2 if da2 is not None else da
        fa, va = ultimo_significativo(da, c["col_a"])
        fb, vb = ultimo_significativo(db, c["col_b"])
        if va is None or vb is None:
            L(f"  ? {c['desc']}: una de las columnas no tiene datos útiles "
              f"({c['col_a']}={va}, {c['col_b']}={vb})")
            return dict(base, estado="SIN DATOS")
        if isinstance(va, (int, float)) and isinstance(vb, (int, float)):
            ok = abs(va - vb) <= TOLERANCIA
        else:
            ok = normalizar(va) == normalizar(vb)
        L(f"  {'OK ' if ok else '>> '}{c['desc']}")
        L(f"        {c['col_a']}{fa} = {str(va)[:38]!r}")
        L(f"        {c['col_b']}{fb} = {str(vb)[:38]!r}")
        return dict(base, estado="OK" if ok else "NO CUADRA",
                    a=f"{c['col_a']}{fa}", b=f"{c['col_b']}{fb}",
                    valor_a=va, valor_b=vb)

    L(f"  ? comprobación de tipo desconocido: {tipo}")
    return dict(base, estado="SIN DATOS")
