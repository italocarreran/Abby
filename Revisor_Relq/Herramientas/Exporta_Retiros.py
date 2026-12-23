# -*- coding: utf-8 -*-
"""
Exporta_Retiros.py
------------------
Lee Retiros_h.parquet (12M+ filas) y exporta a Excel SOLO lo que se filtra,
usando DuckDB para no cargar el parquet completo a memoria.

Filtros: Suministrador, Tipo, Barra, rango de Hora Mensual.
Salidas: hoja de resumen agregado (+ perfil horario y detalle opcionales).

Requisitos: pip install duckdb pandas openpyxl
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import subprocess, sys, traceback, time, threading

import duckdb
import pandas as pd

MAX_FILAS_EXCEL = 1_048_575   # tope de una hoja, menos el encabezado
UMBRAL_CSV = 200_000          # sobre esto, el detalle va a CSV aparte (openpyxl es muy lento)

# ---------------------------------------------------------------- config
def _morir(titulo, mensaje):
    """Muestra un error util incluso cuando el script corre con pythonw."""
    try:
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror(titulo, mensaje)
        raiz.destroy()
    except Exception:
        print(f"{titulo}: {mensaje}")
    raise SystemExit(1)


# __comun__/ vive en la carpeta de arriba (Revisor_Relq/).
DIR_REVISOR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(DIR_REVISOR))
try:
    from __comun__ import config as _cfg
except ImportError as e:
    _morir(
        "Falta la carpeta __comun__/",
        "Tiene que estar la carpeta '__comun__' adentro de Revisor_Relq.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta del Revisor: {DIR_REVISOR}\n\nDetalle: {e}",
    )

CONFIG_PATH = _cfg.carpeta_config() / "config.json"
SECCION = "Exporta_Retiros"   # el config.json es compartido con el Revisor


def leer_config():
    datos = _cfg.leer(CONFIG_PATH).get(SECCION, {})
    return datos if isinstance(datos, dict) else {}


def guardar_config(data):
    _cfg.guardar(CONFIG_PATH, {SECCION: {**leer_config(), **data}})


def abrir_en_explorador(ruta, es_archivo=False):
    p = Path(ruta)
    if not p.exists():
        return
    carpeta = p.parent if es_archivo else p
    if sys.platform == "win32":
        subprocess.Popen(["explorer", str(carpeta)])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(carpeta)])
    else:
        subprocess.Popen(["xdg-open", str(carpeta)])


def actualizar_color_label(lbl, valor, es_archivo=False):
    if not valor or valor.startswith("["):
        lbl.config(fg="red")
    elif es_archivo and Path(valor).is_file():
        lbl.config(fg="blue")
    elif not es_archivo and Path(valor).is_dir():
        lbl.config(fg="blue")
    else:
        lbl.config(fg="red")


def fmt_tiempo(seg):
    m, s = divmod(int(seg), 60)
    h, m = divmod(m, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


# ---------------------------------------------------------------- motor
AGRUPACIONES = {
    "Suministrador":                 ["Suministrador"],
    "Suministrador + Tipo":          ["Suministrador", "Tipo"],
    "Suministrador + Barra":         ["Suministrador", "Barra"],
    "Suministrador + Retiro":        ["Suministrador", "Retiro"],
    "Suministrador + clave":         ["Suministrador", "clave"],
    "Barra":                         ["Barra"],
    "Retiro":                        ["Retiro"],
    "Tipo":                          ["Tipo"],
    "Barra + Tipo":                  ["Barra", "Tipo"],
    "Hora Mensual (perfil)":         ['"Hora Mensual"'],
    "Suministrador + Hora Mensual":  ["Suministrador", '"Hora Mensual"'],
}


def q(col):
    """Cita un nombre de columna para SQL."""
    return col if col.startswith('"') else f'"{col}"'


def sql_in(col, vals):
    lista = ", ".join("'" + str(v).replace("'", "''") + "'" for v in vals)
    return f"{q(col)} IN ({lista})"


def construir_where(sums, tipos, barras, h_ini, h_fin):
    f = [f'"Hora Mensual" BETWEEN {int(h_ini)} AND {int(h_fin)}']
    if sums:
        f.append(sql_in("Suministrador", sums))
    if tipos:
        f.append(sql_in("Tipo", tipos))
    if barras:
        f.append(sql_in("Barra", barras))
    return " AND ".join(f)


def abrir_con(ruta):
    con = duckdb.connect()
    con.execute("PRAGMA disable_progress_bar")
    con.execute(f"CREATE OR REPLACE VIEW retiros AS SELECT * FROM '{ruta}'")
    return con


def valores_unicos(con, col):
    df = con.execute(f"SELECT DISTINCT {q(col)} AS v FROM retiros ORDER BY 1").df()
    return [x for x in df["v"].tolist() if x is not None]


def consulta_resumen(con, where, dims, unidad):
    div = 1000.0 if unidad == "MWh" else 1.0
    gb = ", ".join(q(d) for d in dims)
    return con.execute(f"""
        SELECT {gb},
               SUM(Medida_kWh)/{div}          AS total_{unidad},
               AVG(Medida_kWh)/{div}          AS promedio_{unidad},
               MIN(Medida_kWh)/{div}          AS minimo_{unidad},
               MAX(Medida_kWh)/{div}          AS maximo_{unidad},
               COUNT(*)                       AS n_registros,
               COUNT(DISTINCT "Hora Mensual") AS n_horas
        FROM retiros WHERE {where}
        GROUP BY {gb}
        ORDER BY total_{unidad}
    """).df()


def consulta_perfil(con, where, unidad):
    div = 1000.0 if unidad == "MWh" else 1.0
    return con.execute(f"""
        SELECT "Hora Mensual",
               (("Hora Mensual" - 1) // 24) + 1 AS Dia,
               (("Hora Mensual" - 1) %  24) + 1 AS Hora_Dia,
               SUM(Medida_kWh)/{div}           AS total_{unidad},
               AVG(Medida_kWh)/{div}           AS promedio_{unidad},
               COUNT(*)                        AS n_registros
        FROM retiros WHERE {where}
        GROUP BY 1 ORDER BY 1
    """).df()


def consulta_detalle(con, where, limite):
    return con.execute(f"""
        SELECT * FROM retiros WHERE {where}
        ORDER BY "Hora Mensual", Suministrador, Barra
        LIMIT {int(limite)}
    """).df()


def contar(con, where):
    return con.execute(f"SELECT COUNT(*) FROM retiros WHERE {where}").fetchone()[0]


def autoajustar(ws, df):
    from openpyxl.utils import get_column_letter
    for i, col in enumerate(df.columns, start=1):
        muestra = df[col].head(200).astype(str)
        ancho = max(len(str(col)), int(muestra.str.len().max()) if len(muestra) else 0) + 2
        ws.column_dimensions[get_column_letter(i)].width = min(max(ancho, 10), 45)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


# ---------------------------------------------------------------- GUI
def main():
    cfg = leer_config()

    root = tk.Tk()
    root.title("Exportador de Retiros — parquet a Excel")
    root.geometry("1020x780")

    var_parquet = tk.StringVar(value=cfg.get("parquet", "[seleccione el archivo .parquet]"))
    var_salida = tk.StringVar(value=cfg.get("salida", "[seleccione carpeta de salida]"))
    var_estado = tk.StringVar(value="Listo")
    var_tiempo = tk.StringVar(value="00:00:00")
    var_info = tk.StringVar(value="Sin archivo cargado")
    var_agrup = tk.StringVar(value="Suministrador")
    var_unidad = tk.StringVar(value="MWh")
    var_h_ini = tk.StringVar(value="1")
    var_h_fin = tk.StringVar(value="744")
    var_perfil = tk.BooleanVar(value=True)
    var_detalle = tk.BooleanVar(value=False)

    estado = {"con": None, "cols": [], "corriendo": False}

    # 1) botones fijos abajo PRIMERO
    frame_btns = tk.Frame(root)
    frame_btns.pack(side="bottom", fill="x", pady=8)

    # 2) canvas scrollable
    canvas = tk.Canvas(root, borderwidth=0, highlightthickness=0)
    scroll = tk.Scrollbar(root, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    cont = tk.Frame(canvas)
    canvas_win = canvas.create_window((0, 0), window=cont, anchor="nw")

    def _ajustar(event=None):
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.itemconfig(canvas_win, width=canvas.winfo_width())

    cont.bind("<Configure>", _ajustar)
    canvas.bind("<Configure>", _ajustar)
    canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

    # ---- log
    txt_log = tk.Text(cont, height=8, font=("Consolas", 9))

    def log(msg):
        txt_log.insert("end", str(msg) + "\n")
        txt_log.see("end")
        root.update_idletasks()

    # ---- selector parquet
    fr_p = tk.LabelFrame(cont, text="Archivo parquet de retiros", padx=10, pady=6)
    fr_p.pack(fill="x", padx=20, pady=(10, 4))
    lbl_p = tk.Label(fr_p, textvariable=var_parquet, wraplength=760, justify="center",
                     cursor="hand2", font=("Segoe UI", 9))
    lbl_p.pack()
    lbl_p.bind("<Button-1>", lambda e: abrir_en_explorador(var_parquet.get(), es_archivo=True)
               if not var_parquet.get().startswith("[") else None)

    # ---- selector salida
    fr_s = tk.LabelFrame(cont, text="Carpeta de salida", padx=10, pady=6)
    fr_s.pack(fill="x", padx=20, pady=4)
    lbl_s = tk.Label(fr_s, textvariable=var_salida, wraplength=760, justify="center",
                     cursor="hand2", font=("Segoe UI", 9))
    lbl_s.pack()
    lbl_s.bind("<Button-1>", lambda e: abrir_en_explorador(var_salida.get())
               if not var_salida.get().startswith("[") else None)

    def sel_salida():
        ini = cfg.get("salida", "")
        ini = ini if ini and Path(ini).is_dir() else ""
        r = filedialog.askdirectory(title="Carpeta de salida", initialdir=ini)
        if r:
            var_salida.set(r)
            actualizar_color_label(lbl_s, r)
            guardar_config({"salida": r})

    tk.Button(fr_s, text="Examinar", command=sel_salida).pack(pady=(4, 0))

    tk.Label(cont, textvariable=var_info, fg="#333", font=("Segoe UI", 9, "italic")).pack(pady=(2, 6))

    # ---- filtros (3 listas multi-selección)
    fr_f = tk.LabelFrame(cont, text="Filtros  —  nada seleccionado = TODOS", padx=10, pady=6)
    fr_f.pack(fill="both", expand=True, padx=20, pady=4)

    listas = {}
    for i, (titulo, col) in enumerate([("Suministrador", "Suministrador"),
                                       ("Tipo", "Tipo"),
                                       ("Barra", "Barra")]):
        sub = tk.Frame(fr_f)
        sub.pack(side="left", fill="both", expand=True, padx=4)
        tk.Label(sub, text=titulo, font=("Segoe UI", 9, "bold")).pack()
        cont_lb = tk.Frame(sub)
        cont_lb.pack(fill="both", expand=True)
        sb = tk.Scrollbar(cont_lb, orient="vertical")
        lb = tk.Listbox(cont_lb, selectmode="extended", height=11, exportselection=False,
                        font=("Consolas", 8), yscrollcommand=sb.set)
        sb.config(command=lb.yview)
        sb.pack(side="right", fill="y")
        lb.pack(side="left", fill="both", expand=True)
        bar = tk.Frame(sub)
        bar.pack(fill="x")
        tk.Button(bar, text="Todos", font=("Segoe UI", 7),
                  command=lambda l=lb: l.selection_set(0, "end")).pack(side="left", expand=True, fill="x")
        tk.Button(bar, text="Ninguno", font=("Segoe UI", 7),
                  command=lambda l=lb: l.selection_clear(0, "end")).pack(side="left", expand=True, fill="x")
        listas[col] = lb

    def seleccion(col):
        lb = listas[col]
        idx = lb.curselection()
        if not idx or len(idx) == lb.size():   # nada o todo = sin filtro
            return []
        return [lb.get(i) for i in idx]

    # ---- opciones
    fr_o = tk.LabelFrame(cont, text="Opciones de salida", padx=10, pady=6)
    fr_o.pack(fill="x", padx=20, pady=4)

    r1 = tk.Frame(fr_o); r1.pack(fill="x", pady=2)
    tk.Label(r1, text="Agrupar por:", width=14, anchor="w").pack(side="left")
    ttk.Combobox(r1, textvariable=var_agrup, values=list(AGRUPACIONES.keys()),
                 state="readonly", width=30).pack(side="left")
    tk.Label(r1, text="   Unidad:").pack(side="left")
    ttk.Combobox(r1, textvariable=var_unidad, values=["MWh", "kWh"],
                 state="readonly", width=7).pack(side="left")

    r2 = tk.Frame(fr_o); r2.pack(fill="x", pady=2)
    tk.Label(r2, text="Hora Mensual:", width=14, anchor="w").pack(side="left")
    tk.Entry(r2, textvariable=var_h_ini, width=8).pack(side="left")
    tk.Label(r2, text=" a ").pack(side="left")
    tk.Entry(r2, textvariable=var_h_fin, width=8).pack(side="left")
    tk.Label(r2, text="   (1 = primera hora del mes)", fg="#666").pack(side="left")

    r3 = tk.Frame(fr_o); r3.pack(fill="x", pady=2)
    tk.Checkbutton(r3, text="Incluir hoja de perfil horario", variable=var_perfil).pack(side="left")
    tk.Checkbutton(r3, text="Incluir hoja de detalle (fila por fila)", variable=var_detalle).pack(side="left")

    # ---- progreso
    tk.Label(cont, textvariable=var_estado, anchor="w").pack(fill="x", padx=20, pady=(6, 0))
    tk.Label(cont, textvariable=var_tiempo, font=("Consolas", 10, "bold"), fg="#2d7a2d").pack()
    progress = ttk.Progressbar(cont, mode="determinate", length=400, maximum=100)
    progress.pack(fill="x", padx=20)
    txt_log.pack(fill="both", expand=True, padx=20, pady=(6, 10))

    # ---- timer
    timer = {"running": False, "t_ini": 0.0}

    def tick():
        if timer["running"]:
            var_tiempo.set(fmt_tiempo(time.time() - timer["t_ini"]))
            root.after(500, tick)

    # ---- carga de archivo
    def cargar_parquet(ruta):
        try:
            var_estado.set("Leyendo metadatos...")
            root.update_idletasks()
            con = abrir_con(ruta)
            n = con.execute("SELECT COUNT(*) FROM retiros").fetchone()[0]
            cols = [r[0] for r in con.execute("DESCRIBE retiros").fetchall()]
            estado["con"], estado["cols"] = con, cols

            for col, lb in listas.items():
                lb.delete(0, "end")
                if col in cols:
                    for v in valores_unicos(con, col):
                        lb.insert("end", v)

            h = con.execute('SELECT MIN("Hora Mensual"), MAX("Hora Mensual") FROM retiros').fetchone()
            var_h_ini.set(str(h[0])); var_h_fin.set(str(h[1]))
            per = con.execute("SELECT DISTINCT Clave_Anio_Mes FROM retiros ORDER BY 1").df()
            periodos = ", ".join(str(x) for x in per["Clave_Anio_Mes"].tolist()[:6])
            var_info.set(f"{n:,} filas   |   período(s): {periodos}   |   horas {h[0]}-{h[1]}")
            log(f"Cargado: {Path(ruta).name}  ({n:,} filas)")
            var_estado.set("Archivo cargado. Seleccione filtros.")
        except Exception as e:
            var_estado.set("Error al cargar")
            log(f"ERROR: {e}")
            messagebox.showerror("Error", str(e))

    def sel_parquet():
        ini = cfg.get("parquet", "")
        ini = str(Path(ini).parent) if ini and Path(ini).exists() else ""
        r = filedialog.askopenfilename(title="Seleccione el parquet", initialdir=ini,
                                       filetypes=[("Parquet", "*.parquet"), ("Todos", "*.*")])
        if r:
            var_parquet.set(r)
            actualizar_color_label(lbl_p, r, es_archivo=True)
            guardar_config({"parquet": r})
            cargar_parquet(r)

    tk.Button(fr_p, text="Examinar", command=sel_parquet).pack(pady=(4, 0))

    # ---- previsualizar
    def previsualizar():
        if not estado["con"]:
            messagebox.showwarning("Atención", "Primero cargue un archivo parquet.")
            return
        try:
            where = construir_where(seleccion("Suministrador"), seleccion("Tipo"),
                                    seleccion("Barra"), var_h_ini.get(), var_h_fin.get())
            n = contar(estado["con"], where)
            dims = AGRUPACIONES[var_agrup.get()]
            ng = estado["con"].execute(
                f"SELECT COUNT(*) FROM (SELECT 1 FROM retiros WHERE {where} "
                f"GROUP BY {', '.join(q(d) for d in dims)})").fetchone()[0]
            log(f"Previsualización → {n:,} filas coinciden con el filtro; "
                f"el resumen tendrá {ng:,} filas.")
            if var_detalle.get() and n > MAX_FILAS_EXCEL:
                log(f"  OJO: el detalle se truncará a {MAX_FILAS_EXCEL:,} filas (tope de Excel).")
            var_estado.set(f"{n:,} filas filtradas / resumen de {ng:,} filas")
        except Exception as e:
            log(f"ERROR: {e}")

    # ---- exportar
    def trabajo_exportar():
        con = estado["con"]
        try:
            sums, tipos, barras = seleccion("Suministrador"), seleccion("Tipo"), seleccion("Barra")
            h_ini, h_fin = int(var_h_ini.get()), int(var_h_fin.get())
            unidad = var_unidad.get()
            dims = AGRUPACIONES[var_agrup.get()]
            where = construir_where(sums, tipos, barras, h_ini, h_fin)

            log("-" * 60)
            log(f"Filtro: sum={len(sums) or 'TODOS'}  tipo={tipos or 'TODOS'}  "
                f"barra={len(barras) or 'TODAS'}  horas={h_ini}-{h_fin}")

            var_estado.set("Contando filas..."); progress["value"] = 5
            n = contar(con, where)
            log(f"Filas que cumplen el filtro: {n:,}")
            if n == 0:
                var_estado.set("Sin datos")
                log("El filtro no devolvió filas. Nada que exportar.")
                return

            var_estado.set("Agregando resumen..."); progress["value"] = 20
            df_res = consulta_resumen(con, where, dims, unidad)
            log(f"Resumen: {len(df_res):,} filas")

            df_perf = None
            if var_perfil.get():
                var_estado.set("Calculando perfil horario..."); progress["value"] = 40
                df_perf = consulta_perfil(con, where, unidad)
                log(f"Perfil horario: {len(df_perf):,} filas")

            df_det = None
            if var_detalle.get():
                var_estado.set("Extrayendo detalle..."); progress["value"] = 55
                df_det = consulta_detalle(con, where, MAX_FILAS_EXCEL)
                log(f"Detalle: {len(df_det):,} filas" +
                    ("  (TRUNCADO al tope de Excel)" if n > MAX_FILAS_EXCEL else ""))

            # parámetros usados, para trazabilidad
            df_par = pd.DataFrame({
                "Parametro": ["Archivo origen", "Suministradores", "Tipos", "Barras",
                              "Hora Mensual desde", "Hora Mensual hasta", "Agrupación",
                              "Unidad", "Filas filtradas", "Generado"],
                "Valor": [var_parquet.get(),
                          ", ".join(sums) if sums else "TODOS",
                          ", ".join(tipos) if tipos else "TODOS",
                          (", ".join(barras) if len(barras) <= 20 else f"{len(barras)} barras") if barras else "TODAS",
                          h_ini, h_fin, var_agrup.get(), unidad, f"{n:,}",
                          time.strftime("%Y-%m-%d %H:%M:%S")],
            })

            var_estado.set("Escribiendo Excel..."); progress["value"] = 75
            salida = Path(var_salida.get()) / f"Retiros_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
            with pd.ExcelWriter(salida, engine="openpyxl") as xw:
                df_res.to_excel(xw, sheet_name="Resumen", index=False)
                autoajustar(xw.sheets["Resumen"], df_res)
                if df_perf is not None:
                    df_perf.to_excel(xw, sheet_name="Perfil_Horario", index=False)
                    autoajustar(xw.sheets["Perfil_Horario"], df_perf)
                if df_det is not None and len(df_det) <= UMBRAL_CSV:
                    df_det.to_excel(xw, sheet_name="Detalle", index=False)
                    autoajustar(xw.sheets["Detalle"], df_det)
                df_par.to_excel(xw, sheet_name="Parametros", index=False)
                autoajustar(xw.sheets["Parametros"], df_par)

            # detalle grande: CSV (openpyxl tarda ~1 min por cada 500 mil filas)
            if df_det is not None and len(df_det) > UMBRAL_CSV:
                var_estado.set("Escribiendo detalle a CSV..."); progress["value"] = 90
                csv_out = salida.with_name(salida.stem + "_detalle.csv")
                df_det.to_csv(csv_out, index=False, sep=";", decimal=",", encoding="utf-8-sig")
                log(f"Detalle a CSV (más rápido que Excel) -> {csv_out.name}")

            progress["value"] = 100
            log(f"OK -> {salida}")
            var_estado.set("Listo")
            abrir_en_explorador(salida, es_archivo=True)
        except Exception as e:
            var_estado.set("Error")
            log(f"ERROR: {e}\n{traceback.format_exc()}")
        finally:
            timer["running"] = False
            estado["corriendo"] = False
            btn_exp.config(state="normal", bg="#2d7a2d")

    def exportar():
        if not estado["con"]:
            messagebox.showwarning("Atención", "Primero cargue un archivo parquet.")
            return
        if var_salida.get().startswith("["):
            messagebox.showwarning("Atención", "Seleccione la carpeta de salida.")
            return
        try:
            int(var_h_ini.get()); int(var_h_fin.get())
        except ValueError:
            messagebox.showwarning("Atención", "El rango de Hora Mensual debe ser numérico.")
            return
        if estado["corriendo"]:
            return
        estado["corriendo"] = True
        btn_exp.config(state="disabled", bg="#aaaaaa")
        progress["value"] = 0
        timer["t_ini"] = time.time(); timer["running"] = True
        tick()
        threading.Thread(target=trabajo_exportar, daemon=True).start()

    btn_prev = tk.Button(frame_btns, text="Previsualizar conteo", command=previsualizar)
    btn_prev.pack(side="left", padx=8, expand=True, fill="x")
    btn_exp = tk.Button(frame_btns, text="Exportar a Excel", bg="#2d7a2d", fg="white",
                        font=("Segoe UI", 10, "bold"), command=exportar)
    btn_exp.pack(side="left", padx=8, expand=True, fill="x")

    # ---- init con config guardada
    actualizar_color_label(lbl_p, var_parquet.get(), es_archivo=True)
    actualizar_color_label(lbl_s, var_salida.get())
    if not var_parquet.get().startswith("[") and Path(var_parquet.get()).is_file():
        cargar_parquet(var_parquet.get())

    root.mainloop()


if __name__ == "__main__":
    main()
