import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from pathlib import Path
import sys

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
    from __comun__ import salidas as _sal
except ImportError as e:
    _morir(
        "Falta la carpeta __comun__/",
        "Tiene que estar la carpeta '__comun__' adentro de Revisor_Relq.\n"
        "Baja el repositorio completo, no los .py sueltos.\n\n"
        f"Carpeta del Revisor: {DIR_REVISOR}\n\nDetalle: {e}",
    )

CONFIG_PATH = _cfg.carpeta_config() / "config.json"

# ── Instrucciones/comentario para mostrar en la UI (opcional) ──────────────
# Deja vacío ("") para ocultar el recuadro.
INSTRUCCIONES = (
    "Selecciona los archivos del Caso base y el publicado.\n"
    "OJO: el orden es importante y afecta el resultado.\n"
    "La carpeta de salida es 00_Salidas/AAAA/MM Mes, según el nombre del archivo de reliquidación.\n"
    "Puedes sobreescribir la carpeta de salida con el selector; usa 'Limpiar' para volver al valor por defecto."
)

# ── Versiones por defecto ──────────────────────────────────────────────────
VERSION_PUBLI_DEFAULT = "Publicado"  
VERSION_BASE_DEFAULT  = "Caso base"  

# ── Config ─────────────────────────────────────────────────────────────────

# El config.json es compartido: cada equipo/usuario tiene su bloque y este
# script guarda lo suyo en "Paga_Caso_base".

def leer_config() -> dict:
    return _cfg.leer(CONFIG_PATH)

def guardar_config(data: dict):
    _cfg.guardar(CONFIG_PATH, data)

# ── Extraer AAMM del nombre de archivo ────────────────────────────────────

def extraer_aamm(ruta_publi: str) -> str | None:
    """
    Espera nombre tipo: 1_CUADROS_PAGO_SSCC_AAMM_def
    Extrae la parte AAMM (4 dígitos numéricos en posición 4 del split por '_').
    """
    stem = Path(ruta_publi).stem          # sin extensión
    partes = stem.split("_")
    # Buscar el primer token que sea un AAMM válido
    for p in partes:
        if _sal.partir_aamm(p):
            return p
    return None

# ── Carpeta de salida automática ───────────────────────────────────────────

def carpeta_salida_default(ruta_publi: str) -> Path | None:
    aamm = extraer_aamm(ruta_publi)
    if aamm is None:
        return None
    return _sal.carpeta_mes(_sal.raiz_salidas(), aamm, crear=True)

# ── Lógica ─────────────────────────────────────────────────────────────────

def Paga_Caso_base(ruta_base, ruta_publi, carpeta_salida=None,
                   version_publi=VERSION_PUBLI_DEFAULT,
                   version_base=VERSION_BASE_DEFAULT):

    hoja     = "01.SSCC_Recurso_Técnico"
    columnas = "A:E"

    stem_publi = Path(ruta_publi).stem
    partes = stem_publi.split("_")
    clave = partes[4] if len(partes) > 4 else stem_publi

    df_A = pd.read_excel(ruta_base,  sheet_name=hoja, usecols=columnas, header=7, engine="openpyxl")
    df_B = pd.read_excel(ruta_publi, sheet_name=hoja, usecols=columnas, header=7, engine="openpyxl")

    df_A["RECIBE"] = pd.to_numeric(df_A["RECIBE"], errors="coerce")
    df_B["PAGA"]   = pd.to_numeric(df_B["PAGA"],   errors="coerce")

    df_A = df_A[["Concepto", "Empresa", "RECIBE"]]
    df_B = df_B[["Concepto", "Empresa", "PAGA"]]

    df_ = df_A.merge(df_B, on=["Empresa", "Concepto"], how="outer")
    df_ = df_[(df_["Empresa"].notna()) & (df_["Empresa"] != 0) & (df_["Empresa"] != "")]
    df_[["RECIBE", "PAGA"]] = df_[["RECIBE", "PAGA"]].fillna(0)
    df_["SEN"] = df_["RECIBE"] - df_["PAGA"].abs()
    df_ = df_[["Concepto", "Empresa", "RECIBE", "PAGA", "SEN"]].sort_values("Concepto").reset_index(drop=True)

    if carpeta_salida is None:
        carpeta_salida = carpeta_salida_default(ruta_publi)
    if carpeta_salida is None:
        carpeta_salida = Path(ruta_base).parent

    salida = Path(carpeta_salida) / f"Paga_CasoBase_{clave}.xlsx"
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_.to_excel(writer, sheet_name=f"Compara Pago SSCC {clave}", index=False)

    return salida

# ── Ventana ────────────────────────────────────────────────────────────────

def abrir_ventana():
    config_g = leer_config()
    config   = config_g.get("Paga_Caso_base", {})

    # Versiones configurables (se leen del config o usan defaults)
    ver_publi = config_g.get("version_publi", VERSION_PUBLI_DEFAULT)
    ver_base  = config_g.get("version_base",  VERSION_BASE_DEFAULT)

    root = tk.Tk()
    root.title("Paga Caso Base")
    root.resizable(False, False)

    var_base    = tk.StringVar(value=config.get("ruta_base",      ""))
    var_publi   = tk.StringVar(value=config.get("ruta_publi",     ""))
    var_salida  = tk.StringVar(value=config.get("carpeta_salida", ""))
    def color(var, tipo):
        val = var.get()
        if not val:
            return "gray"
        if tipo == "archivo":
            return "blue" if Path(val).is_file() else "red"
        return "blue" if Path(val).is_dir() else "red"

    def seleccionar_archivo(var, lbl):
        ruta = filedialog.askopenfilename(
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
        )
        if ruta:
            var.set(ruta)
            lbl.config(fg=color(var, "archivo"))

    def seleccionar_carpeta(var, lbl):
        ruta = filedialog.askdirectory()
        if ruta:
            var.set(ruta)
            lbl.config(fg=color(var, "carpeta"))

    def hacer_fila(parent, titulo, var, tipo):
        frame = tk.LabelFrame(parent, text=titulo, padx=10, pady=8)
        frame.pack(fill="x", padx=20, pady=6)
        lbl = tk.Label(frame, textvariable=var, wraplength=560,
                       justify="center", fg=color(var, tipo))
        lbl.pack()
        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=(4, 0))
        if tipo == "archivo":
            tk.Button(btn_frame, text="Seleccionar",
                      command=lambda: seleccionar_archivo(var, lbl)).pack(side="left", padx=4)
        else:
            tk.Button(btn_frame, text="Seleccionar",
                      command=lambda: seleccionar_carpeta(var, lbl)).pack(side="left", padx=4)
            tk.Button(btn_frame, text="Limpiar",
                      command=lambda: [var.set(""), lbl.config(fg="gray")]
                      ).pack(side="left", padx=4)
        return lbl

    # ── Título ──────────────────────────────────────────────────────────────
    tk.Label(root, text="Paga Caso Base",
             font=("Segoe UI", 13, "bold"), pady=12).pack()

    # ── Instrucciones (solo si INSTRUCCIONES no está vacío) ─────────────────
    if INSTRUCCIONES.strip():
        frame_info = tk.LabelFrame(root, text="Instrucciones", padx=10, pady=8)
        frame_info.pack(fill="x", padx=20, pady=(0, 6))
        tk.Label(frame_info, text=INSTRUCCIONES, wraplength=560,
                 justify="left", fg="#333333", font=("Segoe UI", 9)).pack()

    # ── Selección de archivos ───────────────────────────────────────────────
    hacer_fila(root, f"{ver_publi}", var_publi, "archivo")
    hacer_fila(root, f"{ver_base}",      var_base,  "archivo")
    hacer_fila(root, "Carpeta de salida (opcional — se auto-genera en Salidas/AAMM)",
               var_salida, "carpeta")

    def ejecutar():
        base   = var_base.get().strip()
        publi  = var_publi.get().strip()
        salida = var_salida.get().strip() or None
        vp     = ver_publi
        vb     = ver_base

        if not base or not publi:
            messagebox.showerror("Error", "Debes seleccionar los dos archivos.")
            return

        guardar_config({
            "Paga_Caso_base": {
                "ruta_base":      base,
                "ruta_publi":     publi,
                "carpeta_salida": salida or "",
            },
        })

        try:
            resultado = Paga_Caso_base(base, publi, salida, vp, vb)
            messagebox.showinfo("Completado", f"Archivo generado:\n{resultado}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ── Botones ─────────────────────────────────────────────────────────────
    frame_btns = tk.Frame(root)
    frame_btns.pack(pady=16)
    tk.Button(frame_btns, text="Cerrar",   width=12,
              command=root.destroy).pack(side="left", padx=8)
    tk.Button(frame_btns, text="Ejecutar", width=12,
              bg="#2d7a2d", fg="white",
              activebackground="#1f5c1f", activeforeground="white",
              command=ejecutar).pack(side="left", padx=8)

    # ── Centrar ─────────────────────────────────────────────────────────────
    root.update_idletasks()
    w, h = root.winfo_width(), root.winfo_height()
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry(f"+{(sw-w)//2}+{(sh-h)//2}")

    root.mainloop()

# ── Entry point ────────────────────────────────────────────────────────────

if __name__ == "__main__":
    abrir_ventana()