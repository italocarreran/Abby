import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from pathlib import Path
import subprocess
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
INSTRUCCIONES = ""

# ── Versiones por defecto ──────────────────────────────────────────────────
VERSION_V1_DEFAULT = "v1"
VERSION_V2_DEFAULT = "v2"

# ── Config ─────────────────────────────────────────────────────────────────

# El config.json es compartido: cada equipo/usuario tiene su bloque y este
# script guarda lo suyo en "Consolidado_Tabulado".

def leer_config() -> dict:
    return _cfg.leer(CONFIG_PATH)

def guardar_config(data: dict):
    _cfg.guardar(CONFIG_PATH, data)

# ── Abrir carpeta en explorador ────────────────────────────────────────────

def abrir_en_explorador(ruta: str, es_archivo: bool = False):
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

# ── Extraer AAMM del nombre de archivo ────────────────────────────────────

def extraer_aamm(ruta: str) -> str | None:
    stem = Path(ruta).stem
    for p in stem.split("_"):
        if _sal.partir_aamm(p):
            return p
    return None

# ── Carpeta de salida automática ───────────────────────────────────────────

def carpeta_salida_default(ruta_v1: str) -> Path | None:
    aamm = extraer_aamm(ruta_v1)
    if aamm is None:
        return None
    return _sal.carpeta_mes(_sal.raiz_salidas(), aamm, crear=True)

# ── Corrección de hora mes por cambio de hora ──────────────────────────────

def _corregir_hora_mes(df):
    """Si algún día del mes tiene hora 25 (término del horario de verano en Chile),
    la hora mes del archivo queda corrida en 1 desde el día siguiente en adelante,
    porque el cálculo original asume 24 horas por día.

    Suma el desfase acumulado a la columna "Hora Mensual".
    Devuelve (df, lista de días con 25 horas en formato dd-mm-aaaa).
    """
    fechas = pd.to_datetime(df[df.columns[0]], dayfirst=True).dt.normalize()
    horas  = pd.to_numeric(df[df.columns[1]], errors="coerce")

    df["Hora Mensual"] = pd.to_numeric(df["Hora Mensual"], errors="coerce")

    dias_25 = sorted(fechas[horas >= 25].unique())
    if not dias_25:
        return df, []

    desfase = pd.Series(0, index=df.index)
    for dia in dias_25:
        desfase += (fechas > dia).astype(int)

    df["Hora Mensual"] = df["Hora Mensual"] + desfase
    return df, [pd.Timestamp(x).strftime("%d-%m-%Y") for x in dias_25]


# ── Lógica ─────────────────────────────────────────────────────────────────

def Consolidado_Tabulado(ruta_v1, ruta_v2, carpeta_salida=None,
                         nombre_v1=VERSION_V1_DEFAULT,
                         nombre_v2=VERSION_V2_DEFAULT):

    hoja     = "Sobrecostos"
    columnas = "A:J,Q:W,AA:AE"

    df_v1 = pd.read_excel(ruta_v1, sheet_name=hoja, usecols=columnas, header=1, engine="openpyxl")
    df_v2 = pd.read_excel(ruta_v2, sheet_name=hoja, usecols=columnas, header=1, engine="openpyxl")

    # Recortar hasta donde llega la columna A
    col_a = df_v1.columns[0]
    df_v1 = df_v1[df_v1[col_a].notna() & (df_v1[col_a] != "")].reset_index(drop=True)
    col_a = df_v2.columns[0]
    df_v2 = df_v2[df_v2[col_a].notna() & (df_v2[col_a] != "")].reset_index(drop=True)

    df_v1, dias25_v1 = _corregir_hora_mes(df_v1)
    df_v2, dias25_v2 = _corregir_hora_mes(df_v2)

    aviso = ""
    if dias25_v1 or dias25_v2:
        aviso = ("Cambio de hora detectado (día de 25 horas):\n"
                 f"  {nombre_v1} → {', '.join(dias25_v1) or 'ninguno'}\n"
                 f"  {nombre_v2} → {', '.join(dias25_v2) or 'ninguno'}\n\n"
                 "La hora mes se corrigió (+1 desde el día siguiente al cambio).")
        if dias25_v1 != dias25_v2:
            aviso += ("\n\n⚠ Los archivos NO coinciden en el día de cambio. "
                      "Revisar los archivos de origen antes de usar las diferencias.")
        print(aviso)

    for df in (df_v1, df_v2):
        df["Central_HoraMes"] = (
            df["Central"].astype(str) + "_" +
            df["Hora Mensual"].astype(int).astype(str)
        )
        df["Fecha"]    = pd.to_datetime(df[df.columns[0]], dayfirst=True).dt.strftime("%d-%m-%Y")
        df["Hora_día"] = pd.to_numeric(df[df.columns[1]], errors="coerce").astype("Int64")

    col_v1 = f"SOB {nombre_v1}"
    col_v2 = f"SOB {nombre_v2}"

    df_sscc = _procesar_tipo(df_v1, df_v2, ["C.Frec"],       col_v1, col_v2)
    df_baen = _procesar_tipo(df_v1, df_v2, ["OTRO", "SCMT"], col_v1, col_v2)

    if carpeta_salida is None:
        carpeta_salida = carpeta_salida_default(ruta_v1)
    if carpeta_salida is None:
        carpeta_salida = Path(ruta_v1).parent

    salida = Path(carpeta_salida) / f"Comparacion_Consolidado_tabulado_{nombre_v1}_{nombre_v2}.xlsx"
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_sscc.to_excel(writer, sheet_name=f"Compara SSCC {nombre_v1}-{nombre_v2}", index=False)
        df_baen.to_excel(writer, sheet_name=f"Compara BAEN {nombre_v1}-{nombre_v2}", index=False)

    _aplicar_filtro_diferencia(salida, [
        f"Compara SSCC {nombre_v1}-{nombre_v2}",
        f"Compara BAEN {nombre_v1}-{nombre_v2}",
    ])

    # Generar HTML interactivo en la misma carpeta
    ruta_html = Path(salida).parent / f"Comparacion_{nombre_v1}_{nombre_v2}.html"
    generar_html(df_sscc, df_baen, nombre_v1, nombre_v2, ruta_html)

    return salida, ruta_html, aviso


def _aplicar_filtro_diferencia(ruta_excel: Path, hojas: list):
    """Autofiltro activo + filas con Diferencia==0 ocultas. Compatible con todas las versiones de openpyxl."""
    from openpyxl import load_workbook
    from openpyxl.worksheet.filters import FilterColumn, CustomFilters, CustomFilter

    wb = load_workbook(ruta_excel)

    for nombre_hoja in hojas:
        ws = wb[nombre_hoja]

        col_idx = None
        for cell in ws[1]:
            if cell.value == "Diferencia":
                col_idx = cell.column - 1  # 0-based
                break
        if col_idx is None:
            continue

        max_row = ws.max_row
        max_col = ws.max_column

        # Activar autofiltro
        ws.auto_filter.ref = (
            ws.cell(1, 1).coordinate + ":" + ws.cell(max_row, max_col).coordinate
        )

        # Criterio != 0 (visible en el embudo de Excel)
        cf = CustomFilter(operator="notEqual", val="0")
        cfs = CustomFilters(customFilter=[cf])
        fc = FilterColumn(colId=col_idx, customFilters=cfs)
        ws.auto_filter.filterColumn.append(fc)

        # Ocultar filas para que Excel las muestre como filtradas
        for row in ws.iter_rows(min_row=2, max_row=max_row):
            cell = row[col_idx]
            if cell.value == 0 or cell.value is None:
                ws.row_dimensions[cell.row].hidden = True

    wb.save(ruta_excel)


def _procesar_tipo(df_v1, df_v2, tipos, col_v1, col_v2):
    f1 = df_v1[df_v1["Tipo"].isin(tipos)].copy()
    f2 = df_v2[df_v2["Tipo"].isin(tipos)].copy()

    f1 = f1[["Central_HoraMes", "Central", "Tipo", "Hora Mensual", "Fecha", "Hora_día", "Sobrecosto [CLP]"]
             ].rename(columns={"Sobrecosto [CLP]": col_v1})
    f2 = f2[["Central_HoraMes", "Central", "Tipo", "Hora Mensual", "Fecha", "Hora_día", "Sobrecosto [CLP]"]
             ].rename(columns={"Sobrecosto [CLP]": col_v2})

    df = f1.merge(f2, on=["Central_HoraMes", "Central", "Tipo", "Hora Mensual", "Fecha", "Hora_día"], how="outer")
    df[col_v1] = df[col_v1].fillna(0)
    df[col_v2] = df[col_v2].fillna(0)
    df["Diferencia"] = df[col_v2] - df[col_v1]

    return df[["Central", "Tipo", "Hora Mensual", "Fecha", "Hora_día", col_v1, col_v2, "Diferencia"]
              ].sort_values("Hora Mensual").reset_index(drop=True)


# ── Generar HTML interactivo ───────────────────────────────────────────────

def generar_html(df_sscc, df_baen, nombre_v1, nombre_v2, ruta_salida: Path):
    import json as _json

    df_sscc = df_sscc.copy(); df_baen = df_baen.copy()
    df_sscc["Tipo"] = "C.Frec"; df_baen["Tipo"] = "OTRO/SCMT"
    df = pd.concat([df_sscc, df_baen])
    df["Grupo"] = df["Central"].str.split(r"[-_]").str[0]
    df["Mes"]   = df["Fecha"].apply(
        lambda x: x[3:5]+"/"+x[6:] if isinstance(x, str) and len(x)==10 else str(x)
    )
    df_nz = df[df["Diferencia"] != 0].copy()

    grupos_all   = df_nz.groupby(["Mes","Tipo","Grupo"])["Diferencia"].sum().reset_index().rename(columns={"Diferencia":"total"})
    unidades_all = df_nz.groupby(["Mes","Tipo","Grupo","Central"])["Diferencia"].sum().reset_index().rename(columns={"Diferencia":"total"})
    heatmap_all  = df_nz.groupby(["Mes","Tipo","Grupo","Fecha"])["Diferencia"].sum().reset_index().rename(columns={"Diferencia":"total"})
    horas_all    = df_nz.groupby(["Mes","Tipo","Grupo","Fecha","Central","Hora_día"])["Diferencia"].sum().reset_index().rename(columns={"Diferencia":"total"})

    meses = sorted(df_nz["Mes"].unique().tolist())
    tipos = sorted(df_nz["Tipo"].unique().tolist())
    DATA  = dict(
        grupos=grupos_all.to_dict("records"),
        unidades=unidades_all.to_dict("records"),
        heatmap=heatmap_all.to_dict("records"),
        horas=horas_all.to_dict("records"),
        meses=meses, tipos=tipos,
    )
    mes_default = meses[-1] if meses else ""

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Comparación Sobrecostos {nombre_v1} vs {nombre_v2}</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap');
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
:root{{--bg:#f5f4f0;--surface:#fff;--border:#e2e0d8;--text:#1a1917;--muted:#7a7870;--accent:#1a4fd6;--neg:#c0392b;--pos:#1e7e45;--neg-light:#fdf0ef;--pos-light:#eef7f1;--shadow:0 1px 3px rgba(0,0,0,.08),0 4px 16px rgba(0,0,0,.04);}}
body{{font-family:'DM Sans',sans-serif;background:var(--bg);color:var(--text);padding:28px 24px 64px}}
header{{max-width:960px;margin:0 auto 24px}}
header h1{{font-size:1.4rem;font-weight:600;letter-spacing:-.02em;margin-bottom:4px}}
header p{{font-size:.8rem;color:var(--muted);line-height:1.6}}
.filters{{max-width:960px;margin:0 auto 20px;display:flex;gap:12px;flex-wrap:wrap;align-items:center}}
.filter-group{{display:flex;align-items:center;gap:8px}}
.filter-group label{{font-size:.75rem;font-weight:600;color:var(--muted);text-transform:uppercase;letter-spacing:.06em}}
.pill-group{{display:flex;gap:5px;flex-wrap:wrap}}
.pill{{padding:4px 12px;border-radius:999px;border:1.5px solid var(--border);background:var(--surface);font-size:.78rem;font-weight:500;cursor:pointer;transition:all .15s;color:var(--muted);font-family:'DM Sans',sans-serif}}
.pill:hover{{border-color:var(--accent);color:var(--accent)}}
.pill.active{{background:var(--accent);border-color:var(--accent);color:#fff}}
.pill-wrap{{display:inline-flex;flex-direction:column;align-items:center;gap:2px}}
.pill-total{{font-size:.65rem;font-family:'DM Mono',monospace;color:var(--muted);letter-spacing:0;white-space:nowrap}}
.pill-total.neg{{color:var(--neg)}}
.pill-total.pos{{color:var(--pos)}}
.card{{max-width:960px;margin:0 auto 14px;background:var(--surface);border:1px solid var(--border);border-radius:10px;overflow:hidden;box-shadow:var(--shadow)}}
.chart-wrap{{padding:14px 20px 10px;height:280px}}
.hint{{padding:0 20px 12px;font-size:.72rem;color:var(--muted)}}
.section-label{{max-width:960px;margin:0 auto 6px;font-size:.72rem;font-weight:600;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);padding:0 2px}}
.central-pills{{max-width:960px;margin:0 auto 14px;display:flex;gap:6px;flex-wrap:wrap}}
.cpill{{padding:4px 12px;border-radius:999px;border:1.5px solid var(--border);background:var(--surface);font-size:.78rem;font-weight:500;cursor:pointer;transition:all .15s;color:var(--muted);font-family:'DM Sans',sans-serif}}
.cpill:hover{{border-color:#1a1917;color:#1a1917}}
.cpill.active{{background:#1a1917;border-color:#1a1917;color:#fff}}
.drill{{max-width:960px;margin:0 auto 14px;background:var(--surface);border:1px solid var(--border);border-radius:10px;overflow:hidden;box-shadow:var(--shadow);display:none}}
.drill.visible{{display:block}}
.panel-header{{padding:12px 20px;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;align-items:center}}
.panel-header h2{{font-size:.95rem;font-weight:600}}
.panel-header button{{background:none;border:none;cursor:pointer;color:var(--muted);font-size:1.1rem;padding:3px 7px;border-radius:5px;transition:background .15s}}
.panel-header button:hover{{background:var(--bg)}}
table{{width:100%;border-collapse:collapse}}
thead tr{{background:var(--bg)}}
th{{padding:9px 20px;text-align:left;font-size:.72rem;font-weight:600;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);border-bottom:1px solid var(--border)}}
th.num{{text-align:right}}
td{{padding:9px 20px;border-bottom:1px solid var(--border);font-family:'DM Mono',monospace;font-size:.78rem}}
td.name{{font-family:'DM Sans',sans-serif;font-size:.85rem}}
td.num{{text-align:right}}
td.neg{{color:var(--neg);background:var(--neg-light)}}
td.pos{{color:var(--pos);background:var(--pos-light)}}
tbody tr:last-child td{{border-bottom:none}}
tbody tr:hover td{{background:var(--bg)}}
.total-row td{{font-weight:600;background:var(--bg)!important;border-top:2px solid var(--border)}}
.heatmap-wrap{{padding:14px 20px 18px}}
.heatmap-day-labels{{display:grid;grid-template-columns:repeat(7,28px);gap:3px;margin-bottom:3px}}
.heatmap-day-label{{font-size:.6rem;color:var(--muted);text-align:center;font-weight:500}}
.heatmap-grid{{display:grid;grid-template-columns:repeat(7,28px);gap:3px}}
.hday{{width:28px;height:28px;border-radius:4px;cursor:default;transition:transform .1s,box-shadow .1s;position:relative}}
.hday.has-data{{cursor:pointer}}
.hday.has-data:hover{{transform:scale(1.2);box-shadow:0 2px 8px rgba(0,0,0,.18);z-index:2}}
.hday.empty{{background:transparent!important}}
.hday.selected{{outline:2px solid var(--accent);outline-offset:1px}}
.hday-tooltip{{position:absolute;bottom:calc(100% + 5px);left:50%;transform:translateX(-50%);background:#1a1917;color:#fff;font-size:.67rem;padding:3px 7px;border-radius:5px;white-space:nowrap;pointer-events:none;opacity:0;transition:opacity .15s;z-index:10}}
.hday:hover .hday-tooltip{{opacity:1}}
.heat-row{{max-width:960px;margin:0 auto 14px;display:flex;gap:12px;align-items:flex-start}}
.heat-card{{margin:0;flex-shrink:0}}
.hour-panel{{flex:1;background:var(--surface);border:1px solid var(--border);border-radius:10px;overflow:hidden;box-shadow:var(--shadow);display:none;min-width:0}}
.hour-panel.visible{{display:block}}
.hour-subtitle{{padding:6px 20px 0;font-size:.75rem;color:var(--muted)}}
.hour-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(48px,1fr));gap:5px;padding:12px 20px 16px}}
.hcell{{border-radius:7px;padding:5px 3px;text-align:center;border:1px solid transparent}}
.hcell .hora{{font-family:'DM Mono',monospace;font-weight:500;font-size:.77rem}}
.hcell .val{{font-size:.6rem;margin-top:1px;font-family:'DM Mono',monospace}}
.hcell.neg{{background:var(--neg-light);border-color:#e8b4b0;color:var(--neg)}}
.hcell.pos{{background:var(--pos-light);border-color:#a8dab5;color:var(--pos)}}
.empty-msg{{max-width:960px;margin:0 auto;padding:40px;text-align:center;color:var(--muted);font-size:.875rem;background:var(--surface);border:1px solid var(--border);border-radius:10px;display:none}}
</style>
</head>
<body>
<header>
  <h1>Comparación Sobrecostos &mdash; {nombre_v1} vs {nombre_v2}</h1>
  <p>Filtros de Mes y Tipo afectan todo &nbsp;·&nbsp; Selecciona una central para filtrar el heatmap &nbsp;·&nbsp; Clic en día para ver horas</p>
</header>
<div class="filters">
  <div class="filter-group"><label>Mes</label><div class="pill-group" id="pills-mes"></div></div>
  <div class="filter-group"><label>Tipo</label><div class="pill-group" id="pills-tipo"></div></div>
</div>
<div class="section-label">Diferencias por central</div>
<div class="card" id="chartCard">
  <div class="chart-wrap"><canvas id="mainChart"></canvas></div>
  <div class="hint">Clic en barra: detalle por unidad</div>
</div>
<div class="drill" id="drillCard">
  <div class="panel-header"><h2 id="drillTitle">Detalle</h2><button onclick="cerrarDrill()">&#x2715;</button></div>
  <table><thead><tr><th>Unidad</th><th class="num">Diferencia (CLP)</th></tr></thead><tbody id="drillBody"></tbody></table>
</div>
<div class="section-label" id="heatmapLabel">Actividad por día</div>
<div class="central-pills" id="centralPills"></div>
<div class="heat-row">
  <div class="card heat-card" id="heatmapCard"><div class="heatmap-wrap" id="heatmapWrap"></div></div>
  <div class="hour-panel" id="hourPanel">
    <div class="panel-header"><h2 id="hourTitle">Horas</h2><button onclick="cerrarHoras()">&#x2715;</button></div>
    <div class="hour-subtitle" id="hourSubtitle"></div>
    <div class="hour-grid" id="hourGrid"></div>
  </div>
</div>
<div class="empty-msg" id="emptyMsg">Sin diferencias para la selección actual.</div>
<script>
const D={_json.dumps(DATA, ensure_ascii=False)};
let mesSel="{mes_default}",tipoSel="todos",centralSel=null,diaSel=null;
function fmt(v){{const a=Math.abs(v);return(v<0?'-':'+')+( a>=1e9?(a/1e9).toFixed(2)+' B':a>=1e6?(a/1e6).toFixed(2)+' M':a>=1e3?(a/1e3).toFixed(1)+' K':a.toFixed(0));}}
function fmtFull(v){{return(v<0?'-':'+')+Math.abs(v).toLocaleString('es-CL',{{maximumFractionDigits:0}});}}
let chart=null;
function renderChart(){{
  let rows=D.grupos.filter(r=>r.Mes===mesSel);
  if(tipoSel!=='todos') rows=rows.filter(r=>r.Tipo===tipoSel);
  const map={{}};rows.forEach(r=>{{map[r.Grupo]=(map[r.Grupo]||0)+r.total;}});
  const grupos=Object.keys(map).sort((a,b)=>map[a]-map[b]);
  const vals=grupos.map(g=>map[g]);
  const empty=document.getElementById('emptyMsg'),card=document.getElementById('chartCard');
  if(!grupos.length){{card.style.display='none';empty.style.display='block';return;}}
  card.style.display='block';empty.style.display='none';
  if(chart) chart.destroy();
  const ctx=document.getElementById('mainChart').getContext('2d');
  chart=new Chart(ctx,{{
    type:'bar',
    data:{{labels:grupos,datasets:[{{data:vals,backgroundColor:grupos.map((g,i)=>g===centralSel?'rgba(26,79,214,0.9)':vals[i]<0?'rgba(192,57,43,0.65)':'rgba(30,126,69,0.65)'),borderRadius:5,borderSkipped:false}}]}},
    options:{{
      responsive:true,maintainAspectRatio:false,
      onClick:(evt,els)=>{{if(els.length>0){{const g=grupos[els[0].index];abrirDrill(g);centralSel=centralSel===g?null:g;renderCentralPills(grupos);renderHeatmap();}}}},
      plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{label:c=>' '+fmtFull(c.raw)+' CLP'}}}}}},
      scales:{{
        x:{{grid:{{display:false}},ticks:{{font:{{family:'DM Sans',size:11}},color:'#7a7870'}}}},
        y:{{grid:{{color:'#e2e0d8'}},ticks:{{font:{{family:'DM Mono',size:10}},color:'#7a7870',callback:v=>fmt(v)}}}}
      }}
    }}
  }});
  renderCentralPills(grupos);
}}
function renderCentralPills(grupos){{
  const wrap=document.getElementById('centralPills');wrap.innerHTML='';
  const all=document.createElement('button');all.className='cpill'+(centralSel===null?' active':'');all.textContent='Todas';
  all.onclick=()=>{{centralSel=null;cerrarHoras();renderChart();renderHeatmap();}};wrap.appendChild(all);
  grupos.forEach(g=>{{
    const btn=document.createElement('button');btn.className='cpill'+(centralSel===g?' active':'');btn.textContent=g;
    btn.onclick=()=>{{centralSel=centralSel===g?null:g;cerrarHoras();renderChart();renderHeatmap();}};wrap.appendChild(btn);
  }});
}}
function abrirDrill(grupo){{
  let rows=D.unidades.filter(r=>r.Mes===mesSel&&r.Grupo===grupo);
  if(tipoSel!=='todos') rows=rows.filter(r=>r.Tipo===tipoSel);
  const map={{}};rows.forEach(r=>{{map[r.Central]=(map[r.Central]||0)+r.total;}});
  const us=Object.keys(map).sort((a,b)=>map[a]-map[b]);
  const total=us.reduce((s,u)=>s+map[u],0);
  const tbody=document.getElementById('drillBody');tbody.innerHTML='';
  us.forEach(u=>{{const v=map[u];tbody.innerHTML+=`<tr><td class="name">${{u}}</td><td class="num ${{v<0?'neg':'pos'}}">${{fmtFull(v)}}</td></tr>`;}});
  tbody.innerHTML+=`<tr class="total-row"><td class="name">Total</td><td class="num ${{total<0?'neg':'pos'}}">${{fmtFull(total)}}</td></tr>`;
  document.getElementById('drillTitle').textContent=grupo+' — detalle por unidad';
  const card=document.getElementById('drillCard');card.classList.add('visible');card.scrollIntoView({{behavior:'smooth',block:'nearest'}});
}}
function cerrarDrill(){{document.getElementById('drillCard').classList.remove('visible');}}
const DIAS=['Dom','Lun','Mar','Mié','Jue','Vie','Sáb'];
function colorHeat(v,maxAbs){{
  if(v===null) return'#ece9e2';
  const t=Math.min(Math.abs(v)/maxAbs,1);
  const[r,g,b]=v<0?[192,57,43]:[30,126,69];
  const[br,bg_,bb]=[245,244,240];
  return`rgb(${{Math.round(br+(r-br)*t)}},${{Math.round(bg_+(g-bg_)*t)}},${{Math.round(bb+(b-bb)*t)}})`;
}}
function renderHeatmap(){{
  document.getElementById('heatmapLabel').textContent=centralSel?`Actividad por día — ${{centralSel}}`:'Actividad por día';
  let rows=D.heatmap.filter(r=>r.Mes===mesSel);
  if(tipoSel!=='todos') rows=rows.filter(r=>r.Tipo===tipoSel);
  if(centralSel)        rows=rows.filter(r=>r.Grupo===centralSel);
  const mapF={{}};rows.forEach(r=>{{mapF[r.Fecha]=(mapF[r.Fecha]||0)+r.total;}});
  const card=document.getElementById('heatmapCard');
  if(!Object.keys(mapF).length){{card.style.display='none';return;}}
  card.style.display='block';
  function parseF(s){{const[d,m,y]=s.split('-');return new Date(y,m-1,d);}}
  const sorted=Object.keys(mapF).map(parseF).sort((a,b)=>a-b);
  const first=new Date(sorted[0].getFullYear(),sorted[0].getMonth(),1);
  const last=new Date(sorted[sorted.length-1].getFullYear(),sorted[sorted.length-1].getMonth()+1,0);
  const maxAbs=Math.max(...Object.values(mapF).map(Math.abs));
  const wrap=document.getElementById('heatmapWrap');wrap.innerHTML='';
  const labelRow=document.createElement('div');labelRow.className='heatmap-day-labels';
  DIAS.forEach(d=>{{const el=document.createElement('div');el.className='heatmap-day-label';el.textContent=d;labelRow.appendChild(el);}});
  wrap.appendChild(labelRow);
  const grid=document.createElement('div');grid.className='heatmap-grid';
  for(let i=0;i<first.getDay();i++){{const el=document.createElement('div');el.className='hday empty';grid.appendChild(el);}}
  for(let d=new Date(first);d<=last;d.setDate(d.getDate()+1)){{
    const dd=String(d.getDate()).padStart(2,'0'),mm=String(d.getMonth()+1).padStart(2,'0'),yyyy=d.getFullYear();
    const key=`${{dd}}-${{mm}}-${{yyyy}}`;const val=mapF[key]??null;
    const el=document.createElement('div');el.className='hday'+(val!==null?' has-data':'');
    el.style.background=colorHeat(val,maxAbs);
    if(key===diaSel) el.classList.add('selected');
    if(val!==null){{
      const tip=document.createElement('div');tip.className='hday-tooltip';tip.textContent=`${{dd}}/${{mm}} ${{fmt(val)}}`;el.appendChild(tip);
      el.addEventListener('click',()=>abrirHoras(key,`${{dd}}/${{mm}}/${{yyyy}}`));
    }}
    grid.appendChild(el);
  }}
  wrap.appendChild(grid);
}}
function abrirHoras(fecha,label){{
  diaSel=fecha;renderHeatmap();
  let rows=D.horas.filter(r=>r.Mes===mesSel&&r.Fecha===fecha);
  if(tipoSel!=='todos') rows=rows.filter(r=>r.Tipo===tipoSel);
  if(centralSel)        rows=rows.filter(r=>r.Grupo===centralSel);
  const mapH={{}};rows.forEach(r=>{{mapH[r.Hora_día]=(mapH[r.Hora_día]||0)+r.total;}});
  const horas=Object.keys(mapH).map(Number).sort((a,b)=>a-b);
  const panel=document.getElementById('hourPanel'),grid=document.getElementById('hourGrid');
  grid.innerHTML='';
  if(!horas.length){{panel.classList.remove('visible');diaSel=null;renderHeatmap();return;}}
  horas.forEach(h=>{{const v=mapH[h];const cell=document.createElement('div');cell.className='hcell '+(v<0?'neg':'pos');cell.innerHTML=`<div class="hora">H${{h}}</div><div class="val">${{fmt(v)}}</div>`;grid.appendChild(cell);}});
  document.getElementById('hourTitle').textContent=(centralSel?centralSel+' — ':'')+label;
  document.getElementById('hourSubtitle').textContent=tipoSel==='todos'?'Todos los tipos':'Tipo: '+tipoSel;
  panel.classList.add('visible');
}}
function cerrarHoras(){{diaSel=null;document.getElementById('hourPanel').classList.remove('visible');renderHeatmap();}}
function buildPills(id,items,sel,allLabel,onSelect){{
  const c=document.getElementById(id);
  [allLabel,...items].forEach((item,i)=>{{
    const btn=document.createElement('button'),val=i===0?'todos':item;
    btn.className='pill'+(sel===val?' active':'');btn.textContent=item;
    btn.onclick=()=>{{onSelect(val);document.querySelectorAll('#'+id+' .pill').forEach((b,j)=>b.classList.toggle('active',(j===0?'todos':b.textContent)===val));}};
    c.appendChild(btn);
  }});
}}
buildPills('pills-mes',D.meses,mesSel,D.meses[0],v=>{{mesSel=v==='todos'?D.meses[D.meses.length-1]:v;centralSel=null;diaSel=null;cerrarDrill();cerrarHoras();renderChart();renderHeatmap();buildTipoPills();}});
function buildTipoPills(){{
  const c=document.getElementById('pills-tipo');c.innerHTML='';
  const onSelect=v=>{{tipoSel=v;diaSel=null;cerrarDrill();cerrarHoras();renderChart();renderHeatmap();buildTipoPills();}};
  ['todos',...D.tipos].forEach((tipo,i)=>{{
    const label=i===0?'Todos':tipo;
    // Calcular total para este tipo y mes actual
    let rows=D.grupos.filter(r=>r.Mes===mesSel);
    if(tipo!=='todos') rows=rows.filter(r=>r.Tipo===tipo);
    const total=rows.reduce((s,r)=>s+r.total,0);
    const isActive=tipoSel===tipo;
    const wrap=document.createElement('div');wrap.className='pill-wrap';
    const btn=document.createElement('button');
    btn.className='pill'+(isActive?' active':'');
    btn.textContent=label;
    btn.onclick=()=>onSelect(tipo);
    wrap.appendChild(btn);
    if(rows.length>0){{
      const tot=document.createElement('div');
      tot.className='pill-total'+(total<0?' neg':total>0?' pos':'');
      tot.textContent=fmt(total);
      wrap.appendChild(tot);
    }}
    c.appendChild(wrap);
  }});
}}
buildTipoPills();
document.querySelector('#pills-mes .pill').style.display='none';
renderChart();renderHeatmap();
</script>
</body>
</html>"""

    ruta_salida.write_text(html, encoding="utf-8")
    return ruta_salida

# ── Ventana ────────────────────────────────────────────────────────────────

def abrir_ventana():
    config_g = leer_config()
    config   = config_g.get("Consolidado_Tabulado", {})

    root = tk.Tk()
    root.title("Consolidado Tabulado")
    root.resizable(False, False)

    var_v1     = tk.StringVar(value=config.get("ruta_v1",        ""))
    var_v2     = tk.StringVar(value=config.get("ruta_v2",        ""))
    var_salida = tk.StringVar(value=config.get("carpeta_salida", ""))

    def color_archivo(var):
        val = var.get()
        if not val: return "gray"
        return "blue" if Path(val).is_file() else "red"

    def color_carpeta(var):
        val = var.get()
        if not val: return "gray"
        return "blue" if Path(val).is_dir() else "red"

    def hacer_fila_archivo(parent, var, ver_default):
        var_ver   = tk.StringVar(value=ver_default)
        entry_ref = [None]

        frame = tk.LabelFrame(parent, text=var_ver.get(), padx=10, pady=8)
        frame.pack(fill="x", padx=20, pady=6)

        lbl_ruta = tk.Label(frame, textvariable=var, wraplength=560,
                            justify="center", fg=color_archivo(var), cursor="hand2")
        lbl_ruta.pack()
        lbl_ruta.bind("<Button-1>",
                      lambda e: abrir_en_explorador(var.get(), es_archivo=True) if var.get() else None)

        tk.Button(frame, text="Seleccionar",
                  command=lambda: _sel(var, lbl_ruta)).pack(pady=(4, 0))

        tk.Label(frame, text="clic en ruta: abre carpeta  |  clic en título: renombrar",
                 font=("Segoe UI", 7), fg="gray").pack()

        def _sel(v, lbl):
            ruta = filedialog.askopenfilename(
                filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
            )
            if ruta:
                v.set(ruta)
                lbl.config(fg=color_archivo(v))

        def iniciar_edicion(event=None):
            if entry_ref[0] is not None:
                return
            e = tk.Entry(frame, width=12, justify="center",
                         font=("Segoe UI", 9, "bold"))
            e.insert(0, var_ver.get())
            e.place(relx=0.5, rely=0, anchor="n", y=-16)
            e.focus_set()
            e.select_range(0, "end")
            entry_ref[0] = e

            def confirmar(ev=None):
                val = e.get().strip()
                if val:
                    var_ver.set(val)
                    frame.config(text=val)
                e.destroy()
                entry_ref[0] = None

            def cancelar(ev=None):
                e.destroy()
                entry_ref[0] = None

            e.bind("<Return>",   confirmar)
            e.bind("<FocusOut>", confirmar)
            e.bind("<Escape>",   cancelar)

        frame.bind("<Button-1>", iniciar_edicion)

        return frame, var_ver

    def hacer_fila_carpeta(parent, titulo, var):
        frame = tk.LabelFrame(parent, text=titulo, padx=10, pady=8)
        frame.pack(fill="x", padx=20, pady=6)
        lbl = tk.Label(frame, textvariable=var, wraplength=560,
                       justify="center", fg=color_carpeta(var), cursor="hand2")
        lbl.pack()
        lbl.bind("<Button-1>",
                 lambda e: abrir_en_explorador(var.get(), es_archivo=False) if var.get() else None)
        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=(4, 0))

        def seleccionar():
            ruta = filedialog.askdirectory()
            if ruta:
                var.set(ruta)
                lbl.config(fg=color_carpeta(var))

        tk.Button(btn_frame, text="Seleccionar", command=seleccionar).pack(side="left", padx=4)
        tk.Button(btn_frame, text="Limpiar",
                  command=lambda: [var.set(""), lbl.config(fg="gray")]
                  ).pack(side="left", padx=4)

    def _mostrar_completado(ruta_archivo, ruta_html):
        import webbrowser
        win = tk.Toplevel(root)
        win.title("Completado")
        win.resizable(False, False)
        win.grab_set()

        tk.Label(win, text="Archivos generados:", font=("Segoe UI", 9, "bold"),
                 pady=12, padx=20).pack()

        lbl = tk.Label(win, text=str(ruta_archivo), fg="blue", cursor="hand2",
                       wraplength=380, justify="center", padx=20)
        lbl.pack()

        def abrir_y_cerrar(e=None):
            abrir_en_explorador(str(ruta_archivo), es_archivo=True)
            win.destroy()
            root.destroy()

        lbl.bind("<Button-1>", abrir_y_cerrar)
        tk.Label(win, text="clic en la ruta Excel: abre carpeta y cierra",
                 font=("Segoe UI", 7), fg="gray", pady=2).pack()

        lbl_html = tk.Label(win, text=str(ruta_html), fg="#1a4fd6", cursor="hand2",
                            wraplength=380, justify="center", padx=20)
        lbl_html.pack(pady=(8, 0))

        def abrir_html(e=None):
            webbrowser.open(ruta_html.as_uri())

        lbl_html.bind("<Button-1>", abrir_html)
        tk.Label(win, text="clic en la ruta HTML: abre dashboard en el navegador",
                 font=("Segoe UI", 7), fg="gray", pady=2).pack()

        tk.Button(win, text="Aceptar", width=10, command=win.destroy).pack(pady=(12, 12))

        win.update_idletasks()
        w, h = win.winfo_width(), win.winfo_height()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"+{(sw-w)//2}+{(sh-h)//2}")

    # ── Título ──────────────────────────────────────────────────────────────
    tk.Label(root, text="Consolidado Tabulado",
             font=("Segoe UI", 13, "bold"), pady=12).pack()

    # ── Instrucciones ───────────────────────────────────────────────────────
    if INSTRUCCIONES.strip():
        frame_info = tk.LabelFrame(root, text="Instrucciones", padx=10, pady=8)
        frame_info.pack(fill="x", padx=20, pady=(0, 6))
        tk.Label(frame_info, text=INSTRUCCIONES, wraplength=560,
                 justify="left", fg="#333333", font=("Segoe UI", 9)).pack()

    # ── Selección de archivos ───────────────────────────────────────────────
    _, var_ver_v1 = hacer_fila_archivo(root, var_v1, VERSION_V1_DEFAULT)
    _, var_ver_v2 = hacer_fila_archivo(root, var_v2, VERSION_V2_DEFAULT)
    hacer_fila_carpeta(root,
                       "Carpeta de salida (opcional — por defecto, 00_Salidas/AAAA/MM Mes)",
                       var_salida)

    def ejecutar():
        v1     = var_v1.get().strip()
        v2     = var_v2.get().strip()
        salida = var_salida.get().strip() or None
        nv1    = var_ver_v1.get().strip() or VERSION_V1_DEFAULT
        nv2    = var_ver_v2.get().strip() or VERSION_V2_DEFAULT

        if not v1 or not v2:
            messagebox.showerror("Error", "Debes seleccionar los dos archivos.")
            return

        guardar_config({
            "Consolidado_Tabulado": {
                "ruta_v1":        v1,
                "ruta_v2":        v2,
                "carpeta_salida": salida or "",
            }
        })

        try:
            resultado, ruta_html, aviso = Consolidado_Tabulado(v1, v2, salida, nv1, nv2)
            if aviso:
                messagebox.showwarning("Cambio de hora", aviso)
            _mostrar_completado(resultado, ruta_html)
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