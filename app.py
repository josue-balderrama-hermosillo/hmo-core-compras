
# app.py — Compras KPI Hub (Hermosillo) — Multi-source views
# --------------------------------------------------------------------------------------
# ✅ What this is
# Streamlit app to ingest 3 Excel reports with hierarchical formatting and reproduce KPIs
# from the “edited” versions, plus interactive filters and charts — now with dedicated
# uploaders and dashboards per source:
#   • Cumplimiento por Obra
#   • Carga de Trabajo por Comprador
#   • Cumplimiento por Comprador
#
# 📦 How to run (Python 3.11+)
#   python -m venv .venv && .venv/Scripts/activate   # Windows
#   python3 -m venv .venv && source .venv/bin/activate  # macOS/Linux
#   pip install -U pip wheel setuptools
#   pip install streamlit pandas numpy plotly openpyxl python-dateutil
#   # Optional for extras:
#   pip install streamlit-plotly-events kaleido
#   streamlit run app.py
#
# 🧱 Parsing highlights
#   - Specialized block parsers for each source type (iterates buyer/obra blocks, ignores
#     “Estadísticas”, scans “Listado completo de contrataciones”).
#   - Robust date parsing (text/serials/mixed).
#   - Normalized columns in a single fact schema: nombre, estatus, fecha_programada,
#     fecha_real, desviacion, comprador, obra, critico (optional).
#
# 🧮 KPIs
#   - total_contrataciones, sin_fecha_programada, abiertos_en_tiempo, abiertos_vencidos,
#     criticos_abiertos, cerrados_en_tiempo, cerrados_vencidos, % vencidos, cierres_hasta,
#     desviacion_promedio, workload % por comprador.
#
# 🔁 UI
#   - Three file uploaders (one per source).
#   - Big view buttons (Obra • Carga por Comprador • Comprador).
#   - Sidebar: filters + parameters (grace days, critical threshold, ideal workload).
#   - Each dashboard shows KPIs, charts, and a detail table+download for THAT source.
#
# --------------------------------------------------------------------------------------

from __future__ import annotations

import io
import json
import re
from dataclasses import dataclass
from datetime import datetime, date, timedelta
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from dateutil.parser import parse as dtparse
from zoneinfo import ZoneInfo

# Optional: click-to-filter
try:
    from streamlit_plotly_events import plotly_events  # type: ignore
    HAS_PLOTLY_EVENTS = True
except Exception:
    HAS_PLOTLY_EVENTS = False

# ---------- BRAND / THEME ----------
PRIMARY = "#FF6A00"  # Hermosillo Orange
TEXT = "#1F2428"
DARK = "#2B2B2B"
MID = "#7A7A7A"
LIGHT = "#F5F7FA"
CARD = "#FFFFFF"

APP_TITLE = "Compras — KPI Hub"
APP_SUBTITLE = "Cumplimiento y Carga de Trabajo (3 reportes)"

HERMOSILLO_LOGO_URL = "https://hermosillo.com/wp-content/uploads/2019/07/hermosillo-experience-matters-logo.svg"

st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")

# ---------- CSS ----------
st.markdown(
    f"""
    <style>
      html, body, [class*="block-container"] {{ color:{TEXT}; font-size:15px; }}
      .app-header {{ background:white; border-bottom:1px solid #eaecef; padding:8px 16px; margin-bottom:8px; }}
      .brand-row {{ display:grid; grid-template-columns:160px 1fr 160px; align-items:center; gap:12px; }}
      .brand-title {{ text-align:center; }}
      .brand-title h1 {{ font-size:28px; margin:0; }}
      .brand-title p {{ color:{MID}; margin:2px 0 0 0; }}
      .nav-buttons .stButton>button {{
          width:100%; background:{CARD}; border:1px solid #eef0f3; color:{DARK};
          border-radius:12px; padding:10px 12px; font-weight:600;
      }}
      .nav-buttons .active>button {{ background:{PRIMARY}; color:white; border-color:{PRIMARY}; }}
      .kpi-card {{ background:{CARD}; border:1px solid #eef0f3; border-radius:14px; padding:14px 16px;
                  box-shadow:0 1px 2px rgba(0,0,0,0.05);}}
      .kpi-value {{ font-weight:700; font-size:22px; color:{DARK}; }}
      .kpi-label {{ font-size:12px; color:{MID}; text-transform:uppercase; letter-spacing:.04em; }}
      .kpi-accent {{ color:{PRIMARY}; font-weight:600; }}
      .orange-rule {{ height:3px; background:{PRIMARY}; border-radius:2px; margin:8px 0 16px 0; }}
      .footer {{ margin-top:24px; color:{MID}; font-size:12px; text-align:center; }}
      .badge {{ display:inline-block; padding:4px 8px; border-radius:12px; border:1px solid #eee; background:{LIGHT}; font-size:12px; color:{MID}; margin-left:6px; }}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------- HEADER ----------
st.markdown(
    f"""
    <div class="app-header">
      <div class="brand-row">
        <div><img src="{HERMOSILLO_LOGO_URL}" height="40"/></div>
        <div class="brand-title">
          <h1>{APP_TITLE}</h1>
          <p>{APP_SUBTITLE} <span class="badge">Beta</span></p>
        </div>
        <div></div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)
st.markdown('<div class="orange-rule"></div>', unsafe_allow_html=True)

# ---------- GLOBALS / DEFAULTS ----------
TZ = ZoneInfo("America/Monterrey")
TODAY = datetime.now(TZ).date()

STATUS_OPEN_DEFAULT = {"Abierto", "En proceso"}
STATUS_CLOSED_DEFAULT = {"Cerrado", "Completado"}

if "active_view" not in st.session_state:
    st.session_state["active_view"] = "obra"  # default

# ---------- UTILITIES ----------
def strip_accents(s: str) -> str:
    import unicodedata as ud
    return "".join(ch for ch in ud.normalize("NFKD", s) if not ud.combining(ch))

def to_snake(name: str) -> str:
    if not isinstance(name, str):
        name = str(name)
    s = strip_accents(name).strip().lower()
    s = re.sub(r"[^\w\s/]+", "", s)
    s = s.replace("/", " ")
    s = re.sub(r"\s+", "_", s)
    return s

def excel_serial_to_date(val):
    try:
        if pd.isna(val):
            return None
        if isinstance(val, (int, float)) and 20000 < float(val) < 60000:
            return pd.to_datetime(val, unit="D", origin="1899-12-30")
    except Exception:
        return None
    return None

def safe_parse_date(val):
    if pd.isna(val):
        return pd.NaT
    dt = excel_serial_to_date(val)
    if dt is not None:
        return pd.to_datetime(dt)
    try:
        return pd.to_datetime(val, errors="coerce", utc=False, infer_datetime_format=True)
    except Exception:
        pass
    try:
        return pd.to_datetime(dtparse(str(val), dayfirst=False, fuzzy=True), utc=False)
    except Exception:
        return pd.NaT

# ---------- SPECIALIZED PARSERS ----------
def parse_cumplimiento_comprador(file_like) -> pd.DataFrame:
    xl = pd.ExcelFile(file_like)
    sheet = "Reporte" if "Reporte" in xl.sheet_names else xl.sheet_names[0]
    df_raw = xl.parse(sheet_name=sheet, header=None, dtype=object)

    records = []
    current_buyer = None
    current_project = None
    in_listado = False

    for _, row in df_raw.iterrows():
        values = [str(x).strip() if pd.notna(x) else "" for x in row.tolist()]
        if not any(values):
            continue

        if len([v for v in values if v]) == 1 and values[0] not in ["Estadisticas", "Listado completo de contrataciones"]:
            current_buyer = values[0]
            current_project = None
            in_listado = False
            continue

        if values[0].startswith("O/"):
            current_project = values[0]
            in_listado = False
            continue

        if "Estadistica" in values[0]:
            in_listado = False
            continue
        if "Listado completo" in values[0]:
            in_listado = True
            continue

        if in_listado and current_buyer and current_project:
            nombre = values[0]
            estatus = values[1] if len(values) > 1 else ""
            fecha_programada = safe_parse_date(values[2]) if len(values) > 2 else pd.NaT
            fecha_real = safe_parse_date(values[3]) if len(values) > 3 else pd.NaT
            desviacion = None
            if len(values) > 4:
                try:
                    desviacion = float(values[4])
                except Exception:
                    desviacion = None
            records.append({
                "comprador": current_buyer,
                "obra": current_project,
                "nombre": nombre,
                "estatus": estatus,
                "fecha_programada": fecha_programada,
                "fecha_real": fecha_real,
                "desviacion": desviacion,
            })

    return pd.DataFrame(records)

def parse_cumplimiento_obra(file_like) -> pd.DataFrame:
    xl = pd.ExcelFile(file_like)
    sheet = "Reporte" if "Reporte" in xl.sheet_names else xl.sheet_names[0]
    df_raw = xl.parse(sheet_name=sheet, header=None, dtype=object)

    records = []
    current_obra = None
    in_listado = False

    for _, row in df_raw.iterrows():
        values = [str(x).strip() if pd.notna(x) else "" for x in row.tolist()]
        if not any(values):
            continue

        if values[0].startswith("O/"):
            current_obra = values[0]
            in_listado = False
            continue

        if "Estadistica" in values[0]:
            in_listado = False
            continue
        if "Listado completo" in values[0]:
            in_listado = True
            continue

        if in_listado and current_obra:
            nombre = values[0]
            estatus = values[1] if len(values) > 1 else ""
            fecha_programada = safe_parse_date(values[2]) if len(values) > 2 else pd.NaT
            fecha_real = safe_parse_date(values[3]) if len(values) > 3 else pd.NaT
            desviacion = None
            if len(values) > 4:
                try:
                    desviacion = float(values[4])
                except Exception:
                    desviacion = None
            records.append({
                "obra": current_obra,
                "nombre": nombre,
                "estatus": estatus,
                "fecha_programada": fecha_programada,
                "fecha_real": fecha_real,
                "desviacion": desviacion,
            })

    return pd.DataFrame(records)

def parse_carga_trabajo_compradores(file_like) -> pd.DataFrame:
    xl = pd.ExcelFile(file_like)
    sheet = "Reporte" if "Reporte" in xl.sheet_names else xl.sheet_names[0]
    df_raw = xl.parse(sheet_name=sheet, header=None, dtype=object)

    records = []
    current_buyer = None
    current_project = None
    in_listado = False

    for _, row in df_raw.iterrows():
        values = [str(x).strip() if pd.notna(x) else "" for x in row.tolist()]
        if not any(values):
            continue

        if len([v for v in values if v]) == 1 and values[0] not in ["Estadisticas de usuario", "Listado completo de contrataciones"]:
            current_buyer = values[0]
            current_project = None
            in_listado = False
            continue

        if values[0].startswith("O/"):
            current_project = values[0]
            in_listado = False
            continue

        if "Estadistica" in values[0]:
            in_listado = False
            continue
        if "Listado completo" in values[0]:
            in_listado = True
            continue

        if in_listado and current_buyer and current_project:
            nombre = values[0]
            estatus = values[1] if len(values) > 1 else ""
            fecha_programada = safe_parse_date(values[2]) if len(values) > 2 else pd.NaT
            records.append({
                "comprador": current_buyer,
                "obra": current_project,
                "nombre": nombre,
                "estatus": estatus,
                "fecha_programada": fecha_programada,
            })

    return pd.DataFrame(records)

# ---------- KPI CALCULATIONS ----------
def add_calculated_fields(
    df: pd.DataFrame,
    status_open: set[str],
    status_closed: set[str],
    grace_days: int,
    crit_threshold: int,
) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    df = df.copy()

    open_norm = {to_snake(s).replace("_", " ") for s in status_open}
    closed_norm = {to_snake(s).replace("_", " ") for s in status_closed}

    def _normalize_status_label(x: str) -> str:
        key = to_snake(str(x)).replace("_", " ")
        if key in open_norm:
            return "abierto"
        if key in closed_norm:
            return "cerrado"
        return "otro"

    if "estatus" in df.columns:
        df["estado_simple"] = df["estatus"].astype(str).map(_normalize_status_label)
    else:
        df["estado_simple"] = "otro"

    # Desviación (días): closed uses real-programada; open uses today-programada
    def _delta_days(row):
        fp = row.get("fecha_programada", pd.NaT)
        fr = row.get("fecha_real", pd.NaT)
        if pd.notna(fr) and pd.notna(fp):
            return (fr - fp).days
        if row.get("estado_simple") == "abierto" and pd.notna(fp):
            return (pd.Timestamp(TODAY) - fp).days
        return np.nan

    df["desviacion_dias"] = df.apply(_delta_days, axis=1).astype("float")

    # Open on-time vs overdue with grace
    def _is_open_on_time(row) -> bool:
        if row["estado_simple"] != "abierto":
            return False
        fp = row.get("fecha_programada", pd.NaT)
        if pd.isna(fp): return False
        return pd.Timestamp(TODAY) <= (fp + pd.Timedelta(days=grace_days))

    def _is_open_overdue(row) -> bool:
        if row["estado_simple"] != "abierto":
            return False
        fp = row.get("fecha_programada", pd.NaT)
        if pd.isna(fp): return False
        return pd.Timestamp(TODAY) > (fp + pd.Timedelta(days=grace_days))

    df["abierto_en_tiempo"] = df.apply(_is_open_on_time, axis=1)
    df["abierto_vencido"] = df.apply(_is_open_overdue, axis=1)

    # Closed on-time vs late
    def _is_closed_on_time(row) -> bool:
        if row["estado_simple"] != "cerrado":
            return False
        fp = row.get("fecha_programada", pd.NaT)
        fr = row.get("fecha_real", pd.NaT)
        if pd.isna(fp) or pd.isna(fr): return False
        return fr <= fp

    def _is_closed_late(row) -> bool:
        if row["estado_simple"] != "cerrado":
            return False
        fp = row.get("fecha_programada", pd.NaT)
        fr = row.get("fecha_real", pd.NaT)
        if pd.isna(fp) or pd.isna(fr): return False
        return fr > fp

    df["cerrado_en_tiempo"] = df.apply(_is_closed_on_time, axis=1)
    df["cerrado_vencido"] = df.apply(_is_closed_late, axis=1)

    # Critical
    if "critico" in df.columns:
        df["critico_bool"] = df["critico"].astype(str).str.strip().str.lower().isin({"1","true","si","sí","y","yes"}) | (df["critico"] == 1)
    else:
        df["critico_bool"] = False
    inferred = (df["abierto_vencido"]) & (df["desviacion_dias"] > crit_threshold)
    df["critico_flag"] = df["critico_bool"] | inferred

    # Ensure dims
    for col, fallback in [("comprador","Desconocido"), ("obra","Sin proyecto")]:
        if col not in df.columns:
            df[col] = fallback
        df[col] = df[col].fillna(fallback).astype(str)

    # Normalize date columns timezone
    for col in ["fecha_programada","fecha_real"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.tz_localize(None)

    return df

def total_contrataciones(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    return df.groupby(by, dropna=False).size().rename("total_contrataciones").reset_index()

def sin_fecha_programada(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "fecha_programada" not in df.columns:
        return pd.DataFrame(columns=[*by,"sin_fecha_programada"])
    m = df["fecha_programada"].isna()
    return df[m].groupby(by, dropna=False).size().rename("sin_fecha_programada").reset_index()

def abiertos_en_tiempo(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "abierto_en_tiempo" not in df.columns:
        return pd.DataFrame(columns=[*by,"abiertos_en_tiempo"])
    return df[df["abierto_en_tiempo"]].groupby(by, dropna=False).size().rename("abiertos_en_tiempo").reset_index()

def abiertos_vencidos(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "abierto_vencido" not in df.columns:
        return pd.DataFrame(columns=[*by,"abiertos_vencidos"])
    return df[df["abierto_vencido"]].groupby(by, dropna=False).size().rename("abiertos_vencidos").reset_index()

def criticos_abiertos(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "critico_flag" not in df.columns:
        return pd.DataFrame(columns=[*by,"criticos_abiertos"])
    m = (df["estado_simple"]=="abierto") & (df["critico_flag"])
    return df[m].groupby(by, dropna=False).size().rename("criticos_abiertos").reset_index()

def cerrados_en_tiempo(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "cerrado_en_tiempo" not in df.columns:
        return pd.DataFrame(columns=[*by,"cerrados_en_tiempo"])
    return df[df["cerrado_en_tiempo"]].groupby(by, dropna=False).size().rename("cerrados_en_tiempo").reset_index()

def cerrados_vencidos(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "cerrado_vencido" not in df.columns:
        return pd.DataFrame(columns=[*by,"cerrados_vencidos"])
    return df[df["cerrado_vencido"]].groupby(by, dropna=False).size().rename("cerrados_vencidos").reset_index()

def porcentaje_vencidos(df_by_open: pd.DataFrame) -> pd.DataFrame:
    out = df_by_open.copy()
    if "abiertos_en_tiempo" not in out.columns: out["abiertos_en_tiempo"]=0
    if "abiertos_vencidos" not in out.columns: out["abiertos_vencidos"]=0
    denom = (out["abiertos_en_tiempo"] + out["abiertos_vencidos"]).replace(0, np.nan)
    out["porcentaje_vencidos"] = (out["abiertos_vencidos"]/denom)*100.0
    out["porcentaje_vencidos"] = out["porcentaje_vencidos"].fillna(0.0).round(2)
    return out

def cierres_hasta(df: pd.DataFrame, by: List[str], cutoff: date) -> pd.DataFrame:
    if "fecha_real" not in df.columns:
        return pd.DataFrame(columns=[*by,"cierres_hasta"])
    m = (df["estado_simple"]=="cerrado") & (df["fecha_real"].dt.date <= cutoff)
    return df[m].groupby(by, dropna=False).size().rename("cierres_hasta").reset_index()

def desviacion_promedio(df: pd.DataFrame, by: List[str]) -> pd.DataFrame:
    if "desviacion_dias" not in df.columns:
        return pd.DataFrame(columns=[*by,"desviacion_promedio"])
    return df.groupby(by, dropna=False)["desviacion_dias"].mean().round(2).reset_index(name="desviacion_promedio")

def compute_kpis(df: pd.DataFrame, dim: str, cutoff_date: date) -> pd.DataFrame:
    if df is None or df.empty: return pd.DataFrame(columns=[dim])
    by = [dim]
    parts = []
    parts.append(total_contrataciones(df, by))
    parts.append(sin_fecha_programada(df, by))
    aeti = abiertos_en_tiempo(df, by)
    aev  = abiertos_vencidos(df, by)
    parts.extend([aeti, aev, criticos_abiertos(df, by)])
    parts.append(cerrados_en_tiempo(df, by))
    parts.append(cerrados_vencidos(df, by))
    parts.append(cierres_hasta(df, by, cutoff_date))
    parts.append(desviacion_promedio(df, by))

    out = None
    for p in parts:
        out = p if out is None else out.merge(p, on=by, how="outer")

    open_merge = aeti.merge(aev, on=by, how="outer").fillna(0)
    pct = porcentaje_vencidos(open_merge)
    out = out.merge(pct[[*by,"porcentaje_vencidos"]], on=by, how="left")

    for c in ["total_contrataciones","sin_fecha_programada","abiertos_en_tiempo",
              "abiertos_vencidos","criticos_abiertos","cerrados_en_tiempo",
              "cerrados_vencidos","cierres_hasta"]:
        if c in out.columns: out[c]=out[c].fillna(0).astype(int)
    if "desviacion_promedio" in out.columns:
        out["desviacion_promedio"]=out["desviacion_promedio"].fillna(0.0).astype(float)
    if "porcentaje_vencidos" in out.columns:
        out["porcentaje_vencidos"]=out["porcentaje_vencidos"].fillna(0.0).astype(float)

    return out.sort_values(by[0]).reset_index(drop=True)

# ---------- CHART HELPERS ----------
def fig_workload_by_buyer(df: pd.DataFrame, ideal_low: float, ideal_high: float) -> go.Figure:
    m = df["estado_simple"]=="abierto"
    g = df[m].groupby("comprador", dropna=False).size().rename("abiertos").reset_index()
    if g.empty: return go.Figure()
    total = g["abiertos"].sum()
    g["workload_pct"] = (g["abiertos"]/total*100.0).round(2) if total>0 else 0.0
    g["dentro_rango"] = (g["workload_pct"].between(ideal_low, ideal_high))

    fig = px.bar(g.sort_values("workload_pct"), x="workload_pct", y="comprador", orientation="h",
                 title="Distribución de carga (abiertos) por Comprador", text="workload_pct")
    colors = [PRIMARY if not r["dentro_rango"] else "#A3A3A3" for _,r in g.sort_values("workload_pct").iterrows()]
    fig.update_traces(marker_color=colors, texttemplate="%{x:.1f}%", textposition="outside", cliponaxis=False)
    fig.add_vrect(x0=ideal_low, x1=ideal_high, fillcolor=PRIMARY, opacity=0.10, line_width=0)
    fig.update_layout(xaxis_title="% de carga (abiertos)", yaxis_title="Comprador", margin=dict(l=20,r=20,t=60,b=20), showlegend=False)
    return fig

def fig_on_time_vs_late(df: pd.DataFrame, dim: str) -> go.Figure:
    by=[dim]
    aeti = abiertos_en_tiempo(df, by).rename(columns={"abiertos_en_tiempo":"En tiempo"})
    aev  = abiertos_vencidos(df, by).rename(columns={"abiertos_vencidos":"Vencidos"})
    merged = aeti.merge(aev, on=by, how="outer").fillna(0)
    if merged.empty: return go.Figure()
    long = pd.melt(merged, id_vars=by, value_vars=["En tiempo","Vencidos"], var_name="Estado", value_name="Cantidad")
    fig = px.bar(long, x=dim, y="Cantidad", color="Estado", barmode="stack",
                 title=f"Abiertos — En tiempo vs Vencidos por {dim.capitalize()}")
    fig.update_layout(margin=dict(l=20,r=20,t=60,b=20))
    return fig

def fig_closures_trend(df: pd.DataFrame, dim: str) -> go.Figure:
    if "fecha_real" not in df.columns: return go.Figure()
    m = df["estado_simple"]=="cerrado"
    if m.sum()==0: return go.Figure()
    tmp = df.loc[m, [dim,"fecha_real"]].copy()
    tmp["mes"] = tmp["fecha_real"].dt.to_period("M").dt.to_timestamp()
    s = tmp.groupby(["mes", dim]).size().reset_index(name="Cierres")
    fig = px.line(s, x="mes", y="Cierres", color=dim, markers=True, title=f"Tendencia de cierres por {dim.capitalize()}")
    fig.update_layout(margin=dict(l=20,r=20,t=60,b=20), xaxis_title="Mes", yaxis_title="Cierres")
    return fig

def fig_desv_hist(df: pd.DataFrame, dim: Optional[str]=None) -> go.Figure:
    data = df.dropna(subset=["desviacion_dias"])
    if data.empty: return go.Figure()
    if dim and dim in data.columns:
        fig = px.histogram(data, x="desviacion_dias", color=dim, nbins=40, title="Histograma de desviación (días)")
    else:
        fig = px.histogram(data, x="desviacion_dias", nbins=40, title="Histograma de desviación (días)")
    fig.update_layout(margin=dict(l=20,r=20,t=60,b=20), xaxis_title="Días (–=temprano, +=tarde)")
    return fig

def export_png_button(fig: go.Figure, label: str, key: str):
    try:
        buf = io.BytesIO()
        fig.write_image(buf, format="png", engine="kaleido", scale=2)
        st.download_button(label=label, data=buf.getvalue(), file_name=f"{key}.png", mime="image/png", key=f"dl_{key}")
    except Exception:
        st.caption("💡 Instala `kaleido` para exportar PNG: `pip install kaleido`")

# ---------- SIDEBAR CONTROLS ----------
st.sidebar.subheader("📥 Subir reportes")
u_obra = st.sidebar.file_uploader("Cumplimiento por **Obra** (.xlsx)", type=["xlsx"], key="u_obra")
u_carga = st.sidebar.file_uploader("**Carga de Trabajo** por Comprador (.xlsx)", type=["xlsx"], key="u_carga")
u_comp = st.sidebar.file_uploader("Cumplimiento por **Comprador** (.xlsx)", type=["xlsx"], key="u_comp")

demo = st.sidebar.button("Cargar datos de ejemplo")

st.sidebar.markdown("---")
st.sidebar.subheader("⚙️ Parámetros")
ideal_low, ideal_high = st.sidebar.slider("Rango ideal de carga por comprador (%)", 0, 50, (18,22), 1)
grace_days = st.sidebar.number_input("Gracia (días) para 'En tiempo' (abiertos)", 0, 30, 0, 1)
crit_threshold = st.sidebar.number_input("Umbral 'Crítico' (días de desviación)", 0, 60, 7, 1)
open_json = st.sidebar.text_input("Estatus 'Abierto' (JSON)", value=json.dumps(sorted(list(STATUS_OPEN_DEFAULT))))
closed_json = st.sidebar.text_input("Estatus 'Cerrado' (JSON)", value=json.dumps(sorted(list(STATUS_CLOSED_DEFAULT))))
try:
    status_open = set(json.loads(open_json)); status_closed = set(json.loads(closed_json))
except Exception:
    st.sidebar.warning("JSON de estatus inválido. Usando valores por defecto.")
    status_open, status_closed = STATUS_OPEN_DEFAULT, STATUS_CLOSED_DEFAULT

st.sidebar.markdown("---")
st.sidebar.subheader("🔎 Filtros")
status_simple = st.sidebar.multiselect("Estados a incluir", ["abierto","cerrado","otro"], default=["abierto","cerrado"])
date_mode = st.sidebar.selectbox("Campo de fecha para filtrar", ["Fecha programada","Fecha real","Ambas"], index=0)
date_range = st.sidebar.date_input("Rango de fechas", value=(TODAY - timedelta(days=60), TODAY + timedelta(days=30)))
show_raw = st.sidebar.toggle("Mostrar tabla de registros filtrados", value=False)

# ---------- DEMO DATA ----------
def make_fake_data(n_rows: int = 900, seed: int = 7) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    rng = np.random.default_rng(seed)
    compradores = ["Eli", "Cain", "Josu", "Karen", "Rogelio"]
    obras = ["O/MTY/084 - VESTA 05", "O/MTY/088 - DANFOSS HEX F3", "O/NLD/015 - Parque NLD", "O/GDL/102 - ProxPark", "O/HMO/005 - Campus"]
    start = pd.Timestamp(TODAY) - pd.Timedelta(days=120)
    end = pd.Timestamp(TODAY) + pd.Timedelta(days=45)
    fps = pd.to_datetime(rng.integers(int(start.value/1e9), int(end.value/1e9), size=n_rows), unit="s")
    is_closed = rng.random(n_rows) < 0.45
    frs = [fps[i] + pd.Timedelta(days=int(rng.integers(-10, 25))) if is_closed[i] else pd.NaT for i in range(n_rows)]
    estados = ["Cerrado" if is_closed[i] else rng.choice(["Abierto","En proceso"], p=[0.6,0.4]) for i in range(n_rows)]

    base = pd.DataFrame({
        "nombre": [f"Contratación {i+1:04d}" for i in range(n_rows)],
        "estatus": estados,
        "fecha_programada": fps,
        "fecha_real": pd.to_datetime(frs),
        "comprador": rng.choice(compradores, n_rows),
        "obra": rng.choice(obras, n_rows),
    })
    base["critico"] = rng.random(n_rows) < 0.1

    # Simulate the three sources:
    df_comp = base.copy()  # cumplimiento por comprador (has fecha_real, desviación)
    df_obra = base.drop(columns=["comprador"]).copy()  # cumplimiento por obra (no comprador column)
    df_carga = base.drop(columns=["fecha_real"]).copy()  # carga (no fecha_real)
    return df_obra, df_carga, df_comp

# ---------- LOAD DATA ----------
df_obra = df_carga = df_comp = pd.DataFrame()

if demo and not any([u_obra, u_carga, u_comp]):
    df_obra, df_carga, df_comp = make_fake_data()
else:
    if u_obra is not None:
        try:
            df_obra = parse_cumplimiento_obra(u_obra)
        except Exception as e:
            st.warning(f"Cumplimiento por Obra: error al parsear: {e}")

    if u_carga is not None:
        try:
            df_carga = parse_carga_trabajo_compradores(u_carga)
        except Exception as e:
            st.warning(f"Carga de Trabajo por Comprador: error al parsear: {e}")

    if u_comp is not None:
        try:
            df_comp = parse_cumplimiento_comprador(u_comp)
        except Exception as e:
            st.warning(f"Cumplimiento por Comprador: error al parsear: {e}")

# Enrich with calculated fields (independently for each source)
df_obra  = add_calculated_fields(df_obra,  status_open, status_closed, grace_days, crit_threshold)
df_carga = add_calculated_fields(df_carga, status_open, status_closed, grace_days, crit_threshold)
df_comp  = add_calculated_fields(df_comp,  status_open, status_closed, grace_days, crit_threshold)

# ---------- TOP NAV BUTTONS ----------
st.subheader("Selecciona vista")
btn_cols = st.columns(3, gap="small")
with btn_cols[0]:
    cls = "active" if st.session_state["active_view"]=="obra" else ""
    st.markdown('<div class="nav-buttons '+cls+'">', unsafe_allow_html=True)
    if st.button("📁 Cumplimiento por Obra", use_container_width=True):
        st.session_state["active_view"]="obra"
    st.markdown('</div>', unsafe_allow_html=True)
with btn_cols[1]:
    cls = "active" if st.session_state["active_view"]=="carga" else ""
    st.markdown('<div class="nav-buttons '+cls+'">', unsafe_allow_html=True)
    if st.button("🧑‍💼 Carga por Comprador", use_container_width=True):
        st.session_state["active_view"]="carga"
    st.markdown('</div>', unsafe_allow_html=True)
with btn_cols[2]:
    cls = "active" if st.session_state["active_view"]=="comprador" else ""
    st.markdown('<div class="nav-buttons '+cls+'">', unsafe_allow_html=True)
    if st.button("✅ Cumplimiento por Comprador", use_container_width=True):
        st.session_state["active_view"]="comprador"
    st.markdown('</div>', unsafe_allow_html=True)

st.markdown('<div class="orange-rule"></div>', unsafe_allow_html=True)

# ---------- FILTER HELPERS ----------
def apply_filters(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty: return pd.DataFrame()
    # dynamic options
    compradores = sorted(df["comprador"].dropna().unique().tolist()) if "comprador" in df.columns else []
    obras = sorted(df["obra"].dropna().unique().tolist()) if "obra" in df.columns else []

    # show dynamic multiselects under the nav
    c1, c2 = st.columns(2)
    with c1:
        sel_buyers = st.multiselect("Comprador(es)", options=compradores, default=compradores if compradores else [])
    with c2:
        sel_obras = st.multiselect("Obra(s)", options=obras, default=obras if obras else [])

    df2 = df.copy()
    if compradores and sel_buyers:
        df2 = df2[df2["comprador"].isin(sel_buyers)]
    if obras and sel_obras:
        df2 = df2[df2["obra"].isin(sel_obras)]

    # status filter
    if status_simple:
        df2 = df2[df2["estado_simple"].isin(status_simple)]

    # date filter
    start_date, end_date = (date_range if isinstance(date_range,(list,tuple)) else (date_range,date_range))
    mask = pd.Series(False, index=df2.index)
    if date_mode in ["Fecha programada","Ambas"] and "fecha_programada" in df2.columns:
        mask = mask | df2["fecha_programada"].dt.date.between(start_date, end_date, inclusive="both")
    if date_mode in ["Fecha real","Ambas"] and "fecha_real" in df2.columns:
        mask = mask | df2["fecha_real"].dt.date.between(start_date, end_date, inclusive="both")
    df2 = df2[mask] if not df2.empty else df2

    return df2

# ---------- KPI CARDS ----------
def kpi_cards(df: pd.DataFrame):
    col1, col2, col3, col4, col5, col6, col7, col8 = st.columns(8)
    total_all = len(df)
    open_on_time = int(df["abierto_en_tiempo"].sum()) if "abierto_en_tiempo" in df.columns else 0
    open_late = int(df["abierto_vencido"].sum()) if "abierto_vencido" in df.columns else 0
    crit_open = int(((df["estado_simple"]=="abierto") & df["critico_flag"]).sum()) if not df.empty else 0
    closed_on_time = int(df["cerrado_en_tiempo"].sum()) if "cerrado_en_tiempo" in df.columns else 0
    closed_late = int(df["cerrado_vencido"].sum()) if "cerrado_vencido" in df.columns else 0
    pct_overdue = (open_late/(open_on_time+open_late)*100.0) if (open_on_time+open_late)>0 else 0.0
    desv_avg = float(df["desviacion_dias"].mean()) if "desviacion_dias" in df.columns else 0.0

    def card(label, value, accent=False):
        color_class = "kpi-value kpi-accent" if accent else "kpi-value"
        st.markdown(f'<div class="kpi-card"><div class="{color_class}">{value}</div><div class="kpi-label">{label}</div></div>', unsafe_allow_html=True)

    with col1: card("Total contrataciones", f"{total_all:,}")
    with col2: card("Abiertos en tiempo", f"{open_on_time:,}")
    with col3: card("Abiertos vencidos", f"{open_late:,}", open_late>0)
    with col4: card("Críticos abiertos", f"{crit_open:,}", crit_open>0)
    with col5: card("Cerrados en tiempo", f"{closed_on_time:,}")
    with col6: card("Cerrados vencidos", f"{closed_late:,}", closed_late>0)
    with col7: card("% vencidos (abiertos)", f"{pct_overdue:.1f}%")
    with col8: card("Desviación promedio (días)", f"{desv_avg:.1f}")

# ---------- RENDER VIEWS ----------
def render_view_obra(df: pd.DataFrame):
    st.markdown("### Vista: Cumplimiento por **Obra**")
    if df is None or df.empty:
        st.info("Sube el archivo **Cumplimiento por Obra** o activa datos de ejemplo.")
        return
    dfv = apply_filters(df)
    kpi_cards(dfv)
    st.markdown('<div class="orange-rule"></div>', unsafe_allow_html=True)

    cA, cB = st.columns((3,2))
    with cA:
        st.plotly_chart(fig_on_time_vs_late(dfv, dim="obra"), use_container_width=True, theme=None)
    with cB:
        st.plotly_chart(fig_closures_trend(dfv, dim="obra"), use_container_width=True, theme=None)

    st.markdown("#### Histograma de desviación (días)")
    st.plotly_chart(fig_desv_hist(dfv), use_container_width=True, theme=None)

    st.markdown("#### KPIs por Obra")
    k = compute_kpis(dfv, dim="obra", cutoff_date=date_range[1] if isinstance(date_range,(list,tuple)) else TODAY)
    st.dataframe(k, use_container_width=True)
    st.download_button("Descargar KPIs por Obra (CSV)", data=k.to_csv(index=False).encode("utf-8"), file_name="kpis_obra.csv", mime="text/csv")

    st.markdown("#### Detalle")
    if show_raw:
        st.dataframe(dfv, use_container_width=True, height=420)
        st.download_button("Descargar detalle (CSV)", data=dfv.to_csv(index=False).encode("utf-8"), file_name="detalle_obra.csv", mime="text/csv")

def render_view_carga(df: pd.DataFrame):
    st.markdown("### Vista: **Carga de Trabajo** por Comprador")
    if df is None or df.empty:
        st.info("Sube el archivo **Carga de Trabajo por Comprador** o activa datos de ejemplo.")
        return
    dfv = apply_filters(df)
    kpi_cards(dfv)
    st.markdown('<div class="orange-rule"></div>', unsafe_allow_html=True)

    st.plotly_chart(fig_workload_by_buyer(dfv, ideal_low, ideal_high), use_container_width=True, theme=None)
    st.plotly_chart(fig_on_time_vs_late(dfv, dim="comprador"), use_container_width=True, theme=None)

    st.markdown("#### KPIs por Comprador (a partir de carga)")
    k = compute_kpis(dfv, dim="comprador", cutoff_date=date_range[1] if isinstance(date_range,(list,tuple)) else TODAY)
    st.dataframe(k, use_container_width=True)
    st.download_button("Descargar KPIs por Comprador (CSV)", data=k.to_csv(index=False).encode("utf-8"), file_name="kpis_carga_comprador.csv", mime="text/csv")

    st.markdown("#### Detalle")
    if show_raw:
        st.dataframe(dfv, use_container_width=True, height=420)
        st.download_button("Descargar detalle (CSV)", data=dfv.to_csv(index=False).encode("utf-8"), file_name="detalle_carga.csv", mime="text/csv")

def render_view_comprador(df: pd.DataFrame):
    st.markdown("### Vista: Cumplimiento por **Comprador**")
    if df is None or df.empty:
        st.info("Sube el archivo **Cumplimiento por Comprador** o activa datos de ejemplo.")
        return
    dfv = apply_filters(df)
    kpi_cards(dfv)
    st.markdown('<div class="orange-rule"></div>', unsafe_allow_html=True)

    cA, cB = st.columns((3,2))
    with cA:
        st.plotly_chart(fig_on_time_vs_late(dfv, dim="comprador"), use_container_width=True, theme=None)
    with cB:
        st.plotly_chart(fig_closures_trend(dfv, dim="comprador"), use_container_width=True, theme=None)

    st.markdown("#### Balance de carga (abiertos)")
    st.plotly_chart(fig_workload_by_buyer(dfv, ideal_low, ideal_high), use_container_width=True, theme=None)

    st.markdown("#### Histograma de desviación (días)")
    st.plotly_chart(fig_desv_hist(dfv, dim="comprador"), use_container_width=True, theme=None)

    st.markdown("#### KPIs por Comprador")
    k = compute_kpis(dfv, dim="comprador", cutoff_date=date_range[1] if isinstance(date_range,(list,tuple)) else TODAY)
    st.dataframe(k, use_container_width=True)
    st.download_button("Descargar KPIs por Comprador (CSV)", data=k.to_csv(index=False).encode("utf-8"), file_name="kpis_comprador.csv", mime="text/csv")

    st.markdown("#### Detalle")
    if show_raw:
        st.dataframe(dfv, use_container_width=True, height=420)
        st.download_button("Descargar detalle (CSV)", data=dfv.to_csv(index=False).encode("utf-8"), file_name="detalle_comprador.csv", mime="text/csv")

# ---------- ROUTE TO ACTIVE VIEW ----------
view = st.session_state["active_view"]
if view == "obra":
    render_view_obra(df_obra)
elif view == "carga":
    render_view_carga(df_carga)
else:
    render_view_comprador(df_comp)

# ---------- FOOTER ----------
st.markdown(
    f"""
    <div class="footer">
      Desarrollado por Core Innovation — Grupo Hermosillo · {TODAY.year}
    </div>
    """,
    unsafe_allow_html=True,
)
