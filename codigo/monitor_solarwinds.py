"""
Monitor SolarWinds - Módulo de Monitoreo de Servidores
Analiza CPU, Memoria y Disco de servidores consultando SolarWinds Orion.
"""

import streamlit as st
import pandas as pd
import requests
import urllib3
import plotly.graph_objects as go
import plotly.express as px
from datetime import datetime, timedelta, date
import io
import os
import sys

# Importar generador de reporte Word
try:
    from generar_reporte_monitor import generar_reporte_word
except ImportError:
    try:
        sys.path.insert(0, os.path.dirname(__file__))
        from generar_reporte_monitor import generar_reporte_word
    except ImportError:
        generar_reporte_word = None

# Suprimir advertencias de certificado SSL autofirmado
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─────────────────────────────────────────────
# CONFIGURACIÓN SOLARWINDS
# ─────────────────────────────────────────────
SW_URL = "https://orion-solarwinds.anla.gov.co:17774/SolarWinds/InformationService/v3/Json/Query"
SW_USER = r"anla\jpatino"
SW_PASS = "Madagascar@2025"

# ─────────────────────────────────────────────
# UMBRALES DE ANÁLISIS
# ─────────────────────────────────────────────
THRESHOLDS = {
    "cpu": {"warning": 70, "critical": 90},
    "memory": {"warning": 85, "critical": 95},
    "disk": {"warning": 80, "critical": 90},
}


# ─────────────────────────────────────────────
# CLIENTE SOLARWINDS
# ─────────────────────────────────────────────
def sw_query(query: str) -> list:
    """Ejecuta una consulta SWQL y retorna lista de resultados."""
    try:
        resp = requests.get(
            SW_URL,
            params={"query": query},
            auth=(SW_USER, SW_PASS),
            verify=False,
            timeout=20,
        )
        if resp.status_code == 200:
            return resp.json().get("results", [])
        else:
            st.error(f"Error SolarWinds ({resp.status_code}): {resp.json().get('Message','')}")
            return []
    except Exception as e:
        st.error(f"No se pudo conectar a SolarWinds: {e}")
        return []


def get_node(server_name: str) -> dict | None:
    """Busca el nodo por nombre y retorna su info básica."""
    results = sw_query(
        f"SELECT NodeID, Caption, IPAddress, Status, Vendor FROM Orion.Nodes "
        f"WHERE Caption = '{server_name}'"
    )
    if not results:
        results = sw_query(
            f"SELECT NodeID, Caption, IPAddress, Status, Vendor FROM Orion.Nodes "
            f"WHERE Caption LIKE '%{server_name}%'"
        )
    return results[0] if results else None


def get_cpu_mem_history(node_id: int, start: str, end: str) -> pd.DataFrame:
    """Retorna histórico diario de CPU y Memoria."""
    data = sw_query(f"""
        SELECT DATETRUNC('day', DateTime) AS Day,
               AVG(AvgLoad) AS AvgCPU,
               AVG(AvgPercentMemoryUsed) AS AvgMem
        FROM Orion.CPULoad
        WHERE NodeID = {node_id}
          AND DateTime >= '{start}'
          AND DateTime <= '{end}'
        GROUP BY DATETRUNC('day', DateTime)
        ORDER BY DATETRUNC('day', DateTime)
    """)
    if not data:
        return pd.DataFrame()
    df = pd.DataFrame(data)
    df["Day"] = pd.to_datetime(df["Day"]).dt.date
    df["AvgCPU"] = df["AvgCPU"].round(1)
    df["AvgMem"] = df["AvgMem"].round(1)
    return df


def get_volumes(node_id: int) -> pd.DataFrame:
    """Retorna la lista de volúmenes del nodo."""
    data = sw_query(
        f"SELECT VolumeID, Caption, VolumeType FROM Orion.Volumes WHERE NodeID = {node_id}"
    )
    return pd.DataFrame(data) if data else pd.DataFrame()


def get_disk_history(node_id: int, start: str, end: str) -> pd.DataFrame:
    """Retorna histórico diario de uso de disco por volumen."""
    data = sw_query(f"""
        SELECT DATETRUNC('day', DateTime) AS Day,
               VolumeID,
               AVG(PercentDiskUsed) AS AvgDiskUsed
        FROM Orion.VolumeUsageHistory
        WHERE NodeID = {node_id}
          AND DateTime >= '{start}'
          AND DateTime <= '{end}'
        GROUP BY DATETRUNC('day', DateTime), VolumeID
        ORDER BY DATETRUNC('day', DateTime)
    """)
    if not data:
        return pd.DataFrame()
    df = pd.DataFrame(data)
    df["Day"] = pd.to_datetime(df["Day"]).dt.date
    df["AvgDiskUsed"] = df["AvgDiskUsed"].round(1)
    return df


# ─────────────────────────────────────────────
# ANÁLISIS DE UMBRALES
# ─────────────────────────────────────────────
def analyze_metric(value: float, metric_type: str) -> tuple[str, str]:
    """
    Analiza un valor contra los umbrales definidos.
    Retorna (estado, emoji_color).
    """
    t = THRESHOLDS.get(metric_type, {})
    if value >= t.get("critical", 101):
        return "🔴 CRÍTICO", "red"
    elif value >= t.get("warning", 101):
        return "🟡 ADVERTENCIA", "orange"
    else:
        return "🟢 NORMAL", "green"


def get_status_badge(value: float, metric_type: str) -> str:
    status, _ = analyze_metric(value, metric_type)
    return status


def get_trend(current: float, previous: float) -> str:
    """Retorna ícono de tendencia comparando valor actual vs anterior."""
    if previous is None or pd.isna(previous):
        return "➖"
    diff = current - previous
    if diff > 2:
        return f"⬆️ +{diff:.1f}%"
    elif diff < -2:
        return f"⬇️ {diff:.1f}%"
    else:
        return f"➡️ {diff:+.1f}%"


# ─────────────────────────────────────────────
# GRÁFICOS
# ─────────────────────────────────────────────
def chart_cpu_mem(df: pd.DataFrame, server: str) -> go.Figure:
    """Gráfico de líneas para CPU y Memoria."""
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df["Day"].astype(str), y=df["AvgCPU"],
        name="CPU (%)", line=dict(color="#1f77b4", width=2.5),
        mode="lines+markers", marker=dict(size=7),
    ))
    fig.add_trace(go.Scatter(
        x=df["Day"].astype(str), y=df["AvgMem"],
        name="Memoria (%)", line=dict(color="#ff7f0e", width=2.5),
        mode="lines+markers", marker=dict(size=7),
    ))
    # Líneas de umbral
    fig.add_hline(y=THRESHOLDS["cpu"]["warning"], line_dash="dot",
                  line_color="gold", annotation_text="Advertencia CPU")
    fig.add_hline(y=THRESHOLDS["cpu"]["critical"], line_dash="dot",
                  line_color="red", annotation_text="Crítico CPU")
    fig.update_layout(
        title=f"📊 CPU y Memoria — {server}",
        xaxis_title="Fecha",
        yaxis_title="Porcentaje (%)",
        yaxis=dict(range=[0, 105]),
        template="plotly_dark",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        hovermode="x unified",
        height=380,
    )
    return fig


def chart_disk(df_disk: pd.DataFrame, df_volumes: pd.DataFrame, server: str) -> go.Figure:
    """Gráfico de líneas para uso de disco por volumen (solo discos fijos)."""
    fig = go.Figure()
    fixed_disks = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    colors = px.colors.qualitative.Plotly

    for i, (_, vol) in enumerate(fixed_disks.iterrows()):
        vol_data = df_disk[df_disk["VolumeID"] == vol["VolumeID"]]
        if vol_data.empty:
            continue
        label = vol["Caption"].split("\\")[0]  # e.g. "C:"
        fig.add_trace(go.Scatter(
            x=vol_data["Day"].astype(str), y=vol_data["AvgDiskUsed"],
            name=label, line=dict(color=colors[i % len(colors)], width=2.5),
            mode="lines+markers", marker=dict(size=7),
        ))

    fig.add_hline(y=THRESHOLDS["disk"]["warning"], line_dash="dot",
                  line_color="gold", annotation_text="Advertencia Disco (80%)")
    fig.add_hline(y=THRESHOLDS["disk"]["critical"], line_dash="dot",
                  line_color="red", annotation_text="Crítico Disco (90%)")
    fig.update_layout(
        title=f"💾 Uso de Disco — {server}",
        xaxis_title="Fecha",
        yaxis_title="Porcentaje Usado (%)",
        yaxis=dict(range=[0, 105]),
        template="plotly_dark",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        hovermode="x unified",
        height=380,
    )
    return fig


# ─────────────────────────────────────────────
# TABLAS DE REPORTE
# ─────────────────────────────────────────────
def build_summary_table(df_cpu: pd.DataFrame, df_disk: pd.DataFrame,
                         df_volumes: pd.DataFrame) -> pd.DataFrame:
    """Construye tabla resumen diaria con estado y tendencia."""
    rows = []
    sorted_days = sorted(df_cpu["Day"].unique())

    for i, day in enumerate(sorted_days):
        cpu_row = df_cpu[df_cpu["Day"] == day]
        prev_cpu = df_cpu[df_cpu["Day"] == sorted_days[i - 1]] if i > 0 else pd.DataFrame()

        cpu_val = cpu_row["AvgCPU"].values[0] if not cpu_row.empty else None
        mem_val = cpu_row["AvgMem"].values[0] if not cpu_row.empty else None
        prev_cpu_val = prev_cpu["AvgCPU"].values[0] if not prev_cpu.empty else None
        prev_mem_val = prev_cpu["AvgMem"].values[0] if not prev_cpu.empty else None

        # Calcular máximo uso de disco fijo para ese día
        fixed_ids = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]["VolumeID"].tolist()
        day_disk = df_disk[(df_disk["Day"] == day) & (df_disk["VolumeID"].isin(fixed_ids))]
        max_disk = day_disk["AvgDiskUsed"].max() if not day_disk.empty else None
        worst_vol_id = day_disk.loc[day_disk["AvgDiskUsed"].idxmax(), "VolumeID"] if not day_disk.empty else None
        prev_day_disk = df_disk[(df_disk["Day"] == (sorted_days[i-1] if i > 0 else day)) &
                                 (df_disk["VolumeID"] == worst_vol_id)] if worst_vol_id else pd.DataFrame()
        prev_disk = prev_day_disk["AvgDiskUsed"].values[0] if not prev_day_disk.empty and i > 0 else None

        worst_vol_caption = ""
        if worst_vol_id is not None:
            v = df_volumes[df_volumes["VolumeID"] == worst_vol_id]
            worst_vol_caption = v["Caption"].values[0].split("\\")[0] if not v.empty else ""

        rows.append({
            "Fecha": str(day),
            "CPU Prom (%)": f"{cpu_val:.1f}" if cpu_val is not None else "N/A",
            "Estado CPU": get_status_badge(cpu_val, "cpu") if cpu_val else "—",
            "Tendencia CPU": get_trend(cpu_val, prev_cpu_val) if cpu_val and prev_cpu_val else "➖",
            "Mem Prom (%)": f"{mem_val:.1f}" if mem_val is not None else "N/A",
            "Estado Mem": get_status_badge(mem_val, "memory") if mem_val else "—",
            "Tendencia Mem": get_trend(mem_val, prev_mem_val) if mem_val and prev_mem_val else "➖",
            "Disco Máx (%)": f"{max_disk:.1f}" if max_disk is not None else "N/A",
            "Volumen": worst_vol_caption,
            "Estado Disco": get_status_badge(max_disk, "disk") if max_disk else "—",
            "Tendencia Disco": get_trend(max_disk, prev_disk) if max_disk and prev_disk else "➖",
        })

    return pd.DataFrame(rows)


def build_disk_detail_table(df_disk: pd.DataFrame, df_volumes: pd.DataFrame) -> pd.DataFrame:
    """Tabla detallada de uso de disco por volumen y día."""
    rows = []
    fixed_disks = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    for _, vol in fixed_disks.iterrows():
        vol_data = df_disk[df_disk["VolumeID"] == vol["VolumeID"]].sort_values("Day")
        for _, r in vol_data.iterrows():
            estado, _ = analyze_metric(r["AvgDiskUsed"], "disk")
            rows.append({
                "Volumen": vol["Caption"].split("\\")[0],
                "Fecha": str(r["Day"]),
                "Uso Promedio (%)": f"{r['AvgDiskUsed']:.1f}",
                "Estado": estado,
                "Recomendación": _get_recommendation("disk", r["AvgDiskUsed"]),
            })
    return pd.DataFrame(rows)


def _get_recommendation(metric: str, value: float) -> str:
    """Retorna recomendación textual según métrica y valor."""
    if metric == "disk":
        if value >= 90:
            return "🔴 Liberar espacio urgentemente / Expandir volumen"
        elif value >= 80:
            return "🟡 Revisar y limpiar archivos temporales/logs"
        else:
            return "🟢 Sin acción requerida"
    elif metric == "cpu":
        if value >= 90:
            return "🔴 Revisar procesos / Escalar recursos"
        elif value >= 70:
            return "🟡 Monitorear — posible saturación"
        else:
            return "🟢 Sin acción requerida"
    elif metric == "memory":
        if value >= 95:
            return "🔴 Ampliar memoria RAM urgentemente"
        elif value >= 85:
            return "🟡 Revisar aplicaciones que consumen más memoria"
        else:
            return "🟢 Sin acción requerida"
    return ""


def build_analysis_table(df_cpu: pd.DataFrame, df_disk: pd.DataFrame,
                          df_volumes: pd.DataFrame, server: str) -> pd.DataFrame:
    """Tabla final de análisis con recomendaciones consolidadas."""
    rows = []

    # CPU
    if not df_cpu.empty:
        avg_cpu = df_cpu["AvgCPU"].mean()
        max_cpu = df_cpu["AvgCPU"].max()
        estado, _ = analyze_metric(max_cpu, "cpu")
        rows.append({
            "Recurso": "CPU",
            "Servidor": server,
            "Promedio (%)": f"{avg_cpu:.1f}",
            "Máximo (%)": f"{max_cpu:.1f}",
            "Estado": estado,
            "Recomendación": _get_recommendation("cpu", max_cpu),
        })

    # Memoria
    if not df_cpu.empty:
        avg_mem = df_cpu["AvgMem"].mean()
        max_mem = df_cpu["AvgMem"].max()
        estado, _ = analyze_metric(max_mem, "memory")
        rows.append({
            "Recurso": "Memoria RAM",
            "Servidor": server,
            "Promedio (%)": f"{avg_mem:.1f}",
            "Máximo (%)": f"{max_mem:.1f}",
            "Estado": estado,
            "Recomendación": _get_recommendation("memory", max_mem),
        })

    # Discos
    fixed_disks = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    for _, vol in fixed_disks.iterrows():
        vol_data = df_disk[df_disk["VolumeID"] == vol["VolumeID"]]
        if vol_data.empty:
            continue
        avg_d = vol_data["AvgDiskUsed"].mean()
        max_d = vol_data["AvgDiskUsed"].max()
        estado, _ = analyze_metric(max_d, "disk")
        rows.append({
            "Recurso": f"Disco {vol['Caption'].split(chr(92))[0]}",
            "Servidor": server,
            "Promedio (%)": f"{avg_d:.1f}",
            "Máximo (%)": f"{max_d:.1f}",
            "Estado": estado,
            "Recomendación": _get_recommendation("disk", max_d),
        })

    return pd.DataFrame(rows)


# ─────────────────────────────────────────────
# ESTILOS PARA DATAFRAMES
# ─────────────────────────────────────────────
def color_status(val: str) -> str:
    if "CRÍTICO" in val or "🔴" in val:
        return "background-color: #5c1010; color: white; font-weight: bold"
    elif "ADVERTENCIA" in val or "🟡" in val:
        return "background-color: #5c4a00; color: white; font-weight: bold"
    elif "NORMAL" in val or "🟢" in val:
        return "background-color: #0e4a1e; color: white"
    return ""


# ─────────────────────────────────────────────
# EXPORTAR A EXCEL
# ─────────────────────────────────────────────
def export_to_excel(df_summary: pd.DataFrame, df_disk_detail: pd.DataFrame,
                    df_analysis: pd.DataFrame, server: str,
                    start_date: str, end_date: str) -> bytes:
    """Genera reporte Excel con múltiples hojas."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_summary.to_excel(writer, sheet_name="Resumen Diario", index=False)
        df_disk_detail.to_excel(writer, sheet_name="Detalle Discos", index=False)
        df_analysis.to_excel(writer, sheet_name="Análisis y Recomendaciones", index=False)
        # Hoja de meta-datos
        meta = pd.DataFrame({
            "Parámetro": ["Servidor", "Fecha Inicio", "Fecha Fin", "Generado"],
            "Valor": [server, start_date, end_date, datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        })
        meta.to_excel(writer, sheet_name="Información", index=False)
    return output.getvalue()


# ─────────────────────────────────────────────
# FUNCIÓN PRINCIPAL DE LA SECCIÓN
# ─────────────────────────────────────────────
def render_monitor_section():
    st.markdown("""
    <style>
    .metric-card {
        background: linear-gradient(135deg, #1e2a3a 0%, #16213e 100%);
        border-radius: 12px;
        padding: 16px;
        margin: 4px;
        border: 1px solid #2a4a7f;
        text-align: center;
    }
    .metric-value { font-size: 2rem; font-weight: bold; }
    .metric-label { font-size: 0.8rem; color: #aaa; }
    .section-divider { border-top: 1px solid #2a4a7f; margin: 20px 0; }
    </style>
    """, unsafe_allow_html=True)

    st.title("📡 Monitor de Servidores — SolarWinds")
    st.markdown("*Consulta histórica de CPU, Memoria y Disco con análisis automático*")

    # ── Configuración ──
    with st.container(border=True):
        st.subheader("⚙️ Configuración de Consulta")
        col1, col2, col3 = st.columns([2, 1.5, 1.5])
        with col1:
            server_name = st.text_input(
                "🖥️ Nombre del Servidor",
                value="ANTAPPCSILA01",
                placeholder="Ejemplo: ANTAPPCSILA01",
                help="Ingresa el nombre exacto del servidor en SolarWinds (ej: ANTAPPCSILA01)",
            )
        with col2:
            start_date = st.date_input(
                "📅 Fecha Inicio",
                value=date.today() - timedelta(days=7),
                max_value=date.today(),
            )
        with col3:
            end_date = st.date_input(
                "📅 Fecha Fin",
                value=date.today(),
                max_value=date.today(),
            )

    if start_date > end_date:
        st.warning("⚠️ La fecha de inicio no puede ser mayor a la fecha fin.")
        return

    # ── Botón Generar ──
    generate = st.button("🔍 Generar Reporte", type="primary", use_container_width=True)
    if not generate:
        st.info("👆 Ingresa los parámetros y haz clic en **Generar Reporte** para consultar SolarWinds.")
        return

    # ── Proceso ──
    start_str = f"{start_date} 00:00:00"
    end_str = f"{end_date} 23:59:59"

    with st.spinner(f"🔎 Consultando SolarWinds para **{server_name}**..."):
        node = get_node(server_name)

    if not node:
        st.error(f"❌ No se encontró el servidor **{server_name}** en SolarWinds. Verifica el nombre.")
        return

    node_id = node["NodeID"]
    status_map = {1: "🟢 Activo", 2: "🔴 Caído", 9: "🟡 Sin respuesta"}
    node_status = status_map.get(node.get("Status", 0), f"Código {node.get('Status')}")

    # Información del nodo
    with st.container(border=True):
        st.subheader(f"ℹ️ Información del Servidor: {node['Caption']}")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Servidor", node["Caption"])
        c2.metric("IP Address", node.get("IPAddress", "—"))
        c3.metric("Estado", node_status)
        c4.metric("Período", f"{start_date} → {end_date}")

    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)

    # Cargar datos
    with st.spinner("📊 Cargando datos históricos..."):
        df_cpu = get_cpu_mem_history(node_id, start_str, end_str)
        df_volumes = get_volumes(node_id)
        df_disk = get_disk_history(node_id, start_str, end_str)

    if df_cpu.empty:
        st.warning("⚠️ No se encontraron datos de CPU/Memoria para el período seleccionado.")
        return

    # ── Métricas de Resumen ──
    with st.container(border=True):
        st.subheader("📈 Métricas del Período")
        col1, col2, col3, col4 = st.columns(4)
        avg_cpu = df_cpu["AvgCPU"].mean()
        max_cpu = df_cpu["AvgCPU"].max()
        avg_mem = df_cpu["AvgMem"].mean()
        max_mem = df_cpu["AvgMem"].max()

        col1.metric("CPU Promedio", f"{avg_cpu:.1f}%", help="Promedio del período")
        col2.metric("CPU Máximo", f"{max_cpu:.1f}%", help="Pico del período")
        col3.metric("Memoria Promedio", f"{avg_mem:.1f}%")
        col4.metric("Memoria Máxima", f"{max_mem:.1f}%")

        if not df_disk.empty:
            fixed_vol_ids = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]["VolumeID"].tolist()
            disk_fixed = df_disk[df_disk["VolumeID"].isin(fixed_vol_ids)]
            if not disk_fixed.empty:
                max_disk_overall = disk_fixed["AvgDiskUsed"].max()
                avg_disk_overall = disk_fixed["AvgDiskUsed"].mean()
                col5, col6, _, _ = st.columns(4)
                col5.metric("Disco Promedio (máx vol)", f"{avg_disk_overall:.1f}%")
                col6.metric("Disco Máximo", f"{max_disk_overall:.1f}%")

    # ── Gráficos ──
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    tab1, tab2, tab3 = st.tabs(["📊 CPU & Memoria", "💾 Disco", "📋 Tablas de Reporte"])

    with tab1:
        fig_cpu = chart_cpu_mem(df_cpu, server_name)
        st.plotly_chart(fig_cpu, use_container_width=True)

        st.subheader("📋 Tabla CPU y Memoria por Día")
        df_cpu_display = df_cpu.copy()
        df_cpu_display["Estado CPU"] = df_cpu["AvgCPU"].apply(lambda v: get_status_badge(v, "cpu"))
        df_cpu_display["Estado Mem"] = df_cpu["AvgMem"].apply(lambda v: get_status_badge(v, "memory"))
        df_cpu_display["Fecha"] = df_cpu_display["Day"].astype(str)
        st.dataframe(
            df_cpu_display[["Fecha", "AvgCPU", "Estado CPU", "AvgMem", "Estado Mem"]].rename(columns={
                "AvgCPU": "CPU Prom (%)", "AvgMem": "Mem Prom (%)"
            }),
            use_container_width=True,
            hide_index=True,
        )

    with tab2:
        if df_disk.empty or df_volumes.empty:
            st.info("No hay datos de disco disponibles.")
        else:
            fig_disk = chart_disk(df_disk, df_volumes, server_name)
            st.plotly_chart(fig_disk, use_container_width=True)

            st.subheader("💾 Detalle de Uso de Disco por Volumen")
            df_disk_detail = build_disk_detail_table(df_disk, df_volumes)
            st.dataframe(
                df_disk_detail.style.applymap(color_status, subset=["Estado"]),
                use_container_width=True,
                hide_index=True,
            )

    with tab3:
        st.subheader("📊 Resumen Diario (CPU, Memoria, Disco)")
        df_summary = build_summary_table(df_cpu, df_disk, df_volumes)
        st.dataframe(
            df_summary.style.applymap(color_status, subset=["Estado CPU", "Estado Mem", "Estado Disco"]),
            use_container_width=True,
            hide_index=True,
        )

        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("🔍 Análisis y Recomendaciones")
        st.markdown(f"""
        > **Umbrales configurados:**
        > - 🟡 CPU: Advertencia >{THRESHOLDS['cpu']['warning']}% · Crítico >{THRESHOLDS['cpu']['critical']}%
        > - 🟡 Memoria: Advertencia >{THRESHOLDS['memory']['warning']}% · Crítico >{THRESHOLDS['memory']['critical']}%
        > - 🟡 Disco: Advertencia >{THRESHOLDS['disk']['warning']}% · Crítico >{THRESHOLDS['disk']['critical']}%
        """)
        df_analysis = build_analysis_table(df_cpu, df_disk, df_volumes, server_name)
        st.dataframe(
            df_analysis.style.applymap(color_status, subset=["Estado"]),
            use_container_width=True,
            hide_index=True,
        )

        # Exportar
        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("⬇️ Exportar Reporte")

        col_word, col_excel = st.columns(2)

        # ── Botón Word ──
        with col_word:
            if generar_reporte_word is not None:
                with st.spinner("📄 Generando reporte Word..."):
                    try:
                        word_bytes = generar_reporte_word(
                            node=node,
                            df_cpu=df_cpu,
                            df_disk=df_disk if not df_disk.empty else pd.DataFrame(),
                            df_volumes=df_volumes if not df_volumes.empty else pd.DataFrame(),
                            start_date=start_date,
                            end_date=end_date,
                        )
                        st.download_button(
                            label="📄 Descargar Reporte Word (.docx)",
                            data=word_bytes,
                            file_name=f"Monitor_{server_name}_{start_date}_{end_date}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            type="primary",
                        )
                    except Exception as e:
                        st.error(f"Error al generar Word: {e}")
            else:
                st.warning("Módulo de reporte Word no disponible.")

        # ── Botón Excel ──
        with col_excel:
            excel_bytes = export_to_excel(
                df_summary, df_disk_detail if not df_disk.empty else pd.DataFrame(),
                df_analysis, server_name, str(start_date), str(end_date)
            )
            st.download_button(
                label="📊 Descargar Reporte Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"Monitor_{server_name}_{start_date}_{end_date}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )


# ─────────────────────────────────────────────
# PUNTO DE ENTRADA STANDALONE
# ─────────────────────────────────────────────
if __name__ == "__main__":
    st.set_page_config(
        page_title="Monitor SolarWinds",
        page_icon="📡",
        layout="wide",
    )
    render_monitor_section()
