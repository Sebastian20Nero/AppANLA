"""
generar_reporte_monitor.py
Genera un reporte Word profesional con los datos de monitoreo de SolarWinds.
Incluye portada, resumen ejecutivo, gráficos incrustados, tablas de métricas
y sección de análisis con recomendaciones.
"""

import os
import io
import tempfile
from datetime import datetime, date
import pandas as pd

from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import plotly.graph_objects as go
import plotly.express as px
import plotly.io as pio


# ─────────────────────────────────────────────
# PALETA DE COLORES ANLA
# ─────────────────────────────────────────────
COLOR_VERDE = RGBColor(0x00, 0x52, 0x2D)     # Verde institucional ANLA
COLOR_VERDE_CLARO = RGBColor(0x00, 0x8A, 0x4B)
COLOR_AZUL = RGBColor(0x00, 0x3A, 0x63)
COLOR_GRIS = RGBColor(0x60, 0x60, 0x60)
COLOR_GRIS_CLARO = RGBColor(0xF2, 0xF2, 0xF2)
COLOR_BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_ROJO = RGBColor(0xC0, 0x00, 0x00)
COLOR_AMARILLO_BG = RGBColor(0xFF, 0xFF, 0x00)
COLOR_NARANJA = RGBColor(0xFF, 0x6B, 0x00)

THRESHOLDS = {
    "cpu": {"warning": 70, "critical": 90},
    "memory": {"warning": 85, "critical": 95},
    "disk": {"warning": 80, "critical": 90},
}


# ─────────────────────────────────────────────
# HELPERS DE FORMATO DOCX
# ─────────────────────────────────────────────
def _shade_cell(cell, hex_color: str):
    """Aplica color de fondo a una celda."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color.replace("#", ""))
    tcPr.append(shd)


def _set_cell_border(cell, color="000000", sz=6):
    """Aplica bordes a una celda."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def _add_run(para, text: str, bold=False, italic=False,
             size_pt=10, color: RGBColor = None, font="Calibri"):
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = font
    run.font.size = Pt(size_pt)
    if color:
        run.font.color.rgb = color
    return run


def _para(doc, text="", bold=False, italic=False, size_pt=10, align=WD_ALIGN_PARAGRAPH.LEFT,
          color: RGBColor = None, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        _add_run(p, text, bold=bold, italic=italic, size_pt=size_pt, color=color)
    return p


def _heading(doc, text: str, level=1):
    """Encabezado con estilo ANLA."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    if level == 1:
        _add_run(p, text, bold=True, size_pt=14, color=COLOR_VERDE, font="Calibri")
        # Línea horizontal debajo
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        btm = OxmlElement("w:bottom")
        btm.set(qn("w:val"), "single")
        btm.set(qn("w:sz"), "6")
        btm.set(qn("w:color"), "00522D")
        pBdr.append(btm)
        pPr.append(pBdr)
    elif level == 2:
        _add_run(p, text, bold=True, size_pt=12, color=COLOR_AZUL, font="Calibri")
    else:
        _add_run(p, text, bold=True, size_pt=10.5, color=COLOR_GRIS, font="Calibri")
    return p


# ─────────────────────────────────────────────
# ANÁLISIS DE VALOR
# ─────────────────────────────────────────────
def _status(value: float, metric: str) -> tuple[str, str, RGBColor]:
    """Retorna (texto, hex_bg, color_texto) según el umbral."""
    t = THRESHOLDS.get(metric, {})
    if value >= t.get("critical", 101):
        return "CRÍTICO", "C00000", COLOR_BLANCO
    elif value >= t.get("warning", 101):
        return "ADVERTENCIA", "FF6B00", COLOR_BLANCO
    else:
        return "NORMAL", "00522D", COLOR_BLANCO


def _recommendation(metric: str, value: float) -> str:
    if metric == "disk":
        if value >= 90:
            return "Liberar espacio urgentemente / Expandir volumen de disco."
        elif value >= 80:
            return "Revisar y eliminar archivos temporales, logs y backups obsoletos."
        return "Sin acción requerida. Mantener monitoreo de rutina."
    elif metric == "cpu":
        if value >= 90:
            return "Revisar procesos activos / Considerar escalar recursos de cómputo."
        elif value >= 70:
            return "Monitorear tendencia. Posible saturación en horas pico."
        return "Sin acción requerida. Consumo dentro de parámetros aceptables."
    elif metric == "memory":
        if value >= 95:
            return "Ampliar memoria RAM urgentemente. Riesgo de degradación del servicio."
        elif value >= 85:
            return "Revisar aplicaciones que consumen más memoria. Evaluar ampliación."
        return "Sin acción requerida. Consumo dentro de parámetros aceptables."
    return ""


# ─────────────────────────────────────────────
# GENERACIÓN DE GRÁFICOS (imagen PNG en memoria)
# ─────────────────────────────────────────────
def _chart_cpu_mem_png(df: pd.DataFrame, server: str) -> bytes:
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df["Day"].astype(str), y=df["AvgCPU"],
        name="CPU (%)", line=dict(color="#1f77b4", width=2),
        mode="lines+markers", marker=dict(size=6),
    ))
    fig.add_trace(go.Scatter(
        x=df["Day"].astype(str), y=df["AvgMem"],
        name="Memoria (%)", line=dict(color="#ff7f0e", width=2),
        mode="lines+markers", marker=dict(size=6),
    ))
    fig.add_hline(y=THRESHOLDS["cpu"]["warning"], line_dash="dot",
                  line_color="gold", annotation_text="Adv. CPU 70%", annotation_font_size=9)
    fig.add_hline(y=THRESHOLDS["cpu"]["critical"], line_dash="dot",
                  line_color="red", annotation_text="Crít. CPU 90%", annotation_font_size=9)
    fig.update_layout(
        title=f"CPU y Memoria — {server}",
        xaxis_title="Fecha",
        yaxis_title="Porcentaje (%)",
        yaxis=dict(range=[0, 105]),
        template="plotly_white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=350, width=700,
        margin=dict(l=40, r=20, t=60, b=40),
    )
    return pio.to_image(fig, format="png", scale=2)


def _chart_disk_png(df_disk: pd.DataFrame, df_volumes: pd.DataFrame, server: str) -> bytes:
    fig = go.Figure()
    fixed = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    colors = px.colors.qualitative.Plotly
    for i, (_, vol) in enumerate(fixed.iterrows()):
        vd = df_disk[df_disk["VolumeID"] == vol["VolumeID"]]
        if vd.empty:
            continue
        label = vol["Caption"].split("\\")[0]
        fig.add_trace(go.Scatter(
            x=vd["Day"].astype(str), y=vd["AvgDiskUsed"],
            name=label, line=dict(color=colors[i % len(colors)], width=2),
            mode="lines+markers", marker=dict(size=6),
        ))
    fig.add_hline(y=80, line_dash="dot", line_color="orange",
                  annotation_text="Adv. 80%", annotation_font_size=9)
    fig.add_hline(y=90, line_dash="dot", line_color="red",
                  annotation_text="Crít. 90%", annotation_font_size=9)
    fig.update_layout(
        title=f"Uso de Disco — {server}",
        xaxis_title="Fecha",
        yaxis_title="Porcentaje Usado (%)",
        yaxis=dict(range=[0, 105]),
        template="plotly_white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=350, width=700,
        margin=dict(l=40, r=20, t=60, b=40),
    )
    return pio.to_image(fig, format="png", scale=2)


def _chart_bar_summary_png(df: pd.DataFrame, server: str) -> bytes:
    """Gráfico de barras de promedios CPU/Mem por día."""
    days = df["Day"].astype(str).tolist()
    fig = go.Figure()
    fig.add_trace(go.Bar(name="CPU Prom (%)", x=days, y=df["AvgCPU"],
                         marker_color="#1f77b4", opacity=0.85))
    fig.add_trace(go.Bar(name="Memoria Prom (%)", x=days, y=df["AvgMem"],
                         marker_color="#ff7f0e", opacity=0.85))
    fig.update_layout(
        title=f"Comparativo Diario — {server}",
        xaxis_title="Fecha",
        yaxis_title="Porcentaje (%)",
        yaxis=dict(range=[0, 105]),
        barmode="group",
        template="plotly_white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=320, width=700,
        margin=dict(l=40, r=20, t=60, b=40),
    )
    return pio.to_image(fig, format="png", scale=2)


def _insert_image(doc, png_bytes: bytes, width_in=6.0):
    """Inserta una imagen PNG (bytes) centrada en el documento."""
    buf = io.BytesIO(png_bytes)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(buf, width=Inches(width_in))


# ─────────────────────────────────────────────
# TABLA PORTADA / INFO NODO
# ─────────────────────────────────────────────
def _add_info_table(doc, node: dict, start_date, end_date):
    """Tabla de información general del servidor."""
    t = doc.add_table(rows=2, cols=4)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"

    headers = ["Servidor", "IP Address", "Estado", "Período Analizado"]
    values = [
        node.get("Caption", "—"),
        node.get("IPAddress", "—"),
        "Activo" if node.get("Status") == 1 else "Inactivo",
        f"{start_date} al {end_date}",
    ]

    for i, (h, v) in enumerate(zip(headers, values)):
        hcell = t.rows[0].cells[i]
        vcell = t.rows[1].cells[i]
        _shade_cell(hcell, "00522D")
        _set_cell_border(hcell)
        _set_cell_border(vcell)
        hcell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        vcell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(hcell.paragraphs[0], h, bold=True, size_pt=9, color=COLOR_BLANCO)
        _add_run(vcell.paragraphs[0], v, bold=False, size_pt=9)

    doc.add_paragraph()


# ─────────────────────────────────────────────
# TABLA MÉTRICAS DIARIAS CPU/MEM
# ─────────────────────────────────────────────
def _add_cpu_mem_table(doc, df: pd.DataFrame):
    """Tabla diaria de CPU y Memoria con colores de estado."""
    headers = ["Fecha", "CPU Promedio (%)", "Estado CPU", "Mem Promedio (%)", "Estado Mem",
               "Tendencia CPU", "Tendencia Mem"]
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"

    # Encabezado
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        _shade_cell(c, "003A63")
        _set_cell_border(c, "FFFFFF")
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(c.paragraphs[0], h, bold=True, size_pt=8, color=COLOR_BLANCO)

    sorted_df = df.sort_values("Day")
    prev_cpu, prev_mem = None, None

    for _, row in sorted_df.iterrows():
        tr = t.add_row()

        def _trend(cur, prev):
            if prev is None:
                return "—"
            d = cur - prev
            if d > 2:
                return f"↑ +{d:.1f}%"
            elif d < -2:
                return f"↓ {d:.1f}%"
            return f"→ {d:+.1f}%"

        cpu = float(row["AvgCPU"])
        mem = float(row["AvgMem"])
        cpu_lbl, cpu_bg, _ = _status(cpu, "cpu")
        mem_lbl, mem_bg, _ = _status(mem, "memory")

        vals = [
            str(row["Day"]),
            f"{cpu:.1f}%",
            cpu_lbl,
            f"{mem:.1f}%",
            mem_lbl,
            _trend(cpu, prev_cpu),
            _trend(mem, prev_mem),
        ]
        bgs = [None, None, cpu_bg, None, mem_bg, None, None]

        for i, (v, bg) in enumerate(zip(vals, bgs)):
            c = tr.cells[i]
            _set_cell_border(c, "CCCCCC", 4)
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if bg:
                _shade_cell(c, bg)
                _add_run(c.paragraphs[0], v, bold=True, size_pt=8, color=COLOR_BLANCO)
            else:
                _add_run(c.paragraphs[0], v, size_pt=8)

        prev_cpu, prev_mem = cpu, mem

    doc.add_paragraph()


# ─────────────────────────────────────────────
# TABLA DETALLE DISCO
# ─────────────────────────────────────────────
def _add_disk_table(doc, df_disk: pd.DataFrame, df_volumes: pd.DataFrame):
    """Tabla de uso de disco por volumen y día."""
    headers = ["Volumen", "Tipo", "Fecha", "Uso Prom (%)", "Estado", "Recomendación"]
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"

    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        _shade_cell(c, "003A63")
        _set_cell_border(c, "FFFFFF")
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(c.paragraphs[0], h, bold=True, size_pt=8, color=COLOR_BLANCO)

    fixed = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    for _, vol in fixed.iterrows():
        vd = df_disk[df_disk["VolumeID"] == vol["VolumeID"]].sort_values("Day")
        label = vol["Caption"].split("\\")[0]
        for _, r in vd.iterrows():
            used = float(r["AvgDiskUsed"])
            lbl, bg, _ = _status(used, "disk")
            rec = _recommendation("disk", used)
            tr = t.add_row()
            row_vals = [label, vol["VolumeType"], str(r["Day"]), f"{used:.1f}%", lbl, rec]
            row_bgs = [None, None, None, None, bg, None]
            for i, (v, rbg) in enumerate(zip(row_vals, row_bgs)):
                c = tr.cells[i]
                _set_cell_border(c, "CCCCCC", 4)
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i < 5 else WD_ALIGN_PARAGRAPH.LEFT
                if rbg:
                    _shade_cell(c, rbg)
                    _add_run(c.paragraphs[0], v, bold=True, size_pt=8, color=COLOR_BLANCO)
                else:
                    _add_run(c.paragraphs[0], v, size_pt=8)

    doc.add_paragraph()


# ─────────────────────────────────────────────
# TABLA ANÁLISIS CONSOLIDADO
# ─────────────────────────────────────────────
def _add_analysis_table(doc, df_cpu: pd.DataFrame, df_disk: pd.DataFrame,
                         df_volumes: pd.DataFrame, server: str):
    """Tabla consolidada de análisis con recomendaciones."""
    headers = ["Recurso", "Promedio (%)", "Máximo (%)", "Estado", "Recomendación"]
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"

    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        _shade_cell(c, "003A63")
        _set_cell_border(c, "FFFFFF")
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(c.paragraphs[0], h, bold=True, size_pt=9, color=COLOR_BLANCO)

    rows_data = []
    if not df_cpu.empty:
        rows_data.append(("CPU", df_cpu["AvgCPU"].mean(), df_cpu["AvgCPU"].max(), "cpu"))
        rows_data.append(("Memoria RAM", df_cpu["AvgMem"].mean(), df_cpu["AvgMem"].max(), "memory"))

    fixed = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]
    for _, vol in fixed.iterrows():
        vd = df_disk[df_disk["VolumeID"] == vol["VolumeID"]]
        if vd.empty:
            continue
        label = f"Disco {vol['Caption'].split(chr(92))[0]}"
        rows_data.append((label, vd["AvgDiskUsed"].mean(), vd["AvgDiskUsed"].max(), "disk"))

    for (recurso, prom, maximo, metric) in rows_data:
        lbl, bg, _ = _status(maximo, metric)
        rec = _recommendation(metric, maximo)
        tr = t.add_row()
        row_vals = [recurso, f"{prom:.1f}%", f"{maximo:.1f}%", lbl, rec]
        row_bgs = [None, None, None, bg, None]
        for i, (v, rbg) in enumerate(zip(row_vals, row_bgs)):
            c = tr.cells[i]
            _set_cell_border(c, "CCCCCC", 4)
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i < 4 else WD_ALIGN_PARAGRAPH.LEFT
            if rbg:
                _shade_cell(c, rbg)
                _add_run(c.paragraphs[0], v, bold=True, size_pt=9, color=COLOR_BLANCO)
            else:
                _add_run(c.paragraphs[0], v, size_pt=9)

    doc.add_paragraph()


# ─────────────────────────────────────────────
# FUNCIÓN PRINCIPAL
# ─────────────────────────────────────────────
def generar_reporte_word(
    node: dict,
    df_cpu: pd.DataFrame,
    df_disk: pd.DataFrame,
    df_volumes: pd.DataFrame,
    start_date,
    end_date,
    output_dir: str = None,
) -> bytes:
    """
    Genera el reporte Word como bytes (para descarga en Streamlit).
    Opcionalmente guarda en output_dir si se proporciona.
    """
    doc = Document()

    # ── Configurar márgenes ──
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    server = node.get("Caption", "SERVIDOR")
    fecha_gen = datetime.now().strftime("%d/%m/%Y %H:%M")

    # ── PORTADA ──
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    _add_run(p, "AUTORIDAD NACIONAL DE LICENCIAS AMBIENTALES", bold=True, size_pt=14,
             color=COLOR_VERDE)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p2, "ANLA", bold=True, size_pt=13, color=COLOR_VERDE_CLARO)

    doc.add_paragraph()

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p3, "REPORTE DE MONITOREO DE INFRAESTRUCTURA", bold=True, size_pt=16,
             color=COLOR_AZUL)

    doc.add_paragraph()

    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p4, f"Servidor: {server}", bold=True, size_pt=13)

    p5 = doc.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p5, f"Período: {start_date} al {end_date}", size_pt=11, color=COLOR_GRIS)

    p6 = doc.add_paragraph()
    p6.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p6, f"Generado: {fecha_gen}", italic=True, size_pt=9, color=COLOR_GRIS)

    doc.add_paragraph()

    # Tabla de info del nodo
    _add_info_table(doc, node, start_date, end_date)

    # ── PÁGINA 2: RESUMEN EJECUTIVO ──
    doc.add_page_break()
    _heading(doc, "1. Resumen Ejecutivo", level=1)
    _para(doc, space_after=4)

    if not df_cpu.empty:
        avg_cpu = df_cpu["AvgCPU"].mean()
        max_cpu = df_cpu["AvgCPU"].max()
        avg_mem = df_cpu["AvgMem"].mean()
        max_mem = df_cpu["AvgMem"].max()
        dias = (pd.to_datetime(str(end_date)) - pd.to_datetime(str(start_date))).days + 1

        resumen = (
            f"El presente reporte corresponde al análisis de {dias} día(s) de funcionamiento "
            f"del servidor {server} entre el {start_date} y el {end_date}. "
            f"Durante este período, el consumo promedio de CPU fue de {avg_cpu:.1f}% "
            f"(pico: {max_cpu:.1f}%) y el consumo de memoria RAM alcanzó un promedio de "
            f"{avg_mem:.1f}% (pico: {max_mem:.1f}%)."
        )
        _para(doc, resumen, size_pt=10)

        # Nivel de atención requerido
        fixed_ids = df_volumes[df_volumes["VolumeType"] == "Fixed Disk"]["VolumeID"].tolist()
        disk_data = df_disk[df_disk["VolumeID"].isin(fixed_ids)]
        max_disk = disk_data["AvgDiskUsed"].max() if not disk_data.empty else 0

        atenciones = []
        cpu_lbl, _, _ = _status(max_cpu, "cpu")
        mem_lbl, _, _ = _status(max_mem, "memory")
        dsk_lbl, _, _ = _status(max_disk, "disk")

        atenciones.append(f"• CPU: {cpu_lbl} (máximo {max_cpu:.1f}%)")
        atenciones.append(f"• Memoria: {mem_lbl} (máximo {max_mem:.1f}%)")
        atenciones.append(f"• Disco: {dsk_lbl} (máximo {max_disk:.1f}%)")

        doc.add_paragraph()
        _heading(doc, "Estado General del Servidor", level=2)
        for a in atenciones:
            _para(doc, a, size_pt=10, space_after=2)

    # ── SECCIÓN 2: CPU Y MEMORIA ──
    doc.add_page_break()
    _heading(doc, "2. Análisis de CPU y Memoria", level=1)

    _heading(doc, "2.1 Gráfico Histórico — Líneas de Tendencia", level=2)
    if not df_cpu.empty:
        try:
            png = _chart_cpu_mem_png(df_cpu, server)
            _insert_image(doc, png, width_in=6.0)
        except Exception as e:
            _para(doc, f"[No se pudo generar gráfico: {e}]", italic=True, color=COLOR_GRIS)

    doc.add_paragraph()
    _heading(doc, "2.2 Comparativo Diario — Barras", level=2)
    if not df_cpu.empty:
        try:
            png2 = _chart_bar_summary_png(df_cpu, server)
            _insert_image(doc, png2, width_in=6.0)
        except Exception as e:
            _para(doc, f"[No se pudo generar gráfico: {e}]", italic=True, color=COLOR_GRIS)

    doc.add_paragraph()
    _heading(doc, "2.3 Tabla Detallada por Día", level=2)
    if not df_cpu.empty:
        _add_cpu_mem_table(doc, df_cpu)

    _para(doc,
          "Umbrales de referencia — CPU: Advertencia >70%, Crítico >90% | "
          "Memoria: Advertencia >85%, Crítico >95%.",
          italic=True, size_pt=8, color=COLOR_GRIS)

    # ── SECCIÓN 3: DISCO ──
    doc.add_page_break()
    _heading(doc, "3. Análisis de Almacenamiento (Disco)", level=1)

    _heading(doc, "3.1 Gráfico Histórico por Volumen", level=2)
    if not df_disk.empty and not df_volumes.empty:
        try:
            png3 = _chart_disk_png(df_disk, df_volumes, server)
            _insert_image(doc, png3, width_in=6.0)
        except Exception as e:
            _para(doc, f"[No se pudo generar gráfico: {e}]", italic=True, color=COLOR_GRIS)

    # Lista de volúmenes
    doc.add_paragraph()
    _heading(doc, "3.2 Inventario de Volúmenes del Servidor", level=2)
    if not df_volumes.empty:
        vt = doc.add_table(rows=1, cols=3)
        vt.style = "Table Grid"
        for i, h in enumerate(["Volumen", "Tipo", "ID"]):
            c = vt.rows[0].cells[i]
            _shade_cell(c, "003A63")
            _set_cell_border(c, "FFFFFF")
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            _add_run(c.paragraphs[0], h, bold=True, size_pt=9, color=COLOR_BLANCO)
        for _, vol in df_volumes.iterrows():
            tr = vt.add_row()
            for i, v in enumerate([vol["Caption"].split("\\")[0], vol["VolumeType"], str(vol["VolumeID"])]):
                c = tr.cells[i]
                _set_cell_border(c, "CCCCCC", 4)
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                _add_run(c.paragraphs[0], v, size_pt=9)
        doc.add_paragraph()

    _heading(doc, "3.3 Tabla de Uso por Volumen y Día", level=2)
    if not df_disk.empty and not df_volumes.empty:
        _add_disk_table(doc, df_disk, df_volumes)

    _para(doc,
          "Umbrales de referencia — Disco: Advertencia >80%, Crítico >90%.",
          italic=True, size_pt=8, color=COLOR_GRIS)

    # ── SECCIÓN 4: ANÁLISIS Y RECOMENDACIONES ──
    doc.add_page_break()
    _heading(doc, "4. Análisis Consolidado y Recomendaciones", level=1)

    _para(doc,
          "La siguiente tabla consolida el estado de cada recurso durante el período analizado, "
          "incluyendo promedios, valores pico y las acciones recomendadas según el nivel de riesgo:",
          size_pt=10)
    doc.add_paragraph()

    _add_analysis_table(doc, df_cpu, df_disk, df_volumes, server)

    # Leyenda de estados
    _heading(doc, "4.1 Leyenda de Estados", level=2)
    leyenda = [
        ("NORMAL", "00522D", "El recurso opera dentro de los parámetros aceptables."),
        ("ADVERTENCIA", "FF6B00", "El recurso supera el umbral de advertencia. Se requiere revisión."),
        ("CRÍTICO", "C00000", "El recurso supera el umbral crítico. Se requiere acción inmediata."),
    ]
    lt = doc.add_table(rows=1, cols=3)
    lt.style = "Table Grid"
    for i, h in enumerate(["Estado", "Indicador", "Descripción"]):
        c = lt.rows[0].cells[i]
        _shade_cell(c, "003A63")
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(c.paragraphs[0], h, bold=True, size_pt=9, color=COLOR_BLANCO)
    for (lbl, bg, desc) in leyenda:
        tr = lt.add_row()
        _set_cell_border(tr.cells[0], "CCCCCC", 4)
        _set_cell_border(tr.cells[1], "CCCCCC", 4)
        _set_cell_border(tr.cells[2], "CCCCCC", 4)
        _add_run(tr.cells[0].paragraphs[0], lbl, bold=True, size_pt=9)
        _shade_cell(tr.cells[1], bg)
        _add_run(tr.cells[1].paragraphs[0], "██████", bold=True, size_pt=9, color=COLOR_BLANCO)
        tr.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(tr.cells[2].paragraphs[0], desc, size_pt=9)
    doc.add_paragraph()

    # ── PIE DE PÁGINA ──
    _heading(doc, "5. Información del Reporte", level=1)
    info_rows = [
        ("Fuente de datos", "SolarWinds Orion Information Service — ANLA"),
        ("Servidor consultado", f"{server} (IP: {node.get('IPAddress', '—')})"),
        ("Sistema operativo", node.get("Vendor", "Windows")),
        ("Período analizado", f"{start_date} al {end_date}"),
        ("Generado por", "Monitor de Infraestructura ANLA"),
        ("Fecha de generación", fecha_gen),
    ]
    it = doc.add_table(rows=len(info_rows), cols=2)
    it.style = "Table Grid"
    for ri, (k, v) in enumerate(info_rows):
        c0, c1 = it.rows[ri].cells[0], it.rows[ri].cells[1]
        _shade_cell(c0, "F2F2F2")
        _set_cell_border(c0, "CCCCCC", 4)
        _set_cell_border(c1, "CCCCCC", 4)
        _add_run(c0.paragraphs[0], k, bold=True, size_pt=9)
        _add_run(c1.paragraphs[0], v, size_pt=9)

    # ── Guardar y retornar bytes ──
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
        fname = f"Monitor_{server}_{start_date}_{end_date}.docx"
        with open(os.path.join(output_dir, fname), "wb") as f:
            f.write(buf.getvalue())
        buf.seek(0)

    return buf.getvalue()
