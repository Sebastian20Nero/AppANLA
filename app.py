import os
import io
import sys

import streamlit as st
import pandas as pd

import db_manager
from config import EVIDENCIAS_DIR, AZURE_USER_EMAIL, AZURE_TIPO_PADRE

# Importar orquestador Azure (manejo seguro si falla)
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "codigo"))
try:
    from orquestador_azure import (
        azure_disponible,
        obtener_pbis_usuario,
        crear_task_bajo_pbi,
        subir_evidencias_a_task,
        buscar_o_crear_work_item,
        actualizar_work_item,
        obtener_proyectos,
        obtener_iteraciones,
        transicionar_a_done,
        obtener_estado_work_item,
    )
except ImportError:
    def azure_disponible(): return False
    def obtener_pbis_usuario(*a, **kw): return []
    def crear_task_bajo_pbi(*a, **kw): return None, None, None
    def subir_evidencias_a_task(*a, **kw): return []
    def buscar_o_crear_work_item(*a, **kw): return None, False
    def actualizar_work_item(*a, **kw): return False
    def obtener_proyectos(): return []
    def obtener_iteraciones(*a, **kw): return []
    def transicionar_a_done(*a, **kw): return False, "No disponible"
    def obtener_estado_work_item(*a, **kw): return None, None

try:
    from generar_word import generar_words_por_mes
except ImportError:
    def generar_words_por_mes(*a, **kw): return []

try:
    from monitor_solarwinds import render_monitor_section
except ImportError:
    def render_monitor_section(): st.info("Módulo de monitoreo no disponible. Verifica monitor_solarwinds.py")

try:
    from sharepoint_uploader import (
        sharepoint_disponible,
        subir_archivos_sharepoint,
        obtener_token_device_flow,
        completar_autenticacion,
    )
except ImportError:
    def sharepoint_disponible(): return False
    def subir_archivos_sharepoint(*a, **kw): return []
    def obtener_token_device_flow(*a, **kw): return None, "No disponible"
    def completar_autenticacion(*a, **kw): return None, "No disponible"


# Configuracion de la pagina
st.set_page_config(page_title="Gestor de Obligaciones ANLA", page_icon="📋", layout="wide")

st.title("📋 Gestor de Obligaciones ANLA")
st.success("🚀 Aplicación cargada correctamente.")

# --- Cargar catalogos ---
try:
    df_apps = db_manager.obtener_datos("SELECT id, nombre, proyecto_azure, ruta_sprint_azure, area_path_azure FROM aplicativos")
    df_obs = db_manager.obtener_datos("SELECT id, numero, titulo FROM obligaciones")
except Exception as e:
    st.error(f"Error al conectar con la base de datos. Detalle: {e}")
    st.stop()

# --- Cargar configuraciones por defecto ---
try:
    _cfg = db_manager.obtener_datos("SELECT clave, valor FROM configuraciones")
    CFG = dict(zip(_cfg["clave"], _cfg["valor"])) if not _cfg.empty else {}
except Exception:
    CFG = {}

RUTA_DEFAULT = CFG.get("ruta_default_sin_app", "")
PROYECTO_DEFAULT = CFG.get("proyecto_default", "")


# ============================================================
# HELPER: obtener proyecto y ruta para un aplicativo
# ============================================================
def _get_azure_info(app_id):
    """Retorna (proyecto, ruta_sprint, area_path) para el aplicativo dado, o los defaults."""
    if app_id is not None and not df_apps.empty:
        row = df_apps.loc[df_apps["id"] == app_id]
        if not row.empty:
            proy = row["proyecto_azure"].values[0]
            ruta = row["ruta_sprint_azure"].values[0]
            area = row["area_path_azure"].values[0] if "area_path_azure" in row.columns else ""
            if proy:
                return proy, ruta, (area or "")
    return PROYECTO_DEFAULT, RUTA_DEFAULT, ""


# ============================================================
# PESTANAS PRINCIPALES
# ============================================================
with st.sidebar:
    st.image("https://www.anla.gov.co/images/logo_anla_2024.png", width=200)
    st.title("Gestor ANLA")
    st.info("Gestión de obligaciones")
    st.markdown("---")
    st.write("Herramienta para la gestión de obligaciones, procesamiento mensual y monitoreo.")

tab_registro, tab_parametrizacion, tab_procesar, tab_monitor = st.tabs([
    "📝 Registrar Actividad",
    "⚙️ Parametrización",
    "🚀 Procesar Mes",
    "📡 Monitor Servidores",
])


# ============================================================
# PESTANA 1: REGISTRAR ACTIVIDAD
# ============================================================
with tab_registro:
    st.subheader("Nueva Actividad")

    # --- Controles FUERA del form para poder hacer fetch dinámico ---
    meses = [
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
    ]

    col1, col2 = st.columns(2)
    with col1:
        mes_seleccionado = st.selectbox("📅 Mes (Carpeta destino)", meses, index=2)
    with col2:
        opciones_app = [None] + df_apps["id"].tolist()

        def formato_app(x):
            if x is None:
                return "-- General (sin aplicativo) --"
            return df_apps.loc[df_apps["id"] == x, "nombre"].values[0]

        app_id = st.selectbox("💻 Aplicativo", opciones_app, format_func=formato_app)

    ob_id = st.selectbox(
        "📌 Obligacion",
        df_obs["id"].tolist(),
        format_func=lambda x: (
            f"Ob{df_obs.loc[df_obs['id'] == x, 'numero'].values[0]} "
            f"- {df_obs.loc[df_obs['id'] == x, 'titulo'].values[0]}"
        ),
    )

    # --- Sección Azure: Cargar PBIs ---
    proyecto_azure, ruta_sprint, area_path_azure = _get_azure_info(app_id)
    pbi_padre_id = None

    if azure_disponible() and proyecto_azure:
        st.markdown("---")
        st.markdown(f"**🔗 Azure DevOps** — Proyecto: `{proyecto_azure}` | Sprint: `{ruta_sprint}`")

        if "pbis_cache" not in st.session_state:
            st.session_state.pbis_cache = []

        # Si se acaba de crear un PBI, cambiar radio a "Seleccionar existente"
        _idx_radio = 0
        if st.session_state.pop("_switch_radio_pbi", False):
            _idx_radio = 0  # "Seleccionar existente" es el índice 0

        # Opción: Seleccionar PBI existente o Crear nuevo
        opcion_pbi = st.radio(
            "Work Item padre (PBI)",
            ["Seleccionar existente", "Crear nuevo PBI"],
            horizontal=True,
            key="radio_pbi",
            index=_idx_radio,
        )

        if opcion_pbi == "Seleccionar existente":
            col_pbi1, col_pbi2 = st.columns([3, 1])
            with col_pbi2:
                if st.button("🔄 Cargar PBIs"):
                    with st.spinner("Consultando Azure DevOps..."):
                        st.session_state.pbis_cache = obtener_pbis_usuario(proyecto_azure, ruta_sprint)
                    if st.session_state.pbis_cache:
                        st.success(f"{len(st.session_state.pbis_cache)} PBI(s) encontrados.")
                    else:
                        st.warning("No se encontraron PBIs en este sprint.")

            with col_pbi1:
                if st.session_state.pbis_cache:
                    pbi_padre_id = st.selectbox(
                        "PBI Padre",
                        [pbi["id"] for pbi in st.session_state.pbis_cache],
                        format_func=lambda x: next(
                            f"#{p['id']} - {p['titulo']} ({p['estado']})"
                            for p in st.session_state.pbis_cache if p["id"] == x
                        ),
                        key="sel_pbi",
                    )
                else:
                    st.info("Haz clic en 'Cargar PBIs' para obtener los Work Items del sprint.")

        else:  # Crear nuevo PBI
            nuevo_pbi_titulo = st.text_input(
                "Titulo del nuevo PBI",
                placeholder="Ej: Actividades Johan Patino - Marzo 2026",
                key="nuevo_pbi_titulo",
            )
            if st.button("Crear PBI en Azure", key="btn_crear_pbi"):
                if not nuevo_pbi_titulo.strip():
                    st.error("El titulo del PBI no puede estar vacio.")
                else:
                    try:
                        with st.spinner("Creando PBI en Azure DevOps..."):
                            id_nuevo, es_nuevo = buscar_o_crear_work_item(
                                proyecto_azure,
                                AZURE_TIPO_PADRE,
                                nuevo_pbi_titulo.strip(),
                                ruta_sprint,
                                descripcion=nuevo_pbi_titulo.strip(),
                                usuario_email=AZURE_USER_EMAIL,
                                area_path=area_path_azure or None,
                            )
                        if id_nuevo:
                            label = "Creado" if es_nuevo else "Ya existia"
                            st.success(f"PBI {label} (ID: {id_nuevo}).")
                            # Refresh cache y cambiar a selección en el próximo rerun
                            st.session_state.pbis_cache = obtener_pbis_usuario(proyecto_azure, ruta_sprint)
                            st.session_state["_switch_radio_pbi"] = True
                            st.rerun()
                        else:
                            st.error(
                                f"No se pudo crear el PBI. Verifica:\n"
                                f"- Ruta sprint correcta: `{ruta_sprint}`\n"
                                f"- Permisos 'Work Items: Read & Write' en el PAT"
                            )
                    except Exception as ex:
                        st.error(f"Error al crear PBI: {ex}")

    elif not azure_disponible():
        st.caption("Azure DevOps no configurado (sin AZURE_PAT). Se guardara solo localmente.")

    st.markdown("---")

    # --- Formulario principal ---
    with st.form("formulario_registro", clear_on_submit=True):
        descripcion = st.text_area(
            "✍️ Descripcion de la actividad realizada",
            height=150,
            placeholder="Ej: Se realizaron ajustes en el modulo de reportes...",
        )

        archivos_subidos = st.file_uploader(
            "📎 Adjuntar evidencias (imagenes, PDFs, documentos)",
            accept_multiple_files=True,
            type=["png", "jpg", "jpeg", "pdf", "docx", "xlsx", "txt"],
        )

        boton_guardar = st.form_submit_button("Guardar Actividad", type="primary")

        if boton_guardar:
            if not descripcion.strip():
                st.error("La descripcion no puede estar vacia.")
            else:
                try:
                    # 1. Insertar el registro en BD local
                    from datetime import datetime
                    fecha_hoy = datetime.now().strftime("%Y-%m-%d")
                    registro_id = db_manager.ejecutar(
                        """
                        INSERT INTO registros_mensuales 
                        (obligacion_id, aplicativo_id, periodo_mes, descripcion_tarea, 
                         id_work_item_padre, estado_procesamiento, fecha_creacion) 
                        VALUES (?, ?, ?, ?, ?, 'PENDIENTE', ?)
                        """,
                        (ob_id, app_id, mes_seleccionado, descripcion, pbi_padre_id, fecha_hoy),
                    )

                    # 2. Crear carpeta Mes/Ob{num}_{titulo}
                    ob_row = df_obs.loc[df_obs["id"] == ob_id]
                    num_ob = ob_row["numero"].values[0]
                    tit_ob = ob_row["titulo"].values[0]
                    carpeta_ob = f"Ob{num_ob}_{tit_ob}"

                    ruta_destino = os.path.join(
                        str(EVIDENCIAS_DIR), mes_seleccionado, carpeta_ob
                    )
                    os.makedirs(ruta_destino, exist_ok=True)

                    # 3. Guardar archivos adjuntos
                    rutas_evidencias = []
                    if archivos_subidos:
                        archivos_params = []
                        for archivo in archivos_subidos:
                            ruta_archivo = os.path.join(ruta_destino, archivo.name)
                            with open(ruta_archivo, "wb") as f:
                                f.write(archivo.getbuffer())

                            ext = archivo.name.lower().rsplit(".", 1)[-1] if "." in archivo.name else ""
                            tipo = "imagen" if ext in ("png", "jpg", "jpeg") else "documento"

                            archivos_params.append(
                                (registro_id, archivo.name, ruta_archivo, tipo)
                            )
                            rutas_evidencias.append(ruta_archivo)

                        db_manager.ejecutar_muchos(
                            """INSERT INTO archivos_registro 
                            (registro_id, nombre_archivo, ruta_archivo, tipo_archivo) 
                            VALUES (?, ?, ?, ?)""",
                            archivos_params,
                        )

                    num_archivos = len(archivos_subidos) if archivos_subidos else 0
                    st.success(
                        f"✅ Actividad guardada localmente. "
                        f"{num_archivos} archivo(s) adjuntado(s)."
                    )

                    # 4. Intentar crear Task en Azure DevOps
                    if azure_disponible() and proyecto_azure and not pbi_padre_id:
                        st.warning(
                            "⚠️ No se seleccionó un PBI padre. "
                            "La Task no fue creada en Azure DevOps. "
                            "Selecciona un PBI existente o crea uno nuevo antes de guardar."
                        )
                    if azure_disponible() and pbi_padre_id and proyecto_azure:
                        try:
                            titulo_task = f"Ob{num_ob} - {descripcion.strip()[:80]}"
                            id_task, url_task, error_msg = crear_task_bajo_pbi(
                                proyecto_azure,
                                titulo_task,
                                descripcion,
                                ruta_sprint,
                                pbi_padre_id,
                                AZURE_USER_EMAIL,
                                area_path=area_path_azure or None,
                            )

                            if id_task:
                                # Guardar en BD
                                db_manager.ejecutar(
                                    """UPDATE registros_mensuales 
                                       SET id_tarea_azure=?, url_azure=?, estado_procesamiento='AZURE_OK'
                                       WHERE id=?""",
                                    (id_task, url_task, registro_id),
                                )

                                st.success(
                                    f"🚀 Task creada en Azure DevOps (ID: {id_task}) — "
                                    f"[Ver en Azure]({url_task})"
                                )

                                # 5. Subir evidencias a Azure
                                if rutas_evidencias:
                                    resultados_ev = subir_evidencias_a_task(
                                        proyecto_azure, id_task, rutas_evidencias
                                    )
                                    ok_count = sum(1 for _, ok, _ in resultados_ev if ok)
                                    st.info(f"📎 {ok_count}/{len(rutas_evidencias)} evidencia(s) subida(s) a Azure.")
                            else:
                                st.error(
                                    f"❌ No se pudo crear la Task en Azure DevOps.\n\n"
                                    f"**Detalle del error:** {error_msg}\n\n"
                                    f"**Datos enviados:**\n"
                                    f"- Proyecto: `{proyecto_azure}`\n"
                                    f"- Sprint: `{ruta_sprint}`\n"
                                    f"- PBI padre: `{pbi_padre_id}`\n"
                                    f"- Usuario: `{AZURE_USER_EMAIL}`"
                                )
                        except Exception as azure_err:
                            st.warning(f"⚠️ Error en Azure: {azure_err}. Guardado local OK.")

                except Exception as e:
                    st.error(f"Error al guardar la actividad: {e}")

    # -----------------------------------------------------------
    # ACTIVIDADES PENDIENTES: Ver / Editar / Eliminar
    # -----------------------------------------------------------
    st.markdown("---")
    st.subheader("📋 Actividades registradas")

    df_pendientes = db_manager.obtener_datos("""
        SELECT r.id, r.periodo_mes as Mes, 
               COALESCE(a.nombre, '-- General --') as Aplicativo, 
               o.titulo as Obligacion, 
               r.descripcion_tarea as Descripcion,
               r.estado_procesamiento as Estado,
               r.url_azure as Azure,
               (SELECT COUNT(*) FROM archivos_registro ar WHERE ar.registro_id = r.id) as Archivos
        FROM registros_mensuales r
        LEFT JOIN aplicativos a ON r.aplicativo_id = a.id
        JOIN obligaciones o ON r.obligacion_id = o.id
        ORDER BY r.id DESC
    """)

    if not df_pendientes.empty:
        st.dataframe(df_pendientes, width="stretch", hide_index=True)

        st.markdown("##### ✏️ Editar / 🗑️ Eliminar actividad")

        actividad_sel = st.selectbox(
            "Selecciona la actividad",
            df_pendientes["id"].tolist(),
            format_func=lambda x: (
                f"ID {x} — {df_pendientes.loc[df_pendientes['id'] == x, 'Obligacion'].values[0]} "
                f"| {df_pendientes.loc[df_pendientes['id'] == x, 'Descripcion'].values[0][:60]}..."
            ),
            key="sel_actividad_edit",
        )

        row_act = db_manager.obtener_datos(
            "SELECT * FROM registros_mensuales WHERE id = ?", params=(int(actividad_sel),)
        )

        if not row_act.empty:
            _aid = int(actividad_sel)
            col_edit, col_del = st.columns([3, 1])

            with col_edit:
                with st.form(f"form_editar_actividad_{_aid}"):
                    st.markdown("**Editar actividad**")
                    meses_edit = [
                        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
                        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
                    ]
                    idx_mes = meses_edit.index(row_act["periodo_mes"].values[0]) if row_act["periodo_mes"].values[0] in meses_edit else 0

                    ce1, ce2 = st.columns(2)
                    with ce1:
                        edit_mes = st.selectbox("Mes", meses_edit, index=idx_mes, key=f"edit_mes_{_aid}")
                    with ce2:
                        opciones_app_edit = [None] + df_apps["id"].tolist()
                        current_app = row_act["aplicativo_id"].values[0]
                        idx_app = 0
                        if current_app is not None and not pd.isna(current_app):
                            current_app_int = int(current_app)
                            if current_app_int in df_apps["id"].tolist():
                                idx_app = opciones_app_edit.index(current_app_int)
                        edit_app = st.selectbox(
                            "Aplicativo", opciones_app_edit,
                            index=idx_app, format_func=formato_app, key=f"edit_app_{_aid}"
                        )

                    current_ob = int(row_act["obligacion_id"].values[0])
                    idx_ob = df_obs["id"].tolist().index(current_ob) if current_ob in df_obs["id"].tolist() else 0
                    edit_ob = st.selectbox(
                        "Obligacion", df_obs["id"].tolist(), index=idx_ob,
                        format_func=lambda x: (
                            f"Ob{df_obs.loc[df_obs['id'] == x, 'numero'].values[0]} "
                            f"- {df_obs.loc[df_obs['id'] == x, 'titulo'].values[0]}"
                        ),
                        key=f"edit_ob_{_aid}",
                    )

                    edit_desc = st.text_area(
                        "Descripción", value=row_act["descripcion_tarea"].values[0],
                        height=100, key=f"edit_desc_{_aid}"
                    )

                    btn_edit = st.form_submit_button("💾 Guardar cambios", type="primary")
                    if btn_edit:
                        try:
                            db_manager.ejecutar(
                                """UPDATE registros_mensuales 
                                   SET obligacion_id=?, aplicativo_id=?, periodo_mes=?, descripcion_tarea=?
                                   WHERE id=?""",
                                (edit_ob, edit_app, edit_mes, edit_desc, _aid),
                            )
                            st.success("Actividad actualizada correctamente.")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error al actualizar: {e}")

            with col_del:
                st.markdown("**Eliminar**")
                st.warning("Esta acción no se puede deshacer.")
                if st.button("🗑️ Eliminar actividad", key="btn_eliminar_act"):
                    try:
                        db_manager.ejecutar(
                            "DELETE FROM archivos_registro WHERE registro_id = ?",
                            (int(actividad_sel),),
                        )
                        db_manager.ejecutar(
                            "DELETE FROM registros_mensuales WHERE id = ?",
                            (int(actividad_sel),),
                        )
                        st.success("Actividad eliminada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al eliminar: {e}")
    else:
        st.info("No hay actividades registradas.")


# ============================================================
# PESTANA 2: PARAMETRIZACION
# ============================================================
with tab_parametrizacion:
    seccion = st.radio(
        "Sección",
        ["💻 Aplicativos", "📌 Obligaciones", "🛤️ Ruta por defecto"],
        horizontal=True,
        label_visibility="collapsed",
    )

    # ----------------------------------------------------------
    # SECCION: APLICATIVOS
    # ----------------------------------------------------------
    if seccion == "💻 Aplicativos":
        st.subheader("Aplicativos registrados")

        df_apps_full = db_manager.obtener_datos(
            "SELECT id, nombre, proyecto_azure, ruta_sprint_azure, area_path_azure FROM aplicativos"
        )
        if not df_apps_full.empty:
            st.dataframe(df_apps_full, width="stretch", hide_index=True)
        else:
            st.info("No hay aplicativos registrados.")

        st.markdown("---")

        # Agregar
        st.subheader("Agregar nuevo aplicativo")

        # --- Cargar proyectos de Azure ---
        if azure_disponible():
            if "azure_proyectos" not in st.session_state:
                st.session_state.azure_proyectos = []
            if "azure_iteraciones_add" not in st.session_state:
                st.session_state.azure_iteraciones_add = []

            col_btn_p, col_btn_i = st.columns(2)
            with col_btn_p:
                if st.button("🔄 Cargar Proyectos de Azure", key="btn_cargar_proyectos_add"):
                    with st.spinner("Consultando proyectos..."):
                        st.session_state.azure_proyectos = obtener_proyectos()
                    if st.session_state.azure_proyectos:
                        st.success(f"{len(st.session_state.azure_proyectos)} proyecto(s) encontrados.")
                    else:
                        st.warning("No se encontraron proyectos.")

            add_proyecto_sel = None
            if st.session_state.azure_proyectos:
                add_proyecto_sel = st.selectbox(
                    "Proyecto Azure DevOps",
                    st.session_state.azure_proyectos,
                    key="add_proyecto_sel",
                )

            with col_btn_i:
                if add_proyecto_sel and st.button("🔄 Cargar Sprints", key="btn_cargar_sprints_add"):
                    with st.spinner("Consultando sprints..."):
                        st.session_state.azure_iteraciones_add = obtener_iteraciones(add_proyecto_sel)
                    if st.session_state.azure_iteraciones_add:
                        st.success(f"{len(st.session_state.azure_iteraciones_add)} sprint(s) encontrados.")
                    else:
                        st.warning("No se encontraron sprints para este proyecto.")

            add_ruta_sel = None
            if st.session_state.azure_iteraciones_add:
                add_ruta_sel = st.selectbox(
                    "Sprint / Iteración",
                    [it["path"] for it in st.session_state.azure_iteraciones_add],
                    format_func=lambda x: next(
                        f"{it['nombre']}  ({it['path']})" for it in st.session_state.azure_iteraciones_add if it["path"] == x
                    ),
                    key="add_ruta_sel",
                )

        with st.form("form_add_app", clear_on_submit=True):
            nuevo_nombre = st.text_input("Nombre del aplicativo", placeholder="Ej: SILA")

            if not azure_disponible() or not st.session_state.get("azure_proyectos"):
                nuevo_proyecto = st.text_input("Proyecto Azure DevOps", placeholder="Ej: SILA")
                nueva_ruta = st.text_input("Ruta Sprint Azure", placeholder="Ej: SILA\\Sprint Marzo 2026")
            else:
                nuevo_proyecto = add_proyecto_sel or ""
                nueva_ruta = add_ruta_sel or ""
                st.info(f"📌 Proyecto: **{nuevo_proyecto}** | Sprint: **{nueva_ruta}**")

            nuevo_area_path = st.text_input(
                "📍 Area Path Azure DevOps",
                placeholder="Ej: SILA\\Soporte SILA Team",
                help="Area bajo la cual se crearán los PBIs y Tasks en Azure DevOps. Ejemplo: SILA\\Soporte SILA Team",
            )

            btn_agregar = st.form_submit_button("Agregar Aplicativo", type="primary")

            if btn_agregar:
                if not nuevo_nombre.strip():
                    st.error("El nombre del aplicativo no puede estar vacio.")
                else:
                    try:
                        db_manager.ejecutar(
                            "INSERT INTO aplicativos (nombre, proyecto_azure, ruta_sprint_azure, area_path_azure) VALUES (?, ?, ?, ?)",
                            (
                                nuevo_nombre.strip(),
                                nuevo_proyecto.strip() if isinstance(nuevo_proyecto, str) else nuevo_proyecto,
                                nueva_ruta.strip() if isinstance(nueva_ruta, str) else nueva_ruta,
                                nuevo_area_path.strip(),
                            ),
                        )
                        st.success(f"Aplicativo '{nuevo_nombre}' agregado exitosamente.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al agregar: {e}")

        # Editar aplicativo
        st.markdown("---")
        st.subheader("Editar aplicativo")
        if not df_apps_full.empty:
            app_a_editar = st.selectbox(
                "Selecciona el aplicativo a editar",
                df_apps_full["id"].tolist(),
                format_func=lambda x: df_apps_full.loc[
                    df_apps_full["id"] == x, "nombre"
                ].values[0],
                key="select_editar_app",
            )
            _appid = int(app_a_editar)
            row_app = df_apps_full.loc[df_apps_full["id"] == app_a_editar]
            # --- Selectores Azure para edición ---
            if azure_disponible():
                if "azure_iteraciones_edit" not in st.session_state:
                    st.session_state.azure_iteraciones_edit = []

                col_ebtn_p, col_ebtn_i = st.columns(2)
                with col_ebtn_p:
                    if st.button("🔄 Cargar Proyectos", key="btn_cargar_proyectos_edit"):
                        with st.spinner("Consultando proyectos..."):
                            st.session_state.azure_proyectos = obtener_proyectos()

                edit_proyecto_sel = None
                if st.session_state.get("azure_proyectos"):
                    current_proy = row_app["proyecto_azure"].values[0] or ""
                    idx_proy = 0
                    if current_proy in st.session_state.azure_proyectos:
                        idx_proy = st.session_state.azure_proyectos.index(current_proy)
                    edit_proyecto_sel = st.selectbox(
                        "Proyecto Azure",
                        st.session_state.azure_proyectos,
                        index=idx_proy,
                        key=f"edit_proyecto_sel_{_appid}",
                    )

                with col_ebtn_i:
                    if edit_proyecto_sel and st.button("🔄 Cargar Sprints", key="btn_cargar_sprints_edit"):
                        with st.spinner("Consultando sprints..."):
                            st.session_state.azure_iteraciones_edit = obtener_iteraciones(edit_proyecto_sel)

                edit_ruta_sel = None
                if st.session_state.azure_iteraciones_edit:
                    current_ruta = row_app["ruta_sprint_azure"].values[0] or ""
                    paths = [it["path"] for it in st.session_state.azure_iteraciones_edit]
                    idx_ruta = 0
                    if current_ruta in paths:
                        idx_ruta = paths.index(current_ruta)
                    edit_ruta_sel = st.selectbox(
                        "Sprint / Iteración",
                        paths,
                        index=idx_ruta,
                        format_func=lambda x: next(
                            f"{it['nombre']}  ({it['path']})" for it in st.session_state.azure_iteraciones_edit if it["path"] == x
                        ),
                        key=f"edit_ruta_sel_{_appid}",
                    )

            with st.form(f"form_edit_app_{_appid}"):
                edit_nombre_app = st.text_input("Nombre", value=row_app["nombre"].values[0], key=f"edit_nombre_app_{_appid}")

                if not azure_disponible() or not st.session_state.get("azure_proyectos"):
                    edit_proyecto_app = st.text_input(
                        "Proyecto Azure",
                        value=row_app["proyecto_azure"].values[0] if row_app["proyecto_azure"].values[0] else "",
                        key=f"edit_proyecto_app_{_appid}",
                    )
                    edit_ruta_app = st.text_input(
                        "Ruta Sprint Azure",
                        value=row_app["ruta_sprint_azure"].values[0] if row_app["ruta_sprint_azure"].values[0] else "",
                        key=f"edit_ruta_app_{_appid}",
                    )
                else:
                    edit_proyecto_app = edit_proyecto_sel or ""
                    edit_ruta_app = edit_ruta_sel or (row_app["ruta_sprint_azure"].values[0] or "")
                    st.info(f"📌 Proyecto: **{edit_proyecto_app}** | Sprint: **{edit_ruta_app}**")

                current_area = row_app["area_path_azure"].values[0] if "area_path_azure" in row_app.columns and row_app["area_path_azure"].values[0] else ""
                edit_area_path_app = st.text_input(
                    "📍 Area Path Azure DevOps",
                    value=current_area,
                    placeholder="Ej: SILA\\Soporte SILA Team",
                    help="Area bajo la cual se crearán PBIs y Tasks. Ejemplo: SILA\\Soporte SILA Team",
                    key=f"edit_area_path_app_{_appid}",
                )

                btn_edit_app = st.form_submit_button("💾 Guardar cambios", type="primary")
                if btn_edit_app:
                    try:
                        db_manager.ejecutar(
                            "UPDATE aplicativos SET nombre=?, proyecto_azure=?, ruta_sprint_azure=?, area_path_azure=? WHERE id=?",
                            (edit_nombre_app.strip(), edit_proyecto_app.strip(), edit_ruta_app.strip(), edit_area_path_app.strip(), _appid),
                        )
                        st.success("Aplicativo actualizado.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al actualizar: {e}")

        # Eliminar aplicativo
        st.markdown("---")
        st.subheader("Eliminar aplicativo")
        if not df_apps_full.empty:
            col_del1, col_del2 = st.columns([3, 1])
            with col_del1:
                app_a_eliminar = st.selectbox(
                    "Selecciona el aplicativo a eliminar",
                    df_apps_full["id"].tolist(),
                    format_func=lambda x: df_apps_full.loc[
                        df_apps_full["id"] == x, "nombre"
                    ].values[0],
                    key="select_eliminar",
                )
            with col_del2:
                st.write("")
                st.write("")
                if st.button("Eliminar", type="secondary"):
                    try:
                        db_manager.ejecutar(
                            "DELETE FROM aplicativos WHERE id = ?", (app_a_eliminar,)
                        )
                        st.success("Aplicativo eliminado.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al eliminar: {e}")

    # ----------------------------------------------------------
    # SECCION: OBLIGACIONES
    # ----------------------------------------------------------
    elif seccion == "📌 Obligaciones":
        st.subheader("Obligaciones registradas")

        df_obs_full = db_manager.obtener_datos(
            "SELECT id, numero, titulo, descripcion_oficial FROM obligaciones ORDER BY numero"
        )

        if not df_obs_full.empty:
            st.dataframe(df_obs_full, width="stretch", hide_index=True)
        else:
            st.info("No hay obligaciones registradas.")

        # Agregar obligación
        st.markdown("---")
        st.subheader("Agregar nueva obligación")
        with st.form("form_add_ob", clear_on_submit=True):
            co1, co2 = st.columns(2)
            with co1:
                nuevo_num = st.number_input("Número de obligación", min_value=1, step=1)
            with co2:
                nuevo_titulo = st.text_input("Título", placeholder="Ej: Documentación y Pruebas")
            nueva_desc = st.text_area(
                "Descripción oficial",
                height=120,
                placeholder="Descripción completa de la obligación...",
            )
            btn_add_ob = st.form_submit_button("Agregar Obligación", type="primary")

            if btn_add_ob:
                if not nuevo_titulo.strip():
                    st.error("El título no puede estar vacío.")
                else:
                    try:
                        db_manager.ejecutar(
                            "INSERT INTO obligaciones (numero, titulo, descripcion_oficial) VALUES (?, ?, ?)",
                            (int(nuevo_num), nuevo_titulo.strip(), nueva_desc.strip()),
                        )
                        st.success(f"Obligación '{nuevo_titulo}' agregada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al agregar: {e}")

        # Editar obligación
        st.markdown("---")
        st.subheader("Editar obligación")
        if not df_obs_full.empty:
            ob_a_editar = st.selectbox(
                "Selecciona la obligación",
                df_obs_full["id"].tolist(),
                format_func=lambda x: (
                    f"Ob{df_obs_full.loc[df_obs_full['id'] == x, 'numero'].values[0]} "
                    f"- {df_obs_full.loc[df_obs_full['id'] == x, 'titulo'].values[0]}"
                ),
                key="select_editar_ob",
            )
            _obid = int(ob_a_editar)
            row_ob = df_obs_full.loc[df_obs_full["id"] == ob_a_editar]

            with st.form(f"form_edit_ob_{_obid}"):
                eo1, eo2 = st.columns(2)
                with eo1:
                    edit_num_ob = st.number_input(
                        "Número", value=int(row_ob["numero"].values[0]),
                        min_value=1, step=1, key=f"edit_num_ob_{_obid}"
                    )
                with eo2:
                    edit_tit_ob = st.text_input(
                        "Título", value=row_ob["titulo"].values[0], key=f"edit_tit_ob_{_obid}"
                    )
                edit_desc_ob = st.text_area(
                    "Descripción oficial",
                    value=row_ob["descripcion_oficial"].values[0] if row_ob["descripcion_oficial"].values[0] else "",
                    height=120, key=f"edit_desc_ob_{_obid}"
                )
                btn_edit_ob = st.form_submit_button("💾 Guardar cambios", type="primary")
                if btn_edit_ob:
                    try:
                        db_manager.ejecutar(
                            "UPDATE obligaciones SET numero=?, titulo=?, descripcion_oficial=? WHERE id=?",
                            (int(edit_num_ob), edit_tit_ob.strip(), edit_desc_ob.strip(), int(ob_a_editar)),
                        )
                        st.success("Obligación actualizada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al actualizar: {e}")

        # Eliminar obligación
        st.markdown("---")
        st.subheader("Eliminar obligación")
        if not df_obs_full.empty:
            ob_a_eliminar = st.selectbox(
                "Selecciona la obligación a eliminar",
                df_obs_full["id"].tolist(),
                format_func=lambda x: (
                    f"Ob{df_obs_full.loc[df_obs_full['id'] == x, 'numero'].values[0]} "
                    f"- {df_obs_full.loc[df_obs_full['id'] == x, 'titulo'].values[0]}"
                ),
                key="select_eliminar_ob",
            )
            registros_asociados = db_manager.obtener_datos(
                "SELECT COUNT(*) as total FROM registros_mensuales WHERE obligacion_id = ?",
                params=(int(ob_a_eliminar),),
            )
            tiene_registros = registros_asociados["total"].values[0] > 0

            if tiene_registros:
                st.warning("⚠️ Esta obligación tiene actividades registradas. Elimínalas primero.")
            else:
                if st.button("🗑️ Eliminar obligación", key="btn_del_ob"):
                    try:
                        db_manager.ejecutar(
                            "DELETE FROM obligaciones WHERE id = ?", (int(ob_a_eliminar),)
                        )
                        st.success("Obligación eliminada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error al eliminar: {e}")

    # ----------------------------------------------------------
    # SECCION: RUTA POR DEFECTO (sin aplicativo)
    # ----------------------------------------------------------
    elif seccion == "🛤️ Ruta por defecto":
        st.subheader("Configuración por defecto (actividades sin aplicativo)")
        st.markdown(
            "Cuando una actividad se registra **sin aplicativo seleccionado**, "
            "estos valores se usarán para Azure DevOps y la exportación Excel."
        )

        # Cargar valores actuales
        try:
            df_cfg = db_manager.obtener_datos("SELECT clave, valor FROM configuraciones")
            cfg_dict = dict(zip(df_cfg["clave"], df_cfg["valor"])) if not df_cfg.empty else {}
        except Exception:
            cfg_dict = {}

        ruta_actual = cfg_dict.get("ruta_default_sin_app", "")
        proyecto_actual = cfg_dict.get("proyecto_default", "")

        with st.form("form_ruta_default"):
            nueva_ruta_default = st.text_input(
                "Ruta Sprint / Iteración por defecto",
                value=ruta_actual,
                placeholder="Ej: Gestión OTI Team\\Gestión OTI\\2026\\Sprint Marzo 2026",
            )
            nuevo_proyecto_default = st.text_input(
                "Proyecto Azure DevOps por defecto",
                value=proyecto_actual,
                placeholder="Ej: Gestión OTI",
            )
            btn_ruta = st.form_submit_button("💾 Guardar configuración", type="primary")
            if btn_ruta:
                try:
                    # Upsert ruta
                    _existe_ruta = "ruta_default_sin_app" in cfg_dict
                    if _existe_ruta:
                        db_manager.ejecutar(
                            "UPDATE configuraciones SET valor = ? WHERE clave = 'ruta_default_sin_app'",
                            (nueva_ruta_default.strip(),),
                        )
                    else:
                        db_manager.ejecutar(
                            "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
                            ("ruta_default_sin_app", nueva_ruta_default.strip()),
                        )

                    # Upsert proyecto
                    _existe_proy = "proyecto_default" in cfg_dict
                    if _existe_proy:
                        db_manager.ejecutar(
                            "UPDATE configuraciones SET valor = ? WHERE clave = 'proyecto_default'",
                            (nuevo_proyecto_default.strip(),),
                        )
                    else:
                        db_manager.ejecutar(
                            "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
                            ("proyecto_default", nuevo_proyecto_default.strip()),
                        )

                    st.success("Configuración guardada.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error al guardar: {e}")

        # --- Configuración SharePoint ---
        st.markdown("---")
        st.subheader("☁️ Configuración SharePoint")
        st.markdown(
            "Configura la URL del sitio SharePoint y la carpeta donde se subirán "
            "los documentos Word generados."
        )

        sp_site_actual = cfg_dict.get("sharepoint_site_url", "")
        sp_carpeta_actual = cfg_dict.get("sharepoint_carpeta", "")

        with st.form("form_sharepoint_config"):
            sp_site_input = st.text_input(
                "URL del sitio SharePoint",
                value=sp_site_actual,
                placeholder="Ej: https://anla.sharepoint.com/sites/OTI",
            )
            sp_carpeta_input = st.text_input(
                "Carpeta destino (sin el mes)",
                value=sp_carpeta_actual,
                placeholder="Ej: Documentos compartidos/Obligaciones",
                help="El mes se agrega automáticamente al subir (ej: .../Marzo)",
            )
            btn_sp = st.form_submit_button("💾 Guardar SharePoint", type="primary")

            if btn_sp:
                try:
                    # Upsert SharePoint site URL
                    if "sharepoint_site_url" in cfg_dict:
                        db_manager.ejecutar(
                            "UPDATE configuraciones SET valor = ? WHERE clave = 'sharepoint_site_url'",
                            (sp_site_input.strip(),),
                        )
                    else:
                        db_manager.ejecutar(
                            "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
                            ("sharepoint_site_url", sp_site_input.strip()),
                        )

                    # Upsert SharePoint carpeta
                    if "sharepoint_carpeta" in cfg_dict:
                        db_manager.ejecutar(
                            "UPDATE configuraciones SET valor = ? WHERE clave = 'sharepoint_carpeta'",
                            (sp_carpeta_input.strip(),),
                        )
                    else:
                        db_manager.ejecutar(
                            "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
                            ("sharepoint_carpeta", sp_carpeta_input.strip()),
                        )

                    st.success("Configuración de SharePoint guardada.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error al guardar: {e}")


# ============================================================
# PESTANA 3: PROCESAR MES
# ============================================================
with tab_procesar:
    st.subheader("🚀 Procesar Mes")
    st.markdown(
        "Ejecuta el procesamiento completo del mes: cierra Work Items en Azure, "
        "genera documentos Word por obligación y sube todo a SharePoint."
    )

    meses_proc = [
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
    ]
    mes_proc = st.selectbox("📅 Mes a procesar", meses_proc, index=2, key="mes_procesar")

    # --- Preview de actividades del mes ---
    df_mes = db_manager.obtener_datos("""
        SELECT r.id, r.periodo_mes as Mes,
               COALESCE(a.nombre, '-- General --') as Aplicativo,
               a.proyecto_azure as Proyecto,
               o.numero as Num_Ob,
               o.titulo as Obligacion,
               r.descripcion_tarea as Descripcion,
               r.id_work_item_padre as PBI_ID,
               r.id_tarea_azure as Task_ID,
               r.estado_procesamiento as Estado
        FROM registros_mensuales r
        LEFT JOIN aplicativos a ON r.aplicativo_id = a.id
        JOIN obligaciones o ON r.obligacion_id = o.id
        WHERE r.periodo_mes = ?
        ORDER BY o.numero, a.nombre
    """, params=(mes_proc,))

    if df_mes.empty:
        st.info(f"No hay actividades registradas para {mes_proc}.")
    else:
        st.dataframe(df_mes, width="stretch", hide_index=True)
        st.markdown(f"**Total:** {len(df_mes)} actividad(es) en {mes_proc}")

        st.markdown("---")

        # ========================================
        # PASO 1: Cerrar Work Items en Azure
        # ========================================
        st.subheader("🟢 Paso 1: Cerrar Work Items en Azure DevOps")

        # Encontrar WIs únicos (PBIs y Tasks)
        pbi_ids = df_mes["PBI_ID"].dropna().unique().tolist()
        task_ids = df_mes["Task_ID"].dropna().unique().tolist()
        pbi_ids = [int(x) for x in pbi_ids if x]
        task_ids = [int(x) for x in task_ids if x]

        st.markdown(
            f"- **PBIs encontrados:** {len(pbi_ids)} ({', '.join(str(x) for x in pbi_ids) if pbi_ids else 'ninguno'})\n"
            f"- **Tasks encontradas:** {len(task_ids)} ({', '.join(str(x) for x in task_ids) if task_ids else 'ninguna'})"
        )

        if not pbi_ids and not task_ids:
            st.warning("No hay Work Items vinculados a las actividades de este mes.")
        else:
            if st.button("✅ Cerrar todos los Work Items (Done)", key="btn_cerrar_wis", type="primary"):
                todos_ids = task_ids + pbi_ids  # Tasks primero, luego PBIs
                progreso = st.progress(0)
                resultados_cierre = []

                for i, wi_id in enumerate(todos_ids):
                    tipo_label = "Task" if wi_id in task_ids else "PBI"
                    # Obtener proyecto del WI
                    row_wi = df_mes.loc[
                        (df_mes["PBI_ID"] == wi_id) | (df_mes["Task_ID"] == wi_id)
                    ]
                    proy = row_wi["Proyecto"].values[0] if not row_wi.empty and row_wi["Proyecto"].values[0] else PROYECTO_DEFAULT

                    if proy:
                        with st.spinner(f"Cerrando {tipo_label} #{wi_id}..."):
                            ok, err = transicionar_a_done(proy, wi_id)
                        resultados_cierre.append((wi_id, tipo_label, ok, err))
                    else:
                        resultados_cierre.append((wi_id, tipo_label, False, "Sin proyecto Azure configurado"))

                    progreso.progress((i + 1) / len(todos_ids))

                # Mostrar resultados
                exitos = sum(1 for _, _, ok, _ in resultados_cierre if ok)
                fallos = len(resultados_cierre) - exitos
                if exitos:
                    st.success(f"✅ {exitos} Work Item(s) cerrado(s) exitosamente.")
                if fallos:
                    for wi_id, tipo, ok, err in resultados_cierre:
                        if not ok:
                            st.error(f"❌ {tipo} #{wi_id}: {err}")

        st.markdown("---")

        # ========================================
        # PASO 2: Generar documentos Word
        # ========================================
        st.subheader("📄 Paso 2: Generar documentos Word")

        # Preview de obligaciones
        obs_unicas = df_mes[["Num_Ob", "Obligacion"]].drop_duplicates().sort_values("Num_Ob")
        st.markdown("Se generará un documento Word por cada obligación:")
        for _, row in obs_unicas.iterrows():
            n_acts = len(df_mes[df_mes["Num_Ob"] == row["Num_Ob"]])
            st.markdown(f"- **Ob{row['Num_Ob']}** — {row['Obligacion']} ({n_acts} actividad(es))")

        if st.button("📄 Generar Words", key="btn_generar_words", type="primary"):
            with st.spinner("Generando documentos Word..."):
                archivos = generar_words_por_mes(mes_proc)
            if archivos:
                st.success(f"✅ {len(archivos)} documento(s) Word generado(s):")
                for arch in archivos:
                    st.markdown(f"- `{arch}`")
                st.session_state.archivos_word_generados = archivos
            else:
                st.warning("No se generaron documentos.")

        st.markdown("---")

        # ========================================
        # PASO 3: Subir a SharePoint
        # ========================================
        st.subheader("☁️ Paso 3: Subir a SharePoint")

        # Cargar config de SharePoint
        try:
            _sp_cfg = db_manager.obtener_datos("SELECT clave, valor FROM configuraciones")
            sp_dict = dict(zip(_sp_cfg["clave"], _sp_cfg["valor"])) if not _sp_cfg.empty else {}
        except Exception:
            sp_dict = {}

        sp_site = sp_dict.get("sharepoint_site_url", "")
        sp_carpeta = sp_dict.get("sharepoint_carpeta", "")

        if not sharepoint_disponible():
            st.error("Las dependencias de SharePoint no están disponibles.")
        elif not sp_site or not sp_carpeta:
            st.warning(
                "⚠️ SharePoint no está configurado. "
                "Ve a **Parametrización → Ruta por defecto** para configurar la URL del sitio y la carpeta destino."
            )
        else:
            st.markdown(
                f"- **Sitio:** `{sp_site}`\n"
                f"- **Carpeta destino:** `{sp_carpeta}/{mes_proc}`"
            )

            archivos_a_subir = st.session_state.get("archivos_word_generados", [])
            if not archivos_a_subir:
                st.info("Primero genera los documentos Word (Paso 2).")
            else:
                st.markdown(f"**{len(archivos_a_subir)} archivo(s)** listos para subir.")

                # --- Device Code Flow ---
                if "sp_access_token" not in st.session_state:
                    st.session_state.sp_access_token = None
                if "sp_device_flow" not in st.session_state:
                    st.session_state.sp_device_flow = None

                if not st.session_state.sp_access_token:
                    col_auth1, col_auth2 = st.columns(2)
                    with col_auth1:
                        if st.button("🔑 Iniciar autenticación", key="btn_sp_auth"):
                            flow, err = obtener_token_device_flow(sp_site)
                            if err:
                                st.error(f"Error: {err}")
                            elif flow and "user_code" in flow:
                                st.session_state.sp_device_flow = flow
                            else:
                                st.error("No se pudo iniciar la autenticación.")

                    if st.session_state.sp_device_flow:
                        flow = st.session_state.sp_device_flow
                        st.info(
                            f"🔐 **Paso 1:** Abre este enlace en tu navegador:\n\n"
                            f"**{flow.get('verification_uri', '')}**\n\n"
                            f"**Paso 2:** Ingresa el código: **`{flow.get('user_code', '')}`**\n\n"
                            f"**Paso 3:** Inicia sesión con tu cuenta y luego haz clic abajo."
                        )
                        with col_auth2:
                            if st.button("✅ Ya me autentiqué", key="btn_sp_complete_auth"):
                                with st.spinner("Verificando autenticación..."):
                                    token, err = completar_autenticacion(flow)
                                if token:
                                    st.session_state.sp_access_token = token
                                    st.session_state.sp_device_flow = None
                                    st.success("✅ Autenticado exitosamente.")
                                    st.rerun()
                                else:
                                    st.error(f"Error de autenticación: {err}")
                else:
                    st.success("✅ Autenticado con SharePoint.")

                    if st.button("☁️ Subir a SharePoint", key="btn_subir_sp", type="primary"):
                        carpeta_completa = f"{sp_carpeta}/{mes_proc}"
                        with st.spinner("Subiendo archivos a SharePoint..."):
                            resultados_sp = subir_archivos_sharepoint(
                                st.session_state.sp_access_token,
                                sp_site,
                                carpeta_completa,
                                archivos_a_subir,
                            )

                        exitos_sp = sum(1 for _, ok, _ in resultados_sp if ok)
                        fallos_sp = len(resultados_sp) - exitos_sp

                        if exitos_sp:
                            st.success(f"✅ {exitos_sp}/{len(resultados_sp)} archivo(s) subido(s) a SharePoint.")
                        if fallos_sp:
                            for nombre, ok, msg in resultados_sp:
                                if not ok:
                                    st.error(f"❌ {nombre}: {msg}")


# ============================================================
# PESTANA 4: MONITOR SERVIDORES (SOLARWINDS)
# ============================================================
with tab_monitor:
    render_monitor_section()