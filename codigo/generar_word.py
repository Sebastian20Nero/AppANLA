"""
Generador de reportes Word a partir de los registros pendientes en la BD.
Ejecutar desde la raiz del proyecto: python codigo/generar_word.py
"""
import os
import sys

from docx import Document
from docx.shared import Inches

# Permitir importar config.py desde la raiz del proyecto
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import DB_PATH, EVIDENCIAS_DIR

import sqlite3


def obtener_registros_pendientes(conexion):
    """Consulta los registros con estado PENDIENTE (soporta aplicativo NULL)."""
    cursor = conexion.cursor()
    query = """
        SELECT r.id, o.numero, o.titulo, 
               COALESCE(a.nombre, '-- General --'), 
               r.descripcion_tarea, o.descripcion_oficial, r.periodo_mes,
               r.fecha_creacion, r.url_azure
        FROM registros_mensuales r
        JOIN obligaciones o ON r.obligacion_id = o.id
        LEFT JOIN aplicativos a ON r.aplicativo_id = a.id
        WHERE r.estado_procesamiento = 'PENDIENTE'
    """
    cursor.execute(query)
    return cursor.fetchall()


def obtener_archivos_registro(conexion, registro_id):
    """Obtiene los nombres de archivos asociados a un registro."""
    cursor = conexion.cursor()
    cursor.execute(
        "SELECT nombre_archivo FROM archivos_registro WHERE registro_id = ?",
        (registro_id,),
    )
    return [row[0] for row in cursor.fetchall()]


def agrupar_por_obligacion(registros, conexion=None):
    """Agrupa los registros por (mes, numero de obligacion)."""
    reportes = {}
    for reg in registros:
        id_reg, num_ob, tit_ob, app, desc, desc_oficial, mes, fecha, url_azure = reg

        nombre_carpeta_ob = f"Ob{num_ob}_{tit_ob}"
        clave = (mes, num_ob)

        if clave not in reportes:
            reportes[clave] = {
                "numero": num_ob,
                "titulo": tit_ob,
                "oficial": desc_oficial,
                "mes": mes,
                "carpeta": nombre_carpeta_ob,
                "tareas": [],
                "ids": [],
            }

        # Obtener archivos adjuntos si hay conexión
        archivos = []
        if conexion:
            archivos = obtener_archivos_registro(conexion, id_reg)

        reportes[clave]["tareas"].append({
            "app": app,
            "descripcion": desc,
            "fecha": fecha or "Sin fecha",
            "archivos": archivos,
            "url_azure": url_azure or "",
        })
        reportes[clave]["ids"].append(id_reg)

    return reportes


def insertar_evidencias(doc, ruta_carpeta, nombre_doc_final):
    """Busca archivos en la carpeta de evidencias y los inserta en el documento."""
    doc.add_heading("2. Evidencias Adjuntas", level=2)

    if not os.path.exists(ruta_carpeta):
        doc.add_paragraph("No se encontraron archivos de evidencia.")
        return

    archivos = [
        f for f in os.listdir(ruta_carpeta)
        if os.path.isfile(os.path.join(ruta_carpeta, f)) and f != nombre_doc_final
    ]

    if not archivos:
        doc.add_paragraph("No se encontraron archivos de evidencia.")
        return

    for archivo in archivos:
        ruta_completa = os.path.join(ruta_carpeta, archivo)
        doc.add_paragraph(f"Soporte adjunto: {archivo}")

        if archivo.lower().endswith((".png", ".jpg", ".jpeg")):
            try:
                doc.add_picture(ruta_completa, width=Inches(5.5))
            except Exception as e:
                print(f"  [WARN] No se pudo insertar la imagen {archivo}: {e}")


def generar_documento_word(datos_ob):
    """Genera un documento Word para una obligacion especifica."""
    num_ob = datos_ob["numero"]
    mes = datos_ob["mes"]
    carpeta_ob = datos_ob["carpeta"]

    ruta_carpeta = os.path.join(str(EVIDENCIAS_DIR), mes, carpeta_ob)
    os.makedirs(ruta_carpeta, exist_ok=True)

    print(f"Generando documento para: Obligacion {num_ob} en la carpeta {mes}...")
    doc = Document()

    # 1. Titulos y texto legal
    doc.add_heading(f"Obligacion {num_ob} - {datos_ob['titulo']}", level=1)
    if datos_ob["oficial"]:
        doc.add_paragraph(datos_ob["oficial"])

    # 2. Actividades redactadas
    doc.add_heading("1. Actividades Realizadas", level=2)
    for tarea in datos_ob["tareas"]:
        doc.add_heading(f"Aplicativo: {tarea['app']}", level=3)
        doc.add_paragraph(f"Fecha: {tarea.get('fecha', 'Sin fecha')}")
        doc.add_paragraph(tarea["descripcion"])
        # URL de Azure DevOps
        url_az = tarea.get("url_azure", "")
        if url_az:
            doc.add_paragraph(f"Azure DevOps: {url_az}")
        # Archivos adjuntos
        archivos = tarea.get("archivos", [])
        if archivos:
            doc.add_paragraph(f"Archivos adjuntos: {', '.join(archivos)}")

    # 3. Evidencias
    nombre_doc_final = f"obligacion{num_ob}.docx"
    insertar_evidencias(doc, ruta_carpeta, nombre_doc_final)

    # 4. Guardar
    ruta_guardado = os.path.join(ruta_carpeta, nombre_doc_final)
    try:
        doc.save(ruta_guardado)
    except PermissionError:
        # Archivo bloqueado (abierto en Word), guardar con otro nombre
        import time
        ts = int(time.time())
        nombre_alt = f"obligacion{num_ob}_{ts}.docx"
        ruta_guardado = os.path.join(ruta_carpeta, nombre_alt)
        doc.save(ruta_guardado)
        print(f"  [WARN] Archivo original bloqueado, guardado como: {nombre_alt}")
    print(f"[OK] Documento guardado en: {ruta_guardado}")
    return ruta_guardado


def marcar_como_procesados(conexion, ids_registros):
    """Actualiza el estado de los registros a WORD_GENERADO."""
    cursor = conexion.cursor()
    placeholders = ",".join("?" for _ in ids_registros)
    cursor.execute(
        f"UPDATE registros_mensuales SET estado_procesamiento = 'WORD_GENERADO' WHERE id IN ({placeholders})",
        ids_registros,
    )
    conexion.commit()


def generar_reportes_word():
    """Orquesta la generacion de todos los reportes Word pendientes."""
    conexion = sqlite3.connect(str(DB_PATH))

    try:
        registros = obtener_registros_pendientes(conexion)

        if not registros:
            print("No hay registros pendientes por procesar.")
            return

        reportes = agrupar_por_obligacion(registros, conexion)

        for _clave, datos_ob in reportes.items():
            generar_documento_word(datos_ob)
            marcar_como_procesados(conexion, datos_ob["ids"])
    finally:
        conexion.close()


def obtener_registros_por_mes(conexion, mes):
    """Consulta todos los registros de un mes dado."""
    cursor = conexion.cursor()
    query = """
        SELECT r.id, o.numero, o.titulo, 
               COALESCE(a.nombre, '-- General --'), 
               r.descripcion_tarea, o.descripcion_oficial, r.periodo_mes,
               r.fecha_creacion, r.url_azure
        FROM registros_mensuales r
        JOIN obligaciones o ON r.obligacion_id = o.id
        LEFT JOIN aplicativos a ON r.aplicativo_id = a.id
        WHERE r.periodo_mes = ?
    """
    cursor.execute(query, (mes,))
    return cursor.fetchall()


def generar_words_por_mes(mes):
    """
    Genera documentos Word para todas las actividades del mes dado.
    Retorna lista de rutas de archivos generados.
    """
    conexion = sqlite3.connect(str(DB_PATH))
    archivos_generados = []

    try:
        registros = obtener_registros_por_mes(conexion, mes)

        if not registros:
            print(f"No hay registros para el mes de {mes}.")
            return archivos_generados

        reportes = agrupar_por_obligacion(registros, conexion)

        for _clave, datos_ob in reportes.items():
            ruta = generar_documento_word(datos_ob)
            if ruta:
                archivos_generados.append(ruta)
            marcar_como_procesados(conexion, datos_ob["ids"])

        return archivos_generados
    finally:
        conexion.close()


if __name__ == "__main__":
    generar_reportes_word()