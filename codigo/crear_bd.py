"""
Script para crear/reestructurar la base de datos del proyecto.
Ejecutar desde la raíz del proyecto: python codigo/crear_bd.py
"""
import sqlite3
import sys
import os

# Permitir importar config.py desde la raíz del proyecto
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import DB_PATH


def reestructurar_base_datos():
    """Elimina la BD anterior y la recrea con datos de prueba."""
    if DB_PATH.exists():
        DB_PATH.unlink()

    DB_PATH.parent.mkdir(parents=True, exist_ok=True)

    conexion = sqlite3.connect(str(DB_PATH))
    cursor = conexion.cursor()

    # 1. Aplicativos (Independientes)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS aplicativos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        proyecto_azure TEXT DEFAULT '',
        ruta_sprint_azure TEXT DEFAULT ''
    )
    """)

    # 2. Obligaciones (Independientes)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS obligaciones (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        numero INTEGER NOT NULL,
        titulo TEXT NOT NULL,
        descripcion_oficial TEXT
    )
    """)

    # 3. Registros Mensuales (aplicativo_id es OPCIONAL)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS registros_mensuales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        obligacion_id INTEGER NOT NULL,
        aplicativo_id INTEGER,
        periodo_mes TEXT NOT NULL,
        descripcion_tarea TEXT NOT NULL,
        ruta_archivo_local TEXT,
        id_work_item_padre INTEGER,
        id_tarea_azure INTEGER,
        url_azure TEXT,
        estado_procesamiento TEXT DEFAULT 'PENDIENTE',
        fecha_creacion TEXT,
        FOREIGN KEY (obligacion_id) REFERENCES obligaciones (id),
        FOREIGN KEY (aplicativo_id) REFERENCES aplicativos (id)
    )
    """)

    # 4. Archivos asociados a cada registro
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS archivos_registro (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        registro_id INTEGER NOT NULL,
        nombre_archivo TEXT NOT NULL,
        ruta_archivo TEXT NOT NULL,
        tipo_archivo TEXT,
        FOREIGN KEY (registro_id) REFERENCES registros_mensuales (id)
    )
    """)

    # 5. Configuraciones clave-valor
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS configuraciones (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        clave TEXT NOT NULL UNIQUE,
        valor TEXT DEFAULT ''
    )
    """)

    cursor.execute(
        "INSERT INTO aplicativos (nombre, proyecto_azure, ruta_sprint_azure) VALUES (?, ?, ?)",
        ("SILA", "SILA", "SILA\\Sprint Marzo 2026"),
    )
    cursor.execute(
        "INSERT INTO aplicativos (nombre, proyecto_azure, ruta_sprint_azure) VALUES (?, ?, ?)",
        ("GIC", "GIC", "GIC\\GPT\\Sprint Marzo 2026"),
    )

    # Obligaciones de prueba
    obligaciones_seed = [
        (4, "Documentacion y Pruebas",
         "4. Apoyar en la definicion, configuracion, ejecucion "
         "y documentacion del proceso de pruebas..."),
        (5, "Soporte y Mantenimiento",
         "5. Brindar soporte y mantenimiento correctivo y evolutivo "
         "de los sistemas de informacion..."),
        (6, "Gestion de Requerimientos",
         "6. Apoyar en la gestion de requerimientos funcionales y no funcionales..."),
    ]
    cursor.executemany(
        "INSERT INTO obligaciones (numero, titulo, descripcion_oficial) VALUES (?, ?, ?)",
        obligaciones_seed,
    )

    # Ruta y proyecto por defecto para actividades sin aplicativo
    cursor.execute(
        "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
        ("ruta_default_sin_app", "Gesti\u00f3n OTI Team\\Gesti\u00f3n OTI\\2026\\Sprint Marzo 2026"),
    )
    cursor.execute(
        "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
        ("proyecto_default", "Gesti\u00f3n OTI"),
    )

    conexion.commit()
    conexion.close()
    print(f"[OK] Base de datos reestructurada en: {DB_PATH}")


if __name__ == "__main__":
    reestructurar_base_datos()