"""
Migración: agregar columna proyecto_azure a aplicativos y proyecto_default a configuraciones.
Ejecutar desde la raíz: python codigo/migrar_proyecto_azure.py
"""
import sqlite3
import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import DB_PATH

conn = sqlite3.connect(str(DB_PATH))
cursor = conn.cursor()

# 1. Agregar columna proyecto_azure a aplicativos (si no existe)
try:
    cursor.execute("ALTER TABLE aplicativos ADD COLUMN proyecto_azure TEXT DEFAULT ''")
    print("[OK] Columna 'proyecto_azure' agregada a aplicativos.")
except Exception as e:
    if "duplicate column" in str(e).lower():
        print("[INFO] Columna 'proyecto_azure' ya existe.")
    else:
        print(f"[WARN] {e}")

# 2. Agregar proyecto_default a configuraciones (si no existe)
try:
    cursor.execute(
        "INSERT INTO configuraciones (clave, valor) VALUES (?, ?)",
        ("proyecto_default", ""),
    )
    print("[OK] Configuración 'proyecto_default' creada.")
except Exception as e:
    if "UNIQUE" in str(e).upper():
        print("[INFO] Configuración 'proyecto_default' ya existe.")
    else:
        print(f"[WARN] {e}")

conn.commit()
conn.close()
print("[OK] Migración completada.")
