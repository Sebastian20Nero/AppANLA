"""Script para migrar la BD: agrega columna area_path_azure a aplicativos."""
import sqlite3
import os

db_path = os.path.join(os.path.dirname(__file__), '..', 'db', 'gestion_obligaciones.db')
db_path = os.path.normpath(db_path)

print(f"Conectando a: {db_path}")
conn = sqlite3.connect(db_path)
cursor = conn.cursor()

# Verificar si la columna ya existe
cursor.execute("PRAGMA table_info(aplicativos)")
columnas = [row[1] for row in cursor.fetchall()]
print(f"Columnas actuales: {columnas}")

if 'area_path_azure' not in columnas:
    cursor.execute("ALTER TABLE aplicativos ADD COLUMN area_path_azure TEXT DEFAULT ''")
    conn.commit()
    print("✅ Columna 'area_path_azure' agregada exitosamente.")
else:
    print("ℹ️ La columna 'area_path_azure' ya existe, no se requiere cambio.")

# Actualizar SILA con el area path correcto si existe
cursor.execute("SELECT id, nombre FROM aplicativos WHERE nombre LIKE '%SILA%'")
apps_sila = cursor.fetchall()
if apps_sila:
    print(f"\nAplicativos encontrados con 'SILA': {apps_sila}")
    for app_id, app_nombre in apps_sila:
        cursor.execute(
            "UPDATE aplicativos SET area_path_azure=? WHERE id=?",
            ("SILA\\Soporte SILA Team", app_id)
        )
    conn.commit()
    print(f"✅ Area path 'SILA\\Soporte SILA Team' asignado a los aplicativos SILA.")
else:
    print("\nℹ️ No se encontraron aplicativos con nombre 'SILA'. Actualiza el area path desde la UI.")

# Verificar resultado
cursor.execute("SELECT id, nombre, proyecto_azure, ruta_sprint_azure, area_path_azure FROM aplicativos")
for row in cursor.fetchall():
    print(f"  ID={row[0]} | nombre={row[1]} | proyecto={row[2]} | sprint={row[3]} | area_path={row[4]}")

conn.close()
