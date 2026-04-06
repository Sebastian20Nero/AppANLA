"""Actualizar rutas de sprint con las rutas correctas descubiertas de Azure."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import db_manager

# Actualizar SILA
db_manager.ejecutar(
    "UPDATE aplicativos SET proyecto_azure=?, ruta_sprint_azure=? WHERE nombre=?",
    ("SILA", r"SILA\Soporte\2026\Marzo 2026", "SILA"),
)
print("[OK] SILA actualizado")

# Actualizar GIC
db_manager.ejecutar(
    "UPDATE aplicativos SET proyecto_azure=?, ruta_sprint_azure=? WHERE nombre=?",
    ("GIC", r"GIC\GPT\Sprint Febrero 2026", "GIC"),
)
print("[OK] GIC actualizado")

# Actualizar ruta por defecto (Gestion OTI)
db_manager.ejecutar(
    "UPDATE configuraciones SET valor=? WHERE clave='ruta_default_sin_app'",
    (r"Gesti\u00f3n OTI\2026\Sprint Marzo 2026",),
)
db_manager.ejecutar(
    "UPDATE configuraciones SET valor=? WHERE clave='proyecto_default'",
    ("Gesti\u00f3n OTI",),
)
print("[OK] Ruta por defecto actualizada")

# Verificar
df = db_manager.obtener_datos("SELECT id, nombre, proyecto_azure, ruta_sprint_azure FROM aplicativos")
print("\n=== Aplicativos ===")
print(df.to_string())

df2 = db_manager.obtener_datos("SELECT clave, valor FROM configuraciones")
print("\n=== Configuraciones ===")
print(df2.to_string())
