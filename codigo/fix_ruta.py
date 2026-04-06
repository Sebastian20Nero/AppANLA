# -*- coding: utf-8 -*-
"""Fix ruta por defecto con caracter correcto."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import db_manager

ruta = "Gesti\u00f3n OTI\\2026\\Sprint Marzo 2026"
db_manager.ejecutar(
    "UPDATE configuraciones SET valor=? WHERE clave='ruta_default_sin_app'",
    (ruta,),
)
df = db_manager.obtener_datos("SELECT clave, valor FROM configuraciones")
for _, row in df.iterrows():
    print(f"  {row['clave']} = {row['valor']}")
print("OK")
