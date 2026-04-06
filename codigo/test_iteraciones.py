"""Listar iteraciones de GIC y SILA."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import AZURE_PAT, AZURE_ORGANIZATION

import base64, requests

enc = base64.b64encode(f":{AZURE_PAT}".encode()).decode()
h = {"Authorization": f"Basic {enc}", "Content-Type": "application/json"}

def show(node, prefix=""):
    name = node.get("name", "")
    path = node.get("path", "")
    if path:
        # Quitar el prefijo \Iteration\ para mostrar la ruta usable
        clean = path.replace("\\Iteration", "").lstrip("\\")
        print(f"{prefix}{name}  =>  {clean}")
    for c in node.get("children", []):
        show(c, prefix + "  ")

for proj in ["GIC", "SILA"]:
    print(f"\n=== Iteraciones {proj} ===")
    r = requests.get(
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proj}/_apis/wit/classificationnodes/Iterations?$depth=5&api-version=7.1",
        headers=h, timeout=10
    )
    if r.status_code == 200:
        show(r.json())
    else:
        print(f"Error {r.status_code}: {r.text[:200]}")
