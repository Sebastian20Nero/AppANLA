"""
Configuración centralizada del proyecto CargueObligaciones.
Todas las rutas y constantes globales se definen aquí.
"""
import os
from pathlib import Path

# Directorio raíz del proyecto (donde está este archivo)
BASE_DIR = Path(__file__).resolve().parent

# Base de datos
DB_PATH = BASE_DIR / "db" / "gestion_obligaciones.db"

# Carpeta de evidencias / archivos de obligaciones
EVIDENCIAS_DIR = BASE_DIR / "archivosObligaciones"

# Azure DevOps
AZURE_ORGANIZATION = "anla-gov"
AZURE_API_VERSION = "7.1"
AZURE_PAT = os.environ.get("AZURE_PAT", "")
AZURE_USER_EMAIL = os.environ.get("AZURE_USER_EMAIL", "jpatino@anla.gov.co")

# Tipo de Work Item padre en Azure DevOps
AZURE_TIPO_PADRE = "Product Backlog Item"
