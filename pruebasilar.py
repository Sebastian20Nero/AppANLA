import requests
from requests.auth import HTTPBasicAuth
import urllib3
import json

# 1. Ignorar advertencias de certificados SSL no verificados (común en redes internas)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# 2. Configuración de la conexión
url = "https://orion-solarwinds.anla.gov.co:17774/SolarWinds/InformationService/v3/Json/Query"
query = "SELECT EngineID, ServerName, IP FROM Orion.Engines"

# Credenciales
username = "TU_USUARIO"
password = "TU_CONTRASEÑA"

def consultar_solarwinds():
    try:
        # Enviamos la consulta vía GET con parámetros
        response = requests.get(
            url,
            params={'query': query},
            auth=HTTPBasicAuth(username, password),
            verify=False,  # Cambiar a True si el servidor tiene un certificado SSL válido
            timeout=10
        )

        # 3. Validación de la respuesta
        if response.status_code == 200:
            print("✅ Conexión exitosa. Datos recibidos:")
            data = response.json()
            # Imprimir de forma legible
            print(json.dumps(data, indent=4))
        else:
            print(f"❌ Error {response.status_code}: {response.text}")

    except requests.exceptions.ConnectionError:
        print("⚠️ Error de conexión: Asegúrate de estar conectado a la VPN o red interna de la entidad.")
    except Exception as e:
        print(f"⚠️ Ocurrió un error inesperado: {e}")

if __name__ == "__main__":
    consultar_solarwinds()