"""
Módulo para subir archivos a SharePoint Online.

Usa MSAL (Microsoft Authentication Library) con device code flow
para autenticarse con SharePoint. Compatible con MFA y cuentas federadas.
"""
import os
import sys
import json

import requests as http_requests
import msal

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

# Client ID de Microsoft Office (pre-instalado en todos los tenants de M365)
OFFICE_CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c"


def sharepoint_disponible():
    """Retorna True si las dependencias están instaladas."""
    return True


def obtener_token_device_flow(site_url=""):
    """
    Inicia el flujo de device code para autenticarse con SharePoint.
    Extrae el tenant del site_url.
    
    Retorna (flow_dict, error_msg).
    """
    # Extraer tenant del site URL (ej: anla.sharepoint.com -> anla.onmicrosoft.com)
    tenant = "organizations"
    if site_url:
        from urllib.parse import urlparse
        parsed = urlparse(site_url)
        hostname = parsed.hostname or ""
        if ".sharepoint.com" in hostname:
            tenant_name = hostname.split(".sharepoint.com")[0]
            tenant = f"{tenant_name}.onmicrosoft.com"

    authority = f"https://login.microsoftonline.com/{tenant}"
    app = msal.PublicClientApplication(
        OFFICE_CLIENT_ID,
        authority=authority,
    )

    # Intentar token cacheado primero
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(
            scopes=["https://graph.microsoft.com/.default"],
            account=accounts[0],
        )
        if result and "access_token" in result:
            return {"access_token": result["access_token"], "_tenant": tenant}, None

    # Iniciar device code flow
    flow = app.initiate_device_flow(
        scopes=["https://graph.microsoft.com/Sites.ReadWrite.All",
                "https://graph.microsoft.com/Files.ReadWrite.All"]
    )
    if "user_code" not in flow:
        error_detail = flow.get("error_description", flow.get("error", json.dumps(flow)))
        return None, f"Error iniciando autenticación: {error_detail}"

    flow["_tenant"] = tenant
    return flow, None


def completar_autenticacion(flow):
    """
    Completa el flujo de autenticación después de que el usuario ingresó el código.
    
    Retorna (access_token, error_msg).
    """
    tenant = flow.get("_tenant", "organizations")
    authority = f"https://login.microsoftonline.com/{tenant}"
    app = msal.PublicClientApplication(
        OFFICE_CLIENT_ID,
        authority=authority,
    )

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        return result["access_token"], None
    else:
        error = result.get("error_description", result.get("error", "Error desconocido"))
        return None, error


def subir_archivo_graph(access_token, site_url, carpeta_destino, ruta_archivo):
    """
    Sube un archivo a SharePoint usando Microsoft Graph API.
    
    Args:
        access_token: Token de acceso OAuth2
        site_url: URL del sitio (ej: https://anla.sharepoint.com/sites/OTI)
        carpeta_destino: Ruta de la carpeta (ej: Documentos compartidos/Obligaciones/Marzo)
        ruta_archivo: Ruta local del archivo

    Returns:
        (exito, mensaje)
    """
    nombre = os.path.basename(ruta_archivo)

    if not os.path.exists(ruta_archivo):
        return False, "Archivo no encontrado"

    # Extraer hostname y site path del URL
    from urllib.parse import urlparse
    parsed = urlparse(site_url)
    hostname = parsed.hostname  # anla.sharepoint.com
    site_path = parsed.path.rstrip("/")  # /sites/OTI

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/octet-stream",
    }

    # Construir URL de Graph API para subir archivo
    # PUT /sites/{hostname}:/{site-path}:/drive/root:/{folder}/{filename}:/content
    graph_url = (
        f"https://graph.microsoft.com/v1.0/sites/{hostname}:{site_path}:"
        f"/drive/root:/{carpeta_destino}/{nombre}:/content"
    )

    try:
        with open(ruta_archivo, "rb") as f:
            contenido = f.read()

        response = http_requests.put(graph_url, headers=headers, data=contenido)
        
        if response.status_code in (200, 201):
            return True, "OK"
        else:
            error_body = response.text[:300]
            return False, f"HTTP {response.status_code}: {error_body}"

    except Exception as e:
        return False, str(e)[:200]


def subir_archivos_sharepoint(access_token, site_url, carpeta_destino, archivos):
    """
    Sube una lista de archivos a SharePoint usando Graph API.

    Args:
        access_token: Token OAuth2
        site_url: URL del sitio SharePoint
        carpeta_destino: Carpeta destino en SharePoint
        archivos: Lista de rutas locales

    Returns:
        Lista de tuplas (nombre_archivo, exito, mensaje)
    """
    resultados = []
    for ruta in archivos:
        nombre = os.path.basename(ruta)
        ok, msg = subir_archivo_graph(access_token, site_url, carpeta_destino, ruta)
        resultados.append((nombre, ok, msg))
        if ok:
            print(f"   [OK] Subido: {nombre}")
        else:
            print(f"   [ERROR] {nombre}: {msg}")
    return resultados
