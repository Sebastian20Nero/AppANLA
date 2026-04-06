"""
Orquestador para crear y gestionar Work Items en Azure DevOps.

Provee funciones para:
- Buscar PBIs del usuario en un sprint
- Crear Tasks bajo un PBI padre
- Subir evidencias a Work Items

Requiere la variable de entorno AZURE_PAT con el Personal Access Token.
"""
import base64
import json
import os
import sys

import requests

# Permitir importar config.py desde la raíz del proyecto
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import (
    AZURE_ORGANIZATION,
    AZURE_API_VERSION,
    AZURE_PAT,
    AZURE_USER_EMAIL,
    AZURE_TIPO_PADRE,
)


# ==========================================
# 🔐 AUTENTICACIÓN
# ==========================================

def _get_headers(content_type="application/json-patch+json"):
    """Genera los headers de autenticación bajo demanda."""
    if not AZURE_PAT:
        raise ValueError(
            "❌ No se encontró el Personal Access Token de Azure. "
            "Configúralo como variable de entorno: set AZURE_PAT=tu_token"
        )
    encoded = base64.b64encode(f":{AZURE_PAT}".encode()).decode()
    return {
        "Content-Type": content_type,
        "Authorization": f"Basic {encoded}",
    }


def azure_disponible():
    """Retorna True si el PAT está configurado."""
    return bool(AZURE_PAT)


# ==========================================
# 🔍 CONSULTAS
# ==========================================

def obtener_proyectos():
    """Retorna lista de nombres de proyectos disponibles en la organización."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}"
        f"/_apis/projects?api-version={AZURE_API_VERSION}&$top=100"
    )
    try:
        response = requests.get(url, headers=_get_headers(content_type="application/json"))
        response.raise_for_status()
        proyectos = response.json().get("value", [])
        return sorted([p["name"] for p in proyectos])
    except requests.exceptions.RequestException as e:
        print(f"   [WARN] Error obteniendo proyectos: {e}")
        return []


def obtener_iteraciones(proyecto):
    """Retorna lista de iteraciones (sprints) del proyecto, con su path completo."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/work/teamsettings/iterations?api-version={AZURE_API_VERSION}"
    )
    try:
        response = requests.get(url, headers=_get_headers(content_type="application/json"))
        response.raise_for_status()
        iteraciones = response.json().get("value", [])
        return [{"nombre": it["name"], "path": it["path"].lstrip("\\")} for it in iteraciones]
    except requests.exceptions.RequestException as e:
        print(f"   [WARN] Error obteniendo iteraciones: {e}")
        return []

def ejecutar_wiql(proyecto, query):
    """Ejecuta una consulta WIQL para buscar Work Items existentes."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/wiql?api-version={AZURE_API_VERSION}"
    )
    try:
        response = requests.post(
            url,
            headers=_get_headers(content_type="application/json"),
            json={"query": query},
        )
        response.raise_for_status()
        return response.json().get("workItems", [])
    except requests.exceptions.RequestException as e:
        resp_text = getattr(e, 'response', None)
        body = resp_text.text[:300] if resp_text is not None else ''
        print(f"   [WARN] Error en consulta WIQL: {e} | {body}")
        return []


def obtener_pbis_usuario(proyecto, iteracion):
    """
    Busca los PBIs (Product Backlog Items) asignados al usuario
    en el sprint/iteración indicado.
    Retorna lista de dicts: [{"id": 123, "titulo": "..."}, ...]
    """
    # Buscar PBIs en la iteración (asignados a mí o creados por mí)
    filtro_usuario = ""
    if AZURE_USER_EMAIL:
        filtro_usuario = f"AND ([System.AssignedTo] = '{AZURE_USER_EMAIL}' OR [System.CreatedBy] = '{AZURE_USER_EMAIL}')"

    query = f"""
        SELECT [System.Id], [System.Title]
        FROM WorkItems
        WHERE [System.WorkItemType] = '{AZURE_TIPO_PADRE}'
        AND [System.IterationPath] UNDER '{iteracion}'
        {filtro_usuario}
        ORDER BY [System.CreatedDate] DESC
    """
    resultados = ejecutar_wiql(proyecto, query)

    if not resultados:
        return []

    # Obtener detalles de cada Work Item
    ids = [str(wi["id"]) for wi in resultados[:20]]  # Limitar a 20
    ids_str = ",".join(ids)
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems?ids={ids_str}"
        f"&fields=System.Id,System.Title,System.State"
        f"&api-version={AZURE_API_VERSION}"
    )
    try:
        response = requests.get(
            url,
            headers=_get_headers(content_type="application/json"),
        )
        response.raise_for_status()
        items = response.json().get("value", [])
        return [
            {
                "id": item["id"],
                "titulo": item["fields"]["System.Title"],
                "estado": item["fields"].get("System.State", ""),
            }
            for item in items
        ]
    except requests.exceptions.RequestException as e:
        print(f"   [WARN] Error obteniendo detalles de PBIs: {e}")
        return []


# ==========================================
# CREAR / ACTUALIZAR
# ==========================================

def buscar_o_crear_work_item(proyecto, tipo, titulo, iteracion, id_padre=None,
                              descripcion=None, usuario_email=None, area_path=None):
    """Busca un Work Item por título e iteración. Si no existe, lo crea."""
    # 1. Validar si ya existe (evita duplicados)
    query = f"""
        SELECT [System.Id] FROM WorkItems
        WHERE [System.Title] = '{titulo}'
        AND [System.IterationPath] = '{iteracion}'
        AND [System.WorkItemType] = '{tipo}'
    """
    resultados = ejecutar_wiql(proyecto, query)

    if resultados:
        return resultados[0]["id"], False  # False = no es nuevo

    # 2. Preparar payload para creación
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems/${tipo}?api-version={AZURE_API_VERSION}"
    )
    payload = [
        {"op": "add", "path": "/fields/System.Title", "value": titulo},
        {"op": "add", "path": "/fields/System.IterationPath", "value": iteracion},
    ]

    # Agregar Area Path si se provee (ej. "SILA\\Soporte SILA Team")
    if area_path:
        payload.append(
            {"op": "add", "path": "/fields/System.AreaPath", "value": area_path}
        )

    # Agregar descripción si se provee
    if descripcion:
        payload.append(
            {"op": "add", "path": "/fields/System.Description", "value": descripcion}
        )

    # Asignar al usuario si se provee email
    if usuario_email:
        payload.append(
            {"op": "add", "path": "/fields/System.AssignedTo", "value": usuario_email}
        )

    # Si es una Task con padre, agregar la relación jerárquica
    if id_padre:
        payload.append({
            "op": "add",
            "path": "/relations/-",
            "value": {
                "rel": "System.LinkTypes.Hierarchy-Reverse",
                "url": (
                    f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
                    f"/_apis/wit/workitems/{id_padre}"
                ),
                "attributes": {"comment": "Vinculado automáticamente"},
            },
        })

    # 3. Ejecutar creación
    try:
        response = requests.post(url, headers=_get_headers(), data=json.dumps(payload))
        response.raise_for_status()
        return response.json()["id"], True  # True = es nuevo
    except requests.exceptions.RequestException as e:
        resp_text = getattr(e, 'response', None)
        body = resp_text.text[:300] if resp_text is not None else ''
        print(f"   [ERROR] Error creando {tipo}: {e} | {body}")
        return None, False


def crear_task_bajo_pbi(proyecto, titulo_task, descripcion, iteracion, id_pbi, usuario_email=None, area_path=None):
    """
    Crea una Task bajo un PBI padre, la marca como Done y la asigna al usuario.
    Retorna (id_task, url_task, error_msg) — error_msg es None si fue exitoso.
    """
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems/$Task?api-version={AZURE_API_VERSION}"
    )
    payload = [
        {"op": "add", "path": "/fields/System.Title", "value": titulo_task},
        {"op": "add", "path": "/fields/System.Description", "value": descripcion},
        {"op": "add", "path": "/fields/System.IterationPath", "value": iteracion},
        {
            "op": "add",
            "path": "/relations/-",
            "value": {
                "rel": "System.LinkTypes.Hierarchy-Reverse",
                "url": (
                    f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
                    f"/_apis/wit/workitems/{id_pbi}"
                ),
                "attributes": {"comment": "Creado por Gestor de Obligaciones"},
            },
        },
    ]

    # Agregar Area Path si se provee (ej. "SILA\\Soporte SILA Team")
    if area_path:
        payload.append({
            "op": "add",
            "path": "/fields/System.AreaPath",
            "value": area_path,
        })

    # Asignar al usuario si se provee email
    if usuario_email:
        payload.append({
            "op": "add",
            "path": "/fields/System.AssignedTo",
            "value": usuario_email,
        })

    print(f"   [DEBUG] Creando Task: proyecto={proyecto}, pbi={id_pbi}, iteracion={iteracion}, area_path={area_path}")
    print(f"   [DEBUG] URL: {url}")
    print(f"   [DEBUG] Payload: {json.dumps(payload, indent=2)}")

    try:
        response = requests.post(url, headers=_get_headers(), data=json.dumps(payload))
        print(f"   [DEBUG] Response status: {response.status_code}")
        print(f"   [DEBUG] Response body: {response.text[:500]}")
        response.raise_for_status()
        data = response.json()
        id_task = data["id"]
        url_task = (
            f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
            f"/_workitems/edit/{id_task}"
        )
        return id_task, url_task, None
    except requests.exceptions.RequestException as e:
        resp_text = getattr(e, 'response', None)
        body = resp_text.text[:500] if resp_text is not None else ''
        error_msg = f"{e} | {body}"
        print(f"   [ERROR] Error creando Task: {error_msg}")
        return None, None, error_msg


def obtener_estado_work_item(proyecto, id_item):
    """Obtiene el estado actual de un Work Item."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems/{id_item}?fields=System.State,System.WorkItemType"
        f"&api-version={AZURE_API_VERSION}"
    )
    try:
        response = requests.get(url, headers=_get_headers(content_type="application/json"))
        if response.status_code == 404:
            return None, None  # Work Item no existe
        response.raise_for_status()
        fields = response.json().get("fields", {})
        return fields.get("System.State", ""), fields.get("System.WorkItemType", "")
    except requests.exceptions.RequestException as e:
        print(f"   [WARN] Error obteniendo estado de WI {id_item}: {e}")
        return None, None


def obtener_estados_tipo(proyecto, tipo_work_item):
    """Consulta los estados válidos para un tipo de Work Item en el proyecto."""
    # Primero necesitamos obtener el processId del proyecto
    url_project = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/_apis/projects/{proyecto}"
        f"?includeCapabilities=true&api-version={AZURE_API_VERSION}"
    )
    try:
        resp = requests.get(url_project, headers=_get_headers(content_type="application/json"))
        resp.raise_for_status()
        project_data = resp.json()
        process_template = project_data.get("capabilities", {}).get("processTemplate", {})
        process_id = process_template.get("templateTypeId", "")
        
        if not process_id:
            print(f"   [WARN] No se encontró processId para el proyecto {proyecto}")
            return []

        # Obtener estados del tipo de work item
        tipo_encoded = tipo_work_item.replace(" ", "%20")
        url_states = (
            f"https://dev.azure.com/{AZURE_ORGANIZATION}/_apis/work/processes/{process_id}"
            f"/workItemTypes/{tipo_encoded}/states?api-version={AZURE_API_VERSION}"
        )
        resp2 = requests.get(url_states, headers=_get_headers(content_type="application/json"))
        
        # Si falla con el nombre directo, intentar buscar el tipo por referencia
        if resp2.status_code != 200:
            # Listar los tipos de work item del processo
            url_types = (
                f"https://dev.azure.com/{AZURE_ORGANIZATION}/_apis/work/processes/{process_id}"
                f"/workItemTypes?api-version={AZURE_API_VERSION}"
            )
            resp_types = requests.get(url_types, headers=_get_headers(content_type="application/json"))
            if resp_types.status_code == 200:
                types_data = resp_types.json().get("value", [])
                for t in types_data:
                    if t.get("name", "").lower() == tipo_work_item.lower():
                        type_ref = t.get("referenceName", "")
                        if type_ref:
                            url_states = (
                                f"https://dev.azure.com/{AZURE_ORGANIZATION}/_apis/work/processes/{process_id}"
                                f"/workItemTypes/{type_ref}/states?api-version={AZURE_API_VERSION}"
                            )
                            resp2 = requests.get(url_states, headers=_get_headers(content_type="application/json"))
                        break

        resp2.raise_for_status()
        states = resp2.json().get("value", [])
        return [{"nombre": s["name"], "categoria": s.get("stateCategory", "")} for s in states]
    except requests.exceptions.RequestException as e:
        resp_text = getattr(e, 'response', None)
        body = resp_text.text[:300] if resp_text is not None else ''
        print(f"   [WARN] Error obteniendo estados: {e} | {body}")
        return []


def cambiar_estado_work_item(proyecto, id_item, nuevo_estado):
    """Cambia el estado de un Work Item. Retorna (exito, error_msg)."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems/{id_item}?api-version={AZURE_API_VERSION}"
    )
    payload = [
        {"op": "add", "path": "/fields/System.State", "value": nuevo_estado},
    ]
    try:
        response = requests.patch(url, headers=_get_headers(), data=json.dumps(payload))
        response.raise_for_status()
        return True, None
    except requests.exceptions.RequestException as e:
        resp_text = getattr(e, 'response', None)
        body = resp_text.text[:300] if resp_text is not None else ''
        error_msg = f"{e} | {body}"
        print(f"   [ERROR] Error cambiando estado WI {id_item}: {error_msg}")
        return False, error_msg


def transicionar_a_done(proyecto, id_item):
    """
    Transiciona un Work Item a 'Done' pasando por estados intermedios si es necesario.
    Intenta primero directo, luego con intermedios.
    Retorna (exito, error_msg).
    """
    estado_actual, tipo = obtener_estado_work_item(proyecto, id_item)
    if estado_actual is None:
        return False, f"Work Item #{id_item} no encontrado (puede haber sido eliminado)"
    
    if estado_actual == "Done":
        return True, None  # Ya está en Done
    
    # Intentar directamente a Done
    ok, err = cambiar_estado_work_item(proyecto, id_item, "Done")
    if ok:
        return True, None
    
    # Si falla directo, intentar secuencias intermedias según estado actual
    secuencias_intermedias = {
        "To Do": ["In Progress", "Done"],
        "New": ["Active", "Done"],
        "Proposed": ["Active", "Done"],
    }
    
    secuencia = secuencias_intermedias.get(estado_actual)
    if not secuencia:
        return False, f"No se pudo cambiar de '{estado_actual}' a 'Done': {err}"
    
    for estado in secuencia:
        ok2, err2 = cambiar_estado_work_item(proyecto, id_item, estado)
        if not ok2 and estado == secuencia[-1]:
            return False, f"No se pudo transicionar de '{estado_actual}' a '{estado}': {err2}"
    
    return True, None


def actualizar_work_item(proyecto, id_item, descripcion, estado="Done"):
    """Inyecta la descripción y cambia el estado del Work Item."""
    url = (
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
        f"/_apis/wit/workitems/{id_item}?api-version={AZURE_API_VERSION}"
    )
    payload = [
        {"op": "add", "path": "/fields/System.Description", "value": descripcion},
        {"op": "add", "path": "/fields/System.State", "value": estado},
    ]
    try:
        response = requests.patch(url, headers=_get_headers(), data=json.dumps(payload))
        response.raise_for_status()
        return True
    except requests.exceptions.RequestException as e:
        print(f"   [ERROR] Error actualizando Work Item {id_item}: {e}")
        return False


def subir_evidencias_a_task(proyecto, id_tarea, rutas_archivos):
    """Sube múltiples archivos y los adjunta a la tarea."""
    resultados = []
    for ruta in rutas_archivos:
        if not os.path.exists(str(ruta)):
            resultados.append((ruta, False, "Archivo no encontrado"))
            continue

        nombre_archivo = os.path.basename(ruta)
        upload_url = (
            f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
            f"/_apis/wit/attachments?fileName={nombre_archivo}&api-version={AZURE_API_VERSION}"
        )

        try:
            with open(ruta, "rb") as file:
                upload_response = requests.post(
                    upload_url,
                    headers=_get_headers(content_type="application/octet-stream"),
                    data=file,
                )
                upload_response.raise_for_status()

            attachment_url = upload_response.json()["url"]

            # Vincular a la Task
            link_url = (
                f"https://dev.azure.com/{AZURE_ORGANIZATION}/{proyecto}"
                f"/_apis/wit/workitems/{id_tarea}?api-version={AZURE_API_VERSION}"
            )
            link_payload = [{
                "op": "add",
                "path": "/relations/-",
                "value": {"rel": "AttachedFile", "url": attachment_url},
            }]
            requests.patch(link_url, headers=_get_headers(), data=json.dumps(link_payload))
            resultados.append((nombre_archivo, True, "OK"))

        except requests.exceptions.RequestException as e:
            resultados.append((nombre_archivo, False, str(e)))

    return resultados