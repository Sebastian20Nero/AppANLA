"""Test rapido de conexion a Azure DevOps."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from config import AZURE_PAT, AZURE_ORGANIZATION

import base64, requests

enc = base64.b64encode(f":{AZURE_PAT}".encode()).decode()
headers = {"Authorization": f"Basic {enc}", "Content-Type": "application/json"}

print(f"PAT: {AZURE_PAT[:10]}...{AZURE_PAT[-5:]}")
print(f"Org: {AZURE_ORGANIZATION}")
print()

# Test 1: Listar proyectos
print("=== Test 1: Listar proyectos ===")
try:
    r = requests.get(
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/_apis/projects?api-version=7.1",
        headers=headers, timeout=10
    )
    print(f"Status: {r.status_code}")
    if r.status_code == 200:
        for p in r.json().get("value", []):
            print(f"  - {p['name']}")
    else:
        print(f"Body: {r.text[:300]}")
except Exception as e:
    print(f"Error: {e}")

print()

# Test 2: WIQL en proyecto SILA
print("=== Test 2: WIQL en SILA ===")
try:
    query = "SELECT [System.Id], [System.Title] FROM WorkItems WHERE [System.WorkItemType] = 'Product Backlog Item' ORDER BY [System.CreatedDate] DESC"
    r = requests.post(
        f"https://dev.azure.com/{AZURE_ORGANIZATION}/SILA/_apis/wit/wiql?api-version=7.1",
        headers={**headers, "Content-Type": "application/json"},
        json={"query": query}, timeout=10
    )
    print(f"Status: {r.status_code}")
    if r.status_code == 200:
        items = r.json().get("workItems", [])
        print(f"Work Items encontrados: {len(items)}")
        for wi in items[:5]:
            print(f"  - ID: {wi['id']}")
    else:
        print(f"Body: {r.text[:300]}")
except Exception as e:
    print(f"Error: {e}")
