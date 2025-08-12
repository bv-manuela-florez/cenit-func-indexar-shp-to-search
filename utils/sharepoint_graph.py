import requests
import os
# Parámetros de autenticación (puedes parametrizar o usar variables de entorno si lo prefieres)
TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SCOPE = "https://graph.microsoft.com/.default"
DOMINIO = os.getenv("SHAREPOINT_DOMAIN")
SITE = os.getenv("SHAREPOINT_SITE")

def get_access_token():
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    headers = {"Content-Type": "application/x-www-form-urlencoded"}
    data = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "grant_type": "client_credentials",
        "scope": SCOPE
    }
    resp = requests.post(url, headers=headers, data=data)
    resp.raise_for_status()
    return resp.json()["access_token"]

def get_site_id(access_token, site_url=f"{DOMINIO}.sharepoint.com:/sites/{SITE}"):
    url = f"https://graph.microsoft.com/v1.0/sites/{site_url}"
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.json()["id"]

def get_drive_id(access_token, site_id):
    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    drives = resp.json().get("value", [])
    if drives:
        return drives[0]["id"]
    return None

def list_drive_folder(access_token, drive_id, folder_path="/Bot Comunicaciones", parent_path="", file_counter=None):
    if file_counter is None:
        file_counter = {"count": 0}
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:{folder_path}:/children"
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    items = resp.json().get("value", [])
    for item in items:
        item_path = f"{parent_path}/{item['name']}".lstrip("/")
        if "folder" in item:
            print(f"Carpeta: {item_path}")
            subfolder_path = f"{folder_path}/{item['name']}"
            list_drive_folder(access_token, drive_id, subfolder_path, item_path, file_counter)
        else:
            print(f"Archivo: {item_path}")
            file_counter["count"] += 1
    return file_counter["count"]

if __name__ == "__main__":
    token = get_access_token()
    print("Access token obtenido correctamente.")
    site_id = get_site_id(token)
    print("Site id:", site_id)
    drive_id = get_drive_id(token, site_id)
    print("Drive id:", drive_id)
    print("Contenido de la carpeta 'Bot Comunicaciones':")
    total_files = list_drive_folder(token, drive_id, "/Bot Comunicaciones")
    print(f"Total de archivos encontrados: {total_files}")
