import logging
import base64
import azure.functions as func
from PyPDF2 import PdfReader
import requests
import openai
from azure.core.credentials import AzureKeyCredential
from azure.search.documents import SearchClient
from msal import ConfidentialClientApplication
import os
from urllib.parse import unquote
from azure.cognitiveservices.vision.computervision import ComputerVisionClient
from msrest.authentication import CognitiveServicesCredentials
import tempfile
import json
import datetime
from azure.storage.blob import BlobServiceClient
from PIL import Image  # <-- Añadido para redimensionar imágenes
from utils.sharepoint_graph import (
    get_access_token,
    get_site_id,
    get_drive_id,
    list_drive_folder
)
import time

# --- Configuración de Azure Cognitive Search ---
admin_key = os.getenv("AZURE_SEARCH_ADMIN_KEY")
index_name = os.getenv("AZURE_SEARCH_INDEX_NAME")
endpoint = os.getenv("AZURE_SEARCH_ENDPOINT")

settings_path = os.path.join(os.path.dirname(__file__), "local.settings.json")
if (not all([admin_key, index_name, endpoint])) and os.path.exists(settings_path):
    with open(settings_path, "r", encoding="utf-8") as f:
        settings = json.load(f)
        values = settings.get("Values", {})
        admin_key = admin_key or values.get("AZURE_SEARCH_ADMIN_KEY")
        index_name = index_name or values.get("AZURE_SEARCH_INDEX_NAME")
        endpoint = endpoint or values.get("AZURE_SEARCH_ENDPOINT")

if not all([admin_key, index_name, endpoint]):
    raise EnvironmentError("AZURE_SEARCH_ADMIN_KEY, AZURE_SEARCH_INDEX_NAME y AZURE_SEARCH_ENDPOINT deben estar definidos y no vacíos.")

search_client = SearchClient(endpoint=endpoint, index_name=index_name, credential=AzureKeyCredential(str(admin_key)))

# --- Configuración de Azure AD para obtener el token dinámico ---
client_id = os.getenv("AZURE_CLIENT_ID")
client_secret = os.getenv("AZURE_CLIENT_SECRET")
tenant_id = os.getenv("AZURE_TENANT_ID")
authority = f"https://login.microsoftonline.com/{tenant_id}"
scope = ["https://graph.microsoft.com/.default"]

openai.api_type = "azure"
openai.api_base = os.getenv("AZURE_OPENAI_ENDPOINT")
openai.api_version = "2024-02-01"
openai.api_key = os.getenv("AZURE_OPENAI_API_KEY")

# --- Configuración de Azure Blob Storage ---
AZURE_STORAGE_ACCOUNT = os.getenv("AZURE_STORAGE_ACCOUNT") or "stmanuelaflo165722096456"
AZURE_STORAGE_KEY = os.getenv("AZURE_STORAGE_KEY")
AZURE_STORAGE_CONTAINER = os.getenv("AZURE_STORAGE_CONTAINER") or "onedrive-files"

# Leer credenciales de local.settings.json si no están en el entorno
if not AZURE_STORAGE_KEY:
    settings_path = os.path.join(os.path.dirname(__file__), "local.settings.json")
    if os.path.exists(settings_path):
        with open(settings_path, "r", encoding="utf-8") as f:
            settings = json.load(f)
            values = settings.get("Values", {})
            AZURE_STORAGE_KEY = values.get("AZURE_STORAGE_KEY")

if not AZURE_STORAGE_KEY:
    raise EnvironmentError("AZURE_STORAGE_KEY debe estar definido y no vacío.")

blob_service_client = BlobServiceClient(
    f"https://{AZURE_STORAGE_ACCOUNT}.blob.core.windows.net",
    credential=AZURE_STORAGE_KEY
)
container_client = blob_service_client.get_container_client(AZURE_STORAGE_CONTAINER)
try:
    container_client.create_container()
except Exception:
    pass  # Ya existe

# --- Funciones auxiliares ---
def get_access_token():
    """
    Obtiene un token de acceso de Azure AD usando MSAL para autenticarse contra Microsoft Graph.
    """
    app = ConfidentialClientApplication(client_id, authority=authority, client_credential=client_secret)
    result = app.acquire_token_for_client(scopes=scope)
    if "access_token" in result:
        return result["access_token"]
    else:
        raise Exception(f"Error al obtener el token: {result.get('error_description')}")

def get_file_metadata(site_id, drive_id, file_path, access_token):
    """
    Recupera los metadatos de un archivo específico en OneDrive/SharePoint usando Microsoft Graph.
    Devuelve un diccionario con tipo de contenido, fecha de modificación, tamaño y URL de descarga.
    """
    logging.info(f"Obteniendo metadatos para site_id={site_id}, drive_id={drive_id}, file_path={file_path}")
    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root:/{file_path}"
    headers = {"Authorization": f"Bearer {access_token}"}
    response = requests.get(url, headers=headers)
    logging.debug(f"Request URL: {url}")
    logging.debug(f"Response status: {response.status_code}, body: {response.text}")
    if response.status_code == 200:
        data = response.json()
        metadata = {
            "content_type": data["file"]["mimeType"],
            "last_modified": data["lastModifiedDateTime"],
            "size": data["size"],
            "download_url": data["@microsoft.graph.downloadUrl"]
        }
        logging.info(f"Metadatos obtenidos correctamente para {file_path}: {metadata}")
        return metadata
    else:
        logging.error(f"Error al obtener metadatos del archivo: {response.status_code} {response.text}")
        return None

def chunk_text(content, chunk_size=500):
    """
    Divide un texto largo en fragmentos más pequeños de tamaño chunk_size.
    """
    return [content[i:i + chunk_size] for i in range(0, len(content), chunk_size)]

def extract_text_with_azure_ocr(image_path):
    """
    Extrae texto de una imagen usando Azure Computer Vision OCR.
    """
    time.sleep(3.1)  # Limita a ~19 llamadas por minuto para evitar el 429 en F0
    endpoint = os.getenv("AZURE_CV_ENDPOINT")
    api_key = os.getenv("AZURE_CV_KEY")
    client = ComputerVisionClient(endpoint, CognitiveServicesCredentials(api_key))
    with open(image_path, "rb") as image_stream:
        ocr_result = client.recognize_printed_text_in_stream(image=image_stream, language="es")
        text = ""
        for region in ocr_result.regions:
            for line in region.lines:
                text += " ".join([word.text for word in line.words]) + "\n"
        return text.strip()

def extract_pdf_content(download_url):
    """
    Descarga un archivo PDF desde una URL y extrae el texto de cada página usando PyMuPDF.
    Devuelve una lista de textos, uno por página.
    """
    headers = {"Accept": "application/pdf"}
    response = requests.get(download_url, headers=headers)
    if response.status_code == 200:
        # Elimina guardar el PDF en Azure Blob Storage
        # temp_pdf_blob = "temp/temp.pdf"
        # write_blob_file(temp_pdf_blob, response.content)
        page_chunks = []
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_pdf:
            temp_pdf.write(response.content)
            temp_pdf_path = temp_pdf.name
        reader = PdfReader(temp_pdf_path)
        page_chunks = [page.extract_text() or "" for page in reader.pages]
        os.remove(temp_pdf_path)
        # Opcional: eliminar el blob temporal si lo deseas
        # container_client.delete_blob(temp_pdf_blob)
        return page_chunks
    else:
        logging.error(f"Error al descargar el documento: {response.status_code} {response.text}")
        return []

def generate_embeddings(chunks, deployment_id="text-embedding-3-large"):
    embeddings = []
    for chunk in chunks:
        # Para openai>=1.0.0
        response = openai.Embedding.create(
            deployment_id=deployment_id,
            input=chunk
        )
        embeddings.append(response.data[0].embedding)
    return embeddings


def index_file(document_url, file_path, content_type, metadata, download_url):
    """
    Indexa un archivo en Azure Cognitive Search.
    Dependiendo del tipo de archivo, extrae el contenido (texto o metadatos), genera embeddings y sube los fragmentos al índice.
    """
    logging.info(f"Content-Type recibido para {file_path}: {content_type}")

    # Construir la URL de la carpeta a partir del file_path
    sharepoint_base = os.getenv("SHAREPOINT_HOSTNAME")
    sharepoint_site = os.getenv("SHAREPOINT_SITE")
    # El path de carpeta es el file_path sin el nombre del archivo
    folder_rel_path = os.path.dirname(file_path)
    # Codificar espacios y caracteres especiales para URL
    from urllib.parse import quote
    folder_rel_path_url = quote(folder_rel_path.replace("\\", "/"))
    # Construir la URL base de Documentos compartidos (ajusta si tu librería usa otro root)
    folder_url = f"https://{sharepoint_base}/sites/{sharepoint_site}/Documentos%20compartidos/{folder_rel_path_url}" if folder_rel_path else ""

    if content_type == "application/pdf":
        chunks = extract_pdf_content(download_url)
    elif content_type in ["image/png", "image/jpeg", "image/jpg"]:
        response = requests.get(download_url, timeout=10)
        if response.status_code == 200:
            try:
                # Elimina guardar la imagen en Azure Blob Storage
                # temp_image_blob = f"temp/{os.path.basename(file_path)}"
                # write_blob_file(temp_image_blob, response.content)
                with tempfile.NamedTemporaryFile(delete=False, suffix=".jpg") as temp_image:
                    temp_image.write(response.content)
                    temp_image_path = temp_image.name

                # --- Redimensionar/comprimir imagen si es necesario ---
                processed_image_path = resize_and_compress_image_if_needed(temp_image_path)

                content = extract_text_with_azure_ocr(processed_image_path)
                if not content.strip():
                    # Si no hay texto, usar el nombre del archivo
                    content = os.path.basename(file_path)
                    chunks = [content]
                else:
                    chunks = chunk_text(content)
            finally:
                if os.path.exists(temp_image_path):
                    os.remove(temp_image_path)
                if processed_image_path != temp_image_path and os.path.exists(processed_image_path):
                    os.remove(processed_image_path)
                # Opcional: eliminar el blob temporal si lo deseas
                # container_client.delete_blob(temp_image_blob)
        else:
            logging.error(f"Error al descargar la imagen: {response.status_code} {response.text}")
            return
    elif content_type.startswith("video/") or content_type in [
        "application/vnd.ms-powerpoint",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    ]:
        # Indexar el nombre del archivo como contenido y embedding
        content = os.path.basename(file_path)
        chunks = [content]
        embeddings = generate_embeddings(chunks)
    else:
        logging.error(f"Tipo de archivo no soportado: {content_type}")
        return

    if content_type.startswith("video/"):
        # Ya se asignaron chunks y embeddings arriba
        pass
    elif not chunks:
        logging.error("El contenido del documento está vacío.")
        embeddings = []
    else:
        embeddings = generate_embeddings(chunks)
        if not embeddings:
            logging.error("No se generaron embeddings para los fragmentos.")
            return

    safe_id = base64.urlsafe_b64encode(document_url.encode()).decode().strip("=")
    documents = []
    for i, chunk in enumerate(chunks):
        document = {
            "id": f"{safe_id}_{i}",
            "metadata_spo_item_name": document_url.split("/")[-1],
            "metadata_spo_item_path": document_url,
            "metadata_spo_item_content_type": content_type,
            "metadata_spo_item_last_modified": metadata.get("last_modified"),
            "metadata_spo_item_size": metadata.get("size"),
            "metadata_spo_item_folder_url": folder_url,  # <-- Nuevo campo
            "content": chunk,
            "contentVector": embeddings[i] if i < len(embeddings) else []
        }
        documents.append(document)
    if not documents:
        documents.append({
            "id": safe_id,
            "metadata_spo_item_name": document_url.split("/")[-1],
            "metadata_spo_item_path": document_url,
            "metadata_spo_item_content_type": content_type,
            "metadata_spo_item_last_modified": metadata.get("last_modified"),
            "metadata_spo_item_size": metadata.get("size"),
            "metadata_spo_item_folder_url": folder_url,  # <-- Nuevo campo
            "content": "",
            "contentVector": []
        })
    search_client.upload_documents(documents=documents)
    logging.info(f"Fragmentos indexados: {len(documents)} para {document_url}")
    time.sleep(1)

def delete_file(document_url):
    """
    Elimina todos los fragmentos indexados en Azure Cognitive Search asociados a un archivo específico.
    """
    query = f"metadata_spo_item_path eq '{document_url}'"
    results = search_client.search(search_text="*", filter=query)
    fragment_ids = [{"id": doc["id"]} for doc in results]
    if fragment_ids:
        search_client.delete_documents(documents=fragment_ids)
        logging.info(f"Fragmentos eliminados: {len(fragment_ids)} para {document_url}")
    else:
        logging.info(f"No se encontraron fragmentos para eliminar para {document_url}")

def blob_exists(blob_name):
    """
    Verifica si un blob existe en el contenedor de Azure Blob Storage.
    """
    try:
        container_client.get_blob_client(blob_name).get_blob_properties()
        return True
    except Exception:
        return False

def read_blob_json(blob_name):
    """
    Lee y decodifica un blob JSON desde Azure Blob Storage.
    """
    if not blob_exists(blob_name):
        return None
    blob_client = container_client.get_blob_client(blob_name)
    data = blob_client.download_blob().readall()
    try:
        return json.loads(data.decode("utf-8"))
    except json.JSONDecodeError as e:
        logging.warning(f"El blob '{blob_name}' no contiene un JSON válido: {e}")
        return None

def write_blob_json(blob_name, data):
    """
    Escribe un objeto como JSON en un blob de Azure Blob Storage.
    """
    blob_client = container_client.get_blob_client(blob_name)
    blob_client.upload_blob(json.dumps(data), overwrite=True)

def write_blob_file(blob_name, data):
    """
    Escribe datos binarios en un blob de Azure Blob Storage.
    """
    # Ya no se usa para archivos temporales, solo se mantiene para compatibilidad si es necesario
    pass

def read_blob_file(blob_name):
    """
    Lee datos binarios de un blob de Azure Blob Storage.
    """
    # Ya no se usa para archivos temporales, solo se mantiene para compatibilidad si es necesario
    pass

def resize_and_compress_image_if_needed(image_path, max_dim=4200, max_bytes=4 * 1024 * 1024):
    """
    Redimensiona y comprime la imagen si excede las dimensiones o el tamaño máximo permitido.
    Devuelve la ruta del archivo (puede ser la misma o una nueva temporal).
    """
    try:
        with Image.open(image_path) as img:
            width, height = img.size
            need_resize = width > max_dim or height > max_dim
            img_format = img.format or "JPEG"
            temp_path = image_path

            # Redimensionar si es necesario
            if need_resize:
                scale = min(max_dim / width, max_dim / height)
                new_size = (int(width * scale), int(height * scale))
                resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.LANCZOS)
                img = img.resize(new_size, resample)
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
                img.save(temp_file.name, format=img_format, quality=85)
                temp_path = temp_file.name

            # Comprimir si el archivo sigue siendo muy grande
            while os.path.getsize(temp_path) > max_bytes:
                with Image.open(temp_path) as img2:
                    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
                    img2.save(temp_file.name, format="JPEG", quality=70)
                    temp_path = temp_file.name

            return temp_path
    except Exception as e:
        logging.error(f"Error al redimensionar/comprimir la imagen: {e}")
        return image_path

# --- Timer Trigger Function ---

def process_drive_folder(access_token, drive_id, folder_path, parent_path, previous_files, current_files, site_id):
    """
    Recorre recursivamente todas las carpetas y archivos, y procesa indexación/eliminación.
    """
    logging.info(f"Procesando carpeta: folder_path={folder_path}, parent_path={parent_path}")
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:{folder_path}:/children"
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    items = resp.json().get("value", [])
    file_dict = {}
    for item in items:
        item_path = f"{parent_path}/{item['name']}".lstrip("/")
        if "folder" in item:
            logging.info(f"Entrando en subcarpeta: {item_path}")
            process_drive_folder(access_token, drive_id, f"{folder_path}/{item['name']}", item_path, previous_files, current_files, site_id)
        else:
            file_id = item.get("id")
            # Construir file_path real usando parentReference.path y el nombre del archivo
            parent_path_graph = item.get("parentReference", {}).get("path", "")
            # parent_path_graph suele ser: "/drives/{drive_id}/root:/<ruta_relativa>"
            if parent_path_graph.startswith("/drives/") and "/root:/" in parent_path_graph:
                rel_path = parent_path_graph.split("/root:/", 1)[-1]
                if rel_path and not rel_path.endswith("/"):
                    rel_path += "/"
                file_path = f"{rel_path}{item['name']}"
            else:
                file_path = item['name']
            file_dict[file_id] = {
                "name": item.get("name"),
                "webUrl": item.get("webUrl"),
                "relativePath": file_path
            }
    if file_dict:
        folder_id = items[0].get("parentReference", {}).get("id") if items else None
        if folder_id:
            current_files[folder_id] = file_dict
            prev_files = previous_files.get(folder_id, {})
            prev_ids = set(prev_files.keys())
            curr_ids = set(file_dict.keys())
            deleted_ids = prev_ids - curr_ids
            added_ids = curr_ids - prev_ids

            # Procesa archivos eliminados: los elimina del índice de búsqueda
            for did in deleted_ids:
                prev_info = prev_files.get(did, {})
                url = prev_info.get('webUrl', 'URL desconocida')
                logging.info(f"Archivo eliminado detectado: id={did}, url={url}")
                if url and url != 'URL desconocida':
                    delete_file(url)
            # Procesa archivos agregados: los indexa en Azure Search
            for aid in added_ids:
                curr_info = file_dict.get(aid, {})
                url = curr_info.get('webUrl', 'URL desconocida')
                file_path = curr_info.get('relativePath')
                logging.info(f"Archivo agregado detectado: id={aid}, url={url}, file_path={file_path}")
                if url and url != 'URL desconocida' and file_path:
                    try:
                        drive_id_env = os.getenv("AZURE_DRIVE_ID") or drive_id
                        logging.info(f"Llamando a get_file_metadata con site_id={site_id}, drive_id={drive_id_env}, file_path={file_path}")
                        metadata = get_file_metadata(site_id, drive_id_env, file_path, access_token)
                        if not metadata:
                            logging.error("No se pudieron obtener los metadatos del archivo.")
                            continue
                        download_url = metadata.get("download_url")
                        index_file(url, file_path, metadata.get("content_type"), metadata, download_url)
                    except Exception as e:
                        logging.error(f"Error al indexar archivo agregado: {e}")

def main(mytimer: func.TimerRequest) -> None:
    """
    Función principal que se ejecuta periódicamente (Timer Trigger).
    - Carga variables de entorno necesarias.
    - Obtiene la lista de carpetas y archivos actuales en una ruta de OneDrive/SharePoint.
    - Detecta archivos agregados o eliminados desde la última ejecución.
    - Indexa archivos nuevos y elimina del índice los archivos borrados.
    - Guarda el estado actual de archivos para la próxima ejecución.
    """
    logging.info('>>> Timer ejecutado a las %s <<<', datetime.datetime.utcnow().isoformat())

    # Cargar variables de entorno desde local.settings.json si existe
    settings_path = os.path.join(os.path.dirname(__file__), "local.settings.json")
    if os.path.exists(settings_path):
        with open(settings_path, "r", encoding="utf-8") as f:
            settings = json.load(f)
            for k, v in settings.get("Values", {}).items():
                if k not in os.environ:
                    os.environ[k] = v

    # Solo valida las variables realmente necesarias
    REQUIRED_ENV_VARS = ["AZURE_CLIENT_ID", "AZURE_CLIENT_SECRET", "AZURE_TENANT_ID", "SHAREPOINT_HOSTNAME"]
    missing = [var for var in REQUIRED_ENV_VARS if not os.getenv(var)]
    if missing:
        raise EnvironmentError(f"Faltan variables de entorno requeridas: {', '.join(missing)}")

    # Parámetros para SharePoint/Graph
    DOMINIO = os.getenv("SHAREPOINT_HOSTNAME")
    SITE = os.getenv("SHAREPOINT_SITE")
    FOLDER_PATH = os.getenv("SITE_FOLDER_PATH_SHAREPONT")
    LIST_FILE = "last_files.json"

    def load_previous_files():
        """
        Carga la lista de archivos de la ejecución anterior desde Azure Blob Storage.
        """
        data = read_blob_json(LIST_FILE)
        if data is None:
            return {}
        if isinstance(data, list):
            return {}
        return data

    def save_current_files(files_by_folder):
        """
        Guarda la lista actual de archivos en Azure Blob Storage para futuras comparaciones.
        """
        write_blob_json(LIST_FILE, files_by_folder)

    # Obtener access_token, site_id y drive_id usando solo las funciones utilitarias
    access_token = get_access_token()
    site_id = get_site_id(access_token, site_url=f"{DOMINIO}:/sites/{SITE}")
    drive_id = get_drive_id(access_token, site_id)

    # Listar archivos recursivamente usando la función utilitaria
    folder_path_fixed = FOLDER_PATH if FOLDER_PATH.startswith("/") else f"/{FOLDER_PATH}"

    previous_files = load_previous_files()
    current_files = {}

    # Aquí puedes usar la función recursiva que prefieras para poblar current_files
    # Por ejemplo, usando process_drive_folder como en la sugerencia anterior
    process_drive_folder(access_token, drive_id, folder_path_fixed, "", previous_files, current_files, site_id)

    save_current_files(current_files)

# Reduce el nivel de logging de Azure y requests para evitar ruido en consola
logging.getLogger('azure').setLevel(logging.WARNING)
logging.getLogger('azure.core.pipeline.policies.http_logging_policy').setLevel(logging.WARNING)
logging.getLogger('azure.storage').setLevel(logging.WARNING)
logging.getLogger('requests').setLevel(logging.WARNING)
