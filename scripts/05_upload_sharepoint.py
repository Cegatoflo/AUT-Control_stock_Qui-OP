#!/usr/bin/env python3
"""
05_upload_sharepoint.py
Sube los reportes generados a SharePoint via Microsoft Graph API.

Estructura: /Reporte Stocks Quiagral/{Año}/{Mes}/{Día}/Reporte_Almacen/Excel/
            /Reporte Stocks Quiagral/{Año}/{Mes}/{Día}/Reporte_Almacen/PDF/
            /Reporte Stocks Quiagral/{Año}/{Mes}/{Día}/Reporte_Alertas/PDF/

Genera archivo JSON con URLs para 06_send_email.py
"""

import json
import logging
import os
import sys
import requests
from datetime import datetime
from dotenv import load_dotenv

# Logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s: %(message)s')
logger = logging.getLogger(__name__)

GRAPH_BASE = 'https://graph.microsoft.com/v1.0'


def get_access_token():
    """OAuth2 Client Credentials flow."""
    tenant_id = os.getenv('TENANT_ID')
    client_id = os.getenv('CLIENT_ID')
    client_secret = os.getenv('CLIENT_SECRET')
    
    url = f'https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token'
    data = {
        'grant_type': 'client_credentials',
        'client_id': client_id,
        'client_secret': client_secret,
        'scope': 'https://graph.microsoft.com/.default'
    }
    
    resp = requests.post(url, data=data, timeout=30)
    resp.raise_for_status()
    token = resp.json()['access_token']
    logger.info(f"✓ Access token obtenido")
    return token


def get_site_id(token):
    """Obtiene site ID de SharePoint site URL."""
    sharepoint_site = os.getenv('SHAREPOINT_SITE')
    # Formato: quiagralsac.sharepoint.com:/sites/quiagral
    # Extraer: hostname + path
    
    if ':/sites/' in sharepoint_site:
        hostname, path = sharepoint_site.split(':/sites/')
        site_name = path.split('/')[0]
    else:
        raise ValueError(f"Invalid SHAREPOINT_SITE format: {sharepoint_site}")
    
    url = f'{GRAPH_BASE}/sites/{hostname}:/sites/{site_name}'
    headers = {'Authorization': f'Bearer {token}'}
    
    resp = requests.get(url, headers=headers, timeout=30)
    CLIENT_ID = os.getenv('CLIENT_ID')
    CLIENT_SECRET = os.getenv('CLIENT_SECRET')
    TENANT_ID = os.getenv('TENANT_ID')
    SHAREPOINT_SITE = os.getenv('SHAREPOINT_SITE')
    SHAREPOINT_FOLDER = os.getenv('SHAREPOINT_FOLDER')
    USERNAME = os.getenv('USERNAME')
    PASSWORD = os.getenv('PASSWORD')
    """Obtiene el Drive ID de la librería 'Logistica' en el sitio SharePoint."""
    url = f'{GRAPH_BASE}/sites/{site_id}/drives'
    headers = {'Authorization': f'Bearer {token}'}
    
    resp = requests.get(url, headers=headers, timeout=30)
    resp.raise_for_status()
    
    drives = resp.json().get('value', [])
    for drive in drives:
        if drive['name'] == 'Logistica':
            drive_id = drive['id']
            logger.info(f"✓ Drive 'Logistica' encontrado: {drive_id}")
            return drive_id
    
    raise ValueError("Drive 'Logistica' no encontrado en SharePoint site")


def get_folder_id(token, drive_id, folder_path):
    """Obtiene el folder ID de una carpeta existente."""
    url = f'{GRAPH_BASE}/drives/{drive_id}/root:/{folder_path}'
    headers = {'Authorization': f'Bearer {token}'}
    
    resp = requests.get(url, headers=headers, timeout=30)
    if resp.status_code == 404:
        return None
    resp.raise_for_status()
    
    folder_id = resp.json().get('id')
    return folder_id


def create_folder(token, drive_id, parent_folder_id, folder_name):
    """Crea una carpeta dentro de un parent folder."""
    url = f'{GRAPH_BASE}/drives/{drive_id}/items/{parent_folder_id}/children'
    headers = {
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/json'
    }
    body = {
        'name': folder_name,
        'folder': {},
        '@microsoft.graph.conflictBehavior': 'rename'
    }
    
    resp = requests.post(url, headers=headers, json=body, timeout=30)
    if resp.status_code in (200, 201):
        folder_id = resp.json()['id']
        logger.info(f"  ✓ Carpeta '{folder_name}' creada")
        return folder_id
    else:
        logger.error(f"  ERROR creando carpeta '{folder_name}': {resp.status_code}")
        raise Exception(f"Error creating folder: {resp.text}")


def create_folder_if_not_exists(token, drive_id, folder_path):
    """Crea carpetas recursivamente si no existen. Retorna el folder_id."""
    # Dividir path en componentes
    parts = [p for p in folder_path.strip('/').split('/') if p]
    
    current_id = 'root'  # ID raíz del drive
    current_path = ""
    
    for part in parts:
        current_path += f"/{part}"
        
        # Intentar obtener folder ID
        folder_id = get_folder_id(token, drive_id, current_path.lstrip('/'))
        
        if folder_id is None:
            # Crear carpeta
            logger.info(f"Creando carpeta: {current_path}")
            folder_id = create_folder(token, drive_id, current_id, part)
        else:
            logger.info(f"Carpeta existe: {current_path}")
        
        current_id = folder_id
    
    return current_id


def upload_file(token, drive_id, folder_id, local_file_path):
    """
    Sube un archivo a SharePoint (folder_id es el parent folder).
    Retorna el sharing link.
    """
    filename = os.path.basename(local_file_path)
    file_size = os.path.getsize(local_file_path)
    
    # Upload simple para archivos < 4MB
    if file_size < 4 * 1024 * 1024:
        url = f'{GRAPH_BASE}/drives/{drive_id}/items/{folder_id}:/{filename}:/content'
        headers = {
            'Authorization': f'Bearer {token}',
            'Content-Type': 'application/octet-stream'
        }
        
        with open(local_file_path, 'rb') as f:
            data = f.read()
        
        logger.info(f"  Subiendo {filename} ({file_size} bytes)...")
        resp = requests.put(url, headers=headers, data=data, timeout=120)
        resp.raise_for_status()
        result = resp.json()
        
    else:
        # Upload en sesión para archivos > 4MB
        logger.info(f"  Iniciando upload session para {filename} ({file_size} bytes)...")
        
        session_url = f'{GRAPH_BASE}/drives/{drive_id}/items/{folder_id}:/{filename}:/createUploadSession'
        session_headers = {
            'Authorization': f'Bearer {token}',
            'Content-Type': 'application/json'
        }
        session_body = {
            'item': {
                '@microsoft.graph.conflictBehavior': 'replace',
                'name': filename
            }
        }
        
        session_resp = requests.post(session_url, headers=session_headers, json=session_body, timeout=30)
        session_resp.raise_for_status()
        upload_url = session_resp.json()['uploadUrl']
        
        # Subir en chunks de 10MB
        chunk_size = 10 * 1024 * 1024
        with open(local_file_path, 'rb') as f:
            offset = 0
            while offset < file_size:
                chunk = f.read(chunk_size)
                end = offset + len(chunk) - 1
                chunk_headers = {
                    'Content-Length': str(len(chunk)),
                    'Content-Range': f'bytes {offset}-{end}/{file_size}'
                }
                resp = requests.put(upload_url, headers=chunk_headers, data=chunk, timeout=120)
                resp.raise_for_status()
                offset += len(chunk)
        
        result = resp.json()
    
    # Obtener información del archivo subido
    item_id = result.get('id', '')
    web_url = result.get('webUrl', '')
    
    # Crear sharing link de visualización
    if item_id:
        try:
            share_url_api = f'{GRAPH_BASE}/drives/{drive_id}/items/{item_id}/createLink'
            share_headers = {
                'Authorization': f'Bearer {token}',
                'Content-Type': 'application/json'
            }
            share_body = {
                'type': 'view',
                'scope': 'organization'
            }
            
            share_resp = requests.post(share_url_api, headers=share_headers, json=share_body, timeout=30)
            if share_resp.status_code in (200, 201):
                web_url = share_resp.json()['link']['webUrl']
                logger.info(f"  ✓ Link compartible: {web_url[:80]}...")
            else:
                logger.warning(f"  Usando webUrl directo (no se pudo crear sharing link)")
        except Exception as e:
            logger.warning(f"  Error creando sharing link: {e}")
    
    return web_url


def main():
    logger.info("=" * 70)
    logger.info("05_UPLOAD_SHAREPOINT - Subiendo reportes a SharePoint")
    logger.info("=" * 70)
    
    load_dotenv()
    
    try:
        # 1. Autenticación
        logger.info("\n1. Autenticando con MS Graph API...")
        token = get_access_token()
        
        # 2. Obtener IDs
        logger.info("\n2. Obteniendo IDs de SharePoint...")
        site_id = get_site_id(token)
        drive_id = get_drive_id(token, site_id)
        
        # 3. Buscar archivos locales a subir
        logger.info("\n3. Buscando archivos locales...")
        now = datetime.now()
        
        # Usar variables de entorno del DAG (igual que scripts 01-04)
        base_output_dir = os.getenv('BASE_OUTPUT_DIR', os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "archivos"))
        execution_date = os.getenv('EXECUTION_DATE', now.strftime("%Y-%m-%d"))
        archivos_dir = os.path.join(base_output_dir, execution_date)
        
        logger.info(f"BASE_OUTPUT_DIR: {base_output_dir}")
        logger.info(f"EXECUTION_DATE: {execution_date}")
        logger.info(f"Buscando archivos en: {archivos_dir}")
        
        day_str = now.strftime('%d_%m_%y')
        hour_str = now.strftime('%H_%M')
        timestamp = f"{day_str}_{hour_str}"
        
        excel_file = os.path.join(archivos_dir, f"Reporte_Almacen_Quiagral_{timestamp}.xlsx")
        pdf_file = os.path.join(archivos_dir, f"Reporte_Almacen_Quiagral_{timestamp}.pdf")
        alertas_file = os.path.join(archivos_dir, f"Reporte_Alertas_Quiagral_{timestamp}.pdf")
        
        files_to_upload = {
            'excel': (excel_file, 'Reporte_Almacen/Excel') if os.path.exists(excel_file) else None,
            'pdf': (pdf_file, 'Reporte_Almacen/PDF') if os.path.exists(pdf_file) else None,
            'alertas': (alertas_file, 'Reporte_Alertas/PDF') if os.path.exists(alertas_file) else None,
        }
        
        # Limpiar None values
        files_to_upload = {k: v for k, v in files_to_upload.items() if v}
        
        if not files_to_upload:
            logger.warning(f"No se encontraron archivos en {archivos_dir}")
            return 1
        
        logger.info(f"Archivos a subir: {len(files_to_upload)}")
        
        # 4. Crear estructura de carpetas
        logger.info("\n4. Creando estructura de carpetas...")
        base_folder = os.getenv('SHAREPOINT_FOLDER', 'Reporte Stocks Quiagral')
        year_str = now.strftime('%Y')
        month_str = now.strftime('%m')
        day_num_str = now.strftime('%d')
        
        sharepoint_urls = {
            'folder_info': {
                'base_path': base_folder,
                'year': year_str,
                'month': month_str,
                'day': day_num_str,
                'full_path': f"{base_folder}/{year_str}/{month_str}/{day_num_str}"
            }
        }
        
        # 5. Subir archivos
        logger.info("\n5. Subiendo archivos a SharePoint...")
        for file_type, (local_path, rel_folder) in files_to_upload.items():
            logger.info(f"\n  Subiendo {file_type}: {os.path.basename(local_path)}")
            
            # Crear carpeta del día
            folder_path = f"{base_folder}/{year_str}/{month_str}/{day_num_str}/{rel_folder}"
            folder_id = create_folder_if_not_exists(token, drive_id, folder_path)
            
            # Subir archivo
            web_url = upload_file(token, drive_id, folder_id, local_path)
            sharepoint_urls[file_type] = {
                'filename': os.path.basename(local_path),
                'web_url': web_url,
                'folder_path': folder_path
            }
        
        # 6. Guardar URLs en JSON
        logger.info("\n6. Guardando URLs en JSON...")
        urls_file = os.path.join(archivos_dir, 'sharepoint_urls.json')
        with open(urls_file, 'w', encoding='utf-8') as f:
            json.dump(sharepoint_urls, f, indent=2, ensure_ascii=False)
        
        logger.info(f"\n✓ URLs guardadas en: {urls_file}")
        logger.info("\n" + "=" * 70)
        logger.info("✓ Archivos subidos exitosamente a SharePoint")
        logger.info("=" * 70)
        
        return 0
        
    except Exception as e:
        logger.error(f"\n✗ ERROR: {e}", exc_info=True)
        return 1


if __name__ == '__main__':
    sys.exit(main())
