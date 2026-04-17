#!/usr/bin/env python3
"""
06_send_email.py - v3.0
Envía correo con LINKS a los archivos en SharePoint (no adjuntos).
Display Names desde MS Graph + Link a carpeta del mes
"""

import os
import json
import smtplib
import logging
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from dotenv import load_dotenv
import requests

logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s: %(message)s')
logger = logging.getLogger(__name__)

load_dotenv()

# Config SMTP
SMTP_SERVER = os.getenv('SMTP_HOST') or os.getenv('SMTP_SERVER')
SMTP_PORT = int(os.getenv('SMTP_PORT')) if os.getenv('SMTP_PORT') else None
SMTP_USER = os.getenv('SMTP_USER')
SMTP_PASSWORD = os.getenv('SMTP_PASSWORD')
SENDER_EMAIL = os.getenv('SENDER_EMAIL') or os.getenv('SMTP_USER')

# Listas de distribución
dist_excel_raw = os.getenv('DIST_EXCEL', '').strip()
dist_pdf_raw = os.getenv('DIST_PDF', '').strip()
dist_alertas_raw = os.getenv('DIST_ALERTAS', '').strip()

DIST_EXCEL = [r.strip() for r in dist_excel_raw.split(',') if r.strip()] if dist_excel_raw else []
DIST_PDF = [r.strip() for r in dist_pdf_raw.split(',') if r.strip()] if dist_pdf_raw else []
DIST_ALERTAS = [r.strip() for r in dist_alertas_raw.split(',') if r.strip()] if dist_alertas_raw else []

# Credenciales MS Graph
TENANT_ID = os.getenv('TENANT_ID', '')
CLIENT_ID = os.getenv('CLIENT_ID', '')
CLIENT_SECRET = os.getenv('CLIENT_SECRET', '')


def obtener_display_name(access_token, email):
    """Obtener display name de un usuario específico"""
    if not access_token:
        return email
    
    try:
        headers = {'Authorization': f'Bearer {access_token}'}
        url = f"https://graph.microsoft.com/v1.0/users/{email}?$select=displayName"
        response = requests.get(url, headers=headers, timeout=5)
        
        if response.status_code == 200:
            return response.json().get('displayName', email)
        return email
    except Exception as e:
        logger.warning(f"Error obteniendo display name para {email}: {e}")
        return email


def get_access_token():
    """Obtener token de acceso de Microsoft Graph"""
    try:
        url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
        data = {
            'client_id': CLIENT_ID,
            'client_secret': CLIENT_SECRET,
            'scope': 'https://graph.microsoft.com/.default',
            'grant_type': 'client_credentials'
        }
        response = requests.post(url, data=data, timeout=30)
        response.raise_for_status()
        return response.json()['access_token']
    except Exception as e:
        logger.warning(f"Error obteniendo token MS Graph: {e}")
        return None


def detectar_tipo_ejecucion(execution_type, requester_email=None):
    """Detectar tipo de ejecución y retornar destinatarios"""
    
    if execution_type == 'HTTP':
        # HTTP: Solo el solicitante (SIN CAMBIOS)
        logger.info(f"🔹 HTTP: Enviando solo a {requester_email}")
        return [requester_email] if requester_email else []
    
    # MANUAL y SCHEDULE: Leer directamente del .env (NO usar variables globales)
    dist_excel_raw = os.getenv('DIST_EXCEL', '').strip()
    dist_pdf_raw = os.getenv('DIST_PDF', '').strip()
    dist_alertas_raw = os.getenv('DIST_ALERTAS', '').strip()
    
    logger.info(f"📧 DIST_EXCEL raw: '{dist_excel_raw}'")
    logger.info(f"📧 DIST_PDF raw: '{dist_pdf_raw}'")
    logger.info(f"📧 DIST_ALERTAS raw: '{dist_alertas_raw}'")
    
    # Parsear cada una
    dist_excel = [r.strip() for r in dist_excel_raw.split(',') if r.strip()] if dist_excel_raw else []
    dist_pdf = [r.strip() for r in dist_pdf_raw.split(',') if r.strip()] if dist_pdf_raw else []
    dist_alertas = [r.strip() for r in dist_alertas_raw.split(',') if r.strip()] if dist_alertas_raw else []
    
    logger.info(f"📧 DIST_EXCEL parsed: {dist_excel}")
    logger.info(f"📧 DIST_PDF parsed: {dist_pdf}")
    logger.info(f"📧 DIST_ALERTAS parsed: {dist_alertas}")
    
    # Combinar sin duplicar
    all_recipients = set()
    for r in dist_excel + dist_pdf + dist_alertas:
        if r and '@' in r:
            all_recipients.add(r)
    
    logger.info(f"🔹 {execution_type}: Destinatarios finales = {sorted(all_recipients)}")
    return list(all_recipients)


def build_html_body(urls, execution_type, requester_name, display_name, folder_info):
    """Genera el cuerpo HTML del correo"""
    now = datetime.now()
    fecha = now.strftime('%d/%m/%Y %H:%M')
    
    # Tipo de ejecución
    tipo_labels = {
        'SCHEDULE': '👔 Ejecución Programada',
        'MANUAL': '👔 Ejecución Manual',
        'HTTP': '👔 Solicitud HTTP'
    }
    tipo_label = tipo_labels.get(execution_type, execution_type)
    
    # URL a la carpeta del mes - CORREGIDO: agregar /Logistica
    if folder_info and 'full_path' in folder_info:
        carpeta_url = f"https://quiagralsac.sharepoint.com/sites/quiagral/Logistica/{folder_info['full_path']}"
        carpeta_path = f"/{folder_info['full_path']}"
    else:
        carpeta_url = ""
        carpeta_path = ""
    
    # Construir tabla de archivos
    links_html = ''
    
    if 'excel' in urls and isinstance(urls['excel'], dict) and 'web_url' in urls['excel']:
        info = urls['excel']
        filename = info.get('filename', 'Reporte_Almacen.xlsx')
        web_url = info.get('web_url', '#')
        links_html += f"""
        <tr style="background-color: #f9f9f9; border-bottom: 1px solid #ddd;">
            <td style="padding: 12px; border: 1px solid #ddd;">Excel</td>
            <td style="padding: 12px; border: 1px solid #ddd; font-size: 13px;">{filename}</td>
            <td style="padding: 12px; border: 1px solid #ddd; text-align: center;">
                <a href="{web_url}" style="color: #3498db; text-decoration: underline; font-weight: bold;">Abrir en SharePoint →</a>
            </td>
        </tr>"""
    
    if 'pdf' in urls and isinstance(urls['pdf'], dict) and 'web_url' in urls['pdf']:
        info = urls['pdf']
        filename = info.get('filename', 'Reporte_Almacen.pdf')
        web_url = info.get('web_url', '#')
        links_html += f"""
        <tr style="background-color: white; border-bottom: 1px solid #ddd;">
            <td style="padding: 12px; border: 1px solid #ddd;">PDF Principal</td>
            <td style="padding: 12px; border: 1px solid #ddd; font-size: 13px;">{filename}</td>
            <td style="padding: 12px; border: 1px solid #ddd; text-align: center;">
                <a href="{web_url}" style="color: #3498db; text-decoration: underline; font-weight: bold;">Abrir en SharePoint →</a>
            </td>
        </tr>"""
    
    if 'alertas' in urls and isinstance(urls['alertas'], dict) and 'web_url' in urls['alertas']:
        info = urls['alertas']
        filename = info.get('filename', 'Reporte_Alertas.pdf')
        web_url = info.get('web_url', '#')
        links_html += f"""
        <tr style="background-color: #f9f9f9; border-bottom: 1px solid #ddd;">
            <td style="padding: 12px; border: 1px solid #ddd;">Alertas</td>
            <td style="padding: 12px; border: 1px solid #ddd; font-size: 13px;">{filename}</td>
            <td style="padding: 12px; border: 1px solid #ddd; text-align: center;">
                <a href="{web_url}" style="color: #3498db; text-decoration: underline; font-weight: bold;">Abrir en SharePoint →</a>
            </td>
        </tr>"""
    
    # Saludo personalizado solo para HTTP
    saludo_html = ''
    if execution_type == 'HTTP':
        saludo_html = f'<p style="margin: 0 0 15px 0; font-size: 14px; line-height: 1.6;">Estimado/a <strong>{display_name}</strong>,</p>'
    
    html = f'''<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="font-family: 'Segoe UI', Arial, sans-serif; color: #333; max-width: 750px; margin: 0 auto; background-color: #f5f5f5; padding: 20px;">
    
    <div style="background-color: white; border-radius: 8px; overflow: hidden; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">
        
        <!-- Header -->
        <div style="background: linear-gradient(135deg, #1a4d8f, #2d7dd2); padding: 25px; color: white;">
            <h2 style="margin: 0; font-size: 20px;">Reporte Control de Stock - Quiagral</h2>
            <p style="margin: 8px 0 0 0; font-size: 13px; color: #cce0ff;">{tipo_label} | {fecha}</p>
        </div>
        
        <!-- Body -->
        <div style="padding: 25px; border: 1px solid #e0e0e0; border-top: none;">
            {saludo_html}
            
            <p style="margin: 0 0 15px 0; font-size: 14px; line-height: 1.6;">
                Se han generado nuevos reportes de control de stock. Los archivos están disponibles en SharePoint en la siguiente ubicación:
            </p>
            
            <!-- Ubicación en SharePoint - CORREGIDO: Solo texto con link, sin botón -->
            <div style="background-color: #e8f4f8; padding: 15px; border-left: 4px solid #2980b9; margin: 20px 0; border-radius: 0 4px 4px 0;">
                <p style="margin: 0 0 10px 0; font-size: 12px; color: #666;">
                    <strong>Ubicación en SharePoint:</strong>
                </p>
                <p style="margin: 0; font-size: 13px;">
                    <a href="{carpeta_url}" style="color: #3498db; text-decoration: underline; font-weight: bold;">
                        {carpeta_path}
                    </a>
                </p>
            </div>
            
            <h3 style="color: #2c3e50; margin: 25px 0 15px 0; font-size: 14px;">Archivos disponibles:</h3>
            
            <!-- Tabla de archivos -->
            <table style="width: 100%; border-collapse: collapse; background: #fafafa; border-radius: 6px; overflow: hidden; border: 1px solid #ddd;">
                <thead>
                    <tr style="background: #1a4d8f; color: white;">
                        <th style="padding: 12px 15px; text-align: left; font-weight: 600; border: 1px solid #ddd;">Tipo</th>
                        <th style="padding: 12px 15px; text-align: left; font-weight: 600; border: 1px solid #ddd;">Nombre de Archivo</th>
                        <th style="padding: 12px 15px; text-align: center; font-weight: 600; border: 1px solid #ddd;">Enlace</th>
                    </tr>
                </thead>
                <tbody>
                    {links_html}
                </tbody>
            </table>
            
            <hr style="border: none; border-top: 1px solid #ddd; margin: 25px 0;">
            
            <p style="color: #999; font-size: 12px; margin: 0; line-height: 1.5;">
                Este correo fue generado automáticamente por el sistema de reportes Qcorp.<br>
                Automatización: AUT-Control_stock_quiagral_OP
            </p>
        </div>
        
        <!-- Footer -->
        <div style="background: #f5f5f5; padding: 12px 25px; border: 1px solid #e0e0e0; border-top: none;">
            <p style="margin: 0; font-size: 11px; color: #999;">Reportes Qcorp | {fecha}</p>
        </div>
        
    </div>
    
</body>
</html>'''
    
    return html


def main():
    logger.info("=" * 70)
    logger.info("06_SEND_EMAIL - Enviando correo con links de SharePoint")
    logger.info("=" * 70)
    
    try:
        # Obtener variables de Airflow
        execution_type = os.getenv('EXECUTION_TYPE', 'SCHEDULE')
        requester_email = os.getenv('REQUESTER_EMAIL', 'admin@qcorp.com.pe')
        requester_name = os.getenv('REQUESTER_NAME', 'Sistema')
        
        logger.info(f"Tipo de ejecución: {execution_type}")
        logger.info(f"Solicitante: {requester_name} ({requester_email})")
        
        # Obtener URLs desde el JSON generado por 05_upload_sharepoint.py
        now = datetime.now()
        base_output_dir = os.getenv('BASE_OUTPUT_DIR', '/opt/airflow/automations/AUT-Control_stock_quiagral_OP/archivos')
        execution_date = os.getenv('EXECUTION_DATE', now.strftime('%Y-%m-%d'))
        today_dir = os.path.join(base_output_dir, execution_date)
        urls_json = os.path.join(today_dir, 'sharepoint_urls.json')
        
        urls = {}
        folder_info = {}
        
        if os.path.exists(urls_json):
            with open(urls_json, 'r', encoding='utf-8') as f:
                data = json.load(f)
                folder_info = data.get('folder_info', {})
                # Filtrar solo las URLs de archivos (no folder_info)
                urls = {k: v for k, v in data.items() if k != 'folder_info'}
        else:
            logger.warning(f"No encontrado: {urls_json}")
        
        logger.info(f"URLs cargadas: {list(urls.keys())}")
        
        # Determinar destinatarios según tipo de ejecución
        recipients = detectar_tipo_ejecucion(execution_type, requester_email)
        
        logger.info(f"DIST_EXCEL: {DIST_EXCEL}")
        logger.info(f"DIST_PDF: {DIST_PDF}")
        logger.info(f"DIST_ALERTAS: {DIST_ALERTAS}")
        logger.info(f"Destinatarios detectados: {recipients}")
        
        if execution_type == 'HTTP':
            logger.info(f"HTTP: Enviando solo a {requester_email}")
        else:
            logger.info(f"{execution_type}: Enviando a {len(recipients)} destinatario(s)")
        
        if not recipients:
            logger.error("No hay destinatarios definidos")
            return 1
        
        # Obtener token para display names
        access_token = get_access_token()
        
        # Obtener display name del primer destinatario
        display_name = obtener_display_name(access_token, recipients[0]) if recipients else "Usuario"
        
        # Construir HTML (una sola vez)
        html_body = build_html_body(urls, execution_type, requester_name, display_name, folder_info)
        
        # Crear UN SOLO mensaje para todos los destinatarios
        msg = MIMEMultipart('alternative')
        msg['Subject'] = f"Reportes de Control de Stock - {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        msg['From'] = SENDER_EMAIL
        msg['To'] = ', '.join(recipients)  # ← TODOS LOS DESTINATARIOS EN UN SOLO CORREO
        
        # Texto plano
        plain_text = f"Reportes de Control de Stock\nFecha: {datetime.now().strftime('%d/%m/%Y')}\n"
        plain_text += f"Tipo: {execution_type}\nReportes Qcorp\n"
        
        msg.attach(MIMEText(plain_text, 'plain'))
        msg.attach(MIMEText(html_body, 'html'))
        
        # Enviar UN SOLO CORREO a todos
        try:
            logger.info(f"Enviando correo a: {', '.join(recipients)}")
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
                server.starttls()
                server.login(SMTP_USER, SMTP_PASSWORD)
                server.send_message(msg)
            
            logger.info(f"✓ Correo enviado exitosamente a {len(recipients)} destinatario(s)")
        
        except Exception as e:
            logger.error(f"Error enviando correo: {e}", exc_info=True)
            return 1
        
        logger.info("=" * 70)
        logger.info("✓ Proceso completado")
        logger.info("=" * 70)
        return 0
    
    except Exception as e:
        logger.error(f"Error en main: {e}", exc_info=True)
        return 1


if __name__ == '__main__':
    import sys
    sys.exit(main())
