"""
DAG para generación automática de reportes de almacén
Pipeline: Extracción SAP HANA → CSV → Excel → PDF → PDF Alertas → Upload SharePoint → Email con Links

ENTORNO: Ubuntu-Airflow (WSL2) - Producción
AUTOMATIZACIÓN: AUT-Control_stock_quiagral_OP
AISLAMIENTO: Cada automatización tiene su propio .env, scripts y archivos
              en /opt/airflow/automations/<nombre>/

TIPOS DE EJECUCIÓN:
  - SCHEDULE: Automático (cron) → Envía a TODA la lista de distribución
  - MANUAL: Desde UI Airflow → Envía a TODA la lista de distribución
  - HTTP: Solicitud HTTP API → Envía SOLO al solicitante (requester_email)
    curl -X POST .../dagRuns -d '{"conf":{"trigger_source":"http","requester_email":"...","requester_name":"..."}}'
"""
from datetime import datetime, timedelta
from airflow import DAG
from airflow.operators.bash import BashOperator
from airflow.operators.python import PythonOperator
from dotenv import load_dotenv
import os
import logging

logger = logging.getLogger(__name__)

# ============================================================
# CONFIGURACIÓN DE AISLAMIENTO
# ============================================================
AUTOMATION_NAME = 'AUT-Control_stock_quiagral_OP'
AUTOMATION_HOME = f'/opt/airflow/automations/{AUTOMATION_NAME}'
SCRIPTS_DIR = f'{AUTOMATION_HOME}/scripts'
ARCHIVOS_DIR = f'{AUTOMATION_HOME}/archivos'
ENV_FILE = f'{AUTOMATION_HOME}/.env'
PYTHON_BIN = '/opt/airflow/venv/bin/python'

# Cargar variables de entorno específicas de ESTA automatización
load_dotenv(ENV_FILE)

# Configuración por defecto del DAG
default_args = {
    'owner': 'qcorp',
    'depends_on_past': False,
    'email': [os.getenv('DISTRIBUTION_LIST', 'sistemas@qcorp.com.pe')],
    'email_on_failure': True,
    'email_on_retry': False,
    'retries': 1,
    'retry_delay': timedelta(minutes=5),
}


def detectar_tipo_ejecucion(context):
    """
    Detecta el tipo de ejecución del DAG:
      - SCHEDULE: Ejecutado por el scheduler automáticamente (cron)
      - MANUAL:   Ejecutado desde la UI de Airflow (botón Trigger)
      - HTTP:     Ejecutado via solicitud HTTP API (conf tiene 'trigger_source': 'http')
    """
    dag_run = context.get('dag_run')
    run_type = dag_run.run_type  # 'scheduled' o 'manual'
    conf = dag_run.conf or {}

    if run_type == 'scheduled':
        return 'SCHEDULE', conf

    # run_type == 'manual' → puede ser desde UI o desde HTTP
    trigger_source = conf.get('trigger_source', '').lower()
    if trigger_source == 'http':
        return 'HTTP', conf

    return 'MANUAL', conf


def upload_sharepoint(**context):
    """Sube archivos a SharePoint via MS Graph API"""
    import subprocess

    execution_type, conf = detectar_tipo_ejecucion(context)
    logger.info(f"[UPLOAD SHAREPOINT] Tipo ejecución: {execution_type}")
    print(f"🔹 Tipo de ejecución: {execution_type}")

    # Crear una copia del entorno actual y añadir nuestras variables
    env_vars = os.environ.copy()
    env_vars.update({
        'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
        'EXECUTION_DATE': context['ds'],
        'TENANT_ID': os.getenv('TENANT_ID', ''),
        'CLIENT_ID': os.getenv('CLIENT_ID', ''),
        'CLIENT_SECRET': os.getenv('CLIENT_SECRET', ''),
        'SHAREPOINT_SITE': os.getenv('SHAREPOINT_SITE', ''),
        'SHAREPOINT_FOLDER': os.getenv('SHAREPOINT_FOLDER', ''),
    })

    result = subprocess.run(
        [PYTHON_BIN, f'{SCRIPTS_DIR}/05_upload_sharepoint.py'],
        cwd=AUTOMATION_HOME,
        capture_output=True,
        text=True,
        timeout=300,
        env=env_vars
    )

    if result.stdout:
        print(result.stdout)
    if result.stderr:
        print(f"[STDERR] {result.stderr}")
    if result.returncode != 0:
        raise Exception(f"05_upload_sharepoint.py falló: {result.returncode}\nSTDERR: {result.stderr}")

    return {'status': 'success', 'message': f'Archivos subidos a SharePoint ({execution_type})'}


def enviar_correo(**context):
    """Envía correo con links de SharePoint, diferenciado por tipo de ejecución"""
    import subprocess

    execution_type, conf = detectar_tipo_ejecucion(context)
    logger.info(f"[ENVIAR CORREO] Tipo ejecución: {execution_type}")
    print(f"🔹 Tipo de ejecución: {execution_type}")

    # Crear una copia del entorno actual y añadir nuestras variables
    env_vars = os.environ.copy()
    env_vars.update({
        'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
        'EXECUTION_DATE': context['ds'],
        'EXECUTION_TYPE': execution_type,
        'SMTP_HOST': os.getenv('SMTP_HOST', ''),
        'SMTP_SERVER': os.getenv('SMTP_HOST', ''),
        'SMTP_PORT': os.getenv('SMTP_PORT', '587'),
        'SMTP_USER': os.getenv('SMTP_USER', ''),
        'SMTP_PASSWORD': os.getenv('SMTP_PASSWORD', ''),
        'SMTP_DISPLAY_NAME': os.getenv('SMTP_DISPLAY_NAME', 'Reportes Qcorp'),
        'SENDER_EMAIL': os.getenv('SENDER_EMAIL', os.getenv('SMTP_USER', '')),
        'DISTRIBUTION_LIST': os.getenv('DISTRIBUTION_LIST', ''),
        'DIST_EXCEL': os.getenv('DIST_EXCEL', os.getenv('DISTRIBUTION_LIST', '')),
        'DIST_PDF': os.getenv('DIST_PDF', os.getenv('DISTRIBUTION_LIST', '')),
        'DIST_ALERTAS': os.getenv('DIST_ALERTAS', os.getenv('DISTRIBUTION_LIST', '')),
        'CESAR_EMAIL': os.getenv('CESAR_EMAIL', ''),
        'TENANT_ID': os.getenv('TENANT_ID', ''),
        'CLIENT_ID': os.getenv('CLIENT_ID', ''),
        'CLIENT_SECRET': os.getenv('CLIENT_SECRET', ''),
    })

    # Si es HTTP, pasar datos del solicitante
    if execution_type == 'HTTP':
        env_vars['REQUESTER_EMAIL'] = conf.get('requester_email', '')
        env_vars['REQUESTER_NAME'] = conf.get('requester_name', '')
        print(f"Solicitud HTTP de: {conf.get('requester_name', '?')} ({conf.get('requester_email', '?')})")
    elif execution_type == 'MANUAL':
        print(f"👤 Ejecución manual desde UI Airflow")
    else:
        print(f"⏰ Ejecución programada (schedule)")

    result = subprocess.run(
        [PYTHON_BIN, f'{SCRIPTS_DIR}/06_send_email.py'],
        cwd=AUTOMATION_HOME,
        capture_output=True,
        text=True,
        timeout=120,
        env=env_vars
    )

    if result.stdout:
        print(result.stdout)
    if result.stderr:
        print(f"[STDERR] {result.stderr}")
    if result.returncode != 0:
        raise Exception(f"06_send_email.py falló: {result.returncode}\nSTDERR: {result.stderr}")

    return {'status': 'success', 'message': f'Correo enviado ({execution_type})'}


# ============================================================
# DEFINICIÓN DEL DAG
# ============================================================
# El schedule está en UTC: 12:00 UTC = 7:00 AM Perú, 21:00 UTC = 4:00 PM Perú (UTC-5)
with DAG(
    'AUT-Control_stock_quiagral_OP',
    default_args=default_args,
    description='Reportes almacén SAP HANA → SharePoint → Email con Links (7AM y 4PM Lun-Sáb)',
    schedule_interval='0 12,21 * * 1-6',
    start_date=datetime(2025, 11, 1),
    catchup=False,
    tags=['reportes', 'almacen', 'sap-hana', 'sharepoint', 'AUT-Control_stock_quiagral_OP'],
) as dag:

    # ── Tarea 1: Extraer datos de SAP HANA → CSV ──
    extract_data = BashOperator(
        task_id='extract_data',
        bash_command=f'{PYTHON_BIN} {SCRIPTS_DIR}/01_extract_data.py',
        env={
            'HANA_HOST': os.getenv('HANA_HOST'),
            'HANA_PORT': os.getenv('HANA_PORT'),
            'HANA_USER': os.getenv('HANA_USER'),
            'HANA_PASSWORD': os.getenv('HANA_PASSWORD'),
            'HANA_DATABASE': os.getenv('HANA_DATABASE'),
            'HANA_SP': os.getenv('HANA_SP'),
            'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
            'EXECUTION_DATE': '{{ ds }}',
        }
    )

    # ── Tarea 2: CSV → Excel formateado ──
    generar_excel = BashOperator(
        task_id='generar_excel',
        bash_command=f'{PYTHON_BIN} {SCRIPTS_DIR}/02_generate_excel.py',
        env={
            'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
            'EXECUTION_DATE': '{{ ds }}',
        }
    )

    # ── Tarea 3: CSV → PDF principal (landscape A4, todas las columnas) ──
    generar_pdf = BashOperator(
        task_id='generar_pdf',
        bash_command=f'{PYTHON_BIN} {SCRIPTS_DIR}/03_generate_pdf.py',
        env={
            'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
            'EXECUTION_DATE': '{{ ds }}',
        }
    )

    # ── Tarea 4: CSV → PDF alertas (≤360 días, portrait A4) ──
    generar_pdf_alertas = BashOperator(
        task_id='generar_pdf_alertas',
        bash_command=f'{PYTHON_BIN} {SCRIPTS_DIR}/04_generate_pdf_alertas.py',
        env={
            'BASE_OUTPUT_DIR': ARCHIVOS_DIR,
            'EXECUTION_DATE': '{{ ds }}',
        }
    )

    # ── Tarea 5: Subir archivos a SharePoint via MS Graph ──
    subir_sharepoint = PythonOperator(
        task_id='upload_sharepoint',
        python_callable=upload_sharepoint,
    )

    # ── Tarea 6: Enviar correo con links de SharePoint ──
    enviar_email = PythonOperator(
        task_id='enviar_correo',
        python_callable=enviar_correo,
    )

    # ── Pipeline ──
    # extract → excel → [pdf, pdf_alertas] → upload_sharepoint → enviar_correo
    extract_data >> generar_excel >> [generar_pdf, generar_pdf_alertas] >> subir_sharepoint >> enviar_email
