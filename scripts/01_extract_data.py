#!/usr/bin/env python3
"""
01_extract_data.py
Extrae datos del Stored Procedure de SAP HANA y genera CSV temporal.
Basado en test_connection_procedure.py pero adaptado para Docker/Airflow.
"""

import logging
import sys
import os
import csv
from datetime import datetime
from hdbcli import dbapi

# Configuración de logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s: %(message)s')
logger = logging.getLogger(__name__)


def export_to_csv(columns, rows, output_csv_path):
    """Exporta las filas a CSV."""
    os.makedirs(os.path.dirname(output_csv_path) or '.', exist_ok=True)
    with open(output_csv_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(columns)
        for row in rows:
            out = []
            for v in row:
                if v is None:
                    out.append('')
                else:
                    out.append(str(v))
            writer.writerow(out)
    logger.info(f"CSV exportado: {output_csv_path}")


def main():
    # Configuración desde variables de entorno (con valores por defecto)
    address = os.getenv('HANA_HOST')
    port = int(os.getenv('HANA_PORT')) if os.getenv('HANA_PORT') else None
    user = os.getenv('HANA_USER')
    password = os.getenv('HANA_PASSWORD')
    database = os.getenv('HANA_DATABASE')
    sp_name = os.getenv('HANA_SP')

    # Directorio de salida simple: BASE_OUTPUT_DIR/FECHA/
    base_output_dir = os.getenv('BASE_OUTPUT_DIR')
    execution_date = os.getenv('EXECUTION_DATE') or datetime.now().strftime('%Y-%m-%d')
    
    # Crear carpeta de salida: archivos/2025-12-04/
    output_dir = os.path.join(base_output_dir, execution_date)
    
    try:
        logger.info(f"Conectando a SAP HANA {address}:{port} (database={database}, user={user})")
        
        connection = dbapi.connect(
            address=address,
            port=port,
            user=user,
            password=password,
            database=database,
        )
        
        logger.info("Conexión establecida correctamente")
        
        cursor = connection.cursor()
        sp_full = f'"{database}"."{sp_name}"'
        logger.info(f"Ejecutando stored procedure: {sp_full}")
        cursor.callproc(sp_full)
        
        # Obtener columnas
        columns = [desc[0] for desc in cursor.description] if cursor.description else []
        logger.info(f"Columnas devueltas: {len(columns)}")
        
        if not columns:
            logger.error("El stored procedure no devolvió columnas.")
            return 1
        
        # Leer todas las filas
        rows = list(cursor)
        logger.info(f"Registros obtenidos: {len(rows)}")
        
        cursor.close()
        connection.close()
        
        # Generar nombre de archivo con nueva nomenclatura: Nombre_DD_MM_YY_HH_MN
        now = datetime.now()
        timestamp = now.strftime('%d_%m_%y_%H_%M')
        output_csv = os.path.join(output_dir, f'Reporte_Almacen_Quiagral_{timestamp}.csv')
        
        # Exportar a CSV
        export_to_csv(columns, rows, output_csv)
        
        print(f"SUCCESS: {output_csv}")
        print(f"COLUMNS: {len(columns)}")
        print(f"ROWS: {len(rows)}")
        
        return 0
        
    except Exception as exc:
        logger.exception(f"Error al ejecutar el stored procedure: {exc}")
        return 1


if __name__ == '__main__':
    sys.exit(main())
