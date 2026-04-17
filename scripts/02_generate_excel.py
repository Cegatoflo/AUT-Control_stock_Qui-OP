#!/usr/bin/env python3
"""
02_generate_excel.py
Genera reporte Excel a partir del CSV temporal.
Basado en generate_excel.py pero adaptado para Docker/Airflow.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import os
import re
import sys
from datetime import datetime
import time
import glob


# Config simple
BASE_OUTPUT_DIR = os.getenv('BASE_OUTPUT_DIR', '/workspace')
EXECUTION_DATE = os.getenv('EXECUTION_DATE', datetime.now().strftime('%Y-%m-%d'))

# Carpeta de salida: archivos/2025-12-04/
OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, EXECUTION_DATE)



def clean_date(date_str):
    if pd.isna(date_str) or date_str == '':
        return 'SIN ASIGNAR'
    s = str(date_str)
    s = re.sub(r'\s+\d{2}:\d{2}:\d{2}', '', s)
    return s if s else 'SIN ASIGNAR'


def format_date(date_str):
    if pd.isna(date_str) or date_str == '' or str(date_str).upper() == 'SIN ASIGNAR':
        return 'SIN ASIGNAR'
    try:
        dt = pd.to_datetime(str(date_str), errors='coerce')
        if pd.isna(dt):
            return clean_date(date_str)
        return dt.strftime('%d-%m-%Y')
    except Exception:
        return clean_date(date_str)


def format_stock(value):
    if pd.isna(value) or value == '':
        return 'SIN ASIGNAR'
    try:
        fv = float(value)
        if fv.is_integer():
            return str(int(fv))
        return f"{fv:.2f}"
    except Exception:
        return str(value)


def format_days(value):
    if pd.isna(value) or value == '' or str(value).upper() == 'SIN ASIGNAR':
        return 'SIN ASIGNAR'
    try:
        num = pd.to_numeric(value, errors='coerce')
        if pd.isna(num):
            return str(value)
        return str(int(round(float(num))))
    except Exception:
        return str(value)


def find_latest_csv():
    """Busca el CSV más reciente generado."""
    # Primero buscar nueva nomenclatura
    pattern_new = os.path.join(OUTPUT_DIR, 'Reporte_Almacen_Quiagral_*.csv')
    files = glob.glob(pattern_new)
    if not files:
        # Fallback a nomenclatura antigua
        pattern_old = os.path.join(OUTPUT_DIR, 'reporte_QUI_REPORTE_LOTE_ALMACEN_STOCK_*_*.csv')
        files = glob.glob(pattern_old)
    if not files:
        return None
    files.sort(key=os.path.getmtime, reverse=True)
    return files[0]


def main():
    print("=== Generando reporte Excel ===")
    
    # Buscar CSV más reciente
    csv_filename = find_latest_csv()
    
    if not csv_filename:
        print(f"ERROR: No se encontró CSV en {OUTPUT_DIR}")
        return 1
    
    print(f"Usando CSV: {csv_filename}")
    
    # Leer CSV
    df = pd.read_csv(csv_filename, dtype={
        'Articulo': str,
        'Nombre': str,
        'Proveedor': str,
        'Codigo Almacen': str,
        'Nombre Almacen': str,
        'Lote': str
    })
    
    # Forzar columnas a string
    for _s in ['Articulo', 'Nombre', 'Proveedor', 'Codigo Almacen', 'Nombre Almacen', 'Lote']:
        if _s in df.columns:
            df[_s] = df[_s].apply(lambda v: str(v) if not pd.isna(v) else v)
    
    print(f"Registros cargados: {len(df)}")
    
    # Limpiar y formatear
    for col in df.columns:
        if 'Fecha' in col:
            df[col] = df[col].apply(clean_date)
        elif col in ['Stock lote', 'Stock Actual']:
            df[col] = df[col].apply(format_stock)
        else:
            df[col] = df[col].apply(lambda v: 'SIN ASIGNAR' if pd.isna(v) or v == '' else v)
    
    # Obtener fecha para nombre de archivo usando EXECUTION_DATE
    try:
        # Usar EXECUTION_DATE del DAG en lugar de fecha del archivo CSV
        exec_date = datetime.strptime(EXECUTION_DATE, '%Y-%m-%d')
        cut_date = exec_date.strftime('%d-%m-%Y')
    except Exception:
        # Fallback a fecha actual solo si hay error
        cut_date = datetime.now().strftime('%d-%m-%Y')
    
    # Crear workbook
    wb = Workbook()
    ws = wb.active
    ws.title = 'Detalle'
    
    # Headers
    headers = [
        'Artículo', 'Nombre', 'Lote', 'F. Expiración', 'D. antes de Vencer',
        'Proveedor', 'Almacén', 'Stock Lote', 'Stock Total'
    ]
    
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='1A4D8F', end_color='1A4D8F', fill_type='solid')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # Column widths
    col_widths = [20, 50, 18, 16, 12, 36, 30, 14, 14]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    
    # Escribir datos agrupados
    current_row = 2
    soft_red_fill = PatternFill(start_color='FFCCCC', end_color='FFCCCC', fill_type='solid')
    num_red_font = Font(color='CC0000', bold=True)
    
    for (art, name), outer_df in df.groupby(['Articulo', 'Nombre'], sort=False):
        group_start = current_row
        stock_vals = pd.to_numeric(outer_df['Stock Actual'], errors='coerce')
        if not stock_vals.dropna().empty:
            total_stock_num = stock_vals.dropna().iloc[0]
            total_stock_str = format_stock(total_stock_num)
        else:
            total_stock_str = 'SIN ASIGNAR'
        
        for prov, prov_df in outer_df.groupby('Proveedor', sort=False):
            prov_start = current_row
            for _, row in prov_df.iterrows():
                values = [
                    art if current_row == group_start else None,
                    name,
                    row.get('Lote', ''),
                    format_date(row.get('Fecha de Expiracion', '')),
                    format_days(row.get('Dif Dias antes de Vencer', '')),
                    prov if current_row == prov_start else None,
                    row.get('Nombre Almacen', ''),
                    format_stock(row.get('Stock lote', '')),
                    total_stock_str if current_row == group_start else None
                ]
                
                for c_idx, val in enumerate(values, start=1):
                    cell = ws.cell(row=current_row, column=c_idx, value=val)
                    # Columnas Nombre (2) y Almacén (7): alineación a la izquierda
                    if c_idx in (2, 7):
                        cell.alignment = Alignment(horizontal='left', vertical='center')
                    # Otras columnas centradas
                    elif c_idx in (1, 6, 9):
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    else:
                        cell.alignment = Alignment(vertical='center')
                
                # Formato condicional
                raw_before = row.get('Dif Dias antes de Vencer', 'SIN ASIGNAR')
                try:
                    num_before = pd.to_numeric(raw_before, errors='coerce')
                except Exception:
                    num_before = float('nan')
                
                if not pd.isna(num_before):
                    num_int = int(round(float(num_before)))
                    if num_int < 360:
                        ws.cell(row=current_row, column=5).fill = soft_red_fill
                    if num_int < 180:
                        ws.cell(row=current_row, column=5).font = num_red_font
                
                current_row += 1
            
            # Merge provider cells
            prov_end = current_row - 1
            if prov_end > prov_start:
                ws.merge_cells(start_row=prov_start, start_column=6, end_row=prov_end, end_column=6)
                ws.cell(row=prov_start, column=6).alignment = Alignment(horizontal='center', vertical='center')
        
        # Merge articulo, nombre y stock total
        group_end = current_row - 1
        if group_end > group_start:
            # Keep merging for Artículo (col 1) and Stock Total (col 9),
            # but DO NOT merge the Nombre column (col 2) per request.
            ws.merge_cells(start_row=group_start, start_column=1, end_row=group_end, end_column=1)
            ws.merge_cells(start_row=group_start, start_column=9, end_row=group_end, end_column=9)
            ws.cell(row=group_start, column=1).alignment = Alignment(horizontal='center', vertical='center')
            ws.cell(row=group_start, column=9).alignment = Alignment(horizontal='center', vertical='center')
    
    # Guardar Excel con nueva nomenclatura: Nombre_DD_MM_YY_HH_MN
    now = datetime.now()
    timestamp = now.strftime('%d_%m_%y_%H_%M')
    output_filename = os.path.join(OUTPUT_DIR, f'Reporte_Almacen_Quiagral_{timestamp}.xlsx')
    try:
        wb.save(output_filename)
        print(f"Excel generado: {output_filename}")
        return 0
    except PermissionError:
        alt_name = output_filename.replace('.xlsx', f'_{int(time.time())}.xlsx')
        wb.save(alt_name)
        print(f"Guardado como: {alt_name}")
        return 0
    except Exception as e:
        print(f"ERROR al guardar Excel: {e}")
        return 1


if __name__ == '__main__':
    sys.exit(main())
