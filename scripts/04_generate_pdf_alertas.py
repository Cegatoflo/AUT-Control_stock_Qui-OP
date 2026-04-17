#!/usr/bin/env python3
"""
04_generate_pdf_alertas.py
Genera PDF de alertas (productos por vencer <= 360 días).
Basado en Reporte_Almacen_alertas.py pero adaptado para Docker/Airflow.
"""

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
import os
import re
import sys
import glob
from datetime import datetime


# Config simple
BASE_OUTPUT_DIR = os.getenv('BASE_OUTPUT_DIR', '/workspace')
EXECUTION_DATE = os.getenv('EXECUTION_DATE', datetime.now().strftime('%Y-%m-%d'))

# Carpeta de salida: archivos/2025-12-04/
OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, EXECUTION_DATE)


def find_column(df, keywords):
    lower_cols = {c.lower(): c for c in df.columns}
    for kw in keywords:
        for lc, orig in lower_cols.items():
            if kw.lower() in lc:
                return orig
    return None


def clean_date(date_str):
    if pd.isna(date_str) or str(date_str).strip() == '':
        return 'SIN ASIGNAR'
    s = str(date_str)
    s = re.sub(r"\s+\d{2}:\d{2}:\d{2}$", '', s)
    return s


def format_date_for_pdf(date_str):
    if pd.isna(date_str) or str(date_str).strip() == '':
        return 'SIN ASIGNAR'
    try:
        dt = pd.to_datetime(str(date_str), errors='coerce')
        if pd.isna(dt):
            return clean_date(date_str)
        return dt.strftime('%d-%m-%Y')
    except Exception:
        return clean_date(date_str)


def format_days(value):
    try:
        num = pd.to_numeric(value, errors='coerce')
        if pd.isna(num):
            return 'SIN ASIGNAR'
        return str(int(round(float(num))))
    except Exception:
        return str(value)


def format_stock(value):
    try:
        if pd.isna(value) or str(value).strip() == '':
            return 'SIN ASIGNAR'
        fv = float(value)
        if fv.is_integer():
            return str(int(fv))
        return f"{fv:.2f}"
    except Exception:
        return str(value)


def display_text(value):
    """Return printable text for simple string fields: render 'SIN ASIGNAR'
    only at display time for truly-empty values."""
    if pd.isna(value) or str(value).strip() == '':
        return 'SIN ASIGNAR'
    return str(value)


def find_latest_csv():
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
    print("=== Generando reporte PDF de ALERTAS ===")
    
    csv_filename = find_latest_csv()
    if not csv_filename:
        print(f"ERROR: No se encontró CSV en {OUTPUT_DIR}")
        return 1
    
    print(f"Usando CSV: {csv_filename}")
    
    df = pd.read_csv(csv_filename, dtype=str)
    print(f"Registros cargados: {len(df)}")
    
    # Detectar columnas
    col_art = find_column(df, ['articulo']) or 'Articulo'
    col_name = find_column(df, ['nombre']) or 'Nombre'
    col_lote = find_column(df, ['lote']) or 'Lote'
    col_exp = find_column(df, ['expir', 'fecha de expir', 'fecha expir']) or 'Fecha de Expiracion'
    col_antes = find_column(df, ['antes de vencer', 'dif dias antes', 'dif. dias antes']) or 'Dif Dias antes de Vencer'
    
    if 'Nombre Almacen' in df.columns:
        col_alm = 'Nombre Almacen'
    elif 'Codigo Almacen' in df.columns:
        col_alm = 'Codigo Almacen'
    else:
        col_alm = find_column(df, ['nombre almacen', 'almacen']) or 'Nombre Almacen'
    
    col_stock = find_column(df, ['stock lote', 'stock']) or 'Stock lote'
    
    # Validar columna
    if col_antes not in df.columns:
        print("ERROR: No se encontró columna 'D. antes de Vencer'")
        return 1
    
    df[col_antes] = pd.to_numeric(df[col_antes], errors='coerce')
    
    # Filtrar <= 360 días
    mask = df[col_antes].notna() & (df[col_antes] <= 360)
    df_alert = df[mask].copy()
    
    if df_alert.empty:
        print("No hay registros con D. antes de Vencer <= 360 días. No se generará PDF.")
        return 0
    
    print(f"Registros filtrados (<=360 días): {len(df_alert)}")
    
    # Ordenar por Nombre (alfabético) y Artículo para presentación
    sort_cols = []
    if col_name in df_alert.columns:
        sort_cols.append(col_name)
    if col_art in df_alert.columns:
        sort_cols.append(col_art)
    if sort_cols:
        try:
            df_alert = df_alert.sort_values(by=sort_cols, na_position='last')
        except Exception:
            pass

    # Limpiar columnas: normalizar y marcar solo celdas vacías como 'SIN ASIGNAR'
    for c in [col_art, col_name, col_lote, col_exp, col_alm, col_stock]:
        if c in df_alert.columns:
            try:
                # Normalize trimming but do NOT globally replace with 'SIN ASIGNAR'.
                # We'll display 'SIN ASIGNAR' only at render time to avoid
                # contaminating grouping keys.
                df_alert[c] = df_alert[c].fillna('').astype(str).apply(lambda v: v.strip())
            except Exception:
                df_alert[c] = df_alert[c].apply(lambda v: '' if pd.isna(v) else str(v).strip())
    
    # Estilos
    header_style = ParagraphStyle('header', fontSize=10, leading=12,
                                  textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold')
    cell_style = ParagraphStyle('cell', fontSize=10, leading=12, alignment=0, fontName='Helvetica')
    
    # Crear filas agrupadas
    rows = []
    group_spans = []
    row_idx = 1
    
    for (art, name), group in df_alert.groupby([col_art, col_name], sort=False):
        start = row_idx
        for _, r in group.iterrows():
            art_cell = Paragraph(display_text(art), cell_style) if row_idx == start else ''
            name_cell = Paragraph(display_text(name), cell_style) if row_idx == start else ''
            lote_cell = Paragraph(display_text(r.get(col_lote, '')), cell_style)
            exp_cell = Paragraph(format_date_for_pdf(r.get(col_exp, '')), cell_style)
            
            dias_val = r.get(col_antes, None)
            dias_num = None if pd.isna(dias_val) else int(round(float(dias_val)))
            
            if dias_num is None:
                dias_cell = Paragraph('SIN ASIGNAR', cell_style)
            else:
                if dias_num < 180:
                    dias_cell = Paragraph(f'<font color="#cc0000"><b>{dias_num}</b></font>', cell_style)
                else:
                    dias_cell = Paragraph(str(dias_num), cell_style)
            
            alm_cell = Paragraph(display_text(r.get(col_alm, '')), cell_style)
            stock_cell = Paragraph(format_stock(r.get(col_stock, '')), cell_style)
            
            rows.append([art_cell, name_cell, lote_cell, exp_cell, dias_cell, alm_cell, stock_cell])
            row_idx += 1
        
        end = row_idx - 1
        if end > start:
            group_spans.append((0, start, 0, end))
            group_spans.append((1, start, 1, end))
    
    # Fecha usando EXECUTION_DATE
    try:
        # Usar EXECUTION_DATE del DAG en lugar de fecha del archivo CSV
        exec_date = datetime.strptime(EXECUTION_DATE, '%Y-%m-%d')
        cut_date = exec_date.strftime('%d-%m-%Y')
    except Exception:
        cut_date = datetime.now().strftime('%d-%m-%Y')
    
    # Crear PDF alertas con nueva nomenclatura: Nombre_DD_MM_YY_HH_MN
    now = datetime.now()
    timestamp = now.strftime('%d_%m_%y_%H_%M')
    pdf_filename = os.path.join(OUTPUT_DIR, f"Reporte_Alertas_Quiagral_{timestamp}.pdf")
    doc = SimpleDocTemplate(pdf_filename, pagesize=A4,
                           rightMargin=1*cm, leftMargin=1*cm,
                           topMargin=2.2*cm, bottomMargin=1*cm)
    
    def header_footer(canvas, doc):
        canvas.saveState()
        page_w, page_h = doc.pagesize
        
        # Logo
        logo_path = os.path.join('/app', 'Recursos', 'logo.png')
        try:
            if os.path.exists(logo_path):
                logo_h = 1.2 * cm
                img = ImageReader(logo_path)
                iw, ih = img.getSize()
                aspect = ih / float(iw)
                logo_w = logo_h / aspect
                x = doc.leftMargin
                y = page_h - doc.topMargin + (doc.topMargin - logo_h) / 2
                canvas.drawImage(img, x, y, width=logo_w, height=logo_h, mask='auto')
        except Exception:
            pass
        
        canvas.setFont('Helvetica-Bold', 14)
        canvas.setFillColor(colors.HexColor('#1a4d8f'))
        canvas.drawCentredString(page_w / 2.0, page_h - (doc.topMargin / 2.0), 'Reporte almacen - ALERTAS')
        
        canvas.setFont('Helvetica', 9)
        canvas.setFillColor(colors.black)
        canvas.drawRightString(page_w - doc.rightMargin, page_h - (doc.topMargin / 2.0), f'Fecha de corte: {cut_date}')
        
        footer_y = doc.bottomMargin / 2.0
        canvas.setFont('Helvetica', 8)
        canvas.drawString(doc.leftMargin, footer_y, f'Fecha: {cut_date}')
        canvas.drawRightString(page_w - doc.rightMargin, footer_y, f'Página {canvas.getPageNumber()}')
        
        canvas.restoreState()
    
    # Tabla
    table_data = [[
        Paragraph('<b>Artículo</b>', header_style),
        Paragraph('<b>Nombre</b>', header_style),
        Paragraph('<b>Lote</b>', header_style),
        Paragraph('<b>F. Expiración</b>', header_style),
        Paragraph('<b>D. antes de Vencer</b>', header_style),
        Paragraph('<b>Almacén</b>', header_style),
        Paragraph('<b>Stock Lote</b>', header_style)
    ]]
    
    for r in rows:
        table_data.append(r)
    
    col_widths = [1.8*cm, 4.5*cm, 2*cm, 2*cm, 1.5*cm, 3*cm, 1.7*cm]
    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    
    table_style = TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1a4d8f')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,0), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 10),
        ('BACKGROUND', (0,1), (-1,-1), colors.white),
        ('FONTNAME', (0,1), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,1), (-1,-1), 10),
        ('VALIGN', (0,1), (-1,-1), 'TOP'),
        # Alineación a la izquierda para columna Nombre (1) y Almacén (5)
        ('ALIGN', (1,1), (1,-1), 'LEFT'),
        ('ALIGN', (5,1), (5,-1), 'LEFT'),
        # Otras columnas centradas
        ('ALIGN', (0,1), (0,-1), 'CENTER'),
        ('ALIGN', (2,1), (4,-1), 'CENTER'),
        ('ALIGN', (6,1), (6,-1), 'CENTER'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
    ])
    
    # Spans
    for span in group_spans:
        table_style.add('SPAN', (span[0], span[1]), (span[2], span[3]))
        table_style.add('ALIGN', (span[0], span[1]), (span[2], span[3]), 'CENTER')
        table_style.add('VALIGN', (span[0], span[1]), (span[2], span[3]), 'MIDDLE')
    
    # Formato condicional
    for r_idx in range(1, len(table_data)):
        cell = table_data[r_idx][4]
        txt = ''.join(cell.getPlainText().split()) if hasattr(cell, 'getPlainText') else ''
        try:
            val = int(txt) if txt not in ('', 'SINASIGNAR', 'SIN ASIGNAR') else None
        except Exception:
            val = None
        # Resaltar en rojo cuando <= 360 (incluir 360) usando el mismo color definido en el PDF principal
        if val is not None and val <= 360:
            table_style.add('BACKGROUND', (4, r_idx), (4, r_idx), colors.HexColor('#ff6666'))
    
    table.setStyle(table_style)
    elements = [table]
    
    doc.build(elements, onFirstPage=header_footer, onLaterPages=header_footer)
    print(f"PDF de alertas generado: {pdf_filename}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
