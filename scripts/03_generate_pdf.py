#!/usr/bin/env python3
"""
03_generate_pdf.py
Genera reporte PDF principal a partir del CSV temporal.
Basado en generate_pdf.py pero adaptado para Docker/Airflow.
"""

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
import pandas as pd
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


def clean_date(date_str):
    if pd.isna(date_str) or date_str == '':
        return 'SIN ASIGNAR'
    date_str = str(date_str)
    date_str = re.sub(r'\s+\d{2}:\d{2}:\d{2}', '', date_str)
    return date_str if date_str else 'SIN ASIGNAR'


def format_date_for_pdf(date_str):
    if pd.isna(date_str) or date_str == '' or str(date_str).upper() == 'SIN ASIGNAR':
        return 'SIN ASIGNAR'
    try:
        dt = pd.to_datetime(str(date_str), errors='coerce')
        if pd.isna(dt):
            return clean_date(date_str)
        return dt.strftime('%d-%m-%Y')
    except Exception:
        return clean_date(date_str)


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


def format_stock(value):
    if pd.isna(value) or value == '':
        return 'SIN ASIGNAR'
    try:
        fv = float(value)
        if fv.is_integer():
            return str(int(fv))
        else:
            return f"{fv:.2f}"
    except Exception:
        return str(value)


def replace_empty(value):
    if pd.isna(value) or value == '' or value == ' ':
        return 'SIN ASIGNAR'
    return str(value)


def display_text(value):
    """Return printable text for simple string fields: keep original values
    but render 'SIN ASIGNAR' only at display time for truly empty cells."""
    if pd.isna(value) or str(value).strip() == '':
        return 'SIN ASIGNAR'
    return str(value)


def create_paragraph(text, font_size=7):
    style = ParagraphStyle(
        'cell_style',
        fontSize=font_size,
        leading=font_size + 2,
        wordWrap='CJK',
        alignment=0
    )
    return Paragraph(str(text), style)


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


def find_column(df, keywords):
    lower_cols = {c.lower(): c for c in df.columns}
    for kw in keywords:
        for lc, orig in lower_cols.items():
            if kw.lower() in lc:
                return orig
    return None


def main():
    print("=== Generando reporte PDF principal ===")
    
    csv_filename = find_latest_csv()
    if not csv_filename:
        print(f"ERROR: No se encontró CSV en {OUTPUT_DIR}")
        return 1
    
    print(f"Usando CSV: {csv_filename}")
    df = pd.read_csv(csv_filename, dtype={
        'Articulo': str,
        'Nombre': str,
        'Proveedor': str,
        'Codigo Almacen': str,
        'Nombre Almacen': str,
        'Lote': str
    })
    
    print(f"Registros cargados: {len(df)}")
    
    # Detectar nombres de columna flexibles
    col_art = find_column(df, ['articulo']) or 'Articulo'
    col_name = find_column(df, ['nombre']) or 'Nombre'
    col_prov = find_column(df, ['proveedor']) or 'Proveedor'
    col_lote = find_column(df, ['lote']) or 'Lote'
    col_ing = find_column(df, ['fecha de ingreso', 'ingreso']) or 'Fecha de Ingreso'
    col_fab = find_column(df, ['fecha de fabricacion', 'fabricacion']) or 'Fecha de Fabricacion'
    col_exp = find_column(df, ['expir', 'fecha de expir', 'fecha expir']) or 'Fecha de Expiracion'
    col_dias_ing = find_column(df, ['dias desde su ingreso', 'dias desde', 'dias ingreso']) or 'Dias desde su ingreso'
    col_antes = find_column(df, ['antes de vencer', 'dif dias antes', 'dif. dias antes', 'dif dias']) or 'Dif Dias antes de Vencer'
    col_codigo_alm = find_column(df, ['codigo almacen', 'cod. almacen', 'cod almacen']) or 'Codigo Almacen'
    col_nombre_alm = find_column(df, ['nombre almacen', 'almacen']) or 'Nombre Almacen'
    col_stock_lote = find_column(df, ['stock lote', 'stock']) or 'Stock lote'
    col_stock_actual = find_column(df, ['stock actual', 'stock_total', 'stock total']) or 'Stock Actual'

    # Convertir stocks a numérico si existen
    for _c in [col_stock_lote, col_stock_actual]:
        if _c in df.columns:
            df[_c] = pd.to_numeric(df[_c], errors='coerce')

    # Forzar columnas a string para claves
    for _s in [col_art, col_name, col_prov, col_codigo_alm, col_nombre_alm, col_lote]:
        if _s in df.columns:
            df[_s] = df[_s].apply(lambda v: str(v) if not pd.isna(v) else v)
    
    # Limpiar datos
    for col in df.columns:
        if 'Fecha' in col:
            # clean_date already handles NaN and empty
            df[col] = df[col].apply(clean_date)
        elif col in ['Stock lote', 'Stock Actual']:
            df[col] = df[col].apply(format_stock)
        else:
                # Normalizar: limpiar espacios BUT do NOT replace empty strings globally.
                # We'll render 'SIN ASIGNAR' only at output time to avoid contaminating
                # grouping keys (prevents one empty cell from making the whole group show
                # as 'SIN ASIGNAR'). Keep fallback conservative.
                try:
                    df[col] = df[col].fillna('').astype(str).apply(lambda v: v.strip())
                except Exception:
                    df[col] = df[col].apply(lambda v: '' if pd.isna(v) else str(v).strip())
    
    # Ordenar por Nombre (alfabético) y Artículo para presentación
    sort_cols = []
    if col_name in df.columns:
        sort_cols.append(col_name)
    if col_art in df.columns:
        sort_cols.append(col_art)
    if sort_cols:
        try:
            df = df.sort_values(by=sort_cols, na_position='last')
        except Exception:
            pass

    # Preparar datos agrupados para tabla
    grouped_data = []
    conditional_cells = []
    outer_spans = []
    provider_spans = []
    stock_spans = []
    row_idx = 1
    
    for (art, name), outer_df in df.groupby([col_art, col_name], sort=False):
        outer_start = row_idx
        stock_vals = None
        if col_stock_actual in outer_df.columns:
            stock_vals = pd.to_numeric(outer_df[col_stock_actual], errors='coerce')
        elif col_stock_lote in outer_df.columns:
            # fallback: use first stock lote if no stock actual
            stock_vals = pd.to_numeric(outer_df[col_stock_lote], errors='coerce')
        if not stock_vals.dropna().empty:
            total_stock_num = stock_vals.dropna().iloc[0]
        else:
            total_stock_num = None
        total_stock_str = format_stock(total_stock_num)
        
        first_outer_row = True
        for prov, prov_df in outer_df.groupby(col_prov if col_prov in outer_df.columns else 'Proveedor', sort=False):
            provider_start = row_idx
            first_provider_row = True
            for _, row in prov_df.iterrows():
                # Crear fila con todas las columnas originales
                row_data = [
                    create_paragraph(display_text(art)) if first_outer_row else '',
                    create_paragraph(display_text(name)) if first_outer_row else '',
                    create_paragraph(display_text(row.get(col_lote, ''))),
                    create_paragraph(format_date_for_pdf(row.get(col_ing, ''))),
                    create_paragraph(format_date_for_pdf(row.get(col_fab, ''))),
                    create_paragraph(format_date_for_pdf(row.get(col_exp, ''))),
                    create_paragraph(format_days(row.get(col_dias_ing, ''))),
                    create_paragraph(format_days(row.get(col_antes, ''))),
                    create_paragraph(display_text(prov)) if first_provider_row else '',
                    create_paragraph(display_text(row.get(col_codigo_alm, ''))),
                    create_paragraph(display_text(row.get(col_nombre_alm, ''))),
                    create_paragraph(format_stock(row.get(col_stock_lote, ''))),
                    create_paragraph(total_stock_str) if first_outer_row else ''
                ]
                grouped_data.append(row_data)
                
                # Formato condicional para columna 7 (D. antes de Vencer)
                raw_before = row.get(col_antes, 'SIN ASIGNAR')
                try:
                    num_before = pd.to_numeric(raw_before, errors='coerce')
                    if not pd.isna(num_before):
                        conditional_cells.append((7, row_idx, float(num_before)))
                except Exception:
                    pass
                
                first_outer_row = False
                first_provider_row = False
                row_idx += 1
            
            provider_end = row_idx - 1
            if provider_end > provider_start:
                provider_spans.append((8, provider_start, 8, provider_end))
        
        outer_end = row_idx - 1
        if outer_end > outer_start:
            outer_spans.append((0, outer_start, 0, outer_end))
            outer_spans.append((1, outer_start, 1, outer_end))
            stock_spans.append((12, outer_start, 12, outer_end))
    
    # Obtener fecha usando EXECUTION_DATE
    try:
        # Usar EXECUTION_DATE del DAG en lugar de fecha del archivo CSV
        exec_date = datetime.strptime(EXECUTION_DATE, '%Y-%m-%d')
        cut_date = exec_date.strftime('%d-%m-%Y')
    except Exception:
        cut_date = datetime.now().strftime('%d-%m-%Y')
    
    # Crear PDF con nueva nomenclatura: Nombre_DD_MM_YY_HH_MN
    now = datetime.now()
    timestamp = now.strftime('%d_%m_%y_%H_%M')
    pdf_filename = os.path.join(OUTPUT_DIR, f"Reporte_Almacen_Quiagral_{timestamp}.pdf")
    doc = SimpleDocTemplate(pdf_filename, pagesize=landscape(A4),
                           rightMargin=1*cm, leftMargin=1*cm,
                           topMargin=2.2*cm, bottomMargin=1*cm)
    
    def header_footer(canvas, doc):
        canvas.saveState()
        page_width, page_height = doc.pagesize
        
        # Logo (si existe)
        logo_path = os.path.join('/app', 'Recursos', 'logo.png')
        try:
            if os.path.exists(logo_path):
                logo_h = 1.2 * cm
                img = ImageReader(logo_path)
                iw, ih = img.getSize()
                aspect = ih / float(iw)
                logo_w = logo_h / aspect
                x = doc.leftMargin
                y = page_height - doc.topMargin + (doc.topMargin - logo_h) / 2
                canvas.drawImage(img, x, y, width=logo_w, height=logo_h, mask='auto')
        except Exception:
            pass
        
        # Título
        canvas.setFont('Helvetica-Bold', 14)
        canvas.setFillColor(colors.HexColor('#1a4d8f'))
        canvas.drawCentredString(page_width / 2.0, page_height - (doc.topMargin / 2.0), 'Reporte almacen')
        
        # Fecha
        canvas.setFont('Helvetica', 9)
        canvas.setFillColor(colors.black)
        canvas.drawRightString(page_width - doc.rightMargin, page_height - (doc.topMargin / 2.0), f'Fecha de corte: {cut_date}')
        
        # Pie
        footer_y = doc.bottomMargin / 2.0
        canvas.setFont('Helvetica', 8)
        canvas.drawString(doc.leftMargin, footer_y, f'Fecha: {cut_date}')
        canvas.drawRightString(page_width - doc.rightMargin, footer_y, f'Página {canvas.getPageNumber()}')
        
        canvas.restoreState()
    
    # Crear tabla
    header_style = ParagraphStyle('header_style', fontSize=8, leading=10,
                                  textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold')
    
    table_data = [[
        Paragraph('<b>Artículo</b>', header_style),
        Paragraph('<b>Nombre</b>', header_style),
        Paragraph('<b>Lote</b>', header_style),
        Paragraph('<b>F. Ingreso</b>', header_style),
        Paragraph('<b>F. Fabricación</b>', header_style),
        Paragraph('<b>F. Expiración</b>', header_style),
        Paragraph('<b>D. desde su ingreso</b>', header_style),
        Paragraph('<b>D. antes de Vencer</b>', header_style),
        Paragraph('<b>Proveedor</b>', header_style),
        Paragraph('<b>Cód. Almacén</b>', header_style),
        Paragraph('<b>Almacén</b>', header_style),
        Paragraph('<b>Stock Lote</b>', header_style),
        Paragraph('<b>Stock Total</b>', header_style)
    ]]
    
    for row in grouped_data:
        table_data.append(row)
    
    col_widths = [1.8*cm, 4.5*cm, 2*cm, 1.8*cm, 1.8*cm, 1.8*cm,
                  1.2*cm, 1.2*cm, 3.5*cm, 2*cm, 3*cm, 1.5*cm, 1.5*cm]
    
    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    
    table_style = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1a4d8f')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 8),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('TOPPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.white),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 7),
        ('ALIGN', (0, 1), (0, -1), 'CENTER'),
        # Alineación a la izquierda para columna Nombre (1) y Almacén (10)
        ('ALIGN', (1, 1), (1, -1), 'LEFT'),
        ('ALIGN', (10, 1), (10, -1), 'LEFT'),
        # Columnas restantes centradas
        ('ALIGN', (2, 1), (9, -1), 'CENTER'),
        ('ALIGN', (11, 1), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 1), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 1), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 2),
        ('LEFTPADDING', (0, 1), (-1, -1), 3),
        ('RIGHTPADDING', (0, 1), (-1, -1), 3),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ])
    
    # Aplicar spans
    for span in outer_spans:
        table_style.add('SPAN', (span[0], span[1]), (span[2], span[3]))
        table_style.add('ALIGN', (span[0], span[1]), (span[2], span[3]), 'CENTER')
        table_style.add('VALIGN', (span[0], span[1]), (span[2], span[3]), 'MIDDLE')
    
    for span in provider_spans:
        table_style.add('SPAN', (span[0], span[1]), (span[2], span[3]))
        table_style.add('ALIGN', (span[0], span[1]), (span[2], span[3]), 'CENTER')
        table_style.add('VALIGN', (span[0], span[1]), (span[2], span[3]), 'MIDDLE')
    
    for span in stock_spans:
        table_style.add('SPAN', (span[0], span[1]), (span[2], span[3]))
        table_style.add('ALIGN', (span[0], span[1]), (span[2], span[3]), 'CENTER')
        table_style.add('VALIGN', (span[0], span[1]), (span[2], span[3]), 'MIDDLE')
    
    # Formato condicional
    for (col_i, row_i, num_val) in conditional_cells:
        try:
            if num_val < 360:
                table_style.add('BACKGROUND', (col_i, row_i), (col_i, row_i), colors.HexColor('#ff6666'))
        except Exception:
            pass
    
    table.setStyle(table_style)
    elements = [table]
    
    doc.build(elements, onFirstPage=header_footer, onLaterPages=header_footer)
    print(f"PDF generado: {pdf_filename}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
