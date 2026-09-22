#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para filtrar filas del archivo TSV que contengan palabras específicas en el campo "Bot Says"
y generar archivos CSV y Excel separados por cada búsqueda.

Búsquedas actuales:
- "boti" (case-insensitive)
- "MiBa" (case-insensitive, con separadores: "mi ba", "mi-ba", salto de linea; mismo patron que filtrar_miba.py)
- "Suscripciones BA" (case-insensitive)
- "Descubrir BA" o "DescubrirBA" (case-insensitive, con o sin espacio)
- "Clave Ciudad" (case-insensitive)
- "?" con o sin espacio antes (regex: [ ]?[?])
"""

import csv
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from utils_reglas import resolver_entrada, ruta_salida
from filtrar_miba import PATRON_MIBA

def filtrar_por_palabra(archivo_entrada, archivo_salida, palabra_busqueda, titulo_excel, patron_regex=None):
    """
    Filtra las filas del archivo TSV que contengan una palabra específica en Bot Says
    y las escribe en un CSV separado por punto y coma.

    Args:
        archivo_entrada: Ruta al archivo TSV de entrada
        archivo_salida: Ruta al archivo CSV de salida
        palabra_busqueda: Palabra a buscar en Bot Says (case-insensitive)
        titulo_excel: Título para la hoja de Excel
        patron_regex: Patrón regex opcional. Si se provee, se usa en lugar de búsqueda simple.
    """
    filas_filtradas = []
    nombres_columnas = []

    # Intentar diferentes codificaciones
    codificaciones = ['utf-8', 'latin-1', 'windows-1252', 'iso-8859-1']
    archivo_leido = False
    encoding_usado = None

    # Leer el archivo TSV
    for encoding in codificaciones:
        try:
            with open(archivo_entrada, 'r', encoding=encoding) as f:
                # Reiniciar por si una codificacion anterior fallo a mitad de lectura
                filas_filtradas = []
                # Usar csv.DictReader para leer el TSV con nombres de columnas
                lector = csv.DictReader(f, delimiter='\t')

                # Guardar los nombres de las columnas
                nombres_columnas = lector.fieldnames

                # Filtrar filas que contengan la palabra de búsqueda en Bot Says
                for fila in lector:
                    bot_says = fila.get('Bot Says', '')
                    if patron_regex:
                        coincide = bool(re.search(patron_regex, bot_says, re.IGNORECASE))
                    else:
                        coincide = palabra_busqueda.lower() in bot_says.lower()
                    if coincide:
                        filas_filtradas.append(fila)
                
                archivo_leido = True
                encoding_usado = encoding
                break
                
        except UnicodeDecodeError:
            # Intentar con la siguiente codificación
            continue
        except FileNotFoundError:
            print(f"[ERROR] Error: No se encuentra el archivo '{archivo_entrada}'")
            sys.exit(1)
        except Exception as e:
            print(f"[ERROR] Error al leer el archivo: {e}")
            sys.exit(1)
    
    if not archivo_leido:
        print(f"[ERROR] Error: No se pudo leer el archivo con ninguna codificación probada")
        sys.exit(1)
    
    print(f"[OK] Archivo leído correctamente: {archivo_entrada}")
    print(f"[OK] Codificación detectada: {encoding_usado}")
    print(f"[OK] Total de filas encontradas con '{palabra_busqueda}': {len(filas_filtradas)}")
    
    # Columnas que queremos en el output
    columnas_output = ['Active', 'Topic path', 'Name', 'Bot Says']
    
    # Filtrar solo las columnas especificadas
    filas_filtradas_reducidas = []
    for fila in filas_filtradas:
        fila_reducida = {col: fila.get(col, '') for col in columnas_output}
        filas_filtradas_reducidas.append(fila_reducida)
    
    # Escribir el archivo CSV con separador punto y coma y BOM UTF-8 para Excel
    try:
        with open(archivo_salida, 'w', encoding='utf-8-sig', newline='') as f:
            if filas_filtradas:
                escritor = csv.DictWriter(f, fieldnames=columnas_output, delimiter=';')
                escritor.writeheader()
                escritor.writerows(filas_filtradas_reducidas)
                print(f"[OK] Archivo generado correctamente: {archivo_salida}")
            else:
                print(f"[WARN] No se encontraron filas con '{palabra_busqueda}' en Bot Says")
                # Crear archivo vacío con solo encabezados
                escritor = csv.DictWriter(f, fieldnames=columnas_output, delimiter=';')
                escritor.writeheader()
                print(f"[OK] Archivo CSV vacío generado: {archivo_salida}")
                
    except Exception as e:
        print(f"[ERROR] Error al escribir el archivo: {e}")
        sys.exit(1)
    
    # Crear archivo Excel con los mismos datos
    try:
        archivo_excel = archivo_salida.replace('.csv', '.xlsx')
        wb = Workbook()
        sheet = wb.active
        sheet.title = titulo_excel
        
        # Agregar encabezados con formato
        for idx, col in enumerate(columnas_output, start=1):
            cell = sheet.cell(row=1, column=idx)
            cell.value = col
            cell.font = Font(bold=True, color='FFFFFF', size=11)
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Agregar datos
        if filas_filtradas:
            for row_idx, fila in enumerate(filas_filtradas_reducidas, start=2):
                for col_idx, col_name in enumerate(columnas_output, start=1):
                    sheet.cell(row=row_idx, column=col_idx).value = fila[col_name]
        
        # Ajustar ancho de columnas
        sheet.column_dimensions['A'].width = 10
        sheet.column_dimensions['B'].width = 50
        sheet.column_dimensions['C'].width = 50
        sheet.column_dimensions['D'].width = 80
        
        wb.save(archivo_excel)
        print(f"[OK] Archivo Excel generado correctamente: {archivo_excel}")
        
    except Exception as e:
        print(f"[ERROR] Error al crear el archivo Excel: {e}")
        # No hacemos sys.exit() porque el CSV ya se creó correctamente

if __name__ == "__main__":
    print("=" * 60)
    print("Filtrador de reglas - Búsquedas múltiples en Bot Says")
    print("=" * 60)

    # Entrada: --input o el rules-*.tsv más reciente. Salidas con la fecha del TSV.
    archivo_entrada, fecha_input = resolver_entrada("Corre los 6 filtros de reglas sobre un TSV")
    
    # Filtro 1: Boti
    print("\n>> Filtrando: 'Boti'")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_boti", fecha_input), "boti", "Reglas Boti")
    
    # Filtro 2: MIBA
    print("\n>> Filtrando: 'MIBA'")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_miba", fecha_input), "MiBa", "Reglas MIBA", patron_regex=PATRON_MIBA)

    # Filtro 3: Suscripciones BA
    print("\n>> Filtrando: 'Suscripciones BA'")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_suscripciones_ba", fecha_input), "Suscripciones BA", "Suscripciones BA")

    # Filtro 4: Descubrir BA / DescubrirBA
    print("\n>> Filtrando: 'Descubrir BA' / 'DescubrirBA'")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_descubrir_ba", fecha_input), "Descubrir BA", "Descubrir BA", patron_regex=r'descubrir\s?ba')

    # Filtro 5: Clave Ciudad
    print("\n>> Filtrando: 'Clave Ciudad'")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_clave_ciudad", fecha_input), "Clave Ciudad", "Clave Ciudad")

    # Filtro 6: Signo de interrogación simple (no doble)
    print("\n>> Filtrando: '?' simple (excluye ??)")
    print("-" * 60)
    filtrar_por_palabra(archivo_entrada, ruta_salida("reglas_interrogacion_simple", fecha_input), "?", "Interrogacion Simple", patron_regex=r'(?<!\?)[ ]?\?(?!\?)')

    print("\n" + "=" * 60)
    print("Proceso completado - 6 filtros ejecutados")
    print("=" * 60)
