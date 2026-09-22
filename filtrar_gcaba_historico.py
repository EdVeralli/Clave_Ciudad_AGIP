#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para filtrar filas del archivo TSV que contengan "gcaba_historico"
en el campo "Bot Says" y generar un CSV separado por punto y coma (+ Excel).
"""

import csv
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from utils_reglas import resolver_entrada, ruta_salida

# Texto a buscar (en minúsculas para comparación case-insensitive)
TEXTO_BUSCAR = "gcaba_historico"


def filtrar_gcaba_historico(archivo_entrada, archivo_salida):
    """
    Filtra las filas del archivo TSV que contengan "gcaba_historico" en Bot Says
    y las escribe en un CSV separado por punto y coma.

    Args:
        archivo_entrada: Ruta al archivo TSV de entrada
        archivo_salida: Ruta al archivo CSV de salida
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
                lector = csv.DictReader(f, delimiter='\t')
                nombres_columnas = lector.fieldnames

                for fila in lector:
                    bot_says = fila.get('Bot Says', '').lower()
                    if TEXTO_BUSCAR in bot_says:
                        filas_filtradas.append(fila)

                archivo_leido = True
                encoding_usado = encoding
                break

        except UnicodeDecodeError:
            continue
        except FileNotFoundError:
            print(f"✗ Error: No se encuentra el archivo '{archivo_entrada}'")
            sys.exit(1)
        except Exception as e:
            print(f"✗ Error al leer el archivo: {e}")
            sys.exit(1)

    if not archivo_leido:
        print(f"✗ Error: No se pudo leer el archivo con ninguna codificación probada")
        sys.exit(1)

    print(f"✓ Archivo leído correctamente: {archivo_entrada}")
    print(f"✓ Codificación detectada: {encoding_usado}")
    print(f"✓ Total de filas encontradas con '{TEXTO_BUSCAR}': {len(filas_filtradas)}")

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
            escritor = csv.DictWriter(f, fieldnames=columnas_output, delimiter=';')
            escritor.writeheader()
            if filas_filtradas:
                escritor.writerows(filas_filtradas_reducidas)
                print(f"✓ Archivo generado correctamente: {archivo_salida}")
            else:
                print(f"⚠ No se encontraron filas con '{TEXTO_BUSCAR}' en Bot Says")
                print(f"✓ Archivo CSV vacío generado: {archivo_salida}")
    except Exception as e:
        print(f"✗ Error al escribir el archivo: {e}")
        sys.exit(1)

    # Crear archivo Excel con los mismos datos
    try:
        archivo_excel = archivo_salida.replace('.csv', '.xlsx')
        wb = Workbook()
        sheet = wb.active
        sheet.title = "Reglas gcaba_historico"

        # Encabezados con formato
        for idx, col in enumerate(columnas_output, start=1):
            cell = sheet.cell(row=1, column=idx)
            cell.value = col
            cell.font = Font(bold=True, color='FFFFFF', size=11)
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')

        # Datos
        if filas_filtradas:
            for row_idx, fila in enumerate(filas_filtradas_reducidas, start=2):
                for col_idx, col_name in enumerate(columnas_output, start=1):
                    sheet.cell(row=row_idx, column=col_idx).value = fila[col_name]

        # Ancho de columnas
        sheet.column_dimensions['A'].width = 10
        sheet.column_dimensions['B'].width = 50
        sheet.column_dimensions['C'].width = 50
        sheet.column_dimensions['D'].width = 80

        wb.save(archivo_excel)
        print(f"✓ Archivo Excel generado correctamente: {archivo_excel}")

    except Exception as e:
        print(f"✗ Error al crear el archivo Excel: {e}")
        # No hacemos sys.exit() porque el CSV ya se creó correctamente


if __name__ == "__main__":
    print("=" * 60)
    print("Filtrador de reglas - Búsqueda: 'gcaba_historico' en Bot Says")
    print("=" * 60)

    # Entrada: --input o el rules-*.tsv más reciente. Salida con la fecha del TSV.
    archivo_entrada, fecha_input = resolver_entrada("Filtra reglas con 'gcaba_historico' en Bot Says")
    archivo_salida = ruta_salida("reglas_gcaba_historico", fecha_input)

    filtrar_gcaba_historico(archivo_entrada, archivo_salida)

    print("=" * 60)
    print("Proceso completado")
    print("=" * 60)
