#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Funciones comunes a los scripts filtrar_*.py:

- Elegir el TSV de entrada: el que se pase con --input, o si no se pasa nada,
  el rules-*.tsv mas reciente de la carpeta del proyecto (segun la fecha que
  trae en el nombre, no la fecha de modificacion del archivo).
- Armar el nombre de salida con la fecha del TSV usado:
  reglas_boti + rules-2026.09.22-12.35.tsv -> reglas_boti_2026-09-22.csv
"""

import argparse
import glob
import os
import re
import sys

# Carpeta donde estan los scripts y los TSV
CARPETA_PROYECTO = os.path.dirname(os.path.abspath(__file__))

# Fecha (y hora opcional) en el nombre del TSV. Soporta los formatos usados:
#   rules-2026.09.22-12.35.tsv  /  rules-2025_12_01-18_28.tsv
PATRON_FECHA = r'(\d{4})[._-](\d{2})[._-](\d{2})(?:[._-](\d{2})[._-](\d{2}))?'


def fecha_desde_nombre(archivo_entrada):
    """Devuelve 'AAAA-MM-DD' a partir del nombre del TSV, o None si no tiene fecha."""
    m = re.search(PATRON_FECHA, os.path.basename(archivo_entrada))
    if not m:
        return None
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"


def tsv_mas_reciente(carpeta=CARPETA_PROYECTO):
    """Devuelve la ruta del rules-*.tsv con la fecha/hora mas nueva en el nombre."""
    candidatos = []
    for ruta in glob.glob(os.path.join(carpeta, 'rules-*.tsv')):
        m = re.search(PATRON_FECHA, os.path.basename(ruta))
        if m:
            clave = tuple(g or '00' for g in m.groups())
            candidatos.append((clave, ruta))
    if not candidatos:
        return None
    return max(candidatos)[1]


def resolver_entrada(descripcion):
    """
    Lee --input de la linea de comandos (o elige el TSV mas reciente),
    valida que tenga fecha en el nombre e informa por consola cual se usa.

    Returns:
        (archivo_entrada, fecha) con fecha en formato 'AAAA-MM-DD'
    """
    parser = argparse.ArgumentParser(description=descripcion)
    parser.add_argument(
        '--input', '-i',
        help='TSV de entrada. Por defecto: el rules-*.tsv mas reciente de la carpeta del proyecto.'
    )
    args = parser.parse_args()

    if args.input:
        archivo_entrada = args.input
        origen = "indicado con --input"
    else:
        archivo_entrada = tsv_mas_reciente()
        origen = "el mas reciente de la carpeta"
        if not archivo_entrada:
            print(f"[ERROR] No hay archivos rules-*.tsv con fecha en {CARPETA_PROYECTO}")
            sys.exit(1)

    if not os.path.isfile(archivo_entrada):
        print(f"[ERROR] No se encuentra el archivo '{archivo_entrada}'")
        sys.exit(1)

    fecha = fecha_desde_nombre(archivo_entrada)
    if not fecha:
        print(f"[ERROR] No se encontro una fecha en el nombre '{os.path.basename(archivo_entrada)}'")
        sys.exit(1)

    print(f">> TSV de entrada: {os.path.basename(archivo_entrada)} ({origen})")
    print(f">> Fecha del TSV:  {fecha}")
    return archivo_entrada, fecha


def ruta_salida(nombre_base, fecha):
    """reglas_boti + 2026-09-22 -> <carpeta del proyecto>/reglas_boti_2026-09-22.csv"""
    return os.path.join(CARPETA_PROYECTO, f"{nombre_base}_{fecha}.csv")
