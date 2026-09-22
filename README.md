# Clave Ciudad AGIP - Filtros de reglas del chatbot

Scripts en Python que leen el export de reglas conversacionales del chatbot (archivos `rules-*.tsv`) y listan las reglas cuyo campo `Bot Says` menciona algo puntual (Boti, MiBA, Clave Ciudad, etc.). Cada filtro genera un **CSV** (separado por `;`, UTF-8 con BOM para Excel) y un **XLSX** con las columnas `Active`, `Topic path`, `Name` y `Bot Says`.

## Requisitos

```powershell
pip install openpyxl
```

## Cómo correrlos

Desde PowerShell, siempre parado en la carpeta del proyecto:

```powershell
cd "C:\GCBA\Clave_Ciudad_AGIP"
python filtrar_miba.py
```

- **Sin argumentos**, cada script usa el `rules-*.tsv` **más reciente** de la carpeta (según la fecha del nombre, no la fecha de modificación del archivo).
- Para usar otro TSV: `python filtrar_miba.py --input rules-2026.07.16-15.57.tsv`
- Al arrancar, el script informa qué TSV está usando y su fecha.
- La salida lleva la fecha del TSV usado: `rules-2026.09.22-12.35.tsv` → `reglas_miba_2026-09-22.csv` / `.xlsx`. Así no se pisan resultados de distintos exports.

## Scripts

| Script | Busca en `Bot Says` | Salida |
|---|---|---|
| `filtrar_boti.py` | `boti` | `reglas_boti_<fecha>` |
| `filtrar_miba.py` | `MiBa`, también con separador: `mi ba`, `mi-ba`, `mi_ba`, `mi.ba` o salto de línea entre "mi" y "ba" (excluye casos como "mi barrio") | `reglas_miba_<fecha>` |
| `filtrar_clave_ciudad.py` | `clave ciudad` | `reglas_clave_ciudad_<fecha>` |
| `filtrar_elegi_letra.py` | `Elegí la letra` / `Elegí una letra` | `reglas_elegi_letra_<fecha>` |
| `filtrar_gcaba_historico.py` | `gcaba_historico` | `reglas_gcaba_historico_<fecha>` |
| `filtrar_reglas_multiples.py` | Corre 6 filtros juntos: Boti, MiBa, Suscripciones BA, Descubrir BA, Clave Ciudad y `?` simple | un archivo por filtro, con fecha |

Todas las búsquedas ignoran mayúsculas/minúsculas. `utils_reglas.py` tiene las funciones comunes (elegir el TSV de entrada y armar el nombre de salida con la fecha).

## TSV en el repo

En el repo se mantienen **solo los 3 TSV más recientes**. `rules-*.tsv` está en `.gitignore`, así que cada TSV nuevo se agrega a mano y se saca el más viejo (queda en el disco, solo sale del repo):

```powershell
cd "C:\GCBA\Clave_Ciudad_AGIP"
git add -f rules-AAAA.MM.DD-HH.MM.tsv
git rm --cached rules-<el_mas_viejo_del_repo>.tsv
git commit -m "Actualiza TSV de entrada"
git push
```

## Autor

EdVeralli
