# Clave Ciudad AGIP - Filtrador de Intenciones

## 📋 Descripción

Script en Python para detectar y enlistar todas las intenciones conversacionales donde se mencione "Clave Ciudad" en un sistema de chatbot. El proyecto analiza archivos TSV de reglas conversacionales y extrae aquellas que hacen referencia a la Clave Ciudad de AGIP (Administración Gubernamental de Ingresos Públicos de Buenos Aires).

## 🎯 Objetivo

Identificar todas las intenciones del chatbot que requieren o mencionan la **Clave Ciudad** (credencial necesaria para realizar trámites en la web de AGIP) para facilitar su análisis, documentación y mantenimiento.

## ✨ Características

- ✅ Búsqueda automática de "Clave Ciudad" en el campo `Bot Says` de las reglas
- ✅ Soporte para múltiples codificaciones (UTF-8, Latin-1, Windows-1252, ISO-8859-1)
- ✅ Generación de **dos formatos de salida**:
  - **CSV** con separador punto y coma (`;`) y BOM UTF-8 para compatibilidad con Excel
  - **XLSX** con formato profesional (encabezados con estilo, columnas ajustadas)
- ✅ Extracción de solo 4 columnas relevantes: `Active`, `Topic path`, `Name`, `Bot Says`
- ✅ Manejo robusto de errores y mensajes informativos

## 📦 Requisitos

```bash
pip install openpyxl
```

## 🚀 Uso

### Ejecución Básica

```bash
python filtrar_clave_ciudad.py
```

### Configuración de Archivos

Por defecto, el script busca:
- **Entrada**: `rules-2025.10.28-13.55.tsv`
- **Salida CSV**: `reglas_clave_ciudad.csv`
- **Salida Excel**: `reglas_clave_ciudad.xlsx`

Para cambiar estos archivos, edita las variables en la sección `if __name__ == "__main__"`:

```python
archivo_entrada = "tu_archivo.tsv"
archivo_salida = "tu_salida.csv"
```

## 📊 Formato de Salida

### Columnas incluidas:

| Columna | Descripción |
|---------|-------------|
| `Active` | Estado de la regla (true/false) |
| `Topic path` | Ruta jerárquica del tema |
| `Name` | Nombre identificador de la regla |
| `Bot Says` | Respuesta del bot que contiene "Clave Ciudad" |

### Ejemplo de salida:

```
Active;Topic path;Name;Bot Says
true;Desarrollo humano/Inclusión social;DH07CUX02 SAP;Para hacer el trámite necesitás tu Clave Ciudad Nivel 2...
```

## 🔍 Funcionamiento

1. **Lectura del TSV**: Intenta leer el archivo con diferentes codificaciones hasta encontrar la correcta
2. **Filtrado**: Busca "clave ciudad" (case-insensitive) en el campo `Bot Says`
3. **Generación CSV**: Crea archivo con UTF-8-BOM para compatibilidad con Excel
4. **Generación Excel**: Crea archivo `.xlsx` con formato profesional:
   - Encabezados con fondo azul (#4472C4) y texto blanco
   - Columnas con anchos optimizados
   - Formato limpio y legible

## 📈 Salida del Script

```
============================================================
Filtrador de reglas - Búsqueda: 'clave ciudad' en Bot Says
============================================================
✓ Archivo leído correctamente: rules-2025.10.28-13.55.tsv
✓ Codificación detectada: latin-1
✓ Total de filas encontradas con 'clave ciudad': 42
✓ Archivo generado correctamente: reglas_clave_ciudad.csv
✓ Archivo Excel generado correctamente: reglas_clave_ciudad.xlsx
============================================================
Proceso completado
============================================================
```

## 🛠️ Estructura del Código

```python
filtrar_clave_ciudad(archivo_entrada, archivo_salida)
    ├── Detección automática de codificación
    ├── Lectura y filtrado de datos
    ├── Generación de CSV (con UTF-8-BOM)
    └── Generación de Excel (con formato)
```

## 📝 Notas Técnicas

- **Codificación**: El script prueba automáticamente UTF-8, Latin-1, Windows-1252 e ISO-8859-1
- **UTF-8-BOM**: El CSV incluye BOM para que Excel reconozca correctamente los caracteres especiales (tildes, ñ, emojis)
- **Búsqueda case-insensitive**: Detecta "Clave Ciudad", "clave ciudad", "CLAVE CIUDAD", etc.

## 🤝 Contexto

Este proyecto forma parte del análisis de conversaciones del chatbot del Gobierno de la Ciudad de Buenos Aires (BA), específicamente para identificar todos los flujos conversacionales que involucran la **Clave Ciudad de AGIP**.

### ¿Qué es la Clave Ciudad?

La Clave Ciudad es una credencial de seguridad que permite a los contribuyentes realizar trámites online en la web de AGIP, como:
- Declaraciones juradas de Ingresos Brutos
- Consultas de deuda
- Gestión de servicios tributarios
- Y otros trámites relacionados con impuestos de la Ciudad de Buenos Aires

## 📄 Licencia

Este proyecto está bajo licencia [especificar licencia].

## 👤 Autor

EdVeralli

## 🔗 Enlaces Relacionados

- [AGIP - Clave Ciudad](https://claveciudad.agip.gob.ar/)
- [Buenos Aires Ciudad - Obtención Clave Ciudad](https://buenosaires.gob.ar/tramites/obtencion-clave-ciudad)

---

**Última actualización**: Octubre 2025
