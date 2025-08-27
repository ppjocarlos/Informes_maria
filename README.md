# Convertidor de Excel a DataFrame

Este script te permite convertir archivos Excel (.xlsx, .xls) en DataFrames de pandas con múltiples opciones de configuración.

## Características

- ✅ Lectura de archivos Excel (.xlsx y .xls)
- ✅ Selección de hojas específicas
- ✅ Filtrado de columnas
- ✅ Salto de filas iniciales
- ✅ Información detallada del DataFrame
- ✅ Exportación a múltiples formatos (CSV, Excel, JSON)
- ✅ Modo interactivo y línea de comandos
- ✅ Manejo de errores robusto

## Instalación

1. Asegúrate de tener Python 3.7+ instalado
2. Instala las dependencias:

```bash
pip install -r requirements.txt
```

## Uso

### Modo Interactivo

Ejecuta el script sin argumentos para usar el modo interactivo:

```bash
python main.py
```

El script te guiará paso a paso para:
- Seleccionar el archivo Excel
- Elegir la hoja a leer
- Ver información del DataFrame
- Guardar el resultado

### Línea de Comandos

#### Uso Básico

```bash
# Leer la primera hoja de un archivo Excel
python main.py datos.xlsx

# Leer una hoja específica por nombre
python main.py datos.xlsx --hoja "Hoja1"

# Leer una hoja específica por índice
python main.py datos.xlsx --hoja 0
```

#### Opciones Avanzadas

```bash
# Listar todas las hojas disponibles
python main.py datos.xlsx --listar-hojas

# Leer columnas específicas
python main.py datos.xlsx --columnas "Nombre" "Edad" "Ciudad"

# Saltar las primeras 2 filas
python main.py datos.xlsx --skip-rows 2

# Guardar el resultado en CSV
python main.py datos.xlsx --guardar salida.csv

# Guardar en formato Excel
python main.py datos.xlsx --guardar salida.xlsx --formato excel

# Guardar en formato JSON
python main.py datos.xlsx --guardar salida.json --formato json
```

#### Combinando Opciones

```bash
# Leer hoja específica, columnas específicas y guardar
python main.py datos.xlsx --hoja "Ventas" --columnas "Fecha" "Producto" "Precio" --guardar ventas.csv
```

## Parámetros Disponibles

| Parámetro | Abreviatura | Descripción |
|-----------|-------------|-------------|
| `archivo` | - | Ruta al archivo Excel (obligatorio) |
| `--hoja` | `-s` | Nombre o índice de la hoja a leer |
| `--columnas` | `-c` | Lista de columnas específicas a leer |
| `--skip-rows` | `-r` | Número de filas a saltar al inicio |
| `--listar-hojas` | `-l` | Listar todas las hojas disponibles |
| `--guardar` | `-g` | Archivo de salida para guardar |
| `--formato` | `-f` | Formato de salida (csv, excel, json) |

## Ejemplos de Uso

### Ejemplo 1: Análisis Rápido
```bash
python main.py ventas_2024.xlsx
```
Esto leerá la primera hoja y mostrará información completa del DataFrame.

### Ejemplo 2: Extracción de Datos Específicos
```bash
python main.py empleados.xlsx --hoja "Personal" --columnas "ID" "Nombre" "Departamento" --guardar personal.csv
```
Esto extraerá solo las columnas especificadas y las guardará en CSV.

### Ejemplo 3: Exploración de Archivo
```bash
python main.py datos_complejos.xlsx --listar-hojas
```
Esto te mostrará todas las hojas disponibles para que puedas elegir la correcta.

## Información del DataFrame

El script muestra automáticamente:

- **Dimensiones**: Número de filas y columnas
- **Tipos de datos**: Tipo de cada columna
- **Vista previa**: Primeras y últimas 5 filas
- **Información general**: Memoria, tipos, valores no nulos
- **Estadísticas descriptivas**: Para columnas numéricas
- **Valores nulos**: Identificación de datos faltantes

## Formatos de Salida

### CSV
- Formato estándar separado por comas
- Codificación UTF-8
- Sin índice

### Excel
- Archivo .xlsx
- Sin índice
- Mantiene formato de datos

### JSON
- Formato orientado a registros
- Indentado para legibilidad
- Ideal para APIs o procesamiento web

## Manejo de Errores

El script incluye manejo robusto de errores para:

- Archivos no encontrados
- Formatos de archivo no válidos
- Hojas inexistentes
- Columnas no disponibles
- Problemas de permisos
- Errores de lectura de Excel

## Dependencias

- `pandas`: Manipulación de datos
- `openpyxl`: Lectura de archivos .xlsx
- `xlrd`: Lectura de archivos .xls
- `numpy`: Operaciones numéricas

## Solución de Problemas

### Error: "No module named 'pandas'"
```bash
pip install pandas openpyxl xlrd
```

### Error: "El archivo no existe"
Verifica que la ruta del archivo sea correcta y que el archivo esté en el directorio especificado.

### Error: "Formato no soportado"
Asegúrate de que el archivo sea un Excel válido (.xlsx o .xls).

### Error: "Hoja no encontrada"
Usa `--listar-hojas` para ver las hojas disponibles en tu archivo.

## Contribuir

Si encuentras algún problema o tienes sugerencias de mejora, no dudes en crear un issue o pull request. 