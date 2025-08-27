# 📊 Generador de Reportes de Comisiones por Categoría

## 📋 Descripción

Este proyecto automatiza la generación de reportes de comisiones a partir de archivos Excel de ventas. El sistema procesa datos de ventas, los organiza por categorías y genera reportes detallados con cálculos de comisiones específicos para diferentes métodos de pago.

### ✨ Características Principales

- **📁 Procesamiento automático** de archivos Excel de ventas
- **🏷️ Separación por categorías** de productos
- **💰 Cálculo de comisiones** diferenciado por método de pago:
  - **Efectivo y Transferencia**: Sin comisión (neto = bruto)
  - **Débito y Crédito**: Comisión Transbank del 3%
- **📅 Reportes por períodos** con 4 rangos de fechas configurables
- **📊 Cálculo automático de IVA** (19%)
- **📋 Cuadros resumen** con totales para facturación
- **💾 Exportación a Excel** con formato profesional

## 🛠️ Requisitos del Sistema

### Software Necesario
- **Python 3.8 o superior**
- **Microsoft Excel** (para visualizar los reportes generados)
- **Windows 10/11** (recomendado)

## 🚀 Instalación

### 1. Instalar Python

#### Opción A: Desde python.org (Recomendado)
1. Ve a [python.org/downloads](https://www.python.org/downloads/)
2. Descarga Python 3.12 o superior
3. **Importante**: Durante la instalación, marca "Add Python to PATH"

#### Opción B: Verificar instalación existente
```bash
python --version
```

### 2. Clonar el Repositorio

```bash
git clone https://github.com/ppjocarlos/Informes_maria.git
cd Informes_maria
```

### 3. Crear Ambiente Virtual

#### En Windows (PowerShell/CMD):
```bash
python -m venv env
env\Scripts\activate
```

#### En Windows (Git Bash):
```bash
python -m venv env
source env/Scripts/activate
```

#### En macOS/Linux:
```bash
python -m venv env
source env/bin/activate
```

### 4. Instalar Dependencias

```bash
pip install -r requirements.txt
```

### 5. Verificar Instalación

```bash
python main.py
```

## 📖 Uso del Sistema

### 1. Preparar Archivo Excel

Tu archivo Excel debe contener las siguientes columnas:
- **FECHA**: Fecha de la venta (formato DD-MM-YYYY)
- **ARTICULO**: Código o nombre del artículo
- **DESCRIPCION**: Descripción del producto
- **CATEGORIA**: Categoría del producto
- **CANTIDAD**: Cantidad vendida
- **PRECIO UNITARIO**: Precio unitario sin IVA
- **TOTAL**: Total de la venta sin IVA
- **FORMA DE PAGO**: Método de pago (Efectivo, Transferencia, Débito, Crédito)

### 2. Ejecutar el Programa

```bash
python main.py
```

### 3. Seguir el Menú Interactivo

El sistema te solicitará:

1. **📁 Ruta del archivo Excel**: Ingresa la ruta completa o relativa
   ```
   Ejemplo: VENTAS_JULIO_TODOS.xlsx
   ```

2. **💾 Nombre del archivo de salida**: Define el nombre del reporte
   ```
   Ejemplo: reporte_comisiones_julio
   ```

3. **📅 Rango de meses**: Especifica los meses para los períodos
   ```
   Mes de inicio (1-12): 6
   Mes de fin (1-12): 7
   ```

4. **📆 Año**: Define el año (por defecto 2025)
   ```
   Año (Enter para 2025): 2025
   ```

### 4. Resultado

El sistema generará un archivo Excel con:
- **Una hoja por categoría** de productos
- **Reportes de comisiones** con 4 períodos de fechas
- **Cuadros resumen** con totales brutos y netos
- **Datos detallados** de todas las ventas
- **Espaciado profesional** para mejor legibilidad

## 📊 Estructura del Reporte Generado

### Períodos de Comisiones
El sistema genera 4 períodos automáticamente:
1. **26/MM - 05/MM+1**: Del 26 del mes inicial al 05 del mes siguiente
2. **06/MM+1 - 12/MM+1**: Del 06 al 12 del mes final
3. **13/MM+1 - 19/MM+1**: Del 13 al 19 del mes final
4. **20/MM+1 - 25/MM+1**: Del 20 al 25 del mes final

### Cálculos de Comisión
- **Efectivo**: Neto = Bruto (sin comisión)
- **Transferencia**: Neto = Bruto (sin comisión)
- **Débito**: Neto = Bruto - (Bruto × 3%)
- **Crédito**: Neto = Bruto - (Bruto × 3%)

### Cuadro Resumen
- **Total Bruto**: Suma de todas las ventas con IVA
- **Total Neto**: Total bruto menos comisiones
- **Total sin IVA**: Neto ÷ 1.19
- **IVA Desglosado**: Total para facturación

## 🔧 Solución de Problemas

### Error: "No se encontró ninguna de las columnas necesarias"
- Verifica que tu archivo Excel contenga las columnas requeridas
- Revisa que los nombres de las columnas coincidan exactamente

### Error: "No se pudo leer el archivo Excel"
- Verifica que la ruta del archivo sea correcta
- Asegúrate de que el archivo no esté abierto en Excel
- Confirma que el archivo tenga extensión `.xlsx` o `.xls`

### Error: "No hay ventas en el período"
- Verifica el formato de las fechas en tu Excel
- Confirma que las fechas estén en el rango especificado
- Revisa que la columna FECHA no esté vacía

### Problemas con el Ambiente Virtual
```bash
# Desactivar ambiente actual
deactivate

# Eliminar ambiente
rmdir /s env

# Crear nuevo ambiente
python -m venv env
env\Scripts\activate
pip install -r requirements.txt
```

## 📁 Estructura del Proyecto

```
Informes_maria/
├── main.py              # Archivo principal del programa
├── requirements.txt     # Dependencias de Python
├── README.md           # Este archivo de documentación
├── .gitignore          # Archivos ignorados por Git
├── env/                # Ambiente virtual (no incluido en Git)
└── ejemplos/           # Archivos de ejemplo (si los hay)
```

**Desarrollado para automatizar reportes de comisiones de ventas** 🚀