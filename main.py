import pandas as pd
import warnings
import os
import matplotlib.pyplot as plt
import seaborn as sns

# Configurar estilo para gráficos más bonitos
plt.style.use('default')
sns.set_palette("husl")

# Suprimir warnings de openpyxl sobre estilos
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

def leer_excel_a_dataframe(archivo_excel):
    """
    Lee un archivo Excel y lo convierte en un DataFrame de pandas.
    Solo lee las columnas específicas que necesitamos.
    
    Args:
        archivo_excel (str): Ruta al archivo Excel
    
    Returns:
        pandas.DataFrame: DataFrame con los datos del Excel
    """
    try:
        # Verificar que el archivo existe
        if not os.path.exists(archivo_excel):
            raise FileNotFoundError(f"El archivo '{archivo_excel}' no existe")
        
        # Verificar que es un archivo Excel
        if not archivo_excel.lower().endswith(('.xlsx', '.xls')):
            raise ValueError("El archivo debe ser un archivo Excel (.xlsx o .xls)")
        

        
        # Leer el archivo Excel (primera hoja)
        df = pd.read_excel(archivo_excel)
        
        # Columnas que nos interesan
        columnas_importantes = ['FECHA', 'ARTICULO', 'DESCRIPCION', 'CATEGORIA', 'CANTIDAD', 'PRECIO UNITARIO', 'TOTAL', 'FORMA DE PAGO']
        
        # Verificar qué columnas están disponibles
        columnas_disponibles = [col for col in columnas_importantes if col in df.columns]
        columnas_faltantes = [col for col in columnas_importantes if col not in df.columns]
        
        if columnas_faltantes:
            pass  # Columnas faltantes detectadas
        
        if not columnas_disponibles:
            return None
        
        # Filtrar solo las columnas que nos interesan
        df_filtrado = df[columnas_disponibles].copy()
        
        # Calcular columnas con IVA (19%)
        if 'PRECIO UNITARIO' in df_filtrado.columns:
            df_filtrado['PRECIO UNITARIO CON IVA'] = (df_filtrado['PRECIO UNITARIO'] * 1.19).round(0).astype(int)
        
        if 'TOTAL' in df_filtrado.columns:
            df_filtrado['TOTAL CON IVA'] = (df_filtrado['TOTAL'] * 1.19).round(0).astype(int)
        
        # Convertir columna FECHA a datetime y ordenar cronológicamente
        if 'FECHA' in df_filtrado.columns:
            try:
                # Verificar si la columna FECHA tiene datos
                fechas_vacias = df_filtrado['FECHA'].isna().sum()
                total_filas = len(df_filtrado)
                
                if fechas_vacias == total_filas:
                    pass  # FECHA vacía
                else:
                    # Limpiar fechas: eliminar espacios extra y normalizar formato
                    fechas_limpias = df_filtrado['FECHA'].astype(str).str.replace(' ', '').str.strip()
                    
                    # Intentar diferentes formatos de fecha
                    fechas_convertidas = None
                    formatos_intentados = ['%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%y', '%d/%m/%y']
                    
                    for formato in formatos_intentados:
                        try:
                            fechas_convertidas = pd.to_datetime(fechas_limpias, format=formato, errors='coerce')
                            if fechas_convertidas.notna().sum() > 0:
                                break
                        except:
                            continue
                    
                    if fechas_convertidas is None or fechas_convertidas.notna().sum() == 0:
                        # Intentar conversión automática
                        fechas_convertidas = pd.to_datetime(fechas_limpias, errors='coerce')
                        pass  # Fechas convertidas automáticamente
                    
                    # Convertir a solo fecha (sin hora)
                    df_filtrado['FECHA'] = fechas_convertidas.dt.date
                    # Fechas convertidas a solo fecha
                    
                    # Verificar fechas válidas
                    fechas_validas = df_filtrado['FECHA'].notna().sum()
                    fechas_invalidas = df_filtrado['FECHA'].isna().sum()
                    
                    # Procesamiento de fechas completado
                    
                    if fechas_validas > 0:
                        # Ordenar solo las filas con fechas válidas
                        df_con_fechas = df_filtrado[df_filtrado['FECHA'].notna()].sort_values(by='FECHA')
                        df_sin_fechas = df_filtrado[df_filtrado['FECHA'].isna()]
                        
                        # Combinar ordenados
                        df_filtrado = pd.concat([df_con_fechas, df_sin_fechas], ignore_index=True)
                        # Datos ordenados cronológicamente
                    else:
                        pass  # No hay fechas válidas
                
            except Exception as e:
                pass  # Error en fechas - orden original
        
        # Nota: Las columnas con IVA se agregarán al final del DataFrame
        # Para reordenar manualmente en Excel, puedes mover las columnas I y J
        # después de las columnas F y G respectivamente
        
        # DataFrame creado exitosamente
        
        return df_filtrado
        
    except Exception as e:
        print(f"Error al leer el archivo Excel: {str(e)}")
        return None

def separar_por_categoria(df):
    """
    Separa el DataFrame en múltiples DataFrames agrupados por la columna 'CATEGORIA'.
    
    Args:
        df (pandas.DataFrame): DataFrame original
    
    Returns:
        dict: Diccionario con DataFrames separados por categoría
    """
    if df is None:
        return {}
    
    # Verificar si existe la columna 'CATEGORIA'
    if 'CATEGORIA' not in df.columns:
        return {}
    
    # Obtener categorías únicas
    categorias = df['CATEGORIA'].unique()
    # Categorías encontradas
    
    # Separar por categoría
    dataframes_por_categoria = {}
    
    for categoria in categorias:
        # Filtrar datos por categoría
        df_categoria = df[df['CATEGORIA'] == categoria].copy()
        
        # Ordenar por fecha si existe la columna FECHA
        if 'FECHA' in df_categoria.columns:
            df_categoria = df_categoria.sort_values(by='FECHA').reset_index(drop=True)
        
        # Guardar en diccionario
        dataframes_por_categoria[categoria] = df_categoria
        
        # Procesando categoría
    
    return dataframes_por_categoria

def mostrar_resumen_categorias(dataframes_por_categoria):
    """
    Función eliminada para limpiar consola - solo procesamiento interno
    """
    pass

def visualizar_dataframe_bonito(df, titulo="DataFrame"):
    """
    Función eliminada para limpiar consola - solo procesamiento interno
    """
    pass

def crear_graficos_categoria(df, categoria):
    """
    Función eliminada para limpiar consola - solo procesamiento interno
    """
    pass

def calcular_reporte_comisiones_categoria(df_categoria, fecha_inicio, fecha_fin, categoria_nombre):
    """
    Calcula el reporte de comisiones para una categoría específica en un rango de fechas.
    
    Args:
        df_categoria (pandas.DataFrame): DataFrame de la categoría
        fecha_inicio (datetime.date): Fecha de inicio (26 del mes anterior)
        fecha_fin (datetime.date): Fecha de fin (05 del mes siguiente)
        categoria_nombre (str): Nombre de la categoría
    
    Returns:
        pandas.DataFrame: Reporte de comisiones con Bruto y Neto por método de pago
    """
    import datetime
    
    if df_categoria is None or len(df_categoria) == 0:
        pass  # No hay datos para la categoría
        return None
    
    # Verificar columnas necesarias
    columnas_requeridas = ['FECHA', 'FORMA DE PAGO', 'TOTAL CON IVA']
    columnas_faltantes = [col for col in columnas_requeridas if col not in df_categoria.columns]
    
    if columnas_faltantes:
        pass  # Columnas faltantes
        return None
    
    # Filtrar por rango de fechas
    df_filtrado = df_categoria.copy()
    
    # Convertir fechas si no están como datetime
    if df_filtrado['FECHA'].dtype == 'object':
        df_filtrado['FECHA'] = pd.to_datetime(df_filtrado['FECHA'], errors='coerce').dt.date
    
    # Filtrar por rango de fechas
    mask_fecha = (df_filtrado['FECHA'] >= fecha_inicio) & (df_filtrado['FECHA'] <= fecha_fin)
    df_periodo = df_filtrado[mask_fecha].copy()
    
    if len(df_periodo) == 0:
        return None
    
    # Procesando ventas del período
    
    # Normalizar nombres de métodos de pago
    df_periodo['FORMA DE PAGO'] = df_periodo['FORMA DE PAGO'].str.upper().str.strip()
    
    # Mapear variaciones de nombres a nombres estándar
    mapeo_pagos = {
        'EFECTIVO': 'Efectivo',
        'EFECTIVOS': 'Efectivo',  # Agregar plural
        'TRANSFERENCIA': 'Transferencia', 
        'DEBITO': 'Debito',
        'DÉBITO': 'Debito',
        'CREDITO': 'Credito',
        'CRÉDITO': 'Credito',
        'TARJETA DEBITO': 'Debito',  # Como aparece en tu archivo
        'TARJETA CREDITO': 'Credito',  # Como aparece en tu archivo
        'TARJETA CRÉDITO': 'Credito'
    }
    
    df_periodo['FORMA DE PAGO'] = df_periodo['FORMA DE PAGO'].replace(mapeo_pagos)
    
    # Agrupar por método de pago y sumar totales con IVA (BRUTO)
    ventas_por_metodo = df_periodo.groupby('FORMA DE PAGO')['TOTAL CON IVA'].sum().round(0).astype(int)
    
    # Crear DataFrame del reporte
    metodos_pago = ['Efectivo', 'Transferencia', 'Debito', 'Credito']
    
    reporte_data = []
    total_bruto = 0
    total_neto = 0
    
    # Tasa de comisión Transbank (3%) - solo para Débito y Crédito
    COMISION_TRANSBANK = 0.03
    
    for metodo in metodos_pago:
        bruto = ventas_por_metodo.get(metodo, 0)
        
        # Calcular NETO: para Débito y Crédito aplicar comisión Transbank, para otros métodos es igual al bruto
        if metodo in ['Debito', 'Credito']:
            neto = int(bruto - (bruto * COMISION_TRANSBANK))
        else:
            neto = bruto
        
        reporte_data.append({
            'Metodo_Pago': metodo,
            'Bruto': bruto,
            'Neto': neto,
            'Comision': int(bruto * COMISION_TRANSBANK) if metodo in ['Debito', 'Credito'] else 0
        })
        
        total_bruto += bruto
        total_neto += neto
    
    # Agregar fila TOTAL
    reporte_data.append({
        'Metodo_Pago': 'TOTAL',
        'Bruto': total_bruto,
        'Neto': total_neto,
        'Comision': total_bruto - total_neto
    })
    
    # Crear DataFrame
    df_reporte = pd.DataFrame(reporte_data)
    
    return df_reporte

def generar_rango_fechas_comision(año, mes):
    """
    Genera el rango de fechas para el reporte de comisiones (26 del mes anterior al 05 del mes siguiente).
    
    Args:
        año (int): Año para el cálculo
        mes (int): Mes para el cálculo (mes de referencia)
    
    Returns:
        tuple: (fecha_inicio, fecha_fin)
    """
    import datetime
    from datetime import timedelta
    
    # Calcular mes anterior
    if mes == 1:
        mes_anterior = 12
        año_anterior = año - 1
    else:
        mes_anterior = mes - 1
        año_anterior = año
    
    # Calcular mes siguiente
    if mes == 12:
        mes_siguiente = 1
        año_siguiente = año + 1
    else:
        mes_siguiente = mes + 1
        año_siguiente = año
    
    # Fecha inicio: 26 del mes anterior
    fecha_inicio = datetime.date(año_anterior, mes_anterior, 26)
    
    # Fecha fin: 05 del mes siguiente
    fecha_fin = datetime.date(año_siguiente, mes_siguiente, 5)
    
    return fecha_inicio, fecha_fin

def generar_reportes_comisiones_todas_categorias(dataframes_por_categoria, año, mes):
    """
    Genera reportes de comisiones para todas las categorías.
    
    Args:
        dataframes_por_categoria (dict): Diccionario con DataFrames por categoría
        año (int): Año para el cálculo
        mes (int): Mes para el cálculo
    
    Returns:
        dict: Diccionario con reportes de comisiones por categoría
    """
    if not dataframes_por_categoria:
        return {}
    
    # Generar rango de fechas
    fecha_inicio, fecha_fin = generar_rango_fechas_comision(año, mes)
    
    # Generando reportes de comisiones
    
    reportes_comisiones = {}
    
    for categoria, df_categoria in dataframes_por_categoria.items():
        # Procesando categoría
        
        reporte = calcular_reporte_comisiones_categoria(df_categoria, fecha_inicio, fecha_fin, categoria)
        
        if reporte is not None:
            reportes_comisiones[categoria] = reporte
            pass  # Reporte generado
        else:
            pass  # No se pudo generar reporte
    
    return reportes_comisiones

def mostrar_reporte_comisiones_bonito(reporte, categoria_nombre, fecha_inicio, fecha_fin):
    """
    Función eliminada para limpiar consola - solo procesamiento interno
    """
    pass

def exportar_reportes_comisiones_excel(reportes_comisiones, año, mes, nombre_archivo=None):
    """
    Exporta todos los reportes de comisiones a un archivo Excel.
    
    Args:
        reportes_comisiones (dict): Diccionario con reportes por categoría
        año (int): Año del reporte
        mes (int): Mes del reporte
        nombre_archivo (str): Nombre del archivo Excel (opcional)
    """
    if not reportes_comisiones:
        return
    
    if nombre_archivo is None:
        fecha_inicio, fecha_fin = generar_rango_fechas_comision(año, mes)
        nombre_archivo = f"reportes_comisiones_{fecha_inicio.strftime('%d%m%Y')}_{fecha_fin.strftime('%d%m%Y')}.xlsx"
    
    try:
        # Exportando reportes
        
        with pd.ExcelWriter(nombre_archivo, engine='openpyxl') as writer:
            
            # Crear hoja resumen
            resumen_data = []
            for categoria, reporte in reportes_comisiones.items():
                total_row = reporte[reporte['Metodo_Pago'] == 'TOTAL'].iloc[0]
                resumen_data.append({
                    'Categoria': categoria,
                    'Total_Bruto': total_row['Bruto'],
                    'Total_Neto': total_row['Neto'],
                    'Total_Comision': total_row['Comision']
                })
            
            df_resumen = pd.DataFrame(resumen_data)
            df_resumen.to_excel(writer, sheet_name='RESUMEN', index=False)
            pass  # Hoja RESUMEN creada
            
            # Crear hoja por cada categoría
            for categoria, reporte in reportes_comisiones.items():
                nombre_hoja = categoria[:31].replace('/', '_').replace('\\', '_').replace(':', '_')
                reporte.to_excel(writer, sheet_name=nombre_hoja, index=False)
                pass  # Hoja creada
        
        # Reportes exportados
        
    except Exception as e:
        print(f"❌ Error al exportar reportes: {str(e)}")

def generar_reportes_comisiones_multiples_periodos(df_categoria, categoria_nombre, año, mes_inicio, mes_fin):
    """
    Genera reportes de comisiones para los 4 períodos fijos.
    
    Args:
        df_categoria (pandas.DataFrame): DataFrame de la categoría
        categoria_nombre (str): Nombre de la categoría
        año (int): Año base
        mes_inicio (int): Mes de inicio (ej: 6 para junio)
        mes_fin (int): Mes de fin (ej: 7 para julio)
    
    Returns:
        pandas.DataFrame: DataFrame consolidado con los 4 períodos
    """
    import datetime
    
    if df_categoria is None or len(df_categoria) == 0:
        return None
    
    # Verificar columnas necesarias
    columnas_requeridas = ['FECHA', 'FORMA DE PAGO', 'TOTAL CON IVA']
    columnas_faltantes = [col for col in columnas_requeridas if col not in df_categoria.columns]
    
    if columnas_faltantes:
        pass  # Columnas faltantes
        return None
    
    # Preparar DataFrame
    df_trabajo = df_categoria.copy()
    if df_trabajo['FECHA'].dtype == 'object':
        df_trabajo['FECHA'] = pd.to_datetime(df_trabajo['FECHA'], errors='coerce').dt.date
    
    # Normalizar métodos de pago
    df_trabajo['FORMA DE PAGO'] = df_trabajo['FORMA DE PAGO'].str.upper().str.strip()
    mapeo_pagos = {
        'EFECTIVO': 'Efectivo',
        'EFECTIVOS': 'Efectivo',  # Como aparece en el archivo real
        'TRANSFERENCIA': 'Transferencia', 
        'TRANFERENCIA': 'Transferencia',  # Como aparece en el archivo real (falta una S)
        'DEBITO': 'Debito',
        'DÉBITO': 'Debito',
        'TARJETA DEBITO': 'Debito',  # Como aparece en el archivo real
        'CREDITO': 'Credito',
        'CRÉDITO': 'Credito',
        'TARJETA CREDITO': 'Credito',
        'TARJETA CRÉDITO': 'Credito',
        'TARJETA DE CREDITO': 'Credito'  # Como aparece en el archivo real
    }
    df_trabajo['FORMA DE PAGO'] = df_trabajo['FORMA DE PAGO'].replace(mapeo_pagos)
    
    # Definir los 4 períodos fijos
    # Período 1: 26 del mes_inicio al 05 del mes_fin
    # Período 2: 06 al 12 del mes_fin
    # Período 3: 13 al 19 del mes_fin  
    # Período 4: 20 al 25 del mes_fin
    
    # Manejar cambio de año si es necesario
    año_inicio = año
    año_fin = año
    if mes_fin < mes_inicio:  # Ej: diciembre (12) a enero (1)
        año_fin = año + 1
    
    periodos = [
        {
            'nombre': f"26/{mes_inicio:02d}-05/{mes_fin:02d}",
            'fecha_inicio': datetime.date(año_inicio, mes_inicio, 26),
            'fecha_fin': datetime.date(año_fin, mes_fin, 5)
        },
        {
            'nombre': f"06/{mes_fin:02d}-12/{mes_fin:02d}",
            'fecha_inicio': datetime.date(año_fin, mes_fin, 6),
            'fecha_fin': datetime.date(año_fin, mes_fin, 12)
        },
        {
            'nombre': f"13/{mes_fin:02d}-19/{mes_fin:02d}",
            'fecha_inicio': datetime.date(año_fin, mes_fin, 13),
            'fecha_fin': datetime.date(año_fin, mes_fin, 19)
        },
        {
            'nombre': f"20/{mes_fin:02d}-25/{mes_fin:02d}",
            'fecha_inicio': datetime.date(año_fin, mes_fin, 20),
            'fecha_fin': datetime.date(año_fin, mes_fin, 25)
        }
    ]
    
    # Generar datos
    periodos_data = []
    metodos_pago = ['Efectivo', 'Transferencia', 'Debito', 'Credito']
    COMISION_TRANSBANK = 0.03
    
    for periodo in periodos:
        # Filtrar datos del período
        mask_fecha = (df_trabajo['FECHA'] >= periodo['fecha_inicio']) & (df_trabajo['FECHA'] <= periodo['fecha_fin'])
        df_periodo = df_trabajo[mask_fecha]
        
        if len(df_periodo) > 0:
            # Agrupar por método de pago
            ventas_por_metodo = df_periodo.groupby('FORMA DE PAGO')['TOTAL CON IVA'].sum().round(0).astype(int)
            
            # Calcular bruto y neto para cada método
            for metodo in metodos_pago:
                bruto = ventas_por_metodo.get(metodo, 0)
                
                # Aplicar comisión Transbank solo para Débito y Crédito
                if metodo in ['Debito', 'Credito']:
                    neto = int(bruto - (bruto * COMISION_TRANSBANK))
                else:
                    neto = bruto
                
                periodos_data.append({
                    'Periodo': periodo['nombre'],
                    'Metodo_Pago': metodo,
                    'Bruto': bruto,
                    'Neto': neto
                })
        else:
            # Si no hay datos, agregar ceros
            for metodo in metodos_pago:
                periodos_data.append({
                    'Periodo': periodo['nombre'],
                    'Metodo_Pago': metodo,
                    'Bruto': 0,
                    'Neto': 0
                })
    
    if not periodos_data:
        return None
    
    # Crear DataFrame simple sin pivot complejo
    df_periodos = pd.DataFrame(periodos_data)
    
    # Crear tabla simple alternando Bruto/Neto por período
    periodos_nombres = [p['nombre'] for p in periodos]
    metodos_pago = ['Efectivo', 'Transferencia', 'Debito', 'Credito']
    
    # Crear diccionario para el resultado final
    resultado_dict = {}
    
    # Agregar columnas alternando Bruto/Neto por período
    for periodo_nombre in periodos_nombres:
        # Obtener datos para este período
        df_periodo = df_periodos[df_periodos['Periodo'] == periodo_nombre]
        
        # Usar nombres simples para las columnas (solo período_tipo)
        bruto_col = f"{periodo_nombre}_Bruto"
        neto_col = f"{periodo_nombre}_Neto"
        
        bruto_dict = dict(zip(df_periodo['Metodo_Pago'], df_periodo['Bruto']))
        neto_dict = dict(zip(df_periodo['Metodo_Pago'], df_periodo['Neto']))
        
        resultado_dict[bruto_col] = [bruto_dict.get(metodo, 0) for metodo in metodos_pago]
        resultado_dict[neto_col] = [neto_dict.get(metodo, 0) for metodo in metodos_pago]
    
    # Crear DataFrame final con los métodos de pago como índice
    df_resultado = pd.DataFrame(resultado_dict, index=metodos_pago)
    
    # Calcular totales
    totales = df_resultado.sum()
    
    # Agregar fila TOTAL
    df_resultado.loc['TOTAL'] = totales
    
    return df_resultado

def calcular_totales_reporte(reporte_comisiones):
    """
    Calcula los totales bruto y neto de la tabla de comisiones.
    
    Args:
        reporte_comisiones (pandas.DataFrame): DataFrame con el reporte de comisiones
    
    Returns:
        tuple: (total_bruto, total_neto)
    """
    # Obtener la fila TOTAL del reporte
    fila_total = reporte_comisiones.loc['TOTAL']
    
    # Sumar todas las columnas que contengan 'Bruto' y 'Neto'
    total_bruto = 0
    total_neto = 0
    
    for col in reporte_comisiones.columns:
        if '_Bruto' in col:
            total_bruto += fila_total[col]
        elif '_Neto' in col:
            total_neto += fila_total[col]
    
    # Cálculo de totales completado
    return int(total_bruto), int(total_neto)

def escribir_cuadro_resumen_totales(writer, nombre_hoja, fila_inicio, columna_inicio, total_bruto, total_neto):
    """
    Escribe el cuadro resumen de totales al lado de la tabla de comisiones.
    
    Args:
        writer: ExcelWriter object
        nombre_hoja (str): Nombre de la hoja
        fila_inicio (int): Fila donde empezar a escribir
        columna_inicio (int): Columna donde empezar a escribir
        total_bruto (int): Total bruto calculado
        total_neto (int): Total neto calculado
    """
    # Calcular montos para facturación correctamente
    tasa_iva = 1.19
    total_sin_iva = int(total_neto / tasa_iva)
    iva_desglosado = total_neto - total_sin_iva
    
    # Cálculos completados para cuadro resumen
    
    # Estructura del cuadro como en la imagen (alineación corregida)
    cuadro_data = [
        [f'${total_bruto:,.0f}', f'${total_neto:,.0f}'],  # Totales bruto y neto
        ['', ''],  # Fila vacía
        ['Montos para facturacion', ''],  # Header sección 2
        ['Total ventas', f'{total_neto:,.0f}'],  # Total ventas (neto) - alineado correctamente
        ['Tasa IVA 19%', '1,19'],  # Tasa IVA
        ['IVA Desglosado', f'${iva_desglosado:,.0f}'],  # IVA desglosado
        ['Total sin IVA', f'${total_sin_iva:,.0f}']  # Total sin IVA
    ]
    
    # Escribir cada fila del cuadro
    for i, fila_data in enumerate(cuadro_data):
        for j, valor in enumerate(fila_data):
            # Calcular posición en el Excel
            fila = fila_inicio + i
            columna = columna_inicio + j
            
            # Obtener la hoja de trabajo
            if nombre_hoja in writer.sheets:
                worksheet = writer.sheets[nombre_hoja]
            else:
                worksheet = writer.book.create_sheet(nombre_hoja)
            
            # Escribir el valor
            worksheet.cell(row=fila + 1, column=columna + 1, value=valor)

def exportar_categorias_con_comisiones_a_excel(dataframes_por_categoria, año, mes_inicio, mes_fin, nombre_archivo="categorias_con_comisiones.xlsx"):
    """
    Exporta todos los DataFrames de categorías a un archivo Excel con reportes de comisiones incluidos
    
    Args:
        dataframes_por_categoria (dict): Diccionario con DataFrames por categoría
        año (int): Año para el cálculo de comisiones
        mes_inicio (int): Mes de inicio (ej: 6 para junio)
        mes_fin (int): Mes de fin (ej: 7 para julio)
        nombre_archivo (str): Nombre del archivo Excel de salida
    """
    if not dataframes_por_categoria:
        return  # No hay datos
        return
    
    try:
        # Exportando categorías con comisiones
        
        # Crear archivo Excel con múltiples hojas
        with pd.ExcelWriter(nombre_archivo, engine='openpyxl') as writer:
            
            for categoria, df in dataframes_por_categoria.items():
                # Crear nombre de hoja seguro
                nombre_hoja = categoria[:31].replace('/', '_').replace('\\', '_').replace(':', '_').replace('*', '_').replace('?', '_').replace('[', '_').replace(']', '_')
                
                # Generar reporte de comisiones para múltiples períodos
                # Generando reporte para categoría
                reporte_comisiones = generar_reportes_comisiones_multiples_periodos(df, categoria, año, mes_inicio, mes_fin)
                
                fila_inicio = 0
                
                # Escribir reporte de comisiones y datos en la misma hoja
                # Agregar espaciado: empezar en fila 1 y columna 1 (no en 0,0)
                fila_actual = 1  # Fila 1 para dejar espacio arriba
                columna_inicio = 1  # Columna 1 para dejar espacio a la izquierda
                
                if reporte_comisiones is not None:
                    # Crear encabezado con estructura de 2 filas como en la imagen
                    # Fila 1: Períodos
                    # Fila 2: Bruto, Neto
                    
                    # Obtener los períodos únicos de las columnas
                    periodos = []
                    for col in reporte_comisiones.columns:
                        periodo = col.split('_')[0]  # Obtener solo la parte del período (26/06-05/07)
                        if periodo not in periodos:
                            periodos.append(periodo)
                    
                    # Crear fila 1: períodos + espacio + "TOTAL VENTAS"
                    fila1 = ['M. de pago']
                    for periodo in periodos:
                        fila1.extend([periodo, ''])  # Período se extiende por 2 columnas (Bruto, Neto)
                    fila1.append('')  # Columna de espacio
                    fila1.append('TOTAL VENTAS')  # Header del resumen
                    
                    # Crear fila 2: Bruto, Neto + espacio + header del resumen
                    fila2 = ['']  # Vacío bajo "M. de pago"
                    for _ in periodos:
                        fila2.extend(['Bruto', 'Neto'])
                    fila2.append('')  # Columna de espacio
                    fila2.extend(['Bruta', 'Neta'])  # Headers del cuadro resumen
                    
                    # Escribir header personalizado con espaciado
                    header_df = pd.DataFrame([fila1, fila2])
                    header_df.to_excel(writer, sheet_name=nombre_hoja, startrow=fila_actual, startcol=columna_inicio, index=False, header=False)
                    fila_actual += 2
                    
                    # Escribir datos del reporte (sin header automático) con espaciado
                    reporte_comisiones.to_excel(writer, sheet_name=nombre_hoja, startrow=fila_actual, startcol=columna_inicio, index=True, header=False)
                    
                    # Calcular totales para el cuadro resumen
                    total_bruto, total_neto = calcular_totales_reporte(reporte_comisiones)
                    
                    # Escribir cuadro resumen al lado de la tabla (con columna de espacio y ajustado por el espaciado inicial)
                    posicion_resumen_col = columna_inicio + len(reporte_comisiones.columns) + 2  # +1 para el index, +1 para columna de espacio
                    escribir_cuadro_resumen_totales(writer, nombre_hoja, fila_actual, posicion_resumen_col, total_bruto, total_neto)
                    
                    fila_actual += len(reporte_comisiones) + 5  # +5 para más espacio entre tablas
                    
                    pass  # Reporte agregado
                else:
                    pass  # No se pudo generar reporte
                    fila_actual = 1  # Mantener espaciado incluso si no hay reporte de comisiones
                
                # Escribir datos de ventas detalladas con espaciado
                df.to_excel(writer, sheet_name=nombre_hoja, startrow=fila_actual, startcol=columna_inicio, index=False)
                
                # Hoja procesada
        
        print(f"🎉 Archivo Excel creado exitosamente: {nombre_archivo}")
        
    except Exception as e:
        print(f"❌ Error al exportar a Excel: {str(e)}")

def exportar_categorias_a_excel(dataframes_por_categoria, nombre_archivo="categorias_exportadas.xlsx"):
    """
    Exporta todos los DataFrames de categorías a un archivo Excel con una hoja por categoría
    
    Args:
        dataframes_por_categoria (dict): Diccionario con DataFrames por categoría
        nombre_archivo (str): Nombre del archivo Excel de salida
    """
    if not dataframes_por_categoria:
        return  # No hay datos
        return
    
    try:
        # Exportando categorías
        
        # Crear archivo Excel con múltiples hojas
        with pd.ExcelWriter(nombre_archivo, engine='openpyxl') as writer:
            
            for categoria, df in dataframes_por_categoria.items():
                # Crear nombre de hoja seguro (Excel tiene límites)
                nombre_hoja = categoria[:31]  # Excel limita nombres de hoja a 31 caracteres
                
                # Si el nombre es muy largo, truncar y agregar número
                if len(categoria) > 31:
                    nombre_hoja = categoria[:28] + "..."
                
                # Evitar caracteres especiales en nombres de hoja
                nombre_hoja = nombre_hoja.replace('/', '_').replace('\\', '_').replace(':', '_').replace('*', '_').replace('?', '_').replace('[', '_').replace(']', '_')
                
                # Exportar DataFrame a la hoja con espaciado (fila 1, columna 1)
                df.to_excel(writer, sheet_name=nombre_hoja, startrow=1, startcol=1, index=False)
                
                # Hoja procesada
        
        print(f"🎉 Archivo Excel creado exitosamente: {nombre_archivo}")
        
    except Exception as e:
        print(f"❌ Error al exportar a Excel: {str(e)}")

def mostrar_resumen_visual(dataframes_por_categoria):
    """
    Función eliminada para limpiar consola - solo procesamiento interno
    """
    pass

def main():
    """
    Función principal simplificada
    """
    
    print("=== GENERADOR DE REPORTES DE COMISIONES POR CATEGORÍA ===")
    
    # 1. Solicitar archivo de entrada
    archivo = input("📁 Ingresa la ruta del archivo Excel base: ").strip()
    
    if not archivo:
        print("❌ No se especificó ningún archivo")
        return
    
    # 2. Solicitar nombre del archivo de salida
    nombre_archivo = input("💾 Nombre del archivo Excel de salida: ").strip()
    
    if not nombre_archivo:
        print("❌ Debe especificar un nombre de archivo")
        return
    
    # Asegurar que termine en .xlsx
    if not nombre_archivo.lower().endswith('.xlsx'):
        nombre_archivo += '.xlsx'
    
    # 3. Solicitar rango de meses
    try:
        print("\n📅 Ingresa el rango de meses para los períodos:")
        print("   Ejemplo: Para períodos de junio a julio, ingresa 6 y 7")
        mes_inicio = int(input("   Mes de inicio (1-12): ").strip())
        mes_fin = int(input("   Mes de fin (1-12): ").strip())
        
        if mes_inicio < 1 or mes_inicio > 12 or mes_fin < 1 or mes_fin > 12:
            print("❌ Meses inválidos. Deben estar entre 1 y 12")
            return
        
        # 4. Solicitar año
        print("\n📆 Ingresa el año para los reportes:")
        año_input = input("   Año (Enter para 2025): ").strip()
        if año_input:
            año = int(año_input)
        else:
            año = 2025  # Año por defecto
            
        # Configuración aplicada
        
    except ValueError:
        print("❌ Los meses y año deben ser números válidos")
        return
    
    # Procesando archivo
    
    # Leer el archivo Excel
    df = leer_excel_a_dataframe(archivo)
    
    if df is not None:
        # Separar por categoría
        dataframes_por_categoria = separar_por_categoria(df)
        
        if dataframes_por_categoria:
            # Generando archivo Excel
            
            # Exportar con reportes de comisiones
            exportar_categorias_con_comisiones_a_excel(dataframes_por_categoria, año, mes_inicio, mes_fin, nombre_archivo)
            
            print(f"🎉 ¡Proceso completado exitosamente! Archivo: {nombre_archivo}")
            
        else:
            print("❌ Error: No se pudieron separar los datos por categorías")
    else:
        print("❌ Error: No se pudo leer el archivo Excel")

if __name__ == "__main__":
    main()
