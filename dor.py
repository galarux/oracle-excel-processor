import os
import pandas as pd
import glob

# Constante para la ruta donde buscar archivos Excel
RUTA_ARCHIVOS = r"C:\Python\ResultadosExcel"

# Lista de archivos específicos para procesar (comentado para procesar todos)
# ARCHIVOS_ESPECIFICOS = [
#     "02_estructuras_pedidos_internos_pharma.xlsx",
#     "03_planes_corte_pedidos_internos_pharma.xlsx"
# ]
ARCHIVOS_ESPECIFICOS = []  # Vacío para procesar todos los archivos

def limpiar_y_convertir_excel(ruta_excel):
    """
    Convierte un archivo Excel a CSV, lo borra, y luego convierte el CSV de vuelta a Excel
    de la forma más básica posible sin formatos especiales.
    """
    try:
        # Obtener el nombre base del archivo sin extensión
        nombre_base = os.path.splitext(os.path.basename(ruta_excel))[0]
        directorio = os.path.dirname(ruta_excel)
        
        # Crear ruta para el archivo CSV temporal
        ruta_csv = os.path.join(directorio, f"{nombre_base}_temp.csv")
        
        print(f"Procesando: {ruta_excel}")
        
        # Leer el Excel y exportar a CSV
        try:
            # Intentar diferentes métodos para leer el Excel
            df = None
            
            # Método 1: Intentar con openpyxl
            try:
                df = pd.read_excel(ruta_excel, sheet_name=0, engine='openpyxl')
                print(f"  - Leído con openpyxl")
            except Exception as e1:
                print(f"  - Error con openpyxl: {e1}")
                
                # Método 2: Intentar con xlrd para archivos .xls
                try:
                    df = pd.read_excel(ruta_excel, sheet_name=0, engine='xlrd')
                    print(f"  - Leído con xlrd")
                except Exception as e2:
                    print(f"  - Error con xlrd: {e2}")
                    
                    # Método 3: Intentar sin especificar engine
                    try:
                        df = pd.read_excel(ruta_excel, sheet_name=0)
                        print(f"  - Leído con engine automático")
                    except Exception as e3:
                        print(f"  - Error con engine automático: {e3}")
                        return False
            
            if df is None:
                print(f"  - No se pudo leer el archivo Excel")
                return False
            
            # Exportar a CSV con codificación UTF-8
            df.to_csv(ruta_csv, index=False, encoding='utf-8')
            print(f"  - Exportado a CSV: {ruta_csv}")
            
        except Exception as e:
            print(f"  - Error general leyendo Excel: {e}")
            return False
        
        # Borrar el archivo Excel original
        try:
            # Intentar cerrar cualquier handle abierto
            import gc
            gc.collect()
            
            # Intentar borrar el archivo
            os.remove(ruta_excel)
            print(f"  - Excel original borrado: {ruta_excel}")
        except PermissionError as e:
            print(f"  - Archivo en uso, intentando renombrar: {e}")
            try:
                # Renombrar el archivo para borrarlo después
                ruta_renombrada = ruta_excel + ".to_delete"
                os.rename(ruta_excel, ruta_renombrada)
                print(f"  - Archivo renombrado para borrado posterior: {ruta_renombrada}")
            except Exception as e2:
                print(f"  - No se pudo renombrar: {e2}")
                return False
        except Exception as e:
            print(f"  - Error borrando Excel: {e}")
            return False
        
        # Convertir CSV de vuelta a Excel de forma básica
        try:
            # Leer el CSV
            df_csv = pd.read_csv(ruta_csv, encoding='utf-8')
            
            # Crear nuevo Excel sin formato
            ruta_excel_nuevo = os.path.join(directorio, f"{nombre_base}.xlsx")
            
            # Usar xlsxwriter para crear Excel básico sin formato
            with pd.ExcelWriter(ruta_excel_nuevo, engine='xlsxwriter') as writer:
                df_csv.to_excel(writer, sheet_name='Sheet1', index=False)
                
                # Obtener el objeto workbook y worksheet
                workbook = writer.book
                worksheet = writer.sheets['Sheet1']
                
                # Aplicar formato básico sin estilos especiales
                basic_format = workbook.add_format({
                    'text_wrap': False,
                    'valign': 'top'
                })
                
                # Aplicar formato básico a todas las celdas
                worksheet.set_default_row(15)
                worksheet.set_column('A:Z', 12, basic_format)
            
            print(f"  - Convertido a Excel básico: {ruta_excel_nuevo}")
            
        except Exception as e:
            print(f"  - Error convirtiendo CSV a Excel: {e}")
            # Limpiar CSV temporal si hay error
            if os.path.exists(ruta_csv):
                try:
                    os.remove(ruta_csv)
                except:
                    pass
            return False
        
        # Borrar el archivo CSV temporal
        try:
            os.remove(ruta_csv)
            print(f"  - CSV temporal borrado: {ruta_csv}")
        except Exception as e:
            print(f"  - Error borrando CSV temporal: {e}")
        
        return True
        
    except Exception as e:
        print(f"  - Error general procesando {ruta_excel}: {e}")
        return False

def procesar_archivos_excel():
    """
    Recorre la ruta especificada y procesa todos los archivos Excel encontrados.
    """
    if not os.path.exists(RUTA_ARCHIVOS):
        print(f"Error: La ruta {RUTA_ARCHIVOS} no existe.")
        return
    
    print(f"Buscando archivos Excel en: {RUTA_ARCHIVOS}")
    
    # Usar archivos específicos si están definidos, sino buscar todos
    if ARCHIVOS_ESPECIFICOS:
        archivos_excel = []
        for nombre_archivo in ARCHIVOS_ESPECIFICOS:
            ruta_archivo = os.path.join(RUTA_ARCHIVOS, nombre_archivo)
            if os.path.exists(ruta_archivo):
                archivos_excel.append(ruta_archivo)
            else:
                print(f"Archivo específico no encontrado: {nombre_archivo}")
    else:
        # Buscar todos los archivos Excel (.xlsx y .xls)
        patrones_excel = [
            os.path.join(RUTA_ARCHIVOS, "*.xlsx"),
            os.path.join(RUTA_ARCHIVOS, "*.xls")
        ]
        
        archivos_excel = []
        for patron in patrones_excel:
            archivos_excel.extend(glob.glob(patron))
        
        # Filtrar archivos que ya están procesados o son temporales
        archivos_a_procesar = []
        for archivo in archivos_excel:
            nombre_archivo = os.path.basename(archivo)
            # Evitar archivos que ya están procesados o son temporales
            if not any(sufijo in nombre_archivo.lower() for sufijo in ['_limpio', '_temp', '_nuevo', 'to_delete']):
                archivos_a_procesar.append(archivo)
        
        archivos_excel = archivos_a_procesar
    
    if not archivos_excel:
        print("No se encontraron archivos Excel en la ruta especificada.")
        return
    
    print(f"Encontrados {len(archivos_excel)} archivos Excel:")
    for archivo in archivos_excel:
        print(f"  - {os.path.basename(archivo)}")
    
    print("\nIniciando procesamiento...")
    
    exitosos = 0
    fallidos = 0
    
    for archivo in archivos_excel:
        if limpiar_y_convertir_excel(archivo):
            exitosos += 1
        else:
            fallidos += 1
        print()  # Línea en blanco para separar
    
    print(f"Procesamiento completado:")
    print(f"  - Archivos procesados exitosamente: {exitosos}")
    print(f"  - Archivos con errores: {fallidos}")

if __name__ == "__main__":
    print("=== Script de Limpieza de Archivos Excel ===")
    print(f"Ruta configurada: {RUTA_ARCHIVOS}")
    print()
    
    procesar_archivos_excel()
    
    print("\n=== Proceso finalizado ===")
