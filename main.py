import configparser
import oracledb
import os
import pandas as pd
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import stat
import ctypes
from ctypes import wintypes
from datetime import datetime

FECHA_VACIA_BC = datetime(1753, 1, 1).date()
BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def cargar_configuracion():
    config = configparser.ConfigParser()
    ruta_config = os.path.join(BASE_DIR, "config.ini")

    if not os.path.exists(ruta_config):
        raise FileNotFoundError(
            f"No se encuentra el archivo de configuración: {ruta_config}"
        )

    config.read(ruta_config, encoding="utf-8")

    for seccion in ("oracle", "paths"):
        if not config.has_section(seccion):
            raise KeyError(f"Falta la sección [{seccion}] en {ruta_config}")

    return config


def get_config_value(config, seccion, clave):
    valor = config.get(seccion, clave, fallback="").strip()
    if not valor:
        raise ValueError(f"Falta la clave '{clave}' en la sección [{seccion}] de config.ini")
    return valor


def get_optional_config_value(config, seccion, clave):
    if not config.has_section(seccion):
        return ""
    return config.get(seccion, clave, fallback="").strip()


def inicializar_oracle_client(config):
    ruta_configurada = (
        os.environ.get("ORACLE_CLIENT_LIB_DIR", "").strip()
        or get_optional_config_value(config, "oracle", "oracle_client_lib_dir")
    )

    posibles_rutas = []
    if ruta_configurada:
        posibles_rutas.append(ruta_configurada)

    posibles_rutas.extend([
        r"C:\oracle\instantclient_19_15",
        r"C:\oracle\instantclient_21_8",
        r"C:\oracle\instantclient_23_5",
        r"C:\instantclient_19_15",
        r"C:\instantclient_21_8",
        r"C:\instantclient_23_5",
    ])

    oracle_home = os.environ.get("ORACLE_HOME", "").strip()
    if oracle_home:
        posibles_rutas.extend([
            oracle_home,
            os.path.join(oracle_home, "bin"),
            os.path.join(oracle_home, "lib"),
        ])

    rutas_vistas = set()
    for ruta in posibles_rutas:
        ruta_normalizada = os.path.normpath(ruta)
        if not ruta or ruta_normalizada in rutas_vistas:
            continue
        rutas_vistas.add(ruta_normalizada)

        if os.path.exists(ruta_normalizada):
            try:
                oracledb.init_oracle_client(lib_dir=ruta_normalizada)
                print(f"Oracle Client inicializado desde: {ruta_normalizada}")
                return True
            except Exception as e:
                print(f"No se pudo inicializar desde {ruta_normalizada}: {e}")

    print("No se encontró Oracle Instant Client. Intentando modo thin...")
    return False


config = cargar_configuracion()
inicializar_oracle_client(config)

# Datos de conexión
usuario = get_config_value(config, 'oracle', 'usuario')
contrasena = get_config_value(config, 'oracle', 'contrasena')
host = get_config_value(config, 'oracle', 'host')
puerto = get_config_value(config, 'oracle', 'puerto')
sid = get_config_value(config, 'oracle', 'sid')

directorio_salida = get_config_value(config, 'paths', 'directorio_salida')
try:
    # Verificar si la ruta de red es accesible
    if not os.path.exists(directorio_salida):
        print(f"ADVERTENCIA: La ruta de red {directorio_salida} no es accesible.")
        print("Por favor, verifica que:")
        print("  1. El servidor está disponible")
        print("  2. Tienes credenciales correctas para acceder a la ruta")
        print("  3. Puedes acceder manualmente desde el Explorador de Windows")
        print("\nIntentando crear el directorio...")
    os.makedirs(directorio_salida, exist_ok=True)
    print(f"Directorio de salida configurado: {directorio_salida}")
except OSError as e:
    print(f"ERROR: No se puede acceder a la ruta de red: {directorio_salida}")
    print(f"Detalle del error: {e}")
    print("\nPor favor:")
    print("  1. Abre el Explorador de Windows")
    print(f"  2. Navega a: {directorio_salida}")
    print("  3. Introduce las credenciales si se solicitan")
    print("  4. Marca 'Recordar credenciales' si aparece la opción")
    print("  5. Vuelve a ejecutar el script")
    raise

dsn = oracledb.makedsn(host, puerto, sid=sid)
try:
    conn = oracledb.connect(user=usuario, password=contrasena, dsn=dsn)
except oracledb.NotSupportedError as e:
    raise RuntimeError(
        "No se puede conectar en modo thin a esta version de Oracle. "
        "Instala Oracle Instant Client y define ORACLE_CLIENT_LIB_DIR "
        "o la clave opcional 'oracle_client_lib_dir' en [oracle] dentro de config.ini."
    ) from e

# Limpia Excel antiguos en el directorio de salida solo tras conectar correctamente
MOVEFILE_DELAY_UNTIL_REBOOT = 0x00000004
MoveFileExW = ctypes.windll.kernel32.MoveFileExW
MoveFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
MoveFileExW.restype = wintypes.BOOL

def schedule_delete_on_reboot(path_str: str) -> bool:
    try:
        res = MoveFileExW(path_str, None, MOVEFILE_DELAY_UNTIL_REBOOT)
        return bool(res)
    except Exception:
        return False

try:
    for nombre_archivo in os.listdir(directorio_salida):
        if nombre_archivo.lower().endswith('.xlsx'):
            ruta_archivo = os.path.join(directorio_salida, nombre_archivo)
            try:
                try:
                    os.chmod(ruta_archivo, stat.S_IWRITE)
                except Exception:
                    pass
                os.remove(ruta_archivo)
                print(f"Eliminado: {ruta_archivo}")
            except Exception as e1:
                if schedule_delete_on_reboot(ruta_archivo):
                    print(f"Programado para borrar al reiniciar: {ruta_archivo}")
                else:
                    try:
                        ruta_renombrada = ruta_archivo + ".pending_delete"
                        os.replace(ruta_archivo, ruta_renombrada)
                        print(f"Renombrado (bloqueado): {ruta_archivo} -> {ruta_renombrada}")
                    except Exception as e2:
                        print(f"No se pudo eliminar ni renombrar '{ruta_archivo}': {e1} | {e2}")
except Exception as e:
    print(f"No se pudo listar '{directorio_salida}': {e}")

def convertir_fechas_a_formato_bc(df):
    """
    Convierte las columnas de fecha del DataFrame al formato dd/mm/yyyy requerido por Business Central.
    """
    # Patrones de columnas que probablemente contengan fechas
    patrones_fecha = [
        'FEC', 'DATE', 'FECHA', 'FECHPEDI', 'FECHSERV', 'FEC_ALTA', 'FEC_MODI'
    ]
    
    try:
        # Obtener columnas únicas para evitar procesar duplicadas
        columnas_procesadas = set()
        
        for columna in df.columns:
            # Verificar si la columna parece ser una fecha y no ha sido procesada
            es_fecha = any(patron in columna.upper() for patron in patrones_fecha)
            
            if es_fecha and columna not in columnas_procesadas:
                columnas_procesadas.add(columna)
                print(f"  - Procesando columna de fecha: {columna}")
                try:
                    # Convertir a datetime y luego al formato dd/mm/yyyy
                    df[columna] = pd.to_datetime(df[columna], errors='coerce')
                    df.loc[df[columna].dt.date == FECHA_VACIA_BC, columna] = pd.NaT
                    df[columna] = df[columna].dt.strftime('%d/%m/%Y')
                    print(f"    Convertida al formato dd/mm/yyyy")
                except Exception as e:
                    print(f"    Error convirtiendo {columna}: {e}")
                    # Si falla la conversión, intentar convertir solo las fechas válidas
                    try:
                        # Para fechas que ya están en formato string
                        df[columna] = df[columna].apply(lambda x: convertir_fecha_string(x) if pd.notna(x) else x)
                        print(f"    Convertida usando método alternativo")
                    except Exception as e2:
                        print(f"    Error en conversión alternativa: {e2}")
                        # Si todo falla, mantener el valor original
                        pass
    except Exception as e:
        print(f"Error general en conversión de fechas: {e}")
    
    return df

def convertir_fecha_string(fecha_str):
    """
    Convierte una fecha en formato string al formato dd/mm/yyyy.
    """
    if pd.isna(fecha_str) or fecha_str == '':
        return fecha_str
    
    try:
        # Intentar diferentes formatos de entrada
        formatos_entrada = [
            '%Y-%m-%d %H:%M:%S',  # 2023-02-01 09:00:00
            '%Y-%m-%d',           # 2023-02-01
            '%d/%m/%Y',           # 01/02/2023 (ya está en formato correcto)
            '%m/%d/%Y',           # 02/01/2023
        ]
        
        for formato in formatos_entrada:
            try:
                fecha_obj = datetime.strptime(str(fecha_str), formato)
                if fecha_obj.date() == FECHA_VACIA_BC:
                    return ''
                return fecha_obj.strftime('%d/%m/%Y')
            except ValueError:
                continue
        
        # Si no coincide con ningún formato, devolver el original
        return fecha_str
        
    except Exception:
        return fecha_str

# Utilidad para limpiar formatos de un Excel existente
def limpiar_excel(ruta_entrada: str, ruta_salida: str):
    try:
        wb = load_workbook(ruta_entrada)
        for ws in wb.worksheets:
            # Quitar reglas de formato condicional completamente
            try:
                ws.conditional_formatting.clear()
            except Exception:
                pass
            
            # Quitar filtros, inmovilizados y otros elementos problemáticos
            try:
                ws.auto_filter.ref = None
                ws.freeze_panes = None
                ws.page_breaks = []
                ws.page_setup = None
            except Exception:
                pass
        
        # Limpiar rangos con nombre si existen
        try:
            if hasattr(wb, 'defined_names'):
                wb.defined_names.clear()
        except Exception:
            pass
        
        # Configurar propiedades del libro para máxima compatibilidad
        try:
            wb.properties = None
            wb.calculation.calcMode = 'automatic'
        except Exception:
            pass
        
        wb.save(ruta_salida)
    except Exception as e:
        print(f"Error limpiando Excel: {e}")
        # Si falla la limpieza, simplemente copiar el archivo
        import shutil
        shutil.copy2(ruta_entrada, ruta_salida)

# Leer el archivo con todas las consultas
# Usar la ruta del propio script como base
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ruta_sql = os.path.join(BASE_DIR, "consultas.sql")
with open(ruta_sql, "r", encoding="utf-8") as f:
    contenido = f.read()

# Separar consultas aceptando tanto "-- nombre: <nombre>" como "-- <nombre>"
consultas = []
nombre_actual = None
lineas_consulta = []

for linea in contenido.splitlines():
    match = re.match(r"^\s*--\s*(?:nombre:\s*)?([A-Za-z0-9_]+)\s*$", linea)
    if match:
        if nombre_actual and lineas_consulta:
            consultas.append((nombre_actual, "\n".join(lineas_consulta).strip()))
        nombre_actual = match.group(1).strip()
        lineas_consulta = []
        continue

    if nombre_actual:
        lineas_consulta.append(linea)

if nombre_actual and lineas_consulta:
    consultas.append((nombre_actual, "\n".join(lineas_consulta).strip()))

for nombre, consulta in consultas:
    if not consulta:
        continue

    # Limpieza de caracteres no válidos para ejecución via driver (p.ej. backticks y punto y coma final)
    consulta_limpia = re.sub(r"[`]", "", consulta).strip()
    consulta_limpia = re.sub(r";\s*$", "", consulta_limpia)

    print(f"Ejecutando: {nombre}")
    try:
        df = pd.read_sql(consulta_limpia, conn)
        
        # Renombrar columnas duplicadas con sufijos _1, _2, etc.
        if df.columns.duplicated().any():
            print(f"  - Renombrando columnas duplicadas...")
            df.columns = pd.io.common.dedup_names(df.columns, is_potential_multiindex=False)
        
        # Convertir fechas al formato requerido por Business Central
        print(f"  Convirtiendo fechas al formato dd/mm/yyyy...")
        df = convertir_fechas_a_formato_bc(df)
        
        ruta_excel = os.path.join(directorio_salida, f"{nombre}.xlsx")

        # Genera Excel básico con pandas (más estable)
        try:
            df.to_excel(ruta_excel, index=False, engine='openpyxl')
            print(f"  - Archivo Excel generado exitosamente")
            
        except Exception as ewb:
            # Si falla, exporta a CSV como contingencia
            try:
                ruta_csv = os.path.join(directorio_salida, f"{nombre}.csv")
                df.to_csv(ruta_csv, index=False, encoding='cp1252')
                print(f"(Contingencia) Exportado a CSV: {ruta_csv}. Error Excel: {ewb}")
            except Exception:
                raise

        print(f"Consulta '{nombre}' exportada a: {ruta_excel}")
    except Exception as e:
        print(f"Error ejecutando '{nombre}': {e}")

conn.close()
print("¡Todas las consultas han sido exportadas!")
