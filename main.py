import oracledb
import os

# Intentar inicializar Oracle Client en modo thick
try:
    # Buscar Oracle Instant Client en ubicaciones comunes
    posibles_rutas = [
        r"C:\oracle\instantclient_19_15",
        r"C:\oracle\instantclient_21_8", 
        r"C:\oracle\instantclient_23_5",
        r"C:\instantclient_19_15",
        r"C:\instantclient_21_8",
        r"C:\instantclient_23_5",
        os.path.join(os.environ.get('ORACLE_HOME', ''), 'bin'),
        os.path.join(os.environ.get('ORACLE_HOME', ''), 'lib')
    ]
    
    cliente_inicializado = False
    for ruta in posibles_rutas:
        if os.path.exists(ruta):
            try:
                oracledb.init_oracle_client(lib_dir=ruta)
                print(f"Oracle Client inicializado desde: {ruta}")
                cliente_inicializado = True
                break
            except Exception as e:
                print(f"No se pudo inicializar desde {ruta}: {e}")
                continue
    
    if not cliente_inicializado:
        print("No se encontró Oracle Instant Client. Intentando modo thin...")
        # Si no se puede inicializar el cliente, continuar en modo thin
except Exception as e:
    print(f"Error inicializando Oracle Client: {e}")
    print("Continuando en modo thin...")
import pandas as pd
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import stat
import ctypes
from ctypes import wintypes

# Datos de conexión
usuario = 'alfredo'
contrasena = '9'
host = '192.168.106.59'
puerto = '1521'
sid = 'enteco'

directorio_salida = r'C:\Python\ResultadosExcel'
os.makedirs(directorio_salida, exist_ok=True)

# Limpia Excel antiguos en el directorio de salida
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
dsn = oracledb.makedsn(host, puerto, sid=sid)
conn = oracledb.connect(user=usuario, password=contrasena, dsn=dsn)

# Utilidad para limpiar formatos de un Excel existente
def limpiar_excel(ruta_entrada: str, ruta_salida: str):
    wb = load_workbook(ruta_entrada)
    for ws in wb.worksheets:
        # Quitar reglas de formato condicional completamente
        try:
            ws.conditional_formatting.clear()
        except Exception:
            pass
        
        # Limpiar estilos y formatos de celdas
        try:
            for row in ws.iter_rows():
                for cell in row:
                    try:
                        # Resetear todos los estilos a valores por defecto
                        cell.font = Font()
                        cell.fill = PatternFill()
                        cell.border = Border()
                        cell.alignment = Alignment()
                        cell.number_format = "General"
                        cell.protection = None
                    except Exception:
                        continue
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

# Leer el archivo con todas las consultas
ruta_sql = r"C:\Python\consultas.sql"
with open(ruta_sql, "r", encoding="utf-8") as f:
    contenido = f.read()

# Separar consultas por el patrón -- nombre: <nombre>
bloques = re.split(r"--\s*nombre:\s*(\w+)\s*\n", contenido)

for i in range(1, len(bloques), 2):
    nombre = bloques[i].strip()
    consulta = bloques[i+1].strip()
    if not consulta:
        continue

    # Limpieza de caracteres no válidos para ejecución via driver (p.ej. backticks y punto y coma final)
    consulta_limpia = re.sub(r"[`]", "", consulta).strip()
    consulta_limpia = re.sub(r";\s*$", "", consulta_limpia)

    print(f"Ejecutando: {nombre}")
    try:
        df = pd.read_sql(consulta_limpia, conn)
        ruta_excel = os.path.join(directorio_salida, f"{nombre}.xlsx")

        # Genera Excel básico con pandas (más estable)
        try:
            df.to_excel(ruta_excel, index=False, engine='openpyxl')
            
            # Limpiar formato condicional y estilos problemáticos
            ruta_excel_limpio = os.path.join(directorio_salida, f"{nombre}_limpio.xlsx")
            limpiar_excel(ruta_excel, ruta_excel_limpio)
            
            # Reemplazar el archivo original con el limpio
            os.replace(ruta_excel_limpio, ruta_excel)
            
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
