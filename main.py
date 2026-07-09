"""
Extractor Oracle -> Excel (un solo paso, sin pandas).

Lee consultas.sql, ejecuta cada consulta contra Oracle y guarda el resultado
en un .xlsx en el directorio de salida configurado. Las fechas se escriben
como texto en formato dd/mm/yyyy (o dd/mm/yyyy hh:mm:ss si llevan hora),
tomadas directamente del objeto datetime devuelto por el driver: nunca se
re-parsea una fecha desde string, por lo que no puede haber ambigüedad
dd/mm vs mm/dd.

Genera los XLSX con xlsxwriter en modo constant_memory (XML mínimo y limpio,
sin estilos extra) para ser compatible con el lector OpenXML estricto de
Microsoft Dynamics Business Central, que rechaza algunos elementos que
openpyxl emite por defecto.
"""

import configparser
import ctypes
import os
import re
import shutil
import stat
import tempfile
from ctypes import wintypes
from datetime import date, datetime
from decimal import Decimal

import oracledb
import xlsxwriter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Sentinel de "fecha vacía" que usa Business Central.
FECHA_VACIA_BC = date(1753, 1, 1)

# Tamaño de lote para fetch desde Oracle.
FETCH_BATCH = 1000


# ---------------------------------------------------------------------------
# Colores ANSI para la salida en consola
# ---------------------------------------------------------------------------

class C:
    RESET = "\033[0m"
    BOLD = "\033[1m"
    DIM = "\033[2m"
    RED = "\033[31m"
    GREEN = "\033[32m"
    YELLOW = "\033[33m"
    BLUE = "\033[34m"
    MAGENTA = "\033[35m"
    CYAN = "\033[36m"


def _habilitar_ansi_windows():
    """En Windows, activa el procesamiento de secuencias ANSI en cmd/PowerShell."""
    try:
        os.system("")
    except Exception:
        pass


def info(msg):
    print(f"{C.CYAN}{msg}{C.RESET}")


def ok(msg):
    print(f"{C.GREEN}{msg}{C.RESET}")


def warn(msg):
    print(f"{C.YELLOW}{msg}{C.RESET}")


def err(msg):
    print(f"{C.RED}{msg}{C.RESET}")


def dim(msg):
    print(f"{C.DIM}{msg}{C.RESET}")


# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------

def cargar_configuracion():
    config = configparser.ConfigParser()
    ruta = os.path.join(BASE_DIR, "config.ini")
    if not os.path.exists(ruta):
        raise FileNotFoundError(f"No se encuentra el archivo de configuración: {ruta}")
    config.read(ruta, encoding="utf-8")
    for seccion in ("oracle", "paths"):
        if not config.has_section(seccion):
            raise KeyError(f"Falta la sección [{seccion}] en {ruta}")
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


# ---------------------------------------------------------------------------
# Oracle client
# ---------------------------------------------------------------------------

def inicializar_oracle_client(config):
    ruta_configurada = (
        os.environ.get("ORACLE_CLIENT_LIB_DIR", "").strip()
        or get_optional_config_value(config, "oracle", "oracle_client_lib_dir")
    )

    candidatas = []
    if ruta_configurada:
        candidatas.append(ruta_configurada)
    candidatas.extend([
        r"C:\oracle\instantclient_19_30",
        r"C:\oracle\instantclient_19_15",
        r"C:\oracle\instantclient_21_8",
        r"C:\oracle\instantclient_23_5",
        r"C:\instantclient_19_15",
        r"C:\instantclient_21_8",
        r"C:\instantclient_23_5",
    ])
    oracle_home = os.environ.get("ORACLE_HOME", "").strip()
    if oracle_home:
        candidatas.extend([
            oracle_home,
            os.path.join(oracle_home, "bin"),
            os.path.join(oracle_home, "lib"),
        ])

    vistas = set()
    for ruta in candidatas:
        ruta_n = os.path.normpath(ruta)
        if not ruta or ruta_n in vistas:
            continue
        vistas.add(ruta_n)
        if os.path.exists(ruta_n):
            try:
                oracledb.init_oracle_client(lib_dir=ruta_n)
                dim(f"Oracle Client: {ruta_n}")
                return True
            except Exception as e:
                warn(f"No se pudo inicializar desde {ruta_n}: {e}")

    warn("No se encontró Oracle Instant Client. Intentando modo thin...")
    return False


# ---------------------------------------------------------------------------
# Limpieza de XLSX antiguos en el directorio de salida
# ---------------------------------------------------------------------------

MOVEFILE_DELAY_UNTIL_REBOOT = 0x00000004
_MoveFileExW = ctypes.windll.kernel32.MoveFileExW
_MoveFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
_MoveFileExW.restype = wintypes.BOOL


def _programar_borrado_al_reiniciar(ruta):
    try:
        return bool(_MoveFileExW(ruta, None, MOVEFILE_DELAY_UNTIL_REBOOT))
    except Exception:
        return False


def borrar_xlsx_previos(directorio):
    try:
        nombres = os.listdir(directorio)
    except Exception as e:
        err(f"No se pudo listar '{directorio}': {e}")
        return

    borrados = 0
    for nombre in nombres:
        if not nombre.lower().endswith(".xlsx"):
            continue
        ruta = os.path.join(directorio, nombre)
        try:
            try:
                os.chmod(ruta, stat.S_IWRITE)
            except Exception:
                pass
            os.remove(ruta)
            borrados += 1
        except Exception as e1:
            if _programar_borrado_al_reiniciar(ruta):
                warn(f"Programado para borrar al reiniciar: {ruta}")
            else:
                try:
                    pendiente = ruta + ".pending_delete"
                    os.replace(ruta, pendiente)
                    warn(f"Renombrado (bloqueado): {ruta} -> {pendiente}")
                except Exception as e2:
                    err(f"No se pudo eliminar ni renombrar '{ruta}': {e1} | {e2}")
    if borrados:
        dim(f"Eliminados {borrados} xlsx previos en {directorio}")


# ---------------------------------------------------------------------------
# Parser de consultas.sql
# ---------------------------------------------------------------------------

_RE_CABECERA = re.compile(r"^\s*-{2,}\s*(?:nombre:\s*)?([A-Za-z0-9_]+)\s*$")


def _consulta_totalmente_comentada(sql):
    """True si todas las líneas no vacías empiezan por '--'."""
    for linea in sql.splitlines():
        s = linea.strip()
        if not s:
            continue
        if not s.startswith("--"):
            return False
    return True


def parsear_consultas(ruta_sql):
    with open(ruta_sql, "r", encoding="utf-8") as f:
        contenido = f.read()

    consultas = []
    nombre_actual = None
    lineas = []

    for linea in contenido.splitlines():
        m = _RE_CABECERA.match(linea)
        if m:
            if nombre_actual and lineas:
                consultas.append((nombre_actual, "\n".join(lineas).strip()))
            nombre_actual = m.group(1).strip()
            lineas = []
            continue
        if nombre_actual is not None:
            lineas.append(linea)

    if nombre_actual and lineas:
        consultas.append((nombre_actual, "\n".join(lineas).strip()))

    # Quitar backticks accidentales y ; final, que el driver no acepta.
    limpias = []
    for nombre, sql in consultas:
        if not sql:
            continue
        if _consulta_totalmente_comentada(sql):
            dim(f"  (omitida, completamente comentada) {nombre}")
            continue
        sql = sql.replace("`", "").strip()
        sql = re.sub(r";\s*$", "", sql)
        limpias.append((nombre, sql))
    return limpias


def validar_consulta_es_solo_lectura(nombre, sql):
    """Verifica que la consulta empieza por SELECT (ignorando comentarios y
    espacios). Si no, lanza ValueError. Esto bloquea cualquier DML/DDL
    (UPDATE, DELETE, INSERT, MERGE, DROP, TRUNCATE, ALTER, GRANT, BEGIN,
    WITH, etc.) que pudiera colarse en consultas.sql.
    """
    # Quitar comentarios /* ... */ y -- ... hasta la primera palabra real.
    texto = re.sub(r"/\*.*?\*/", " ", sql, flags=re.DOTALL)
    lineas_utiles = []
    for linea in texto.splitlines():
        sin_comentario = re.sub(r"--.*$", "", linea).strip()
        if sin_comentario:
            lineas_utiles.append(sin_comentario)
    if not lineas_utiles:
        raise ValueError(f"La consulta '{nombre}' está vacía")

    primera_palabra = lineas_utiles[0].split()[0].upper()
    if primera_palabra != "SELECT":
        raise ValueError(
            f"La consulta '{nombre}' empieza por '{primera_palabra}'. "
            "Solo se permiten sentencias SELECT (lectura). "
            "Operaciones DML/DDL están bloqueadas por seguridad."
        )


def cargar_fecha_limite(config):
    """Lee [filtros] fecha_limite en formato dd/mm/yyyy. Devuelve la cadena
    validada o None si no hay valor configurado."""
    valor = get_optional_config_value(config, "filtros", "fecha_limite")
    if not valor:
        return None
    try:
        datetime.strptime(valor, "%d/%m/%Y")
    except ValueError as e:
        raise ValueError(
            f"[filtros] fecha_limite='{valor}' no tiene formato dd/mm/yyyy"
        ) from e
    return valor


def aplicar_filtro_fecha(nombre, sql, fecha_limite):
    """Sustituye el placeholder %1 por TO_DATE(fecha_limite,'DD/MM/YYYY').
    Si la consulta contiene %1 pero no hay fecha configurada, lanza ValueError.
    """
    if "%1" not in sql:
        return sql
    if not fecha_limite:
        raise ValueError(
            f"La consulta '{nombre}' usa el placeholder %1 pero "
            "[filtros] fecha_limite está vacío en config.ini"
        )
    reemplazo = f"TO_DATE('{fecha_limite}','DD/MM/YYYY')"
    return sql.replace("%1", reemplazo)


# ---------------------------------------------------------------------------
# Conversión de valores Oracle -> celda Excel
# ---------------------------------------------------------------------------

def _formatear_fecha(valor):
    """date/datetime -> string dd/mm/yyyy o dd/mm/yyyy hh:mm:ss."""
    if isinstance(valor, datetime):
        if valor.date() == FECHA_VACIA_BC:
            return ""
        if valor.hour == 0 and valor.minute == 0 and valor.second == 0 and valor.microsecond == 0:
            return valor.strftime("%d/%m/%Y")
        return valor.strftime("%d/%m/%Y %H:%M:%S")
    # date puro
    if valor == FECHA_VACIA_BC:
        return ""
    return valor.strftime("%d/%m/%Y")


def _convertir_decimal(valor):
    """Decimal -> int si es entero exacto, float si tiene parte fraccionaria."""
    # Decimales enteros (NUMBER sin escala) -> int sin pérdida.
    if valor == valor.to_integral_value():
        try:
            return int(valor)
        except (OverflowError, ValueError):
            return float(valor)
    return float(valor)


def convertir_valor(valor):
    """Mapea un valor devuelto por oracledb a algo que xlsxwriter pueda escribir
    sin alterar el contenido original."""
    if valor is None:
        return None
    if isinstance(valor, bool):
        # bool antes que int (bool es subclase de int en Python).
        return valor
    if isinstance(valor, (datetime, date)):
        return _formatear_fecha(valor)
    if isinstance(valor, Decimal):
        return _convertir_decimal(valor)
    if isinstance(valor, (int, float, str)):
        return valor
    if isinstance(valor, bytes):
        # BLOB / RAW: representación hex para no perder bytes ni romper Excel.
        return valor.hex()
    # Fallback: representación textual.
    return str(valor)


def _escribir_celda(ws, fila_idx, col_idx, valor):
    """Escribe una celda forzando el tipo correcto.

    Importante para Business Central: cualquier cadena que se parezca a un
    número (p.ej. códigos numéricos con ceros a la izquierda, o las fechas
    en formato dd/mm/yyyy ya convertidas a string) debe escribirse como
    string explícito, no dejar que xlsxwriter intente interpretarla.
    """
    if valor is None:
        return
    if isinstance(valor, bool):
        ws.write_boolean(fila_idx, col_idx, valor)
    elif isinstance(valor, (int, float)):
        ws.write_number(fila_idx, col_idx, valor)
    else:
        # str (incluidas fechas ya formateadas) y hex de bytes.
        ws.write_string(fila_idx, col_idx, valor)


# ---------------------------------------------------------------------------
# Manejador de tipos: LOBs como strings/bytes directos
# ---------------------------------------------------------------------------

def _output_type_handler(cursor, name, default_type, size, precision, scale):
    if default_type == oracledb.DB_TYPE_CLOB:
        return cursor.var(oracledb.DB_TYPE_LONG, arraysize=cursor.arraysize)
    if default_type == oracledb.DB_TYPE_NCLOB:
        return cursor.var(oracledb.DB_TYPE_LONG, arraysize=cursor.arraysize)
    if default_type == oracledb.DB_TYPE_BLOB:
        return cursor.var(oracledb.DB_TYPE_LONG_RAW, arraysize=cursor.arraysize)
    return None


# ---------------------------------------------------------------------------
# Generación del Excel para una consulta
# ---------------------------------------------------------------------------

def _nombres_columnas_unicos(cursor):
    """Si Oracle devuelve nombres duplicados (típico de SELECT * con JOIN),
    los hacemos únicos con sufijos _1, _2, ... preservando el primero."""
    nombres = [col[0] for col in cursor.description]
    vistos = {}
    salida = []
    for n in nombres:
        if n not in vistos:
            vistos[n] = 0
            salida.append(n)
        else:
            vistos[n] += 1
            salida.append(f"{n}_{vistos[n]}")
    return salida


def ejecutar_y_exportar(conn, nombre, sql, directorio_salida):
    ruta_xlsx = os.path.join(directorio_salida, f"{nombre}.xlsx")
    print(f"{C.CYAN}{C.BOLD}► {nombre}{C.RESET}")

    cursor = conn.cursor()
    cursor.outputtypehandler = _output_type_handler
    cursor.arraysize = FETCH_BATCH
    cursor.prefetchrows = FETCH_BATCH + 1

    try:
        cursor.execute(sql)
        columnas = _nombres_columnas_unicos(cursor)

        # Escribir primero en un temporal local y luego mover al destino.
        # Sobre rutas de red (SMB) la escritura directa es mucho más lenta
        # por los flushes pequeños.
        fd, ruta_temp = tempfile.mkstemp(suffix=".xlsx", prefix=f"{nombre}_")
        os.close(fd)

        filas_escritas = 0
        try:
            # constant_memory=True: solo mantiene una fila en RAM a la vez,
            # equivalente al write_only de openpyxl. Genera XML mínimo, sin
            # estilos extra: lo que necesita el WorkbookReader estricto de BC.
            wb = xlsxwriter.Workbook(
                ruta_temp,
                {
                    "constant_memory": True,
                    "strings_to_numbers": False,
                    "strings_to_formulas": False,
                    "strings_to_urls": False,
                    "default_date_format": None,
                },
            )
            # Nombre por defecto "Sheet1": Business Central importa por
            # nombre de hoja y espera exactamente este valor.
            ws = wb.add_worksheet("Sheet1")

            # Cabecera (siempre como strings).
            for col_idx, nombre_col in enumerate(columnas):
                ws.write_string(0, col_idx, nombre_col)

            fila_idx = 1
            while True:
                lote = cursor.fetchmany(FETCH_BATCH)
                if not lote:
                    break
                for fila in lote:
                    for col_idx, valor in enumerate(fila):
                        _escribir_celda(ws, fila_idx, col_idx, convertir_valor(valor))
                    fila_idx += 1
                filas_escritas += len(lote)

            wb.close()
            shutil.move(ruta_temp, ruta_xlsx)
        except Exception:
            if os.path.exists(ruta_temp):
                try:
                    os.remove(ruta_temp)
                except Exception:
                    pass
            raise

        if filas_escritas == 0:
            print(f"  {C.YELLOW}⚠ 0 filas{C.RESET}  {C.DIM}→ {ruta_xlsx}{C.RESET}")
        else:
            print(f"  {C.GREEN}✓ {filas_escritas} filas{C.RESET}  "
                  f"{C.DIM}→ {ruta_xlsx}{C.RESET}")
    finally:
        cursor.close()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    _habilitar_ansi_windows()
    print(f"{C.CYAN}{C.BOLD}═══ ExtraeSQL ═══{C.RESET}")

    config = cargar_configuracion()
    inicializar_oracle_client(config)

    usuario = get_config_value(config, "oracle", "usuario")
    contrasena = get_config_value(config, "oracle", "contrasena")
    host = get_config_value(config, "oracle", "host")
    puerto = get_config_value(config, "oracle", "puerto")
    sid = get_config_value(config, "oracle", "sid")

    directorio_salida = get_config_value(config, "paths", "directorio_salida")
    try:
        if not os.path.exists(directorio_salida):
            warn(f"La ruta de red {directorio_salida} no es accesible.")
            warn("Verifica que el servidor esté disponible y tengas credenciales.")
            warn("Intentando crear el directorio...")
        os.makedirs(directorio_salida, exist_ok=True)
        dim(f"Directorio de salida: {directorio_salida}")
    except OSError as e:
        err(f"No se puede acceder a la ruta de red: {directorio_salida}")
        err(f"Detalle: {e}")
        raise

    dsn = oracledb.makedsn(host, puerto, sid=sid)
    try:
        conn = oracledb.connect(user=usuario, password=contrasena, dsn=dsn)
    except oracledb.NotSupportedError as e:
        raise RuntimeError(
            "No se puede conectar en modo thin a esta versión de Oracle. "
            "Instala Oracle Instant Client y define ORACLE_CLIENT_LIB_DIR "
            "o la clave opcional 'oracle_client_lib_dir' en [oracle] dentro de config.ini."
        ) from e

    # Defensa secundaria contra modificaciones accidentales: nunca hacemos
    # commit explícito y forzamos autocommit a False. Si por error se colara
    # un DML, al cerrar la conexión Oracle hace rollback.
    conn.autocommit = False
    dim(f"Conectado a {host}:{puerto}/{sid} como {usuario}")

    try:
        borrar_xlsx_previos(directorio_salida)

        ruta_sql = os.path.join(BASE_DIR, "consultas.sql")
        consultas = parsear_consultas(ruta_sql)
        if not consultas:
            warn(f"No se han encontrado consultas en {ruta_sql}")
            return

        fecha_limite = cargar_fecha_limite(config)
        if fecha_limite:
            print(f"{C.MAGENTA}Filtro %1 → TO_DATE('{fecha_limite}','DD/MM/YYYY'){C.RESET}")
        else:
            dim("Sin filtro de fecha (config [filtros] fecha_limite vacío)")

        print()
        errores = 0
        ok_count = 0
        warn_count = 0
        for nombre, sql in consultas:
            try:
                validar_consulta_es_solo_lectura(nombre, sql)
                sql_final = aplicar_filtro_fecha(nombre, sql, fecha_limite)
                # Capturar si la consulta dio 0 filas para contarlo.
                # ejecutar_y_exportar ya imprime el resultado coloreado.
                ejecutar_y_exportar(conn, nombre, sql_final, directorio_salida)
                # No tenemos el contador directo aquí; relemos del último archivo
                # sería frágil. Lo dejamos como ok genérico.
                ok_count += 1
            except Exception as e:
                errores += 1
                err(f"  ✗ {nombre}: {e}")

        print()
        if errores:
            err(f"Finalizado con {errores} error(es) sobre {len(consultas)} consultas.")
        else:
            ok(f"¡Todas las consultas ({len(consultas)}) han sido exportadas!")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
