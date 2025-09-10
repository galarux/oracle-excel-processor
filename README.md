# Proyecto de Procesamiento de Datos Oracle-Excel

Este proyecto contiene scripts de Python para extraer datos de una base de datos Oracle y procesarlos en archivos Excel.

## Descripción

El proyecto incluye dos scripts principales:

- **`main.py`**: Script principal que se conecta a Oracle y ejecuta consultas SQL almacenadas en `consultas.sql`, exportando los resultados a archivos Excel.
- **`dor.py`**: Script de limpieza que procesa archivos Excel existentes, eliminando formatos problemáticos y convirtiéndolos a formato básico.

## Requisitos

- Python 3.x
- Oracle Database (con Oracle Instant Client)
- Dependencias listadas en `requirements.txt`

## Instalación

1. Instalar las dependencias:
```bash
pip install -r requirements.txt
```

2. Configurar Oracle Instant Client (ver sección de configuración)

## Configuración

### Oracle Instant Client

El script intenta inicializar Oracle Client automáticamente desde ubicaciones comunes:
- `C:\oracle\instantclient_19_15`
- `C:\oracle\instantclient_21_8`
- `C:\oracle\instantclient_23_5`

Si no encuentra el cliente, funcionará en modo "thin" (limitado).

### Base de Datos

Modificar las credenciales en `main.py`:
```python
usuario = 'tu_usuario'
contrasena = 'tu_contraseña'
host = 'tu_host'
puerto = '1521'
sid = 'tu_sid'
```

## Uso

### Ejecutar extracción de datos:
```bash
python main.py
```

### Limpiar archivos Excel existentes:
```bash
python dor.py
```

## Archivos de Salida

Los archivos Excel se generan en el directorio `ResultadosExcel/` con nombres descriptivos basados en las consultas SQL.

## Estructura del Proyecto

```
├── main.py              # Script principal de extracción
├── dor.py               # Script de limpieza de Excel
├── consultas.sql        # Consultas SQL a ejecutar
├── requirements.txt     # Dependencias Python
├── .gitignore          # Archivos a ignorar en Git
├── README.md           # Este archivo
└── ResultadosExcel/    # Directorio de archivos Excel generados
    ├── *.xlsx          # Archivos de resultados
    └── ...
```

## Notas

- Los archivos Excel se generan con formato básico para máxima compatibilidad
- El script incluye manejo de errores para archivos bloqueados
- Se limpian automáticamente archivos temporales y de formato problemático
