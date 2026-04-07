import os
import sys
from dotenv import load_dotenv

# Configuración Global de Rutas y Variables de Entorno

# Ruta base del proyecto (donde está app/)
# Si este archivo está en app/core, subimos dos niveles para llegar a la raíz del proyecto
# Pero usualmente BASE_DIR se refiere a la carpeta 'app' para Flask
CORE_DIR = os.path.dirname(os.path.abspath(__file__))
APP_DIR = os.path.dirname(CORE_DIR)
PROJECT_ROOT = os.path.dirname(os.path.dirname(APP_DIR))

# Cargar variables de entorno desde app/.env
load_dotenv(os.path.join(APP_DIR, ".env"))

# Rutas estándar
RESOURCES_DIR = os.path.join(APP_DIR, "resources")
LOGS_DIR = os.path.join(APP_DIR, "logs")
OUTPUT_PATH = os.path.join(APP_DIR, "output")
TEMPLATES_DIR = os.path.join(APP_DIR, "templates")

# Asegurar directorios críticos
for d in [LOGS_DIR, OUTPUT_PATH, TEMPLATES_DIR]:
    if not os.path.exists(d):
        os.makedirs(d)

# Configuración del servidor
SERVER_PORT = int(os.getenv("SERVER_PORT", 5005))
DEBUG_MODE = os.getenv("DEBUG", "False").lower() in ("true", "1", "t")

# Agregar APP_DIR al path para importaciones limpias
if APP_DIR not in sys.path:
    sys.path.append(APP_DIR)
