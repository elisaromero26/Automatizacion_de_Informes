import os
import mysql.connector
import logging
from dotenv import load_dotenv

# Conexión a DB

# Configurar logger
logger = logging.getLogger(__name__)

# Cargar variables de entorno
# Si database.py esta en app/core, .env esta en app/
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
load_dotenv(os.path.join(BASE_DIR, ".env"))

def conectar_bd():
    """Conecta a la base de datos usando variables de entorno."""
    try:
        # Priorizar variables de entorno, usar valores de desarrollo solo como último recurso
        db_user = os.getenv("DB_USER", "elisa")
        db_pass = os.getenv("DB_PASS", "1234")
        db_host = os.getenv("DB_HOST", "localhost")
        db_name = os.getenv("DB_NAME", "cde_db")
        
        logger.info(f"Intentando conectar a DB: Host={db_host}, User={db_user}, DB={db_name}")
        
        return mysql.connector.connect(
            user=db_user,
            password=db_pass,
            host=db_host,
            database=db_name
        )
    except mysql.connector.Error as e:
        logger.error(f"Error de conexión a la base de datos: {e}")
        return None

def obtener_nombre_tecnico(codigo):
    """Obtiene el nombre de un técnico por su código."""
    res = obtener_tecnico_por_codigo(codigo)
    return res['nombre'] if res else None

def obtener_tecnico_por_codigo(codigo):
    """Busca en la tabla tecnicos_de_proyectos usando el código."""
    conexion = conectar_bd()
    if not conexion:
        return None
    try:
        cursor = conexion.cursor(dictionary=True)
        cursor.execute("SELECT nombre_del_tecnico, unidad FROM tecnicos_de_proyectos WHERE codigo = %s", (codigo,))
        resultado = cursor.fetchone()
        if resultado:
            return {
                "nombre": resultado["nombre_del_tecnico"],
                "unidad": resultado["unidad"]
            }
        return None
    finally:
        conexion.close()
