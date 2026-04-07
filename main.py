import sys
import os
import socket
import logging
import json
import urllib.parse
import urllib.request
import re
from flask import Flask, jsonify, request, render_template, send_file
from flask_mysqldb import MySQL
from core.config import LOGS_DIR, SERVER_PORT, OUTPUT_PATH, APP_DIR

# Configurar logging usando config centralizada
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler(os.path.join(LOGS_DIR, "app.log"), encoding="utf-8"),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

app = Flask(__name__, template_folder='templates')
app.url_map.strict_slashes = False

# CORS: permite peticiones desde la interfaz (localhost:5500) sin dependencias externas
@app.after_request
def add_cors_headers(response):
    origin = request.headers.get('Origin', '*')
    response.headers['Access-Control-Allow-Origin'] = origin
    response.headers['Access-Control-Allow-Methods'] = 'GET, POST, PUT, DELETE, PATCH, OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type, Authorization, X-Requested-With'
    response.headers['Access-Control-Allow-Credentials'] = 'true'
    return response

# Configuración de base de datos usando variables de entorno cargadas en config.py
app.config['MYSQL_HOST'] = os.getenv("DB_HOST", "localhost")
app.config['MYSQL_USER'] = os.getenv("DB_USER", "elisa")
app.config['MYSQL_PASSWORD'] = os.getenv("DB_PASS", "1234")
app.config['MYSQL_DB'] = os.getenv("DB_NAME", "cde_db")

mysql = MySQL(app)

# Globales para rutas (se pueden obtener de config.py si es necesario)
SERVER_IP = "127.0.0.1"
SERVER_NAME = socket.gethostname()

# ==========================================
# RUTAS DE LA API Y APLICACION
# ==========================================

# Mapeo de números a nombres de meses en español
MONTH_NAMES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

def convert_months_to_names(months_raw):
    """Convierte una lista de valores numéricos (1-12) a nombres de meses."""
    result = []
    
    # Si recibimos un string que parece una lista "[1,2]", lo intentamos limpiar
    if isinstance(months_raw, str):
        months_raw = months_raw.replace('[', '').replace(']', '').split(',')
        
    for m in months_raw:
        try:
            m_str = str(m).strip()
            if not m_str:
                continue
            num = int(m_str)
            if 1 <= num <= 12:
                result.append(MONTH_NAMES[num])
            else:
                logger.warning(f"Mes fuera de rango ignorado: {num}")
        except (ValueError, TypeError):
            # Si no es numérico, verificar si es un nombre de mes válido
            m_cap = str(m).strip().capitalize()
            if m_cap in MONTH_NAMES.values():
                result.append(m_cap)
            else:
                logger.warning(f"Valor de mes no reconocido: {m}")
    return result

@app.route('/')
def index():
    return render_template('index.html',
                           server_ip=SERVER_IP,
                           server_name=SERVER_NAME,
                           server_port=SERVER_PORT)

@app.route('/server-info')
def server_info():
    return jsonify({
        "local_url": f"http://localhost:{SERVER_PORT}",
        "network_ip_url": f"http://{SERVER_IP}:{SERVER_PORT}",
        "network_name_url": f"http://{SERVER_NAME}:{SERVER_PORT}"
    })

@app.route('/proyectos', methods=['GET'])
def obtener_proyectos():
    try:
        cur = mysql.connection.cursor()
        cur.execute("SELECT id_proyecto, nombre FROM proyectos ORDER BY nombre")
        filas = cur.fetchall()
        cur.close()
        return jsonify([{"id": f[0], "nombre": f[1]} for f in filas])
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route('/tecnico/<int:id_buscado>', methods=['GET'])
def obtener_tecnico_por_id(id_buscado):
    if 'text/html' in request.headers.get('Accept', ''):
        return render_template('index.html',
                               server_ip=SERVER_IP,
                               server_name=SERVER_NAME,
                               server_port=SERVER_PORT)
    
    try:
        cur = mysql.connection.cursor()
        query = "SELECT codigo, nombre_del_tecnico, nombre_del_proyecto, unidad FROM tecnicos_de_proyectos WHERE codigo = %s"
        cur.execute(query, (id_buscado,))
        fila = cur.fetchone()
        cur.close()
        if fila:
            return jsonify({
                "codigo": fila[0],
                "nombre_del_tecnico": fila[1],
                "nombre_del_proyecto": fila[2],
                "unidad": fila[3]
            }), 200
        return jsonify({"mensaje": "No encontrado"}), 404
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route('/reportes', methods=['POST'])
def generate():
    from core import informe_mensual
    import tempfile
    import shutil
    import base64
    
    # Soporte para JSON (Base64) o Form-Data
    if request.is_json:
        data = request.get_json()
        tech_id = data.get('tech_id')
        year = data.get('year')
        id_proyecto = data.get('id_proyecto', 1)
        months_raw = data.get('months', [])
        months = convert_months_to_names(months_raw)
        b64_images = data.get('images', [])
        
        # Soporte para 'desc' o 'img_descs'
        img_descs = data.get('desc') or data.get('img_descs') or []
        if isinstance(img_descs, str):
            try:
                img_descs = json.loads(img_descs)
            except Exception:
                img_descs = [img_descs]
            
        # Rellenar con vacios hasta tener 4
        while len(img_descs) < 4:
            img_descs.append("")
        
        # Validar datos obligatorios
        if not tech_id or not year or not months:
            return jsonify({
                "success": False, 
                "error": "Faltan datos obligatorios. Se requiere: tech_id, year, meses."
            }), 400
        
        def get_drive_direct_link(url):
            """Convierte un link de visualización de Drive en un link de descarga directa."""
            if 'drive.google.com' in url:
                # Extraer el ID del archivo
                file_id_match = re.search(r'/d/([^/]+)', url)
                if file_id_match:
                    file_id = file_id_match.group(1)
                    return f"https://drive.google.com/uc?export=download&id={file_id}"
            return url

        temp_images = []
        temp_dir = tempfile.mkdtemp()
        
        for i, img_input in enumerate(b64_images):
            if not img_input:
                continue
            try:
                # Caso A: Es un link de Google Drive o URL
                if img_input.startswith("http"):
                    direct_url = get_drive_direct_link(img_input)
                    path = os.path.join(temp_dir, f"gal_{i}.jpg")
                    logger.info(f"Descargando imagen desde URL: {img_input}")
                    # Descargar usando urllib (para evitar instalar requests si no está)
                    urllib.request.urlretrieve(direct_url, path)
                    temp_images.append(path)
                
                # Caso B: Es Base64
                else:
                    b64_str = img_input
                    if "," in b64_str:
                        b64_str = b64_str.split(",")[1]
                    
                    img_data = base64.b64decode(b64_str)
                    path = os.path.join(temp_dir, f"gal_{i}.jpg")
                    with open(path, "wb") as f:
                        f.write(img_data)
                    temp_images.append(path)
            except Exception as e:
                logger.error(f"Error procesando imagen index {i}: {e}")
    else:
        # Form-Data original
        tech_id = request.form.get('tech_id')
        year = request.form.get('year')
        id_proyecto = request.form.get('id_proyecto', 1)
        months_json = request.form.get('months')
        months_raw = json.loads(months_json) if months_json else []
        months = convert_months_to_names(months_raw)
        try:
            # Soporte flexible para 'desc' (como en la captura del usuario) o 'img_descs'
            raw_descs = request.form.get('desc') or request.form.get('img_descs', '[]')
            img_descs = json.loads(raw_descs) if raw_descs else []
        except (json.JSONDecodeError, TypeError):
            img_descs = []
            
        images = request.files.getlist('images')
        valid_images = []
        
        # Validar si mandaron array de 'images' (clave repetida)
        if any(f and f.filename for f in images):
            valid_images = [f for f in images if f and f.filename]
            while len(img_descs) < max(len(valid_images), 4):
                img_descs.append("")
        else:
            # Soporte para Postman: image1/desc1, image2/desc2... o images1/desc1...
            for i in range(1, 5):
                # Intentar primero 'image1', luego 'images1'
                img = request.files.get(f'image{i}') or request.files.get(f'images{i}')
                if img and img.filename:
                    valid_images.append(img)
                    # Descripción: desc1, desc2... 
                    desc_val = request.form.get(f'desc{i}', '').strip()
                    img_descs.append(desc_val)
                    
        # Rellenar con vacios hasta tener 4
        while len(img_descs) < 4:
            img_descs.append("")
        
        # Validar datos obligatorios
        if not tech_id or not year or not months:
            return jsonify({
                "success": False, 
                "error": "Faltan datos obligatorios. Se requiere: tech_id, year, meses."
            }), 400
            
        temp_images = []
        temp_dir = tempfile.mkdtemp()
        for i, file in enumerate(valid_images):
            if file and file.filename:
                path = os.path.join(temp_dir, f"gal_{i}{os.path.splitext(file.filename)[1]}")
                file.save(path)
                temp_images.append(path)

    try:
        paths = informe_mensual.main(
            codigo_especifico=str(tech_id),
            lista_meses=months, 
            anio_manual=str(year), 
            ruta_guardado=OUTPUT_PATH,
            imagenes=temp_images,
            img_descs=img_descs,
            id_proyecto=int(id_proyecto)
        )
        if not paths or all(p is None for p in paths): 
            return jsonify({
                "success": False, 
                "error": "No se pudo generar el documento. Verifica los datos de entrada o si el archivo está abierto en Word."
            }), 400
            
        final_files = [os.path.basename(p) for p in paths if p is not None]
        download_urls = [f"{request.host_url.rstrip('/')}/download/{urllib.parse.quote(f)}" for f in final_files]
        
        return jsonify({
            "success": True, 
            "files": final_files,
            "download_links": download_urls
        })
    except ValueError as ve:
        logger.warning(f"Error de validación: {ve}")
        return jsonify({"success": False, "error": str(ve)}), 400
    except Exception as e:
        logger.error(f"Error inesperado: {e}", exc_info=True)
        return jsonify({"success": False, "error": "Error interno del servidor. " + str(e)}), 500
    finally:
        try:
            shutil.rmtree(temp_dir)
        except Exception:
            pass

@app.route('/download/<path:filename>')
def download_file(filename):
    full_path = os.path.join(OUTPUT_PATH, filename)
    
    if not os.path.exists(full_path):
        return "El archivo no existe.", 404
        
    try:
        response = send_file(
            full_path,
            as_attachment=True,
            download_name=filename,
            mimetype='application/octet-stream' 
        )

        quoted_filename = urllib.parse.quote(filename)
        response.headers["Content-Disposition"] = f"attachment; filename*=UTF-8''{quoted_filename}"
        response.headers["X-Content-Type-Options"] = "nosniff"
        
        return response

    except Exception as e:
        return f"Error: {str(e)}", 500

def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"

if __name__ == '__main__':
    from waitress import serve
    SERVER_IP = get_local_ip()
    SERVER_NAME = socket.gethostname()
    SERVER_PORT = 5005
    print(f"URL LOCAL: http://localhost:{SERVER_PORT}")
    print(f"URL IP:    http://{SERVER_IP}:{SERVER_PORT}")
    print(f"URL NOMBRE: http://{SERVER_NAME}:{SERVER_PORT}")
    
    # Agregar el directorio actual al path para que las importaciones funcionen
    if APP_DIR not in sys.path:
        sys.path.append(APP_DIR)
    
    serve(app, host='0.0.0.0', port=SERVER_PORT, threads=8)
