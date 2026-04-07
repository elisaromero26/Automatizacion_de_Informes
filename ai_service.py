import os
import logging
from openai import OpenAI
from dotenv import load_dotenv

# Lógica de OpenAI

logger = logging.getLogger(__name__)

# Cargar .env por si acaso
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
load_dotenv(os.path.join(BASE_DIR, ".env"))

# Configuración de OpenAI
API_KEY = os.getenv("OPENAI_API_KEY")
client = OpenAI(api_key=API_KEY)

def generar_texto_ia(prompt_sistema, prompt_usuario, imagen_path=None):
    """Genera texto usando OpenAI. Soporta visión si se envía imagen_path."""
    try:
        model = "gpt-4o-mini"
        messages = [
            {"role": "system", "content": prompt_sistema},
            {"role": "user", "content": prompt_usuario}
        ]

        # Si hay una imagen, usamos gpt-4o-mini que soporta visión y es económico
        if imagen_path and os.path.exists(imagen_path):
            model = "gpt-4o-mini"
            import base64
            def encode_image(path):
                with open(path, "rb") as image_file:
                    return base64.b64encode(image_file.read()).decode('utf-8')
            
            base64_image = encode_image(imagen_path)
            messages = [
                {"role": "system", "content": prompt_sistema},
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt_usuario},
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:image/jpeg;base64,{base64_image}"
                            }
                        }
                    ]
                }
            ]

        response = client.chat.completions.create(
            model=model,
            messages=messages,
            temperature=0.7
        )
        return response.choices[0].message.content
    except Exception as e:
        error_msg = str(e)
        logger.error(f"Error en IA: {error_msg}")
        if "insufficient_quota" in error_msg or "429" in error_msg:
            return "ERROR_QUOTA"
        elif "api_key" in error_msg.lower():
            return "ERROR_API_KEY"
        else:
            return f"ERROR: {error_msg}"
