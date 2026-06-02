# For runnin thi script python main.py asistentes/ponentes
import os
import re
import smtplib
import logging
import argparse
from pathlib import Path
from email.message import EmailMessage
from typing import Optional, List, Tuple

import pandas as pd
import fitz  # PyMuPDF
from dotenv import load_dotenv

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

EMAIL_SENDER = os.getenv("EMAIL_SENDER")
EMAIL_PASSWORD = os.getenv("EMAIL_PASSWORD")
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))


def sanitize_filename(name: str) -> str:
    return re.sub(r'[^a-zA-Z0-9_\-\s]', '', name).strip()


def is_valid_email(email: str) -> bool:
    if not isinstance(email, str): return False
    return re.match(r"^[\w\.-]+@[\w\.-]+\.\w+$", email) is not None

def generate_certificate(
    identifier_name: str, 
    texts_to_insert: List[Tuple[str, int, int]], 
    template_path: Path, 
    output_dir: Path,
    font_path: Optional[Path] = None
) -> Optional[Path]:
    """
    Escribe líneas de texto sobre un PDF existente. Utiliza cajas de texto 
    para permitir saltos de línea automáticos si el texto es muy largo.
    :param texts_to_insert: Lista de tuplas (texto_a_insertar, posicion_y, tamano_fuente)
    """
    try:
        doc = fitz.open(template_path)
        page = doc[0]
        
        text_color = (0.17, 0.25, 0.4)
        page_width = page.rect.width
        use_custom_font = font_path and font_path.exists()
        if font_path and not use_custom_font:
            logging.warning(f"Fuente no encontrada en {font_path}. Usando Helvetica por defecto.", stack_info=True)
        if use_custom_font:
            page.insert_font(fontname="custom_gill", fontfile=str(font_path))

        for text, y_pos, font_size in texts_to_insert:
            if not text:
                continue
            
            # --- CONFIGURACIÓN DE LA CAJA DE TEXTO ---
            # Margen a los lados para que el texto no toque los bordes del PDF (ej. 50 puntos)
            margen_x = 50 
            caja_texto = fitz.Rect(margen_x, y_pos, page_width - margen_x, y_pos + (font_size * 4))
                
            if use_custom_font:
                page.insert_textbox(
                    caja_texto, 
                    text.upper(), 
                    fontname="custom_gill",
                    fontsize=font_size, 
                    color=text_color,
                    align=fitz.TEXT_ALIGN_CENTER 
                )
            else:
                page.insert_textbox(
                    caja_texto, 
                    text, 
                    fontname="helv", 
                    fontsize=font_size, 
                    color=text_color,
                    align=fitz.TEXT_ALIGN_CENTER  
                )
        
        safe_name = sanitize_filename(identifier_name)
        output_path = output_dir / f"Constancia_{safe_name}.pdf"
        
        doc.save(output_path)
        doc.close()
        return output_path

    except Exception as e:
        logging.error(f"Error generando PDF para {identifier_name}: {e}", exc_info=True)
        return None
def send_email(to_email: str, name: str, attachment_path: Path):
    if not EMAIL_SENDER or not EMAIL_PASSWORD:
        logging.error("Faltan credenciales en el archivo .env", stack_info=True)
        return
    
    msg = EmailMessage()
    msg['Subject'] = 'Tu Constancia de Participación'
    msg['From'] = EMAIL_SENDER
    msg['To'] = to_email
    msg.set_content(f"Hola {name},\n\nAdjuntamos tu constancia en PDF.\n\nSaludos.")

    try:
        with open(attachment_path, 'rb') as f:
            msg.add_attachment(f.read(), maintype='application', subtype='pdf', filename=attachment_path.name)

        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(EMAIL_SENDER, EMAIL_PASSWORD)
            server.send_message(msg)
        logging.info(f"Enviado a: {to_email}")
    except Exception as e:
        logging.error(f"Fallo envío a {to_email}: {e}", exc_info=True)


def process_asistentes(base_dir: Path, template_path: Path, output_dir: Path, font_path: Path):
    """Procesa el archivo asistentes.xlsx y envía correos."""
    excel_path = base_dir / "asistentes.xlsx"
    
    try:
        df = pd.read_excel(excel_path)
    except Exception as e:
        logging.error(f"Error crítico leyendo {excel_path}: {e}", exc_info=True)
        return

    for index, row in df.iterrows():
        nombre = str(row.get('Nombre Completo', '')).strip()
        correo = str(row.get('Correo electrónico', '')).strip()

        if not nombre:
            logging.warning(f"Fila {index} ignorada en asistentes: No tiene nombre.", stack_info=False)
            continue

        text_data = [(nombre, 305, 30)]
        
        path = generate_certificate(nombre, text_data, template_path, output_dir, font_path)
        if path:
            print(f"Constancia generada para {nombre}: {path}")
        #    if is_valid_email(correo):
        #        send_email(correo, nombre, path)
        #    else:
        #        logging.warning(f"Correo inválido para {nombre}: '{correo}'. No se envió el mensaje.", stack_info=False)


def process_ponentes(base_dir: Path, template_path: Path, output_dir: Path, font_path: Path):
    """Procesa el archivo ponentes.xlsx sin enviar correos."""
    excel_path = base_dir / "ponentes.xlsx"
    
    try:
        df = pd.read_excel(excel_path)
    except Exception as e:
        logging.error(f"Error crítico leyendo {excel_path}: {e}", exc_info=True)
        return

    for index, row in df.iterrows():
        nombre = str(row.get('nombre', '')).strip()
        ponencia = str(row.get('ponencia', '')).strip()

        if not nombre:
            logging.warning(f"Fila {index} ignorada en ponentes: No tiene nombre.", stack_info=False)
            continue
        text_data = [
            (nombre, 290, 30),
            (ponencia, 395, 20) 
        ]
        
        path = generate_certificate(nombre, text_data, template_path, output_dir, font_path)
        if path:
            print(f"Constancia de ponente generada para {nombre}: {path}")


def main():
    parser = argparse.ArgumentParser(description="Automatización de Constancias PDF")
    parser.add_argument(
        "modo", 
        choices=["asistentes", "ponentes"], 
        help="Define qué flujo ejecutar. Opciones: 'asistentes' o 'ponentes'."
    )
    args = parser.parse_args()

    base_dir = Path.cwd()
    template_path = base_dir / "plantilla.pdf"
    output_dir = base_dir / "constancias_generadas"
    font_path = Path("/System/Library/Fonts/Supplemental/GillSans.ttc")

    output_dir.mkdir(exist_ok=True)

    if not template_path.exists():
        logging.error(f"Error crítico: No se encontró la plantilla en: {template_path}", stack_info=True)
        return

    if args.modo == "asistentes":
        logging.info("Iniciando procesamiento de ASISTENTES...")
        process_asistentes(base_dir, template_path, output_dir, font_path)
    elif args.modo == "ponentes":
        logging.info("Iniciando procesamiento de PONENTES...")
        process_ponentes(base_dir, template_path, output_dir, font_path)

if __name__ == "__main__":
    main()