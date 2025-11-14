# CONFIGURACIÓN CENTRAL

import os
from pathlib import Path

# === Remitentes permitidos ===
# === Remitentes permitidos ===
REMITENTES_VALIDOS = {
    "jorge.quintero@ypf.com",
    "leonardo.cermeno@ypf.com",   
    "jose.luciani@ypf.com"     
}

# === Variantes de asunto válidas (normalizadas) ===

VARIANTES_ASUNTO = [r"\bhoja\s+(de\s+)?datos\b", r"\bdata\s*sheet\b", r"\bdatasheet\b",]

# === Rutas base ===
BASE_DIR = Path(r"C:\Users\ry35055\OneDrive - YPF\Procesamiento_Automatizado_Data_Sheet")
DATA_DIR = BASE_DIR / "data"
LOG_DIR = BASE_DIR / "logs"
STATE_DIR = BASE_DIR / "state"

# === Subcarpetas de flujo ===
# Nota: Dejo igual que tu versión. (Sugerencia futura: separar inbox de outputs)
INBOX_ATTACHMENTS_DIR = DATA_DIR / "outputs"
QUEUE_DIR             = DATA_DIR / "queue"
OUTPUT_DIR            = DATA_DIR / "outputs"
PROCESSED_DIR         = DATA_DIR / "processed"

# === Rutas de estado ===
PROCESSED_IDS_JSON = STATE_DIR / "processed_ids.json"
BOT_LOG_FILE       = LOG_DIR / "bot_correo.log"

# === Notebook y reglas ===
NOTEBOOK_PATH = BASE_DIR / "PCP PROGRAMAS + Correcciones_con ancla y sin ancla_SIN WIDGETS_AUTOMATIZADA_vCuasiFinal.ipynb"
ARCHIVO_JSON_REGLAS = BASE_DIR / "reglas_validacion_reparado.json"

# === Intervalos ===
LISTENER_INTERVALO_SEG     = 60  # escucha de correos (s)
ORCHESTRATOR_INTERVALO_SEG = 30  # orquestador (s)

# === Outlook (opcional) ===
MOVER_CORREO_A_CARPETA = False
NOMBRE_CARPETA_PROCESADOS = "Procesados - Bot"

# === Nombres de salida (para el adjunto enviado) ===
# Modo fijo pedido por Jorge: Programa_intervención_<resto>.xlsx
OUTPUT_NAMING_MODE = "programa_intervencion"  # no agrega "_con_tiempos"
OUTPUT_PREFIX = "Programa_intervención"
# Prefijos posibles del nombre de entrada a recortar (si vienen así)
INPUT_PREFIXES = ["hoja_datos", "hoja de datos", "data sheet", "datasheet"]

# Patrón para ubicar el archivo generado por el pipeline
CON_TIEMPOS_PATTERN = "*con_tiempos.xlsx"