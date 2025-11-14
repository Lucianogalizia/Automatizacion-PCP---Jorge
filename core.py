# core.py

import os
import json
import time
import shutil
import unicodedata
from pathlib import Path
from datetime import datetime
from typing import Optional
import threading

import win32com.client
import pythoncom  # 👈 necesario para CoInitialize

from config import (
    BOT_LOG_FILE, LOG_DIR, STATE_DIR, PROCESSED_DIR,
    OUTPUT_DIR, OUTPUT_NAMING_MODE, OUTPUT_PREFIX,
    INPUT_PREFIXES, CON_TIEMPOS_PATTERN)

# ----------------------------
# Inicialización COM por hilo
# ----------------------------
_COM_STATE = threading.local()

def ensure_com_initialized():
    """Inicializa COM en el hilo actual si aún no se hizo."""
    if getattr(_COM_STATE, "inited", False):
        return
    pythoncom.CoInitialize()  # CoInitializeEx por default (STA)
    _COM_STATE.inited = True

# (Opcional) para emparejar, podríamos llamar a CoUninitialize en el fin del hilo.
# Pero como son hilos de vida-larga del proceso, no es necesario.

# ----------------------------
# Carpetas y logging
# ----------------------------
def asegurar_carpetas(*rutas: Path | str):
    for r in rutas + (LOG_DIR, STATE_DIR):
        Path(r).mkdir(parents=True, exist_ok=True)

def timestamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def log(msg: str, print_also: bool = True):
    linea = f"[{timestamp()}] {msg}"
    if print_also:
        print(linea, flush=True)
    try:
        BOT_LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
        with open(BOT_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(linea + "\n")
    except Exception:
        pass

# ----------------------------
# Texto / validación de asunto
# ----------------------------
def normalizar_texto(s: str) -> str:
    if not s:
        return ""
    s = s.lower()
    s = "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))
    return " ".join(s.split())

def asunto_es_valido(subject: str, variantes) -> bool:
    """
    Evalúa si el 'subject' contiene alguna de las variantes,
    tolerando prefijos de respuesta/reenvío y el 'de' opcional en 'hoja de datos'.
    'variantes' es una lista de regex (se aplican sobre texto normalizado).
    """
    import re

    s = normalizar_texto(subject or "")
    if not s:
        return False

    # Remover prefijos típicos RE:/RV:/FW:/FWD:/etc. (posibles múltiples)
    prefixes = ("re:", "rv:", "fw:", "fwd:", "aw:", "sv:", "enc:", "res:", "respuesta:")
    changed = True
    while changed:
        changed = False
        for pref in prefixes:
            if s.startswith(pref):
                s = s[len(pref):].strip()
                changed = True

    # Evaluar regex normalizadas
    for pat in variantes:
        try:
            if re.search(pat, s):
                return True
        except re.error:
            # Si alguna variante viniera en texto plano, fallback a 'in'
            if pat in s:
                return True
    return False

# ----------------------------
# JSON seguro (lectura/escritura atómica)
# ----------------------------
def load_json(path: Path | str, default):
    try:
        p = Path(path)
        if p.exists():
            with open(p, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return default

def save_json_atomic(path: Path | str, data):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)

# ----------------------------
# Archivos y paths
# ----------------------------
def unique_path(base_dir: Path | str, filename: str) -> Path:
    base = Path(base_dir)
    candidate = base / filename
    if not candidate.exists():
        return candidate
    name = candidate.stem
    ext = candidate.suffix
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    return base / f"{name}_{stamp}{ext}"

def archivo_mas_reciente_desde(carpeta: Path | str, t_inicio: float, extensiones=(".xlsx", ".xlsm", ".csv", ".pdf")) -> Optional[str]:
    carpeta = Path(carpeta)
    candidato = None
    mejor_mtime = t_inicio
    for path in carpeta.rglob("*"):
        if path.is_file() and path.suffix.lower() in extensiones:
            mtime = path.stat().st_mtime
            if mtime >= mejor_mtime:
                mejor_mtime = mtime
                candidato = str(path)
    return candidato


# ----------------------------
# Formateo de nombre de salida (para el adjunto)
# ----------------------------
import re

def _quitar_prefijo_conocido(stem: str) -> str:
    """
    Si el nombre comienza con un prefijo conocido (hoja_datos, data sheet, datasheet),
    lo quita y retorna el resto (limpiando separadores iniciales).
    """
    s_norm = normalizar_texto(stem)
    for pref in INPUT_PREFIXES:
        p_norm = normalizar_texto(pref)
        if s_norm.startswith(p_norm):
            # Cortar por longitud del prefijo en la versión original (conserva mayúsculas/acentos)
            resto = stem[len(pref):]
            return resto.lstrip(" _-")
    return stem

def formatear_nombre_salida(nombre_original_adj: str, modo: str = OUTPUT_NAMING_MODE) -> str:
    """
    Devuelve el nombre final del archivo a enviar según el 'modo'.
    - programa_intervencion: Programa_intervención_<resto>.xlsx
    (Este es el modo pedido por vos)
    """
    stem, _ = os.path.splitext(nombre_original_adj)

    # Único modo activo hoy (pediste que sea exactamente Programa_intervención_XXX.xlsx)
    resto = _quitar_prefijo_conocido(stem)
    base = OUTPUT_PREFIX if resto == "" else f"{OUTPUT_PREFIX}_{resto}"
    nuevo = f"{base}.xlsx"

    # Sanitizar (evitar caracteres inválidos en Windows)
    return "".join(c for c in nuevo if c not in '<>:"/\\|?*')

def _esperar_archivo_estable(path: Path, timeout: int = 30, estable_seg: int = 2) -> bool:
    """
    Espera a que el archivo exista, tenga tamaño > 0 y que su tamaño se mantenga
    estable por 'estable_seg' segundos, hasta 'timeout' total.
    """
    deadline = time.time() + timeout
    ultimo_tam = -1
    t_ultimo_cambio = time.time()
    while time.time() < deadline:
        if path.exists():
            tam = path.stat().st_size
            if tam > 0:
                if tam == ultimo_tam:
                    if time.time() - t_ultimo_cambio >= estable_seg:
                        return True
                else:
                    ultimo_tam = tam
                    t_ultimo_cambio = time.time()
        time.sleep(0.5)
    return False

def _buscar_ultimo_con_tiempos(outputs_dir: Path, patron: str = CON_TIEMPOS_PATTERN, timeout: int = 30) -> Optional[Path]:
    """
    Devuelve el Path del archivo más reciente que cumpla 'patron' dentro de outputs_dir.
    Espera hasta 'timeout' si aún no aparece o si se está escribiendo.
    Además, tolera ambas variantes: '*con_tiempos.xlsx' y '*con_tiempo.xlsx'.
    """
    outputs_dir = Path(outputs_dir)
    patrones = [patron]
    if patron == "*con_tiempos.xlsx":
        patrones.append("*con_tiempo.xlsx")  # tolerancia singular/plural

    deadline = time.time() + timeout
    while time.time() < deadline:
        candidatos = []
        for pat in patrones:
            candidatos.extend([p for p in outputs_dir.glob(pat) if p.is_file()])
        if candidatos:
            ultimo = max(candidatos, key=lambda p: p.stat().st_mtime)
            restante = max(1, int(deadline - time.time()))
            if _esperar_archivo_estable(ultimo, timeout=restante):
                return ultimo
        time.sleep(1)
    return None

def _inferir_nombre_entrada_desde_asunto(subject: str) -> str:
    """
    Fallback si no tenemos el nombre real del adjunto original.
    Intenta extraer el token principal del Asunto.
    Ej: 'RV: Data Sheet PP.x-6' -> 'hoja_datos_PP.x-6.xlsx'
    """
    s = normalizar_texto(subject)
    # Remover prefijos típicos de respuesta/forward
    for pref in ("rv:", "re:", "fw:", "fwd:"):
        if s.startswith(pref):
            s = s[len(pref):].strip()
            break

    token = subject.strip()
    try:
        idx = s.find("data sheet")
        if idx != -1:
            # tomar lo que sigue a 'data sheet' en el asunto original (conserva mayúsculas)
            original = subject
            # Buscar índice aproximado también en el original para conservar formato
            idx_orig = normalizar_texto(original).find("data sheet")
            if idx_orig != -1:
                token = original[idx_orig + len("data sheet"):].strip()
            else:
                token = original
    except Exception:
        pass

    # Estandarizar a guiones bajos para evitar espacios raros
    token = token.replace(" ", "_")

    # Prefijar 'hoja_datos_' si no viene con ese prefijo (para mapear a Programa_intervención_)
    if not normalizar_texto(token).startswith("hoja_datos"):
        token = f"hoja_datos_{token}"

    return f"{token}.xlsx"

def _limpiar_job_id_del_html(html: str) -> str:
    """
    Elimina del HTML cualquier renglón o fragmento que contenga 'Job ID:'.
    Funciona con texto plano o dentro de tags <p>, <div>, etc.
    """
    if not html:
        return html

    # Quitar 'Job ID: ...' hasta fin de línea o cierre de tag
    patrones = [
        r"(?is)<[^>]*>\s*Job\s*ID:\s*[^<\r\n]+(?:</[^>]+>)?",  # dentro de algún tag
        r"(?is)Job\s*ID:\s*[A-Za-z0-9\-\._]+",                # texto suelto
    ]
    limpio = html
    for pat in patrones:
        limpio = re.sub(pat, "", limpio)

    # Colapsar espacios múltiples
    limpio = re.sub(r"\n{2,}", "\n", limpio)
    limpio = re.sub(r">\s+<", "><", limpio)
    return limpio.strip()

def _sanitizar_nombre_archivo(nombre: str) -> str:
    """Quita caracteres inválidos para nombres de archivo en Windows."""
    return "".join(c for c in nombre if c not in '<>:"/\\|?*')

def _extraer_pozo_de_texto(texto: str) -> str:
    """
    Extrae el 'pozo' de un asunto o nombre de archivo, tomando lo que viene DESPUÉS de:
      - 'hoja_datos', 'hoja de datos', 'data sheet' o 'datasheet'
    Limpia:
      - Tags tipo [OK], [ERROR]
      - Prefijos 'Programa generado -' / 'Programa intervención -'
      - Extensión del archivo
      - Timestamps tipo _YYYYMMDD_HHMMSS_XXXXXX
      - Paréntesis envolventes
      - Reemplaza underscores por espacios y colapsa espacios
    Usa la ÚLTIMA ocurrencia de las claves.
    """
    if not texto:
        return "SIN_POZO"

    t = str(texto)

    # Quitar tags y prefijos de comunicados
    t = re.sub(r"\[[^\]]+\]\s*", "", t)
    t = re.sub(r"(?i)\bprograma\s+generado\s*-\s*", "", t)
    t = re.sub(r"(?i)\bprograma\s+intervenci[oó]n\s*-\s*", "", t)

    # Si viene con extensión, quitarla
    base, ext = os.path.splitext(t)
    t = base if ext else t

    # Reemplazar underscores por espacios para mejor lectura
    t = t.replace("_", " ")

    # Buscar la ÚLTIMA ocurrencia de una clave y tomar lo que sigue
    rem = None
    patrones = [
        r"(?i)hoja\s*datos\s*(.*)$",
        r"(?i)data\s*sheet\s*(.*)$",
        r"(?i)datasheet\s*(.*)$",
    ]
    for pat in patrones:
        matches = list(re.finditer(pat, t))
        if matches:
            rem = matches[-1].group(1).strip()
            break
    if rem is None:
        # Si no hay clave, usamos todo el string
        rem = t.strip()

    # Quitar timestamps / colas numéricas comunes
    rem = re.sub(r"[_\s-]*\d{8}[_-]\d{6}(?:[_-]\d{6})?$", "", rem)  # _YYYYMMDD_HHMMSS[_XXXXXX]
    rem = re.sub(r"[_\s-]*\d{6,}$", "", rem)

    # Quitar paréntesis envolventes
    rem = rem.strip()
    if rem.startswith("(") and rem.endswith(")"):
        rem = rem[1:-1].strip()

    # Colapsar espacios
    rem = re.sub(r"\s+", " ", rem).strip()

    return rem or "SIN_POZO"

# ----------------------------
# Outlook / Email
# ----------------------------
def outlook_namespace():
    try:
        ensure_com_initialized()
        log("[DEBUG][Outlook] COM inicializado en este hilo")

        # EnsureDispatch genera proxy con tipado (más robusto que Dispatch a veces)
        try:
            outlook = win32com.client.gencache.EnsureDispatch("Outlook.Application")
            log("[DEBUG][Outlook] EnsureDispatch('Outlook.Application') OK")
        except Exception as e:
            log(f"[DEBUG][Outlook] EnsureDispatch falló: {e}. Intento Dispatch simple...")
            outlook = win32com.client.Dispatch("Outlook.Application")
            log("[DEBUG][Outlook] Dispatch simple OK")

        ns = outlook.GetNamespace("MAPI")
        log("[DEBUG][Outlook] GetNamespace('MAPI') OK")

        # Intento logon silencioso al perfil por defecto
        try:
            ns.Logon("", "", False, False)
            log("[DEBUG][Outlook] ns.Logon() intentado (perfil por defecto)")
        except Exception as e:
            log(f"[DEBUG][Outlook] ns.Logon() omitido/falló (posible perfil ya abierto): {e}")

        return ns

    except Exception as e:
        log(f"Error al obtener el namespace de Outlook: {e}")
        return None

def obtener_email_smtp(mail_item) -> str:
    try:
        if getattr(mail_item, "SenderEmailType", "") == "SMTP":
            return (mail_item.SenderEmailAddress or "").lower()
        pa = mail_item.PropertyAccessor
        PR_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
        smtp = pa.GetProperty(PR_SMTP)
        if smtp:
            return smtp.lower()
    except Exception:
        pass
    try:
        ex_user = mail_item.Sender.GetExchangeUser()
        if ex_user:
            return (ex_user.PrimarySmtpAddress or "").lower()
    except Exception:
        pass
    return (getattr(mail_item, "SenderEmailAddress", "") or "").lower()



# ----------------------------
# Helpers de procesado
# ----------------------------

def mover_job(path_job: Path | str, subcarpeta: str):
    """
    Mueve el archivo del 'job' (por ejemplo, el adjunto original recibido) a
    PROCESSED_DIR/<subcarpeta>.
    """
    destino = Path(PROCESSED_DIR) / subcarpeta
    destino.mkdir(parents=True, exist_ok=True)
    dst = destino / Path(path_job).name
    shutil.move(str(path_job), str(dst))
    log(f"📦 Job movido: {Path(path_job).name} -> {dst}", print_also=True)


def mover_archivos_asociados(attachment: Optional[str], resultado: Optional[str], subcarpeta: str):
    """
    Mueve el archivo adjunto original (attachment) y el archivo de resultado (resultado)
    a la subcarpeta indicada dentro de PROCESSED_DIR.
    - attachment: ruta al archivo recibido por correo (puede ser None)
    - resultado: ruta al archivo generado/renombrado que enviaste (puede ser None)
    - subcarpeta: p.ej. 'ok' o 'error'
    """
    destino = Path(PROCESSED_DIR) / subcarpeta
    destino.mkdir(parents=True, exist_ok=True)

    for p in (attachment, resultado):
        if not p:
            continue
        try:
            src = Path(p)
            if not src.exists():
                log(f"ℹ️ mover_archivos_asociados: no existe {src}", print_also=True)
                continue
            dst = destino / src.name
            shutil.move(str(src), str(dst))
            log(f"📦 Movido: {src.name} -> {dst}", print_also=True)
        except Exception as e:
            log(f"⚠️ No pude mover {p} -> {destino}: {e}", print_also=True)


# === Reemplazar esta función en core.py ===

def enviar_correo(destinatario: str,
                  asunto: str,
                  cuerpo_html: str,
                  path_adjunto: Optional[str] = None,
                  nombre_adj_entrada: Optional[str] = None) -> None:
    """
    Envía correo por Outlook.
    - Toma el 'pozo' desde el nombre del adjunto original (nombre_adj_entrada) o cae al asunto.
    - Si 'path_adjunto' es un '*con_tiempos.xlsx' válido, lo usa; si no, busca el último en OUTPUT_DIR.
    - Copia/renombra el adjunto real a: 'Programa_intervención_hoja_datos (POZO).xlsx'.
    - Limpia 'Job ID:' del cuerpo antes de enviar.
    """
    ensure_com_initialized()
    outputs_dir = Path(OUTPUT_DIR)

    # 0) Extraer el POZO (siempre disponible, aún si no hay adjunto)
    pozo_lbl = _extraer_pozo_de_texto(nombre_adj_entrada or asunto)

    # 1) Resolver el adjunto real generado por el pipeline
    adjunto_real: Optional[Path] = None
    if path_adjunto:
        p = Path(path_adjunto)
        if p.exists() and p.is_file():
            if p.name.lower().endswith("con_tiempos.xlsx"):
                adjunto_real = p
            else:
                log(f"⚠️ El adjunto provisto no termina en 'con_tiempos.xlsx': {p.name}. Intento buscar el correcto en {outputs_dir}", print_also=True)
        else:
            log(f"⚠️ El path_adjunto provisto no existe: {path_adjunto}. Intento buscar el correcto en {outputs_dir}", print_also=True)

    if adjunto_real is None:
        adjunto_real = _buscar_ultimo_con_tiempos(outputs_dir, CON_TIEMPOS_PATTERN, timeout=30)

    # 2) Construir el adjunto final con el nombre exacto pedido
    if adjunto_real:
        nombre_final = f"Programa_intervención_hoja_datos ({pozo_lbl}).xlsx"
        nombre_final = _sanitizar_nombre_archivo(nombre_final)

        adjunto_para_enviar = unique_path(outputs_dir, nombre_final)
        try:
            shutil.copy2(str(adjunto_real), str(adjunto_para_enviar))
            log(f"📎 Adjunto seleccionado y renombrado: {adjunto_para_enviar.name}", print_also=True)
        except Exception as e:
            log(f"⚠️ No pude copiar/renombrar el adjunto. Envío el real: {adjunto_real.name}. Error: {e}", print_also=True)
            adjunto_para_enviar = adjunto_real
    else:
        adjunto_para_enviar = None
        log(f"❌ No se encontró '{CON_TIEMPOS_PATTERN}' en {outputs_dir}. El correo se enviará sin adjunto.", print_also=True)

    # 3) Limpiar el cuerpo del correo para quitar 'Job ID: ...'
    cuerpo_html_limpio = _limpiar_job_id_del_html(cuerpo_html)

    # 4) Envío por Outlook
    ol = win32com.client.Dispatch("Outlook.Application")
    mail = ol.CreateItem(0)
    mail.To = destinatario

    # Asunto exacto deseado:
    mail.Subject = f"Programa generado - hoja_datos ({pozo_lbl})"

    mail.HTMLBody = cuerpo_html_limpio

    if adjunto_para_enviar and Path(adjunto_para_enviar).exists():
        mail.Attachments.Add(Source=str(adjunto_para_enviar))
    else:
        log("ℹ️ Envío sin adjunto.", print_also=True)

    mail.Send()
    log("✉️ Correo enviado", print_also=True)