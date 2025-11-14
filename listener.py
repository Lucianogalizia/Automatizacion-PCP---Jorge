# listener.py — procesar de a UN correo por vez, pausando mientras hay trabajo

import re
import time
import json
from pathlib import Path

from config import (
    REMITENTES_VALIDOS, VARIANTES_ASUNTO,
    INBOX_ATTACHMENTS_DIR, QUEUE_DIR,
    LISTENER_INTERVALO_SEG, PROCESSED_IDS_JSON,
    MOVER_CORREO_A_CARPETA, NOMBRE_CARPETA_PROCESADOS,
    STATE_DIR,
    DEDUPLICAR_POR_ENTRYID,  # <-- nuevo
)
from core import (
    asegurar_carpetas, log, normalizar_texto, asunto_es_valido,
    obtener_email_smtp, load_json, save_json_atomic, unique_path, outlook_namespace
)

# --- DEBUG lento (para leer cómodo) ---
DEBUG_SLEEP_SEC = 0.4  # ajustá la pausa (0.3–1.0 s)
def debug_log(msg: str):
    log(msg, print_also=True)
    time.sleep(DEBUG_SLEEP_SEC)

# --- Lock compartido con worker ---
LOCK_FILE = Path(STATE_DIR) / "processing.lock"

def _hay_trabajo_en_curso() -> bool:
    """Devuelve True si hay jobs en cola o si el worker está procesando (lock presente)."""
    hay_jobs = any(Path(QUEUE_DIR).glob("*.json"))
    hay_lock = LOCK_FILE.exists()
    return hay_jobs or hay_lock

def encolar_job(entry_id: str, sender: str, subject: str, attachment_path: str):
    """Escribe un job .json en la cola para que el worker lo procese."""
    job = {
        "job_id": entry_id,
        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "sender": sender,
        "subject": subject,
        "attachment_path": attachment_path,
        "attachment_original_name": Path(attachment_path).name
    }
    out_path = Path(QUEUE_DIR) / f"{entry_id}.json"
    tmp_path = out_path.with_suffix(".json.tmp")
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(job, f, ensure_ascii=False, indent=2)
    tmp_path.replace(out_path)
    log(f"🧾 Job encolado: {out_path}")

def run_listener():
    asegurar_carpetas(INBOX_ATTACHMENTS_DIR, QUEUE_DIR)
    # Carga condicional de IDs procesados (según el toggle)
    if DEDUPLICAR_POR_ENTRYID:
        procesados = set(load_json(PROCESSED_IDS_JSON, default=[]))
    else:
        procesados = set()

    # Logs iniciales (siempre, no dentro del else)
    log(f"🟢 Listener activo. Revisión cada {LISTENER_INTERVALO_SEG}s.")
    log("🕒 Esperando hoja de datos para ejecución de programas...")

    # Obtener namespace Outlook con reintentos
    ns = None
    while ns is None:
        ns = outlook_namespace()
        if ns is None:
            log("❌ No se pudo obtener MAPI. ¿Outlook Desktop con perfil abierto? Reintento en 10s...")
            time.sleep(10)

    inbox = ns.GetDefaultFolder(6)  # 6 = Inbox

    while True:
        try:
            # --- No escanear si hay trabajo en curso (cola o lock del worker) ---
            if _hay_trabajo_en_curso():
                log("⏸️ Procesamiento en curso. Vuelvo a revisar en unos segundos...")
                time.sleep(LISTENER_INTERVALO_SEG)
                continue

            items = inbox.Items
            items.Sort("[ReceivedTime]", True)
            item = items.GetFirst()
            encolo_algo = False

            while item:
                try:
                    entry_id = str(getattr(item, "EntryID", "") or "")
                    if not entry_id:
                        time.sleep(0.15)
                        item = items.GetNext()
                        continue
                    
                    # Si el toggle de dedupe está activo, evitamos reprocesar el mismo EntryID
                    if DEDUPLICAR_POR_ENTRYID and entry_id in procesados:
                        time.sleep(0.15)
                        item = items.GetNext()
                        continue

                    subject = getattr(item, "Subject", "") or ""
                    sender = obtener_email_smtp(item)

                    # DEBUG de cada mail visto
                    debug_log(f"[DEBUG] Visto mail: sender={sender} | subject='{subject}'")

                    # 1) Filtro por remitente
                    if sender not in REMITENTES_VALIDOS:
                        debug_log(f"[DEBUG] descartado: remitente no permitido -> {sender}")
                        item = items.GetNext()
                        continue
                    # 2) Filtro por asunto, con fallback por nombre de adjunto
                    asunto_ok = asunto_es_valido(subject, VARIANTES_ASUNTO)
                    if not asunto_ok:
                        adj_name_match = False
                        if item.Attachments.Count > 0:
                            for i in range(1, item.Attachments.Count + 1):
                                att = item.Attachments.Item(i)
                                # Reutilizamos la misma lógica regex para el nombre del archivo
                                if asunto_es_valido(att.FileName or "", VARIANTES_ASUNTO):
                                    adj_name_match = True
                                    break
                        if not adj_name_match:
                            debug_log(f"[DEBUG] descartado: ni asunto ni adjuntos contienen variantes -> '{subject}'")
                            item = items.GetNext()
                            continue
                    # 3) Buscar primer adjunto Excel (extensiones ampliadas)
                    adj = None
                    if item.Attachments.Count > 0:
                        for i in range(1, item.Attachments.Count + 1):
                            att = item.Attachments.Item(i)
                            fname = (att.FileName or "").lower()
                            if fname.endswith((".xlsm", ".xlsx", ".xlsb", ".xls")):
                                adj = att
                                break

                    if not adj:
                        debug_log(f"[DEBUG] descartado: válido pero sin Excel adjunto -> '{subject}' de {sender}")
                        item = items.GetNext()
                        continue

                    # 4) Guardar adjunto con NOMBRE ORIGINAL
                    original_name = adj.FileName or "hoja_de_datos.xlsx"
                    path_adj = unique_path(INBOX_ATTACHMENTS_DIR, original_name)
                    adj.SaveAsFile(str(path_adj))

                    # 5) Encolar job
                    encolar_job(entry_id, sender, subject, str(path_adj))
                    # 6) Persistir como procesado sólo si está activada la dedupe
                    if DEDUPLICAR_POR_ENTRYID:
                        procesados.add(entry_id)
                        save_json_atomic(PROCESSED_IDS_JSON, list(procesados))
                    # 7) (opcional) mover correo
                    if MOVER_CORREO_A_CARPETA:
                        try:
                            dest = inbox.Folders(NOMBRE_CARPETA_PROCESADOS)
                        except Exception:
                            dest = inbox.Folders.Add(NOMBRE_CARPETA_PROCESADOS)
                        item.Move(dest)

                    encolo_algo = True
                    debug_log("✅ Se encoló 1 job. Pauso el escaneo hasta que termine el procesamiento.")
                    break  # 🔴 rompo aquí: no sigo leyendo más correos en este ciclo

                except Exception as e:
                    log(f"💥 Error en item: {e}")
                    # si algo raro pasa con este item, seguir con el siguiente
                    item = items.GetNext()

            if not encolo_algo:
                log("⏳ No encontré correos válidos. Reviso más tarde...")

        except Exception as e:
            log(f"💥 Error en listener: {e}")

        time.sleep(LISTENER_INTERVALO_SEG)

if __name__ == "__main__":
    run_listener()