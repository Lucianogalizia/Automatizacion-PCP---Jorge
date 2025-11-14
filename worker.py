from pathlib import Path
import json
import time
import traceback
import papermill as pm
from config import QUEUE_DIR, OUTPUT_DIR, PROCESSED_DIR, NOTEBOOK_PATH, STATE_DIR
from core import (
    log, asegurar_carpetas, mover_archivos_asociados,
    archivo_mas_reciente_desde, enviar_correo
)

LOCK_FILE = Path(STATE_DIR) / "processing.lock"

def _create_lock(job_id: str):
    try:
        LOCK_FILE.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "job_id": job_id,
            "started_at": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        log(f"🔒 Lock creado: {LOCK_FILE}")
    except Exception as e:
        log(f"⚠️ No se pudo crear lock: {e}")

def _release_lock():
    try:
        LOCK_FILE.unlink(missing_ok=True)
        log("🔓 Lock liberado")
    except Exception as e:
        log(f"⚠️ No se pudo liberar lock: {e}")

def ejecutar_notebook(path_excel: str) -> str:
    path_excel = str(Path(path_excel).resolve())
    nb_in = str(Path(NOTEBOOK_PATH).resolve())
    stem = Path(path_excel).stem
    ts = time.strftime("%Y%m%d_%H%M%S")
    nb_out = Path(OUTPUT_DIR) / f"{stem}__executed_{ts}.ipynb"
    log(f"▶️ Ejecutando notebook: {nb_in}")
    log(f" - excel_input_path = {path_excel}")
    log(f" - OUTPUT_DIR = {Path(OUTPUT_DIR).resolve()}")
    pm.execute_notebook(
        input_path=nb_in,
        output_path=str(nb_out),
        parameters={
            "excel_input_path": path_excel,
            "OUTPUT_DIR": str(Path(OUTPUT_DIR).resolve())
        },
        kernel_name="python3",
        log_output=True
    )
    return str(nb_out)

def _cargar_job(path_json: Path) -> dict:
    with open(path_json, "r", encoding="utf-8") as f:
        return json.load(f)

def _borrar_job(path_json: Path):
    try:
        Path(path_json).unlink(missing_ok=True)
    except Exception as e:
        log(f"⚠️ No pude borrar job {path_json}: {e}")

def _orden_fifo(path: Path) -> tuple:
    st = path.stat()
    return (st.st_mtime, path.name)

def run_orchestrator() -> None:
    log("🟢 Orchestrator activo. Consumiendo cola...")
    asegurar_carpetas(QUEUE_DIR, OUTPUT_DIR, PROCESSED_DIR)

    while True:
        try:
            jobs = sorted(Path(QUEUE_DIR).glob("*.json"), key=_orden_fifo)
            if not jobs:
                log("⏳ No hay jobs en cola. Reviso en 10s...")
                time.sleep(10)
                continue

            for job_path in jobs:
                inicio = time.time()
                try:
                    job = _cargar_job(job_path)
                    job_id = job.get("job_id", "sin_id")
                    sender = job.get("sender", "")
                    subject = job.get("subject", "")
                    adj_path = job.get("attachment_path", "")
                    log(f"📥 Procesando job {job_id}\n {Path(adj_path).name}\n de: {sender}")

                    _create_lock(job_id)

                    from validator import validar_excel_contra_reglas

                    resultado_validacion = validar_excel_contra_reglas(
                        path_excel=adj_path,
                        sender=sender,
                        subject=subject,
                        nombre_archivo=Path(adj_path).name
                    )

                    if not resultado_validacion["valido"]:
                        log("❌ Validación fallida. Se enviará correo con errores al remitente.", print_also=True)
                        cuerpo_err = f"""
                        <html>
                          <body style="font-family: Arial, sans-serif; font-size: 14px;">
                            <p>Hola,</p>
                            <p>Ocurrieron errores al validar la hoja de datos enviada con asunto:<br>
                            <strong>{subject}</strong></p>
                            <p><b>Errores detectados:</b></p>
                            <ul>
                              {''.join(f'<li>{err}</li>' for err in resultado_validacion['errores'])}
                            </ul>
                            <p>Por favor, corregí los errores y reenviá el archivo.</p>
                            <p>Saludos,<br>Bot de Automatización</p>
                          </body>
                        </html>
                        """
                        enviar_correo(
                            destinatario=sender,
                            asunto=f"[ERROR VALIDACIÓN] Errores en Data Sheet - {Path(adj_path).name}",
                            cuerpo_html=cuerpo_err,
                            path_adjunto=adj_path
                        )
                        mover_archivos_asociados(attachment=adj_path, resultado=None, subcarpeta="error")
                        _borrar_job(job_path)
                        _release_lock()
                        continue

                    nb_out = ejecutar_notebook(adj_path)

                    exts = (".xlsx", ".xlsm", ".pdf", ".docx", ".ipynb")
                    result_file = (
                        archivo_mas_reciente_desde(OUTPUT_DIR, inicio, exts) or
                        archivo_mas_reciente_desde(Path(NOTEBOOK_PATH).parent, inicio, exts)
                    )

                    nombre_adj_entrada = Path(adj_path).name
                    log(f"nombre_adj_entrada -> {nombre_adj_entrada}", print_also=True)

                    cuerpo_ok = f"""
                    <html>
                      <body style="font-family: Arial, sans-serif; font-size: 14px;">
                        <p>Hola,</p>
                        <p>Se procesó correctamente la hoja de datos enviada con asunto:<br>
                        <strong>{subject}</strong></p>
                        <p>Adjunto el programa de intervención generado automáticamente.</p>
                        <p>Saludos,<br>Bot de Automatización</p>
                      </body>
                    </html>
                    """

                    adjunto_envio = result_file or nb_out

                    if sender:
                        try:
                            enviar_correo(
                                destinatario=sender,
                                asunto=subject,
                                cuerpo_html=cuerpo_ok,
                                path_adjunto=None,
                                nombre_adj_entrada=nombre_adj_entrada
                            )
                            log(f"📧 Correo de éxito enviado a {sender}")
                        except Exception as e:
                            log(f"⚠️ No se pudo enviar correo a {sender}: {e}")

                    mover_archivos_asociados(attachment=adj_path, resultado=adjunto_envio, subcarpeta="success")
                    _borrar_job(job_path)

                except Exception as e:
                    err = f"{type(e).__name__}: {e}"
                    log(f"💥 Error procesando {job_path.name}: {err}\n{traceback.format_exc()}")
                    asunto_err = f"[ERROR] No se pudo procesar - {Path(adj_path).name if 'adj_path' in locals() else job_path.name}"
                    cuerpo_err = f"""
                    <html>
                      <body style="font-family: Arial, sans-serif; font-size: 14px;">
                        <p>Hola,</p>
                        <p>Ocurrió un error al procesar la hoja de datos enviada con asunto:<br>
                        <strong>{job.get('subject','')}</strong></p>
                        <p><b>Error:</b></p>
                        <pre>{err}</pre>
                        <p>Job ID: <code>{job.get('job_id','sin_id')}</code></p>
                        <p>Saludos,<br>Bot de Automatización</p>
                      </body>
                    </html>
                    """
                    try:
                        enviar_correo(
                            destinatario=job.get("sender",""),
                            asunto=asunto_err,
                            cuerpo_html=cuerpo_err,
                            path_adjunto=job.get("attachment_path")
                        )
                    except Exception as e2:
                        log(f"⚠️ No se pudo enviar correo de error: {e2}")
                    try:
                        mover_archivos_asociados(attachment=job.get("attachment_path"), resultado=None, subcarpeta="error")
                    except Exception as e3:
                        log(f"⚠️ No se pudo mover a processed/error: {e3}")
                    _borrar_job(job_path)
                finally:
                    _release_lock()

        except Exception as loop_e:
            log(f"💥 Error en loop del orquestador: {loop_e}\n{traceback.format_exc()}")
            time.sleep(5)