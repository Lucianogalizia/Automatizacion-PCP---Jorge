# BOT: lanza listener + worker en paralelo

import threading
import time
import traceback
import logging

from listener import run_listener
from worker import run_orchestrator

# --- Configuración básica de logging ---
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(threadName)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)

def _thread_wrapper(target, name: str, delay_restart: float = 5.0):
    """
    Envuelve una función 'target' para que:
    - Loggee inicio/fin.
    - Capture excepciones.
    - Reintente tras un backoff si la función cae.
    """
    while True:
        try:
            logging.info(f"➡️ Iniciando {name} ...")
            target()  # Ejecuta la función (bloqueante)
            logging.warning(f"⚠️ {name} finalizó sin excepción. Se reiniciará en {delay_restart}s.")
        except Exception as e:
            logging.error(f"💥 {name} lanzó excepción: {e}\n{traceback.format_exc()}")
            logging.info(f"🔁 Reiniciando {name} en {delay_restart}s ...")
        time.sleep(delay_restart)

if __name__ == "__main__":
    # Hilo 1: Listener de correo / carpeta (según tu implementación)
    t1 = threading.Thread(
        target=_thread_wrapper, 
        args=(run_listener, "run_listener"),
        name="ListenerThread",
        daemon=True
    )

    # Hilo 2: Orquestador de procesamiento (sin argumentos)
    t2 = threading.Thread(
        target=_thread_wrapper,
        args=(run_orchestrator, "run_orchestrator"),
        name="OrchestratorThread",
        daemon=True
    )

    t1.start()
    t2.start()

    # Mantener el proceso vivo (join sobre hilos daemon para no salir)
    try:
        t1.join()
        t2.join()
    except KeyboardInterrupt:
        logging.info("🛑 Interrumpido por el usuario. Saliendo...")
