"""Run the web server and the single-process background task queue."""
import os
import signal
import subprocess
import sys
import time


worker = subprocess.Popen([sys.executable, "manage.py", "run_task_worker", "--once"])
gunicorn = subprocess.Popen([
    "gunicorn", "backend.wsgi:application",
    "--bind", "0.0.0.0:" + os.environ.get("PORT", "8000"),
    "--workers", "1",
    "--timeout", "360",
    "--max-requests", os.environ.get("GUNICORN_MAX_REQUESTS", "1"),
    "--max-requests-jitter", "0",
])


def shutdown(*_):
    for process in (gunicorn, worker):
        if process.poll() is None:
            process.terminate()


signal.signal(signal.SIGTERM, shutdown)
signal.signal(signal.SIGINT, shutdown)
while gunicorn.poll() is None:
    if worker.poll() is not None:
        worker = subprocess.Popen([sys.executable, "manage.py", "run_task_worker", "--once"])
    time.sleep(0.25)
shutdown()
worker.wait(timeout=15)
sys.exit(gunicorn.returncode or 0)
