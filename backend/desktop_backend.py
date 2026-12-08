"""Local Django server entry point used by the Electron desktop app."""
from __future__ import annotations

import os
import threading


def main() -> None:
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "backend.settings")
    os.environ.setdefault("MLCIS_DESKTOP_MODE", "1")
    os.environ.setdefault("DEBUG", "False")
    os.environ.setdefault("ALLOWED_HOSTS", "127.0.0.1,localhost")

    import django

    django.setup()

    from django.core.management import call_command
    from django.core.wsgi import get_wsgi_application
    from waitress import serve

    worker = threading.Thread(
        target=call_command,
        args=("run_task_worker",),
        name="mlcis-task-worker",
        daemon=True,
    )
    worker.start()
    serve(
        get_wsgi_application(),
        host="127.0.0.1",
        port=int(os.environ.get("PORT", "8765")),
        threads=4,
    )


if __name__ == "__main__":
    main()
