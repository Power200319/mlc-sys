"""Smoke-check the frozen desktop backend API before packaging or release."""
from __future__ import annotations

import json
import os
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from urllib.request import urlopen


def request_json(url: str) -> dict:
    with urlopen(url, timeout=3) as response:
        return json.loads(response.read().decode("utf-8"))


def main() -> int:
    if len(sys.argv) != 2:
        raise SystemExit("Usage: smoke_desktop_backend.py <frozen-backend-executable>")

    executable = Path(sys.argv[1]).resolve()
    if not executable.is_file():
        raise SystemExit(f"Frozen backend executable was not found: {executable}")

    with socket.socket() as probe:
        probe.bind(("127.0.0.1", 0))
        port = probe.getsockname()[1]

    with tempfile.TemporaryDirectory(prefix="mlcis-desktop-smoke-") as temp_dir:
        temp_path = Path(temp_dir)
        environment = os.environ.copy()
        environment.update({
            "PORT": str(port),
            "DEBUG": "False",
            "MLCIS_DESKTOP_MODE": "1",
            "MLCIS_DESKTOP_DATA_DIR": str(temp_path / "data"),
            "ALLOWED_HOSTS": "127.0.0.1,localhost",
            "DATABASE_URL": "",
            "SECRET_KEY": "mlcis-desktop-smoke-check",
        })
        log_path = temp_path / "backend.log"
        with log_path.open("w", encoding="utf-8") as log_file:
            process = subprocess.Popen(
                [str(executable)], cwd=executable.parent, env=environment,
                stdout=log_file, stderr=subprocess.STDOUT,
            )
            try:
                base_url = f"http://127.0.0.1:{port}"
                deadline = time.monotonic() + 60
                while time.monotonic() < deadline:
                    if process.poll() is not None:
                        break
                    try:
                        if request_json(f"{base_url}/api/health/").get("status") == "ok":
                            break
                    except OSError:
                        time.sleep(0.5)
                else:
                    raise RuntimeError("Backend did not become healthy within 60 seconds.")

                if process.poll() is not None:
                    raise RuntimeError(f"Backend exited with code {process.returncode}.")

                grades = request_json(f"{base_url}/api/grades/").get("grades", [])
                if [item.get("value") for item in grades] != list(range(1, 10)):
                    raise RuntimeError(f"Expected Grades 1–9; received {grades!r}.")

                options = request_json(f"{base_url}/api/report-options/?grade=6")
                if not options.get("branches"):
                    raise RuntimeError("No report-card branches were returned for Grade 6.")

                print("Backend smoke check passed: health, Grades 1–9, Grade 6 report options.")
                return 0
            except Exception as error:
                log_file.flush()
                details = log_path.read_text(encoding="utf-8", errors="replace")
                raise RuntimeError(f"{error}\nBackend log:\n{details}") from error
            finally:
                if process.poll() is None:
                    process.terminate()
                    try:
                        process.wait(timeout=10)
                    except subprocess.TimeoutExpired:
                        process.kill()
                        process.wait(timeout=5)


if __name__ == "__main__":
    raise SystemExit(main())
