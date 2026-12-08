import logging
import os
import time

from django.core.management.base import BaseCommand
from django.core.files import File

from app import task_queue
from app.services import (
    ProcessingError,
    generate_reports_for_job,
    generate_reports_from_scoring_upload,
    process_gradebooks,
)

logger = logging.getLogger(__name__)


def _open_uploads(task):
    handles = []
    uploads = {}
    for field, descriptor in task.get("files", {}).items():
        is_list = isinstance(descriptor, list)
        descriptors = descriptor if is_list else [descriptor]
        opened = []
        for item in descriptors:
            handle = open(item["path"], "rb")
            handles.append(handle)
            opened.append(File(handle, name=item["name"]))
        uploads[field] = opened if is_list else opened[0]
    return uploads, handles


def _run_task(task):
    uploads, handles = _open_uploads(task)
    params = task["params"]
    try:
        if task["operation"] == "process":
            return process_gradebooks(
                uploads.get("gradebooks", []),
                params["period"],
                uploads.get("scoring_workbook"),
                params.get("print_stage", ""),
                int(params["grade"]),
            )
        if task["operation"] == "generate_direct":
            return generate_reports_from_scoring_upload(
                uploads.get("scoring_workbook"), int(params["grade"]),
                params["period"], params["academic_year"], params["branch"],
                uploads.get("attendance_workbook"),
            )
        if task["operation"] == "generate_review":
            return generate_reports_for_job(
                params["job_id"], int(params["grade"]), params["branch"],
                uploads.get("scoring_workbook"), uploads.get("attendance_workbook"),
            )
        raise ProcessingError("Unsupported queued task.")
    finally:
        for handle in handles:
            handle.close()


class Command(BaseCommand):
    help = "Run memory-bounded queued workbook and report-card generation tasks."

    def add_arguments(self, parser):
        parser.add_argument("--once", action="store_true", help="Process one task, then exit.")

    def handle(self, *args, **options):
        lock_path = task_queue._root() / "worker.lock"
        lock = lock_path.open("a+")
        if os.name == "nt":
            import msvcrt

            lock.seek(0)
            if lock.read(1) == "":
                lock.write("0")
                lock.flush()
            lock.seek(0)
            try:
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                self.stdout.write("Another task worker is already running.")
                lock.close()
                return
        else:
            import fcntl

            try:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                self.stdout.write("Another task worker is already running.")
                lock.close()
                return
        self.stdout.write("Report task worker started; processing one job at a time.")
        task_queue.recover_interrupted_tasks()
        while True:
            claimed = task_queue.next_task()
            if claimed is None:
                time.sleep(0.5)
                continue
            task_path, task = claimed
            task_id = task["task_id"]
            task_queue.set_task_state(task_id, "running", started_at=time.time())
            try:
                result = _run_task(task)
                task_queue.set_task_state(task_id, "complete", result=result)
            except ProcessingError as error:
                task_queue.set_task_state(task_id, "failed", error=str(error))
            except Exception as error:
                logger.exception("Queued task %s failed", task_id)
                task_queue.set_task_state(
                    task_id, "failed",
                    error=f"Task failed unexpectedly ({type(error).__name__}). Please try again.",
                )
            finally:
                task_queue.finish_task(task_path, task)
            if options["once"]:
                return
