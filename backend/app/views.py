from django.http import HttpResponse, JsonResponse
from django.conf import settings
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_GET, require_POST
import logging
import os

from .grade_config import get_available_grades, get_grade_label, load_grade_config
from .early_years import consume_early_years_output, early_years_profiles, process_early_years as process_early_years_workbook
from .early_years_reports import consume_early_years_reports, generate_early_years_report_cards
from .services import (
    ProcessingError,
    consume_output,
)
from . import task_queue

logger = logging.getLogger(__name__)


@require_GET
def health(request):
    return JsonResponse({
        "status": "ok",
        "commit": os.environ.get("RENDER_GIT_COMMIT", "local"),
    })


@require_GET
def grades(request):
    """List available grades with labels."""
    return JsonResponse({
        "grades": [
            {"value": g, "label": get_grade_label(g)}
            for g in get_available_grades()
        ],
    })


@require_GET
def report_options(request):
    try:
        grade = int(request.GET.get("grade", "1"))
        config = load_grade_config(grade)
        return JsonResponse({
            "periods": list(config.periods),
            "branches": [{"value": name, "label": name} for name in config.report_branches],
        })
    except (TypeError, ValueError, FileNotFoundError) as error:
        return JsonResponse({"error": str(error) or "Choose a supported grade."}, status=400)


@require_GET
def early_years_profiles_view(request):
    """Expose the separate K1--K3 workflow without mixing it with E-Gradebook."""
    return JsonResponse({"profiles": early_years_profiles()})


@csrf_exempt
@require_POST
def process_early_years(request):
    uploads = request.FILES.getlist("e_progress")
    try:
        return JsonResponse(
            process_early_years_workbook(
                uploads,
                request.POST.get("grade", ""),
                request.POST.get("term", ""),
                request.FILES.get("attendance_workbook"),
            ),
            status=201,
        )
    except ProcessingError as error:
        return JsonResponse({"error": str(error)}, status=400)
    except Exception as error:
        logger.exception("Early Years processing failed")
        message = "Early Years processing failed unexpectedly. Check the backend terminal log."
        if settings.DEBUG:
            message = f"Early Years processing failed: {type(error).__name__}: {error}"
        return JsonResponse({"error": message}, status=500)


@csrf_exempt
@require_POST
def process(request):
    uploads = request.FILES.getlist("gradebooks") or request.FILES.getlist("gradebook")
    if not uploads:
        return JsonResponse({"error": "Choose one or more .xlsx E-gradebook files."}, status=400)
    try:
        grade = int(request.POST.get("grade", "6"))
    except (TypeError, ValueError):
        grade = 6
    try:
        task_id = task_queue.enqueue(
            "process",
            {
                "period": request.POST.get("period", ""),
                "print_stage": request.POST.get("print_stage", ""),
                "grade": grade,
            },
            {
                "gradebooks": uploads,
                "scoring_workbook": request.FILES.get("scoring_workbook"),
            },
        )
        return JsonResponse({"task_id": task_id, "status": "queued"}, status=202)
    except OverflowError as error:
        return JsonResponse({"error": str(error)}, status=429)
    except Exception:
        return JsonResponse({"error": "Processing failed unexpectedly. No output has been marked successful."}, status=500)


@csrf_exempt
@require_POST
def generate_reports(request):
    try:
        grade = int(request.POST.get("grade", "6"))
    except (TypeError, ValueError):
        grade = 6
    try:
        job_id = request.POST.get("job_id", "")
        scoring_workbook = request.FILES.get("scoring_workbook")
        attendance_workbook = request.FILES.get("attendance_workbook")
        operation = "generate_direct" if not job_id else "generate_review"
        task_id = task_queue.enqueue(
            operation,
            {
                "job_id": job_id,
                "grade": grade,
                "period": request.POST.get("period", ""),
                "academic_year": request.POST.get("academic_year", ""),
                "branch": request.POST.get("branch", ""),
            },
            {
                "scoring_workbook": scoring_workbook,
                "attendance_workbook": attendance_workbook,
            },
        )
        return JsonResponse({"task_id": task_id, "status": "queued"}, status=202)
    except OverflowError as error:
        return JsonResponse({"error": str(error)}, status=429)
    except Exception:
        logger.exception("Report generation failed")
        return JsonResponse({"error": "Student card generation failed unexpectedly."}, status=500)


@require_GET
def task_status(request, task_id):
    state = task_queue.task_status(task_id)
    if state is None:
        return JsonResponse({"error": "This queued task was not found or has expired."}, status=404)
    return JsonResponse(state)


@require_GET
def download(request, job_id, kind):
    try:
        grade = int(request.GET.get("grade", "6"))
    except (TypeError, ValueError):
        grade = 6
    try:
        content, filename = consume_output(job_id, kind, grade)
    except ProcessingError as error:
        return JsonResponse({"error": str(error)}, status=404)
    response = HttpResponse(content)
    response["Content-Disposition"] = f'attachment; filename="{filename}"'
    response["Content-Length"] = str(len(content))
    response["Cache-Control"] = "no-store"
    return response


@require_GET
def download_early_years(request, job_id):
    try:
        content, filename = consume_early_years_output(job_id)
    except ProcessingError as error:
        return JsonResponse({"error": str(error)}, status=404)
    response = HttpResponse(content, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    response["Content-Disposition"] = f'attachment; filename="{filename}"'
    response["Content-Length"] = str(len(content))
    response["Cache-Control"] = "no-store"
    return response


@csrf_exempt
@require_POST
def generate_early_years_reports(request):
    try:
        result = generate_early_years_report_cards(
            request.FILES.get("scoring_workbook"),
            request.POST.get("grade", ""),
            request.POST.get("academic_year", ""),
            request.POST.get("branch", "PL"),
        )
        return JsonResponse(result, status=201)
    except ProcessingError as error:
        return JsonResponse({"error": str(error)}, status=400)
    except Exception as error:
        logger.exception("Early Years report-card generation failed")
        message = "Early Years report-card generation failed unexpectedly. Check the backend terminal log."
        if settings.DEBUG:
            message = f"Early Years report-card generation failed: {type(error).__name__}: {error}"
        return JsonResponse({"error": message}, status=500)


@require_GET
def download_early_years_reports(request, job_id):
    try:
        content, filename = consume_early_years_reports(job_id)
    except ProcessingError as error:
        return JsonResponse({"error": str(error)}, status=404)
    response = HttpResponse(content, content_type="application/zip")
    response["Content-Disposition"] = f'attachment; filename="{filename}"'
    response["Content-Length"] = str(len(content))
    response["Cache-Control"] = "no-store"
    return response
