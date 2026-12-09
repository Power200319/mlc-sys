"""Batch-import subject E-gradebooks into a fresh scoring-format copy.

Supports multiple grades via grade configuration files in backend/config/grades/.
Pass `grade` (1-12) to functions that need grade-specific subject mappings,
column mappings, credits, report cell maps, or template paths.
"""

from __future__ import annotations

import uuid
import logging
import zipfile
import json
import time
import os
import gc
import ctypes
from copy import copy
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any
import re
import shutil
import subprocess
import tempfile
import posixpath
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from xml.sax.saxutils import escape

from django.conf import settings
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string

from .grade_config import GradeConfig, SubjectMapping, load_grade_config

logger = logging.getLogger(__name__)


class ProcessingError(Exception):
    pass


def release_memory() -> None:
    """Collect temporary report data and return free glibc pages to the OS."""
    gc.collect()
    try:
        ctypes.CDLL("libc.so.6").malloc_trim(0)
    except (AttributeError, OSError):
        pass


def report_card_memory(stage: str) -> None:
    """Leave compact RSS/cgroup checkpoints in Render logs for OOM diagnosis."""
    try:
        with open("/proc/self/status", encoding="ascii") as status_file:
            rss = next((line.split()[1] for line in status_file if line.startswith("VmRSS:")), "unknown")
    except OSError:
        rss = "unknown"
    try:
        with open("/sys/fs/cgroup/memory.current", encoding="ascii") as memory_file:
            cgroup_bytes = int(memory_file.read().strip())
    except (OSError, ValueError):
        cgroup_bytes = -1
    print(f"[report-card-memory] stage={stage} rss_kb={rss} cgroup_bytes={cgroup_bytes}", flush=True)


@dataclass
class Student:
    source_row: int
    number: int | None
    english_name: str
    khmer_name: str
    student_id: str
    sex: str
    group: str
    total: float | None
    comments: tuple[str | None, str | None, str | None]
    attendance: tuple[str, ...] = ()
    card_fields: dict[str, str] = field(default_factory=dict)
    teacher_comments: dict[str, tuple[str, str, str, str]] = field(default_factory=dict)


@dataclass
class SubjectUpload:
    filename: str
    subject_name: str
    teacher_name: str
    mapping: SubjectMapping
    source_period: str | None
    students: list[Student]


def report_subject_groups(config: GradeConfig) -> tuple[set[str], set[str]]:
    """Return the Khmer and English report-card subject groups for a grade."""
    english_keys = {
        key for key in config.subject_score_keys
        if key.startswith("english_") or key in {
            "english", "chinese", "robothink", "computer", "arts",
            "techbot_coding", "project_based",
        }
    }
    khmer_keys = set(config.subject_score_keys) - english_keys
    return khmer_keys, english_keys


def is_xlsx_upload(upload) -> bool:
    upload.seek(0)
    valid = upload.name.lower().endswith(".xlsx") and zipfile.is_zipfile(upload)
    upload.seek(0)
    return valid


def is_scoring_workbook_upload(upload) -> bool:
    """A continued scoring workbook must remain an Excel macro workbook."""
    if upload is None:
        return False
    upload.seek(0)
    valid = upload.name.lower().endswith(".xlsm") and zipfile.is_zipfile(upload)
    upload.seek(0)
    return valid


def configured_templates(grade: int = 6) -> dict[str, Path]:
    """Return template paths for a given grade."""
    config = load_grade_config(grade)
    base = Path(settings.BASE_DIR)
    def template_path(relative_path: str | None) -> Path | None:
        return base / relative_path if relative_path else None

    return {
        "scoring": template_path(config.scoring_template),
        "quarter_report": template_path(config.report_template),
        "semester_report": template_path(config.semester_template),
        "end_year_report": template_path(config.end_year_template),
    }


def purge_expired_jobs() -> None:
    """Remove unclaimed output files after the short privacy retention window."""
    jobs_dir = Path(settings.MLCIS_JOB_DIR)
    if not jobs_dir.exists():
        return
    cutoff = time.time() - settings.MLCIS_JOB_RETENTION_SECONDS
    for job_dir in jobs_dir.iterdir():
        if job_dir.is_dir() and job_dir.stat().st_mtime < cutoff:
            shutil.rmtree(job_dir, ignore_errors=True)


def _source_setting(workbook_path: Path, cell: str) -> str:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if "SETTINGS" not in workbook.sheetnames:
            raise ProcessingError("An uploaded file does not contain a SETTINGS sheet.")
        return str(workbook["SETTINGS"][cell].value or "").strip()
    finally:
        workbook.close()


def source_period(workbook_path: Path, grade: int = 6) -> str | None:
    value = _source_setting(workbook_path, "F14")
    normalised = value.upper().replace("QUARTER", "Q").replace(" ", "")
    supported = load_grade_config(grade).periods
    return normalised if normalised in supported else None


def source_subject(workbook_path: Path) -> str:
    return _source_setting(workbook_path, "F23")


def source_teacher_name(workbook_path: Path) -> str:
    """Teacher's Name is stored in SETTINGS!F20 in the supplied E-gradebook."""
    return _source_setting(workbook_path, "F20")


def _read_subject_students_sheet(sheet) -> list[Student]:
    """Read a loaded common E-gradebook Scoring System sheet once."""
    if str(sheet["AM9"].value or "").strip().casefold() != "total":
        raise ProcessingError("An uploaded file has no verified Scoring System Total column (AM9).")
    students: list[Student] = []
    blank_streak = 0
    for row in range(11, sheet.max_row + 1):
        name = sheet[f"C{row}"].value
        if not name:
            blank_streak += 1
            if students and blank_streak >= 3:
                break
            continue
        blank_streak = 0
        total = sheet[f"AM{row}"].value
        students.append(Student(
            source_row=row,
            number=sheet[f"B{row}"].value if isinstance(sheet[f"B{row}"].value, int) else None,
            english_name=str(name).strip(),
            khmer_name=str(sheet[f"D{row}"].value or "").strip(),
            student_id=str(sheet[f"E{row}"].value or "").strip(),
            sex=str(sheet[f"F{row}"].value or "").strip(),
            group=str(sheet[f"G{row}"].value or "").strip(),
            total=float(total) if isinstance(total, (int, float)) else None,
            comments=tuple(str(sheet[f"{column}{row}"].value or "").strip() or None for column in ("AP", "AQ", "AR")),
        ))
    if not students:
        raise ProcessingError("No student rows with displayed names were found in Scoring System!C11:C.")
    return students


def read_subject_students(workbook_path: Path) -> list[Student]:
    """Compatibility wrapper for callers that only need one standard subject."""
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if "Scoring System" not in workbook.sheetnames:
            raise ProcessingError("An uploaded file does not contain a Scoring System sheet.")
        return _read_subject_students_sheet(workbook["Scoring System"])
    finally:
        workbook.close()


def _first_nonempty(values) -> str:
    return next((str(value).strip() for value in values if values and value not in (None, "")), "")


def _read_teacher_name_column(sheet, header_row: int = 9, first_data_row: int = 11) -> str:
    """Read a subject teacher from the column labeled Teacher's Name.

    Standard E-Gradebooks store comments and teacher names in the same
    Scoring System sheet (usually AP:AS). The standard roster reader does not
    need those columns, but report/scoring generation still needs the teacher
    name for the Comment Q sheet.
    """
    teacher_column = next((
        column for column in range(1, sheet.max_column + 1)
        if "teacher" in str(sheet.cell(header_row, column).value or "").casefold()
    ), None)
    if teacher_column is None:
        return ""
    for row in range(first_data_row, sheet.max_row + 1):
        value = sheet.cell(row, teacher_column).value
        if value not in (None, ""):
            return str(value).strip()
    return ""


def _read_multi_subject_sheet(sheet, sheet_name: str) -> tuple[list[Student], str]:
    """Read one already-loaded actual subject worksheet."""
    limit = min(sheet.max_column, 100)
    header_row = next((
        row
        for row in (9, 7, 8, 6)
        for column in range(1, limit)
        if str(sheet.cell(row, column).value or "").strip().casefold() == "total"
        and "letter" in str(sheet.cell(row, column + 1).value or "").casefold()
    ), 9)
    total_column = next((
        column for column in range(1, limit)
        if str(sheet.cell(header_row, column).value or "").strip().casefold() == "total"
        and "letter" in str(sheet.cell(header_row, column + 1).value or "").casefold()
    ), None)
    # Health Education's supplied form labels its compact Total header in row 7
    # differently in some Excel/Numbers exports; its approved Total column is N.
    if total_column is None and sheet_name.strip().casefold() == "health education":
        header_row, total_column = 7, 14
    if total_column is None:
        raise ProcessingError(f"{sheet_name}: could not locate final Total beside Letter Grade.")
    teacher_column = next((
        column for column in range(1, limit + 1)
        if "teacher" in str(sheet.cell(header_row, column).value or "").casefold()
    ), None)
    comment_columns = (teacher_column - 3, teacher_column - 2, teacher_column - 1) if teacher_column and teacher_column > 3 else None
    students: list[Student] = []
    blank_streak = 0
    teacher_names: list[str] = []
    for row in range(11, sheet.max_row + 1):
        name = sheet[f"C{row}"].value
        if not name:
            blank_streak += 1
            if students and blank_streak >= 3:
                break
            continue
        blank_streak = 0
        total = sheet.cell(row, total_column).value
        if teacher_column:
            teacher_names.append(str(sheet.cell(row, teacher_column).value or "").strip())
        comments = tuple(str(sheet.cell(row, column).value or "").strip() or None for column in comment_columns) if comment_columns else (None, None, None)
        students.append(Student(
            source_row=row, number=sheet[f"B{row}"].value if isinstance(sheet[f"B{row}"].value, int) else None,
            english_name=str(name).strip(), khmer_name=str(sheet[f"D{row}"].value or "").strip(),
            student_id=str(sheet[f"E{row}"].value or "").strip(), sex=str(sheet[f"F{row}"].value or "").strip(),
            group=str(sheet[f"G{row}"].value or "").strip(), total=float(total) if isinstance(total, (int, float)) else None, comments=comments,
        ))
    if not students:
        raise ProcessingError(f"{sheet_name}: no student rows were found.")
    return students, _first_nonempty(teacher_names)


def read_multi_subject_sheet(workbook_path: Path, sheet_name: str) -> tuple[list[Student], str]:
    """Compatibility wrapper for callers that need a single subject sheet."""
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        return _read_multi_subject_sheet(workbook[sheet_name], sheet_name)
    finally:
        workbook.close()


def ensure_scoring_template_is_usable(path: Path, grade: int = 6) -> None:
    if not path.exists():
        raise ProcessingError("The scoring template file is not configured or cannot be found.")
    config = load_grade_config(grade)
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        required = set(config.period_sheets.values()) | set(config.comment_sheets.values())
        if not required.issubset(workbook.sheetnames):
            raise ProcessingError("The scoring template is missing a required Quarter or Comment Quarter sheet.")
    finally:
        workbook.close()
    with zipfile.ZipFile(path) as archive:
        if "xl/vbaProject.bin" not in archive.namelist():
            raise ProcessingError("The scoring template VBA project could not be read.")


def roster_matches(reference: list[Student], candidate: list[Student]) -> bool:
    if len(reference) != len(candidate):
        return False
    for left, right in zip(reference, candidate):
        if left.student_id and right.student_id:
            if left.student_id != right.student_id:
                return False
        elif left.english_name.casefold() != right.english_name.casefold():
            return False
    return True


def align_subject_rosters(uploads: list[SubjectUpload]) -> tuple[list[SubjectUpload], list[str]]:
    """Deduplicate rosters, then align subject scores to the largest roster."""
    if not uploads:
        return uploads, []

    def student_id_key(student: Student) -> str:
        return student.student_id.strip().casefold()

    def name_key(student: Student) -> str:
        return " ".join(student.english_name.casefold().split())

    def same_student(left: Student, right: Student) -> bool:
        left_id, right_id = student_id_key(left), student_id_key(right)
        if left_id and right_id:
            return left_id == right_id
        return bool(name_key(left) and name_key(left) == name_key(right))

    def deduplicate(upload: SubjectUpload) -> tuple[SubjectUpload, int, int]:
        unique: list[Student] = []
        duplicate_count = conflict_count = 0
        for incoming in upload.students:
            existing_index = next(
                (index for index, existing in enumerate(unique) if same_student(existing, incoming)),
                None,
            )
            if existing_index is None:
                unique.append(incoming)
                continue

            duplicate_count += 1
            existing = unique[existing_index]
            if existing.total is not None and incoming.total is not None and existing.total != incoming.total:
                conflict_count += 1
            comments = tuple(left or right for left, right in zip(existing.comments, incoming.comments))
            unique[existing_index] = replace(
                existing,
                number=existing.number or incoming.number,
                khmer_name=existing.khmer_name or incoming.khmer_name,
                student_id=existing.student_id or incoming.student_id,
                sex=existing.sex or incoming.sex,
                group=existing.group or incoming.group,
                total=existing.total if existing.total is not None else incoming.total,
                comments=comments,
            )
        return replace(upload, students=unique), duplicate_count, conflict_count

    cleaned_uploads: list[SubjectUpload] = []
    notices: list[str] = []
    for upload in uploads:
        cleaned, duplicate_count, conflict_count = deduplicate(upload)
        cleaned_uploads.append(cleaned)
        if duplicate_count:
            notices.append(f"{upload.mapping.label}: removed {duplicate_count} duplicate student row(s).")
        if conflict_count:
            notices.append(
                f"{upload.mapping.label}: {conflict_count} duplicate student row(s) had different scores; "
                "the first nonblank score was kept."
            )

    # The largest deduplicated subject roster is the class roster. Keep the
    # original subject order when two subjects have the same number of students.
    roster_upload = max(cleaned_uploads, key=lambda item: len(item.students))
    roster = roster_upload.students
    aligned_uploads: list[SubjectUpload] = []

    for upload in cleaned_uploads:
        if upload is roster_upload:
            aligned_uploads.append(upload)
            continue

        by_id: dict[str, Student] = {}
        by_name: dict[str, list[Student]] = {}
        for student in upload.students:
            sid = student_id_key(student)
            if sid:
                if sid in by_id:
                    raise ProcessingError(
                        f"{upload.mapping.label}: duplicate student ID {student.student_id!r}; "
                        "scores cannot be matched safely."
                    )
                by_id[sid] = student
            by_name.setdefault(name_key(student), []).append(student)

        matched_rows: set[int] = set()
        aligned_students: list[Student] = []
        missing = 0
        for student in roster:
            sid = student_id_key(student)
            match = by_id.get(sid) if sid else None
            if match is None:
                candidates = by_name.get(name_key(student), [])
                # Names are a fallback only when one roster is missing an ID;
                # conflicting IDs must not exchange scores.
                candidates = [candidate for candidate in candidates if not (
                    sid and student_id_key(candidate) and student_id_key(candidate) != sid
                )]
                if len(candidates) > 1:
                    raise ProcessingError(
                        f"{upload.mapping.label}: multiple students share the name "
                        f"{student.english_name!r} without matching IDs."
                    )
                match = candidates[0] if candidates else None

            if match is None:
                aligned_students.append(replace(student, total=0.0, comments=(None, None, None)))
                missing += 1
            else:
                aligned_students.append(match)
                matched_rows.add(id(match))

        extra = len(upload.students) - len(matched_rows)
        if missing:
            notices.append(f"{upload.mapping.label}: {missing} missing student score(s) were set to 0.")
        if extra > 0:
            notices.append(
                f"{upload.mapping.label}: {extra} student row(s) not found in the largest roster were skipped."
            )
        aligned_uploads.append(replace(upload, students=aligned_students))

    aligned_uploads.sort(key=lambda item: 0 if item is roster_upload else 1)
    return aligned_uploads, notices


def clear_sample_constants(sheet, first_data_row: int, last_column: int) -> None:
    """Remove sample data without deleting the format's formulas or styling."""
    for row in range(first_data_row, sheet.max_row + 1):
        for column in range(1, last_column + 1):
            cell = sheet.cell(row, column)
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = None


def clear_all_quarters(workbook, grade: int = 6) -> None:
    """An output contains data only for quarters imported in this job."""
    config = load_grade_config(grade)
    last_score_column = max(
        column_index_from_string(subject.target_score_column)
        for subject in config.subjects
    )
    for quarter in config.period_sheets.values():
        clear_sample_constants(workbook[quarter], 15, last_score_column)
    for comment_quarter in config.comment_sheets.values():
        clear_sample_constants(workbook[comment_quarter], 9, workbook[comment_quarter].max_column)


def extend_quarter_rows(quarter_sheet, required_students: int) -> None:
    """Extend the final student row when the supplied format is too short."""
    first_row = 15
    existing_students = quarter_sheet.max_row - first_row + 1
    while existing_students < required_students:
        source_row = first_row + existing_students - 1
        destination_row = source_row + 1
        quarter_sheet.row_dimensions[destination_row].height = quarter_sheet.row_dimensions[source_row].height
        for column in range(1, quarter_sheet.max_column + 1):
            source = quarter_sheet.cell(source_row, column)
            target = quarter_sheet.cell(destination_row, column)
            if isinstance(source.value, str) and source.value.startswith("="):
                target.value = Translator(source.value, origin=source.coordinate).translate_formula(target.coordinate)
            else:
                target.value = source.value
            if source.has_style:
                target._style = copy(source._style)
            if source.number_format:
                target.number_format = source.number_format
            if source.alignment:
                target.alignment = copy(source.alignment)
            if source.font:
                target.font = copy(source.font)
            if source.fill:
                target.fill = copy(source.fill)
            if source.border:
                target.border = copy(source.border)
            if source.protection:
                target.protection = copy(source.protection)
        existing_students += 1


def target_identity_columns(quarter_sheet) -> dict[str, str]:
    """Locate roster fields by the format's visible row-13 headers.

    Q1-Q3 place Sex before ID, while the supplied Q4 formats place ID before
    Sex. Reading labels prevents a Q4 import from silently swapping them.
    """
    columns = {
        "number": "A",
        "english_name": "B",
        "khmer_name": "C",
        "sex": "D",
        "student_id": "E",
        "group": "F",
    }
    header_fields = {
        "fullname": "english_name",
        "fullnameinkhmer": "khmer_name",
        "sex": "sex",
        "id": "student_id",
        "group": "group",
    }
    for column in range(1, min(quarter_sheet.max_column, 20) + 1):
        value = quarter_sheet.cell(13, column).value
        label = "".join(character for character in str(value or "").casefold() if character.isalnum())
        field = header_fields.get(label)
        if field:
            columns[field] = quarter_sheet.cell(13, column).column_letter
    return columns


def comment_identity_columns(comment_sheet) -> dict[str, str]:
    """Locate Comment Q roster headers and do not rely on broken template links.

    Several approved formats have stale formulas in Comment Q that point at a
    different quarter or swap ID and Sex.  Writing by the visible row-6 header
    guarantees comments carry the same identity as the imported quarter.
    """
    columns = {
        "number": "A",
        "english_name": "B",
        "khmer_name": "C",
        "student_id": "D",
        "sex": "E",
        "group": "F",
    }
    header_fields = {
        "nº": "number",
        "no": "number",
        "number": "number",
        "fullname": "english_name",
        "fullnameinkhmer": "khmer_name",
        "id": "student_id",
        "sex": "sex",
        "group": "group",
    }
    for column in range(1, min(comment_sheet.max_column, 20) + 1):
        value = comment_sheet.cell(6, column).value
        label = "".join(character for character in str(value or "").casefold() if character.isalnum())
        field = header_fields.get(label)
        if field:
            columns[field] = comment_sheet.cell(6, column).column_letter
    return columns


def populate_scoring_template(
    template_path: Path,
    output_path: Path,
    period: str,
    uploads: list[SubjectUpload],
    grade: int = 6,
    *,
    clear_samples: bool = True,
    class_label: str = "",
) -> tuple[int, int]:
    config = load_grade_config(grade)
    workbook = load_workbook(template_path, keep_vba=template_path.suffix.lower() == ".xlsm", keep_links=True)
    try:
        quarter_sheet = workbook[config.period_sheets[period]]
        comment_sheet = workbook[config.comment_sheets[period]]
        if class_label:
            # Keep the source class section (for example 1A/2B) on every
            # quarter sheet; report generation reads the selected quarter's C9.
            for sheet_name in config.period_sheets.values():
                workbook[sheet_name]["C9"] = class_label
        roster = uploads[0].students
        first_target_row, first_comment_row = 15, 9
        comment_capacity = comment_sheet.max_row - first_comment_row + 1
        if len(roster) > comment_capacity:
            raise ProcessingError(f"The {period} Comment format has room for {comment_capacity} students, but an upload contains {len(roster)}.")
        extend_quarter_rows(quarter_sheet, len(roster))

        if clear_samples:
            clear_all_quarters(workbook, grade)
        identity_columns = target_identity_columns(quarter_sheet)
        comment_columns = comment_identity_columns(comment_sheet)
        for index, student in enumerate(roster):
            row = first_target_row + index
            quarter_sheet[f"{identity_columns['number']}{row}"] = student.number or index + 1
            quarter_sheet[f"{identity_columns['english_name']}{row}"] = student.english_name
            quarter_sheet[f"{identity_columns['khmer_name']}{row}"] = student.khmer_name
            quarter_sheet[f"{identity_columns['sex']}{row}"] = student.sex
            quarter_sheet[f"{identity_columns['student_id']}{row}"] = student.student_id
            quarter_sheet[f"{identity_columns['group']}{row}"] = student.group
            comment_row = first_comment_row + index
            comment_sheet[f"{comment_columns['number']}{comment_row}"] = student.number or index + 1
            comment_sheet[f"{comment_columns['english_name']}{comment_row}"] = student.english_name
            comment_sheet[f"{comment_columns['khmer_name']}{comment_row}"] = student.khmer_name
            comment_sheet[f"{comment_columns['student_id']}{comment_row}"] = student.student_id
            comment_sheet[f"{comment_columns['sex']}{comment_row}"] = student.sex
            comment_sheet[f"{comment_columns['group']}{comment_row}"] = student.group

        transferred_scores = transferred_comments = 0
        for upload in uploads:
            for index, student in enumerate(upload.students):
                row = first_target_row + index
                if student.total is not None:
                    quarter_sheet[f"{upload.mapping.target_score_column}{row}"] = student.total
                    transferred_scores += 1
                if upload.mapping.comment_columns:
                    for column, value in zip(upload.mapping.comment_columns, student.comments):
                        if value:
                            comment_sheet[f"{column}{first_comment_row + index}"] = value
                            transferred_comments += 1
                if upload.mapping.teacher_name_column and upload.teacher_name:
                    comment_sheet[f"{upload.mapping.teacher_name_column}{first_comment_row + index}"] = upload.teacher_name

        # openpyxl preserves formulas but cannot calculate their displayed
        # values. Ask Excel to recalculate all dependent FinalSem formulas
        # when the generated workbook is opened.
        workbook.calculation.calcMode = "auto"
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcOnSave = True
        workbook.save(output_path)
        return transferred_scores, transferred_comments
    finally:
        workbook.close()


def report_values(
    student_index: int,
    uploads: list[SubjectUpload],
    academic_year: str,
    grade: int = 6,
) -> dict[str, str]:
    config = load_grade_config(grade)
    roster_student = uploads[0].students[student_index]
    uploads_by_key = {item.mapping.key: item for item in uploads}
    scores = [
        uploads_by_key[key].students[student_index].total if key in uploads_by_key else None
        for key in config.subject_score_keys
    ]
    card_fields = roster_student.card_fields
    group_value = str(roster_student.group or "").strip()
    raw_sex = str(roster_student.sex or "").strip()
    # The Khmer roster codes used in scoring workbooks are abbreviations for
    # female (ស្រី) and male (ប្រុស). Render Latin letters on the card so the
    # value remains readable with the report template's English font.
    sex_value = {"ស": "F", "ប": "M"}.get(raw_sex, raw_sex)
    # Some scoring workbooks contain lowercase l characters in Roman-numeral
    # groups (for example, "lll" for III). Render these as capital Roman I's.
    if group_value and all(character.casefold() in {"i", "l", "v"} for character in group_value):
        group_value = group_value.upper().replace("L", "I")
    grade_label = card_fields.get("GRADE_LABEL", "").strip() or str(grade)
    grades = [card_fields.get(f"SUBJECT_{key}_GRADE", "") for key in config.subject_score_keys]

    cell_map = config.report_cell_map
    values: dict[str, str] = {
        cell_map.get("english_name", "F2"): roster_student.english_name,
        cell_map.get("sex", "F5"): sex_value,
        cell_map.get("student_id", "F4"): roster_student.student_id,
        cell_map.get("khmer_name", "F3"): roster_student.khmer_name,
        cell_map.get("academic_year", "ACADEMIC_YEAR"): academic_year,
        "F1": str(roster_student.number) if roster_student.number is not None else "",
        "F6": roster_student.group,
        "STUDENT_NAME": roster_student.english_name,
        "KHMER_NAME": roster_student.khmer_name,
        "STUDENT_ID": roster_student.student_id,
        "SEX": sex_value,
        "GROUP": group_value,
        "GRADE_LABEL": grade_label,
    }

    # The new Q1 Word templates use duplicate F-cell merge fields. Their rows
    # are relabeled at fill time with subject-specific names; supply those here.
    values["AVERAGE_ENGLISH"] = card_fields.get("AVERAGE_ENGLISH", "")
    values["AVERAGE_KHMER"] = card_fields.get("AVERAGE_KHMER", "")
    values["AVERAGE_GRADE_ENGLISH"] = card_fields.get("AVERAGE_GRADE_ENGLISH", "")
    values["AVERAGE_GRADE_KHMER"] = card_fields.get("AVERAGE_GRADE_KHMER", "")
    values["CREDITS_ENGLISH"] = card_fields.get("CREDITS_ENGLISH", "")
    values["CREDITS_KHMER"] = card_fields.get("CREDITS_KHMER", "")

    # Per-subject score/grade/credit cells
    for idx, (key, score, grade_letter, subject) in enumerate(zip(
        config.subject_score_keys, scores, grades, config.subjects
    )):
        # Keep blank scoring cells blank; the card mirrors saved scoring data.
        card_score = f"{score:.2f}" if score is not None else ""
        values[f"SUBJECT_{key}_SCORE"] = card_score
        values[f"SUBJECT_{key}_GRADE"] = grade_letter
        values[f"SUBJECT_{key}_CREDIT"] = card_fields.get(f"SUBJECT_{key}_CREDIT", "")
        values[f"F{7 + idx}"] = card_score
        values[f"F{7 + idx + 16}"] = grade_letter
        values[f"F{7 + idx + 32}"] = card_fields.get(f"SUBJECT_{key}_CREDIT", "")

    # Khmer aggregate
    values[cell_map.get("khmer_avg", "F90")] = card_fields.get("AVERAGE_KHMER", "")
    values[cell_map.get("khmer_grade", "F91")] = card_fields.get("AVERAGE_GRADE_KHMER", "")
    values[cell_map.get("khmer_credits", "F87")] = card_fields.get("CREDITS_KHMER", "")

    # English aggregate
    values[cell_map.get("english_avg", "F96")] = card_fields.get("AVERAGE_ENGLISH", "")
    values[cell_map.get("english_grade", "F97")] = card_fields.get("AVERAGE_GRADE_ENGLISH", "")
    values[cell_map.get("english_credits", "F93")] = card_fields.get("CREDITS_ENGLISH", "")

    # Totals
    values[cell_map.get("total_credits", "F99")] = card_fields.get("TOTAL_CREDITS", "")
    values[cell_map.get("overall_avg", "F102")] = card_fields.get("OVERALL", "")
    values[cell_map.get("overall_grade", "F103")] = card_fields.get("OVERALL_GRADE", "")
    values[cell_map.get("gpa", "F104")] = card_fields.get("GPA", "")
    values[cell_map.get("rank", "F105")] = card_fields.get("RANK", "")
    values[cell_map.get("class_size", "F107")] = card_fields.get("CLASS_SIZE", "")
    values.update({
        "OVERALL_AVERAGE": card_fields.get("OVERALL", ""),
        "OVERALL_GRADE": card_fields.get("OVERALL_GRADE", ""),
        "GPA": card_fields.get("GPA", ""),
        "TOTAL_CREDITS": card_fields.get("TOTAL_CREDITS", ""),
        "RANK": card_fields.get("RANK", ""),
        "CLASS_SIZE": card_fields.get("CLASS_SIZE", ""),
    })

    # Attendance is taken from the same scoring sheet as the student and scores.
    # Its fixed order is school days, excused, unexcused, total absences, tardy,
    # and the presence value read from the source workbook.
    attendance_fields = (
        "ATTENDANCE_TOTAL_SCHOOL_DAYS",
        "ATTENDANCE_EXCUSED_ABSENCES",
        "ATTENDANCE_UNEXCUSED_ABSENCES",
        "ATTENDANCE_TOTAL_ABSENCES",
        "ATTENDANCE_TIMES_TARDY",
        "ATTENDANCE_OVERALL_PRESENCE",
    )
    attendance_values = roster_student.attendance or ("", "", "", "", "", "")
    values.update(dict(zip(attendance_fields, attendance_values)))
    for cell, value in zip(cell_map.get("attendance", []), attendance_values):
        values[cell] = value
    values[cell_map.get("total_school_day", "Total_School_Day")] = attendance_values[0]

    return values


def read_docx_template_parts(template_path: Path) -> list[tuple[zipfile.ZipInfo, bytes]]:
    """Read the report template once for an entire student batch."""
    with zipfile.ZipFile(template_path) as source:
        return [(info, source.read(info.filename)) for info in source.infolist()]


def fill_merge_fields(
    template_path: Path,
    output_path: Path,
    values: dict[str, str],
    period: str,
    template_parts: list[tuple[zipfile.ZipInfo, bytes]] | None = None,
    grade: int = 6,
) -> None:
    """Fill cached merge-field results without serializing/rebuilding Word XML."""
    quarter_names = {"Q1": "First", "Q2": "Second", "Q3": "Third", "Q4": "Fourth"}
    config = load_grade_config(grade)
    field_pattern = re.compile(
        rb'(?P<begin><w:fldChar\b[^>]*w:fldCharType="begin"[^>]*/>)'
        rb'(?P<instructions>.*?)'
        rb'(?P<separate><w:fldChar\b[^>]*w:fldCharType="separate"[^>]*/>)'
        rb'(?P<result>.*?)'
        rb'(?P<end><w:fldChar\b[^>]*w:fldCharType="end"[^>]*/>)',
        re.DOTALL,
    )
    instruction_text_pattern = re.compile(rb'(<w:instrText\b[^>]*>)(.*?)(</w:instrText>)', re.DOTALL)
    text_pattern = re.compile(rb'(<w:t\b[^>]*>)(.*?)(</w:t>)', re.DOTALL)
    simple_field_pattern = re.compile(
        rb'<w:fldSimple\b(?P<attributes>[^>]*)>(?P<result>.*?)</w:fldSimple>',
        re.DOTALL,
    )

    def replace_field(match: re.Match[bytes]) -> bytes:
        instruction = b"".join(piece[1] for piece in instruction_text_pattern.findall(match.group("instructions")))
        instruction = instruction.decode("utf-8", errors="ignore")
        field = re.search(r'MERGEFIELD\s+"?([^"\\ ]+)', instruction)
        if not field:
            return match.group(0)
        replacement = escape(values.get(field.group(1), "")).encode("utf-8")
        result, changed = text_pattern.subn(lambda text: text.group(1) + replacement + text.group(3), match.group("result"), count=1)
        return (
            match.group("begin") + match.group("instructions") + match.group("separate")
            + (result if changed else match.group("result")) + match.group("end")
        )

    def fix_new_report_fields(content: bytes) -> bytes:
        """Give each row in the new report cards its own data field.

        The supplied Word files contain copied merge-field names (for example,
        several Khmer subjects all point to F15). Resolve fields from each row's
        visible subject label so scores cannot be repeated across subjects.
        """
        subject_candidates: list[tuple[str, str]] = []
        for subject in config.subjects:
            for name in (subject.label, subject.source_subject, *subject.source_aliases):
                normal = "".join(c for c in name.casefold() if c.isalnum())
                if len(normal) >= 4:
                    subject_candidates.append((normal, subject.key))
        # Common labels abbreviated in the report card templates.
        subject_candidates.extend([
            ("robotics", "robothink"), ("math", "english_math"),
            ("mathematics", "english_math"), ("science", "english_science"),
        ])
        subject_candidates.sort(key=lambda item: len(item[0]), reverse=True)
        khmer_keys, english_keys = report_subject_groups(config)
        group = "khmer"
        row_pattern = re.compile(rb"<w:tr\b[^>]*>.*?</w:tr>", re.DOTALL)
        complex_field_pattern = re.compile(
            rb'(?P<begin><w:fldChar\b[^>]*w:fldCharType="begin"[^>]*/>)'
            rb'(?P<instructions>.*?)'
            rb'(?P<separate><w:fldChar\b[^>]*w:fldCharType="separate"[^>]*/>)',
            re.DOTALL,
        )

        def rename_field_instruction(instructions: bytes, name: str) -> bytes:
            pieces = list(instruction_text_pattern.finditer(instructions))
            if not pieces:
                return instructions
            output = bytearray()
            cursor = 0
            for index, piece in enumerate(pieces):
                output.extend(instructions[cursor:piece.start()])
                content = f" MERGEFIELD {name}".encode("ascii") if index == 0 else b""
                output.extend(piece.group(1) + content + piece.group(3))
                cursor = piece.end()
            output.extend(instructions[cursor:])
            return bytes(output)

        def repair_row(row_match: re.Match[bytes]) -> bytes:
            nonlocal group
            row = row_match.group(0)
            plain = re.sub(rb"<[^>]+>", b" ", row).decode("utf-8", errors="ignore")
            label = "".join(c for c in plain.casefold() if c.isalnum())
            if "subjectsinenglish" in label or "internationalcurriculum" in label:
                group = "english"
            elif "subjectsinkhmer" in label or "nationalcurriculum" in label:
                group = "khmer"

            allowed_keys = english_keys if group == "english" else khmer_keys
            key = next((
                subject_key for token, subject_key in subject_candidates
                if subject_key in allowed_keys and token in label
            ), None)
            names: list[str] = []
            if key:
                names = [f"SUBJECT_{key}_SCORE", f"SUBJECT_{key}_GRADE", f"SUBJECT_{key}_CREDIT"]
            elif "scoreaverage" in label:
                names = [f"AVERAGE_{group.upper()}", f"AVERAGE_GRADE_{group.upper()}", f"CREDITS_{group.upper()}"]
            else:
                for marker, field in (
                    ("totalschooldays", "ATTENDANCE_TOTAL_SCHOOL_DAYS"),
                    ("excusedabsences", "ATTENDANCE_EXCUSED_ABSENCES"),
                    ("unexcusedabsence", "ATTENDANCE_UNEXCUSED_ABSENCES"),
                    ("totalabsences", "ATTENDANCE_TOTAL_ABSENCES"),
                    ("timestardy", "ATTENDANCE_TIMES_TARDY"),
                    ("overallpresence", "ATTENDANCE_OVERALL_PRESENCE"),
                ):
                    if marker in label:
                        names = [field]
                        break
            if not names:
                for marker, field in (
                    ("overallaverage", "OVERALL_AVERAGE"),
                    ("cumulativelettergrade", "OVERALL_GRADE"), ("gpa", "GPA"),
                    ("creditsearned", "TOTAL_CREDITS"), ("rank", "RANK"),
                    ("numberofstudents", "CLASS_SIZE"),
                ):
                    if marker in label:
                        names = [field]
                        break

            if not names:
                return row
            cursor = 0
            def replace_row_field(match: re.Match[bytes]) -> bytes:
                nonlocal cursor
                instruction = b"".join(piece[1] for piece in instruction_text_pattern.findall(match.group("instructions")))
                if not re.search(rb"MERGEFIELD\s+", instruction) or cursor >= len(names):
                    return match.group(0)
                instructions = rename_field_instruction(match.group("instructions"), names[cursor])
                cursor += 1
                return match.group("begin") + instructions + match.group("separate")
            row = complex_field_pattern.sub(replace_row_field, row)

            # Some supplied templates contain literal credit numbers instead
            # of merge fields. Replace the final cell with a simple field so
            # credits always come from the scoring profile and blank scores
            # do not keep a stale printed credit.
            if key or "scoreaverage" in label:
                if cursor < len(names):
                    cell_pattern = re.compile(rb"<w:tc\b[^>]*>.*?</w:tc>", re.DOTALL)
                    cells = list(cell_pattern.finditer(row))
                    if len(cells) >= 5:
                        credit_cell = cells[4]
                        cell = credit_cell.group(0)
                        if not complex_field_pattern.search(cell) and not simple_field_pattern.search(cell):
                            paragraph_pattern = re.compile(rb"<w:p\b[^>]*>.*?</w:p>", re.DOTALL)
                            paragraph_match = paragraph_pattern.search(cell)
                            if paragraph_match:
                                paragraph = paragraph_match.group(0)
                                displayed_value = text_pattern.search(paragraph)
                                if displayed_value:
                                    paragraph_open = re.match(rb"<w:p\b[^>]*>", paragraph).group(0)
                                    paragraph_properties = re.search(
                                        rb"<w:pPr\b[^>]*/>|<w:pPr\b[^>]*>.*?</w:pPr>",
                                        paragraph,
                                        re.DOTALL,
                                    )
                                    run_properties = re.search(
                                        rb"<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>",
                                        paragraph,
                                        re.DOTALL,
                                    )
                                    properties = paragraph_properties.group(0) if paragraph_properties else b""
                                    run_props = run_properties.group(0) if run_properties else b""
                                    simple_field = (
                                        f'<w:fldSimple w:instr=" MERGEFIELD {names[-1]} ">'
                                        .encode("ascii")
                                        + b"<w:r>" + run_props
                                        + displayed_value.group(0)
                                        + b"</w:r></w:fldSimple>"
                                    )
                                    new_paragraph = paragraph_open + properties + simple_field + b"</w:p>"
                                    new_cell = (
                                        cell[:paragraph_match.start()]
                                        + new_paragraph
                                        + cell[paragraph_match.end():]
                                    )
                                    row = (
                                        row[:credit_cell.start()]
                                        + new_cell
                                        + row[credit_cell.end():]
                                    )
            elif names and names[0].startswith("ATTENDANCE_"):
                cell_pattern = re.compile(rb"<w:tc\b[^>]*>.*?</w:tc>", re.DOTALL)
                cells = list(cell_pattern.finditer(row))
                if len(cells) >= 2:
                    value_cell = cells[-1]
                    cell = value_cell.group(0)
                    if not complex_field_pattern.search(cell) and not simple_field_pattern.search(cell):
                        paragraph_pattern = re.compile(rb"<w:p\b[^>]*>.*?</w:p>", re.DOTALL)
                        paragraph_match = paragraph_pattern.search(cell)
                        if paragraph_match:
                            paragraph = paragraph_match.group(0)
                            displayed_value = text_pattern.search(paragraph)
                            paragraph_open = re.match(rb"<w:p\b[^>]*>", paragraph).group(0)
                            paragraph_properties = re.search(
                                rb"<w:pPr\b[^>]*/>|<w:pPr\b[^>]*>.*?</w:pPr>",
                                paragraph,
                                re.DOTALL,
                            )
                            run_properties = re.search(
                                rb"<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>",
                                paragraph,
                                re.DOTALL,
                            )
                            properties = paragraph_properties.group(0) if paragraph_properties else b""
                            run_props = run_properties.group(0) if run_properties else b""
                            result_text = displayed_value.group(0) if displayed_value else b"<w:t></w:t>"
                            simple_field = (
                                f'<w:fldSimple w:instr=" MERGEFIELD {names[0]} ">'.encode("ascii")
                                + b"<w:r>" + run_props + result_text + b"</w:r></w:fldSimple>"
                            )
                            new_paragraph = paragraph_open + properties + simple_field + b"</w:p>"
                            new_cell = cell[:paragraph_match.start()] + new_paragraph + cell[paragraph_match.end():]
                            row = row[:value_cell.start()] + new_cell + row[value_cell.end():]
            return row

        return row_pattern.sub(repair_row, content)

    def apply_reference_table_style(content: bytes) -> bytes:
        """Match the navy headers in the approved PDFs instead of the old pink Word theme."""
        table_properties = re.compile(rb"<w:tblPr\b[^>]*>.*?</w:tblPr>", re.DOTALL)

        def use_grid_style(match: re.Match[bytes]) -> bytes:
            properties = match.group(0)
            if b"<w:tblStyle" in properties:
                return re.sub(
                    rb'<w:tblStyle\b([^>]*w:val=")[^"]*("[^>]*/>)',
                    rb'\g<1>TableGrid\2', properties, count=1,
                )
            return re.sub(
                rb"(<w:tblPr\b[^>]*>)",
                rb'\1<w:tblStyle w:val="TableGrid"/>',
                properties, count=1,
            )

        content = table_properties.sub(use_grid_style, content)
        cell_pattern = re.compile(rb"<w:tc\b[^>]*>.*?</w:tc>", re.DOTALL)
        shade_pattern = re.compile(rb"<w:shd\b[^>]*>")
        run_pattern = re.compile(rb"<w:r\b[^>]*>.*?</w:r>", re.DOTALL)

        def style_cell(match: re.Match[bytes]) -> bytes:
            cell = match.group(0)
            target_fills = (b'w:fill="F2DBDB"', b'w:fill="DAEEF3"', b'w:fill="002060"')
            if not any(fill in cell for fill in target_fills):
                return cell

            def recolor_shading(shade: re.Match[bytes]) -> bytes:
                value = shade.group(0)
                value = re.sub(rb'\s+w:themeFill="[^"]*"', b"", value)
                value = re.sub(rb'\s+w:themeFillTint="[^"]*"', b"", value)
                for fill in target_fills:
                    value = value.replace(fill, b'w:fill="002060"')
                return value

            cell = shade_pattern.sub(recolor_shading, cell)

            def white_text(run: re.Match[bytes]) -> bytes:
                value = run.group(0)
                color = b'<w:color w:val="FFFFFF"/>'
                if re.search(rb"<w:rPr\b[^>]*/>", value):
                    return re.sub(rb"<w:rPr\b[^>]*/>", b"<w:rPr>" + color + b"</w:rPr>", value, count=1)
                if re.search(rb"<w:rPr\b[^>]*>", value):
                    if re.search(rb"<w:color\b[^>]*/>", value):
                        return re.sub(rb"<w:color\b[^>]*/>", color, value, count=1)
                    return re.sub(rb"(<w:rPr\b[^>]*>)", rb"\1" + color, value, count=1)
                return re.sub(rb"(<w:r\b[^>]*>)", rb"\1" + b"<w:rPr>" + color + b"</w:rPr>", value, count=1)

            return run_pattern.sub(white_text, cell)

        return cell_pattern.sub(style_cell, content)

    parts = template_parts or read_docx_template_parts(template_path)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as destination:
        for info, original_content in parts:
            content = original_content
            if info.filename == "word/document.xml":
                content = apply_reference_table_style(content)
                content = fix_new_report_fields(content)
                content = field_pattern.sub(replace_field, content)
                def replace_simple_field(match: re.Match[bytes]) -> bytes:
                    instruction_match = re.search(rb'\bw:instr="([^"]*)"', match.group("attributes"))
                    if not instruction_match:
                        return match.group(0)
                    instruction = instruction_match.group(1).decode("utf-8", errors="ignore")
                    field = re.search(r'MERGEFIELD\s+"?([^"\\ ]+)', instruction)
                    if not field:
                        return match.group(0)
                    replacement = escape(values.get(field.group(1), "")).encode("utf-8")
                    result, changed = text_pattern.subn(
                        lambda text: text.group(1) + replacement + text.group(3),
                        match.group("result"),
                        count=1,
                    )
                    if not changed:
                        return match.group(0)
                    return (
                        b"<w:fldSimple" + match.group("attributes") + b">"
                        + result + b"</w:fldSimple>"
                    )
                content = simple_field_pattern.sub(replace_simple_field, content)
                content = content.replace(b">Fourth</w:t>", f">{quarter_names[period]}</w:t>".encode("utf-8"))
                content = re.sub(
                    rb">20\d{2}-20\d{2}</w:t>",
                    f">{escape(values.get('ACADEMIC_YEAR', ''))}</w:t>".encode("utf-8"),
                    content,
                )
            destination.writestr(info, content)


def install_embedded_report_fonts(template_path: Path, font_dir: Path) -> int:
    """Extract fonts embedded by Word so LibreOffice uses the template faces."""
    main_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    with zipfile.ZipFile(template_path) as package:
        if "word/fontTable.xml" not in package.namelist() or "word/_rels/fontTable.xml.rels" not in package.namelist():
            return 0
        fonts = ET.fromstring(package.read("word/fontTable.xml"))
        relationships = ET.fromstring(package.read("word/_rels/fontTable.xml.rels"))
        targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in relationships.findall(f"{{{package_ns}}}Relationship")}
        font_dir.mkdir(parents=True, exist_ok=True)
        written = 0
        for font in fonts.findall(f"{{{main_ns}}}font"):
            for embedded in font:
                style = embedded.tag.rsplit("}", 1)[-1]
                if not style.startswith("embed"):
                    continue
                rel_id = embedded.attrib.get(f"{{{rel_ns}}}id")
                font_key = embedded.attrib.get(f"{{{main_ns}}}fontKey")
                target = targets.get(rel_id or "")
                if not target or not font_key:
                    continue
                package_path = posixpath.normpath(posixpath.join("word", target))
                if not package_path.startswith("word/") or package_path not in package.namelist():
                    continue
                data = bytearray(package.read(package_path))
                try:
                    key = uuid.UUID(font_key.strip("{}")).bytes_le[::-1]
                except ValueError:
                    continue
                for index in range(min(32, len(data))):
                    data[index] ^= key[index % len(key)]

                # OpenType fsType restricted-license and bitmap-only bits.
                if data[:4] not in (b"\x00\x01\x00\x00", b"OTTO") or len(data) < 12:
                    continue
                table_count = int.from_bytes(data[4:6], "big")
                fs_type = 0
                for table_index in range(table_count):
                    record = 12 + table_index * 16
                    if record + 16 > len(data):
                        break
                    if data[record:record + 4] == b"OS/2":
                        offset = int.from_bytes(data[record + 8:record + 12], "big")
                        if offset + 10 <= len(data):
                            fs_type = int.from_bytes(data[offset + 8:offset + 10], "big")
                        break
                if fs_type & (0x0002 | 0x0200):
                    continue
                extension = ".otf" if data[:4] == b"OTTO" else ".ttf"
                filename = f"{written:02d}-{style}{extension}"
                (font_dir / filename).write_bytes(data)
                written += 1
        return written


def convert_word_reports_to_pdf(reports_dir: Path, template_path: Path) -> None:
    """Convert one report at a time to keep the worker's peak memory bounded."""
    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")
    if libreoffice:
        documents = sorted(reports_dir.glob("*.docx"))
        if not documents:
            raise ProcessingError("No student report documents were created.")
        # LibreOffice can retain every document supplied on one command line.
        # A separate temporary profile and process for each student has a much
        # lower peak RAM requirement on Render's small instances.
        font_home = Path(tempfile.mkdtemp(prefix="mlcis-font-home-"))
        font_dir = font_home / ".local" / "share" / "fonts"
        try:
            embedded_font_count = install_embedded_report_fonts(template_path, font_dir)
            process_env = os.environ.copy()
            process_env["HOME"] = str(font_home)
            fc_cache = shutil.which("fc-cache")
            if embedded_font_count and fc_cache:
                subprocess.run(
                    [fc_cache, "-f", str(font_dir)], capture_output=True, text=True,
                    timeout=30, env=process_env,
                )
            for document in documents:
                report_card_memory(f"before-lo:{document.name}")
                profile_dir = Path(tempfile.mkdtemp(prefix="mlcis-libreoffice-"))
                command = [
                    libreoffice,
                    # ``Path.as_uri()`` already returns file:///tmp/... . Adding
                    # another file:// prefix produces an invalid profile URL.
                    f"-env:UserInstallation={profile_dir.as_uri()}",
                    "--headless", "--nologo", "--nofirststartwizard", "--norestore",
                    "--convert-to", "pdf:writer_pdf_Export",
                    "--outdir", str(reports_dir), str(document),
                ]
                try:
                    completed = subprocess.run(command, capture_output=True, text=True, timeout=90, env=process_env)
                except subprocess.TimeoutExpired as error:
                    raise ProcessingError(
                        f"PDF export timed out for {document.name}. Please try generating the student cards again."
                    ) from error
                finally:
                    shutil.rmtree(profile_dir, ignore_errors=True)
                if completed.returncode != 0 or not document.with_suffix(".pdf").exists():
                    detail = (completed.stderr or completed.stdout or "LibreOffice could not export the PDF.").strip()
                    raise ProcessingError(f"PDF export failed for {document.name}: {detail[:260]}")
                # Keep only finished PDFs on disk while the rest are converted.
                # This limits page-cache pressure on small Render instances.
                document.unlink(missing_ok=True)
                release_memory()
                report_card_memory(f"after-lo:{document.name}")
        finally:
            shutil.rmtree(font_home, ignore_errors=True)
    elif os.name == "nt":
        script = Path(__file__).with_name("word_to_pdf.ps1")
        command = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(script), str(reports_dir)]
        completed = subprocess.run(command, capture_output=True, text=True, timeout=180)
    else:
        raise ProcessingError(
            "PDF conversion is unavailable on this server. Install LibreOffice Writer to generate report cards as PDF."
        )
    expected = list(reports_dir.glob("*.docx"))
    if not libreoffice and (completed.returncode != 0 or any(not document.with_suffix(".pdf").exists() for document in expected)):
        detail = (completed.stderr or completed.stdout or "Microsoft Word could not export the PDF.").strip()
        raise ProcessingError(f"PDF export failed: {detail[:300]}")


@contextmanager
def libreoffice_report_exporter(template_path: Path):
    """Prepare one reusable font environment and export one DOCX at a time."""
    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not libreoffice:
        yield None
        return

    font_home = Path(tempfile.mkdtemp(prefix="mlcis-font-home-"))
    font_dir = font_home / ".local" / "share" / "fonts"
    try:
        embedded_font_count = install_embedded_report_fonts(template_path, font_dir)
        process_env = os.environ.copy()
        process_env["HOME"] = str(font_home)
        fc_cache = shutil.which("fc-cache")
        if embedded_font_count and fc_cache:
            subprocess.run(
                [fc_cache, "-f", str(font_dir)], capture_output=True, text=True,
                timeout=30, env=process_env,
            )

        def export_one(document: Path) -> None:
            reports_dir = document.parent
            report_card_memory(f"before-lo:{document.name}")
            profile_dir = Path(tempfile.mkdtemp(prefix="mlcis-libreoffice-"))
            command = [
                libreoffice,
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--headless", "--nologo", "--nofirststartwizard", "--norestore",
                "--convert-to", "pdf:writer_pdf_Export",
                "--outdir", str(reports_dir), str(document),
            ]
            try:
                completed = subprocess.run(
                    command, capture_output=True, text=True, timeout=90, env=process_env,
                )
            except subprocess.TimeoutExpired as error:
                raise ProcessingError(
                    f"PDF export timed out for {document.name}. Please try generating the student cards again."
                ) from error
            finally:
                shutil.rmtree(profile_dir, ignore_errors=True)
            if completed.returncode != 0 or not document.with_suffix(".pdf").exists():
                detail = (completed.stderr or completed.stdout or "LibreOffice could not export the PDF.").strip()
                raise ProcessingError(f"PDF export failed for {document.name}: {detail[:260]}")
            document.unlink(missing_ok=True)
            release_memory()
            report_card_memory(f"after-lo:{document.name}")

        yield export_one
    finally:
        shutil.rmtree(font_home, ignore_errors=True)


def apply_report_card_branding(pdf_path: Path, template_path: Path, grade: int) -> None:
    """Restore the PL header, watermark, and footer artwork after Writer export."""
    if grade <= 3:
        group = "g1-g3"
    elif grade <= 6:
        group = "g4-g6"
    elif grade <= 9:
        group = "g7-g9"
    else:
        return
    artwork = template_path.parent / "assets" / f"{group}-branding.pdf"
    if not artwork.is_file():
        return

    temporary_pdf = pdf_path.with_suffix(".branded.pdf")
    command = [
        "qpdf",
        str(pdf_path),
        "--underlay",
        str(artwork),
        "--from=",
        "--repeat=1",
        "--",
        str(temporary_pdf),
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=90)
    except subprocess.TimeoutExpired as error:
        temporary_pdf.unlink(missing_ok=True)
        raise ProcessingError("PDF branding timed out. Please generate the report cards again.") from error
    if completed.returncode != 0 or not temporary_pdf.is_file():
        temporary_pdf.unlink(missing_ok=True)
        detail = (completed.stderr or completed.stdout or "qpdf could not apply the report-card artwork.").strip()
        raise ProcessingError(f"PDF branding failed: {detail[:260]}")
    temporary_pdf.replace(pdf_path)


def safe_filename(value: str) -> str:
    return re.sub(r"[<>:\\/?*\"|]", "_", value).strip(" .") or "student"


def pdf_report_font_archive():
    """Return the font archive used to place Khmer and Latin data on PDF cards."""
    import fitz

    font_roots = [Path("/usr/share/fonts/truetype"), Path("/System/Library/Fonts/Supplemental")]
    windows_fonts = os.environ.get("WINDIR")
    if windows_fonts:
        font_roots.append(Path(windows_fonts) / "Fonts")
    font_roots.append(Path(settings.BASE_DIR) / "assets" / "fonts")
    font_roots = [root for root in font_roots if root.is_dir()]

    def find_fonts(*names: str) -> list[Path]:
        for name in names:
            matches = [candidate for root in font_roots for candidate in root.rglob(name)]
            if matches:
                return matches
        return []

    khmer_fonts = find_fonts(
        "KhmerOSbattambang.ttf", "Khmer Sangam MN.ttf", "Khmer UI.ttf",
        "NotoSansKhmer-Regular.ttf",
    )
    latin_fonts = find_fonts("NotoSerif-Regular.ttf", "Times New Roman.ttf", "Times.ttf")
    latin_bold_fonts = find_fonts("NotoSerif-Bold.ttf", "Times New Roman Bold.ttf", "Times Bold.ttf")
    if not khmer_fonts or not latin_fonts or not latin_bold_fonts:
        raise ProcessingError("The PDF report-card fonts are missing from the server.")
    khmer_path = khmer_fonts[0]
    latin_path = latin_fonts[0]
    bold_path = latin_bold_fonts[0]
    font_root = Path(os.path.commonpath([
        str(khmer_path.parent), str(latin_path.parent), str(bold_path.parent),
    ]))
    css = (
        "@font-face{font-family:KhmerCard;src:url('%s');}"
        "@font-face{font-family:CardSerif;src:url('%s');}"
        "@font-face{font-family:CardSerif;src:url('%s');font-weight:bold;}"
    ) % (
        khmer_path.relative_to(font_root).as_posix(),
        latin_path.relative_to(font_root).as_posix(),
        bold_path.relative_to(font_root).as_posix(),
    )
    return fitz.Archive(str(font_root)), css, khmer_path, latin_path, bold_path


def generate_teacher_comment_pdfs(
    template_path: Path,
    output_dir: Path,
    students: list[Student],
    grade: int,
) -> None:
    """Fill the supplied PL comment form without changing its original artwork."""
    import fitz

    if not template_path.is_file():
        raise ProcessingError("The PL Teacher Comment PDF template is missing.")
    config = load_grade_config(grade)
    template = fitz.open(template_path)
    try:
        subject_positions: dict[str, tuple[int, float]] = {}
        # The source PDF places each subject heading above its three comment
        # fields. Match the English heading text so page layout stays intact.
        explicit_names = {
            "english_math": ("mathematics",),
            "english_science": ("science",),
            "khmer_math": ("khmathematics", "khmath"),
            "khmer_public_speaking": ("khpublicspeaking", "publicspeaking"),
            "khmer_social_studies": ("khsocialstudies", "socialstudies"),
            "khmer_science": ("khscience",),
            "khmer_physics": ("khphysics",),
            "khmer_chemistry": ("khchemistry",),
            "khmer_biology": ("khbiology",),
            "khmer_values_education": ("valueedu", "valueseducation"),
            "khmer_earth_science": ("khearthscience", "earthscience"),
            "khmer_geography": ("khgeography", "geography"),
            "khmer_history": ("khhistory", "history"),
            "khmer_dictation": ("khmerdictation",),
            "khmer_essays": ("khmeressays",),
            "khmer_reading": ("khmerreading",),
            "khmer_calligraphy": ("khmercalligraphy",),
            "sport": ("sports",),
            "health_education": ("healtheducation",),
            "robothink": ("robotics",),
            "arts": ("arts",),
            "techbot_coding": ("techbotcoding",),
            "project_based": ("projectbase", "projectbased"),
            "english_grammar": ("grammar",),
        }

        def normalise(value: str) -> str:
            return "".join(character for character in value.casefold() if character.isalnum())

        for page_index, page in enumerate(template):
            for block in page.get_text("dict")["blocks"]:
                if "lines" not in block:
                    continue
                for line in block["lines"]:
                    spans = line.get("spans", [])
                    text = "".join(span.get("text", "") for span in spans)
                    normalized = normalise(text)
                    if not normalized:
                        continue
                    y = min((span["bbox"][1] for span in spans), default=0)
                    for subject in config.subjects:
                        if subject.key in subject_positions:
                            continue
                        aliases = explicit_names.get(subject.key, ())
                        if not aliases:
                            aliases = tuple(
                                normalise(name)
                                for name in (subject.label, subject.source_subject, *subject.source_aliases)
                                if len(normalise(name)) >= 5
                            )
                        if any(alias and alias in normalized for alias in aliases):
                            subject_positions[subject.key] = (page_index, y)

        missing = [subject.label for subject in config.subjects if subject.key not in subject_positions]
        if missing:
            raise ProcessingError(
                "Teacher Comment PDF is missing subject sections for: " + ", ".join(missing)
            )

        def nearest_label(rectangles, after_y):
            choices = [rect for rect in rectangles if rect.y0 > after_y and rect.y0 < after_y + 220]
            return min(choices, key=lambda rect: rect.y0) if choices else None

        comment_layouts: dict[str, tuple[Any, Any, Any, Any, float, float]] = {}
        for subject in config.subjects:
            page_index, heading_y = subject_positions[subject.key]
            page = template[page_index]
            achievement = page.search_for("Achievement")
            attitude = page.search_for("Attitude")
            improve = page.search_for("Area to improve")
            teacher = page.search_for("Teacher’s Name") or page.search_for("Teacher's Name")
            ach_label = nearest_label(achievement, heading_y)
            attitude_label = nearest_label(attitude, heading_y)
            improve_label = nearest_label(improve, heading_y)
            teacher_label = nearest_label(teacher, max(0, heading_y - 80))
            if not (ach_label and attitude_label and improve_label):
                continue

            centers = [rect.y0 + rect.height / 2 for rect in (ach_label, attitude_label, improve_label)]
            min_x = max(rect.x1 for rect in (ach_label, attitude_label, improve_label)) + 4
            vertical_lines: dict[int, set[int]] = {}

            def consider_vertical(x0: float, y0: float, x1: float, y1: float) -> None:
                if abs(x1 - x0) > 1.0 or abs(y1 - y0) < 12:
                    return
                x = (x0 + x1) / 2
                if x <= min_x or x >= page.rect.width - 45:
                    return
                key = round(x)
                top, bottom = sorted((y0, y1))
                for row_index, center in enumerate(centers):
                    if top - 3 <= center <= bottom + 3:
                        vertical_lines.setdefault(key, set()).add(row_index)

            for drawing in page.get_drawings():
                for item in drawing.get("items", ()):
                    if item[0] == "l":
                        first, second = item[1], item[2]
                        consider_vertical(first.x, first.y, second.x, second.y)
                    elif item[0] == "re":
                        rect = item[1]
                        consider_vertical(rect.x0, rect.y0, rect.x0, rect.y1)
                        consider_vertical(rect.x1, rect.y0, rect.x1, rect.y1)
            divider_candidates = [x for x, rows in vertical_lines.items() if len(rows) >= 2]
            divider_x = min(divider_candidates, key=lambda x: (abs(x - 178), x)) if divider_candidates else 170
            comment_left = min(page.rect.width - 35, divider_x + 8)
            following_subject_y = min(
                (y for other_page, y in subject_positions.values() if other_page == page_index and y > heading_y),
                default=min(page.rect.height - 30, heading_y + 230),
            )
            comment_layouts[subject.key] = (
                ach_label, attitude_label, improve_label, teacher_label,
                comment_left, following_subject_y,
            )

        font_archive, font_css, _, _, _ = pdf_report_font_archive()
        for student_index, student in enumerate(students):
            document = fitz.open(template_path)
            first_page = document[0]
            grade_box = (527.9, 114.09, 575, 133.09) if grade <= 3 else (532, 114, 575, 133)
            header_values = (
                ("Ref. No", student.number or student_index + 1, (118, 95, 190, 112)),
                ("Student Name", student.english_name, (158, 114, 440, 133)),
                ("Grade", student.card_fields.get("GRADE_LABEL", str(grade)), grade_box),
            )
            if grade <= 3:
                # The G1-G3 comment PDF has a sample "1" printed in the
                # Grade field. Cover that static digit before writing the
                # current grade/section from the scoring workbook.
                first_page.draw_rect(
                    fitz.Rect(527, 116.5, 536, 129.5),
                    color=None, fill=(1, 1, 1), overlay=True,
                )
            for label, value, box in header_values:
                first_page.insert_textbox(
                    fitz.Rect(*box), str(value), fontname="Times-Roman",
                    fontsize=11 if label == "Student Name" else 10,
                    color=(0, 0, 0), overlay=True,
                )

            for subject in config.subjects:
                page_index, _ = subject_positions[subject.key]
                page = document[page_index]
                layout = comment_layouts.get(subject.key)
                if not layout:
                    continue
                ach_label, attitude_label, improve_label, teacher_label, comment_left, following_subject_y = layout

                def draw_comment(value: str, box, size: float = 13.0) -> None:
                    if not value:
                        return
                    bounds = fitz.Rect(box)
                    if any("\u1780" <= character <= "\u17ff" for character in value):
                        css = (
                            font_css
                            + f"html,body,div{{margin:0;padding:2pt 5pt 1pt 5pt;box-sizing:border-box;font-family:KhmerCard;font-size:{size}pt;line-height:1.0;color:#000;}}"
                        )
                        page.insert_htmlbox(
                            bounds, f"<div>{escape(value)}</div>", css=css,
                            archive=font_archive, scale_low=0.9, overlay=True,
                        )
                    else:
                        page.insert_textbox(
                            bounds, value, fontname="Times-Roman", fontsize=size,
                            lineheight=1.1, color=(0, 0, 0), overlay=True,
                        )

                ach_value, attitude_value, improve_value, teacher_value = student.teacher_comments.get(
                    subject.key, ("", "", "", "")
                )
                # The left table column contains the printed bilingual labels;
                # comments belong in the empty wide cell to their right.
                values = (
                    (ach_value, fitz.Rect(comment_left, ach_label.y0 - 1, 570, attitude_label.y0 - 8)),
                    (attitude_value, fitz.Rect(comment_left, attitude_label.y0 - 1, 570, improve_label.y0 - 8)),
                )
                improve_box = fitz.Rect(comment_left, improve_label.y0 - 1, 570, max(improve_label.y0 + 15, following_subject_y - 10))
                for value, box in (*values, (improve_value, improve_box)):
                    draw_comment(value, box)
                if teacher_value and teacher_label:
                    teacher_top = teacher_label.y0 + 1.85
                    teacher_bottom = teacher_label.y1 + 10
                    if any("\u1780" <= character <= "\u17ff" for character in teacher_value):
                        # Khmer glyphs in the selected font have taller line
                        # metrics than the template's KhmerOS label. Center
                        # their text box against that label's visual row.
                        teacher_top -= 4.3
                        teacher_bottom -= 4.3
                    draw_comment(
                        teacher_value,
                        fitz.Rect(teacher_label.x1 + 9, teacher_top, 565, teacher_bottom),
                        size=11,
                    )

            student_name = safe_filename(student.english_name)
            document.save(output_dir / f"{student_index + 1:02d}-{student_name}-Teacher Comment.pdf", garbage=1, deflate=True)
            document.close()
            release_memory()
    finally:
        template.close()


def append_teacher_comments_to_report_cards(
    reports_dir: Path,
    comments_dir: Path,
    students: list[Student],
) -> None:
    """Append each student's comment-template pages to their report-card PDF."""
    import fitz

    try:
        for index, student in enumerate(students):
            stem = f"{index + 1:02d}-{safe_filename(student.english_name)}"
            report_path = reports_dir / f"{stem}.pdf"
            comment_path = comments_dir / f"{stem}-Teacher Comment.pdf"
            if not report_path.is_file() or not comment_path.is_file():
                raise ProcessingError(f"Could not join the report card and Teacher Comment for {student.english_name}.")
            merged_path = reports_dir / f"{stem}.combined.pdf"
            with fitz.open(report_path) as report, fitz.open(comment_path) as comments:
                report.insert_pdf(comments)
                report.save(merged_path, garbage=1, deflate=True)
            merged_path.replace(report_path)
            release_memory()
    finally:
        shutil.rmtree(comments_dir, ignore_errors=True)


def generate_pdf_report_cards(
    template_path: Path,
    job_dir: Path,
    uploads: list[SubjectUpload],
    academic_year: str,
    period: str,
    grade: int,
    teacher_comment_template: Path | None = None,
) -> tuple[Path, int, str, str | None]:
    """Fill the supplied blank PDF directly, preserving its original page art."""
    import fitz

    if not uploads or not uploads[0].students:
        raise ProcessingError("No students are available for report-card generation.")

    student_count = len(uploads[0].students)
    class_label = report_class_label(uploads, grade)
    reports_dir = job_dir / "student-report-cards"
    shutil.rmtree(reports_dir, ignore_errors=True)
    reports_dir.mkdir(parents=True, exist_ok=True)
    font_archive, font_css, khmer_font, latin_font, latin_bold_font = pdf_report_font_archive()
    latin_measure_fonts = {
        "cardserif": fitz.Font(fontfile=str(latin_font)),
        "cardserifbold": fitz.Font(fontfile=str(latin_bold_font)),
    }
    config = load_grade_config(grade)

    # Text bounds read from the blank G1-G3 PDF (A4, points from top-left).
    page_height = 841.70
    left_rows = [
        (499.62, 11.07), (481.49, 11.07), (463.39, 11.07),
        (445.29, 11.07), (427.19, 11.07), (409.61, 9.96),
        (390.99, 11.07), (372.89, 11.07), (354.79, 11.07),
    ]
    right_rows = [
        (519.92, 11.07), (502.42, 11.07), (484.92, 11.07),
        (467.39, 11.07), (449.89, 11.07), (432.39, 11.07),
        (414.89, 11.07), (397.39, 11.07),
    ]

    def draw_value(page, value, rect, *, align="left", khmer=False, bold=False, size=10.5, color=(0, 0, 0), y_shift=0.0):
        if value in (None, ""):
            return
        bounds = fitz.Rect(*rect)
        bounds.y0 += y_shift
        bounds.y1 += y_shift
        if grade <= 3:
            # The newly supplied G1-G3 PDF moves the printed card contents
            # upward by about six points compared with the previous artwork.
            bounds.y0 -= 6.0
            bounds.y1 -= 6.0
        if khmer:
            # Use Story/HarfBuzz for Khmer shaping. This is only needed for the
            # Khmer name; Latin values use insert_textbox and reuse page fonts.
            safe_value = escape(str(value))
            css = (
                font_css
                + f"html,body,div{{margin:0;padding:0;font-family:KhmerCard;font-size:{size}pt;"
                + f"line-height:1.8;text-align:{align};color:rgb({int(color[0]*255)},{int(color[1]*255)},{int(color[2]*255)});}}"
            )
            # Khmer vowel/diacritic marks can extend above the font's nominal
            # line box. Give the name room above and below so its first glyph
            # is not clipped by the template's tight metadata rectangle.
            bounds.y0 -= 2.5
            bounds.y1 += 3.5
            page.insert_htmlbox(
                bounds, f"<div>{safe_value}</div>", css=css, archive=font_archive,
                scale_low=0.85, overlay=True,
            )
            return

        font_name = "cardserifbold" if bold else "cardserif"
        font_file = latin_bold_font if bold else latin_font
        page.insert_font(fontname=font_name, fontfile=str(font_file))
        text = str(value)
        measure_font = latin_measure_fonts[font_name]
        text_width = measure_font.text_length(text, fontsize=size)
        if text_width > bounds.width:
            size *= bounds.width / text_width * 0.96
        # On the production Linux font files, textbox line metrics are taller
        # than the font metrics on macOS. Keep the same top edge and allow
        # enough space below it; otherwise insert_textbox silently writes
        # nothing when the template's original cell is only 14 points high.
        bounds.y1 = bounds.y0 + max(bounds.height, size * 2.5)
        text_align = {
            "left": fitz.TEXT_ALIGN_LEFT,
            "center": fitz.TEXT_ALIGN_CENTER,
            "right": fitz.TEXT_ALIGN_RIGHT,
        }.get(align, fitz.TEXT_ALIGN_LEFT)
        spare_height = page.insert_textbox(
            bounds, text, fontname=font_name, fontsize=size,
            align=text_align, color=color, overlay=True,
        )
        if spare_height < 0:
            bounds.y1 = bounds.y0 + max(bounds.height, size * 4)
            spare_height = page.insert_textbox(
                bounds, text, fontname=font_name, fontsize=size * 0.9,
                align=text_align, color=color, overlay=True,
            )
        if spare_height < 0:
            raise ProcessingError(f"Could not place {text!r} on the PDF report card.")

    def row_box(baseline_y: float, text_height: float, x0: float, x1: float):
        top = page_height - baseline_y - text_height - 0.5
        return (x0, top, x1, top + 14.0)

    if grade >= 4:
        # Coordinates are read from the supplied G4-G6 and G7-G9 PDFs.
        # The PDF page itself remains the artwork; this branch writes only
        # student data into the existing blank cells.
        if grade <= 6:
            left_keys = [subject.key for subject in config.subjects if subject.key in report_subject_groups(config)[0]]
            right_keys = [
                "english", "english_math", "english_science", "chinese",
                "computer", "robothink", "english_grammar",
            ]
            left_bounds = [
                (303.0, 317.8), (317.8, 332.5), (332.5, 347.2),
                (347.2, 362.0), (362.0, 376.8), (376.8, 395.6),
                (395.6, 410.4), (410.4, 425.1), (425.1, 439.9),
            ]
            right_bounds = [
                (303.9, 321.4), (321.4, 338.9), (338.9, 356.4),
                (356.4, 373.9), (373.9, 391.4), (391.4, 408.9), (408.9, 426.85),
            ]
            left_cols = ((177.0, 218.4), (218.9, 260.4), (260.9, 302.5))
            right_cols = ((454.2, 497.3), (497.8, 536.5), (537.0, 576.1))
            left_average = ((439.9, 463.4), 177.0, (218.4, 260.4, 302.5))
            right_average = ((426.85, 443.85), 454.2, (497.3, 536.5, 576.1))
            summary_x = (210.4, 299.5)
            summary_tops = (479.5, 497.5, 514.0, 530.0, 548.0, 566.0)
            attendance_bounds = [
                (609.57, 624.07), (624.07, 638.57), (638.57, 653.07),
                (653.07, 667.60), (667.60, 682.10), (682.10, 698.80),
            ]
            attendance_x = (215.5, 291.5)
            metadata_rects = {
                "ref": (84, 185, 130, 198), "khmer_year": (88, 201, 190, 216),
                "khmer_name": (88, 214, 240, 229), "khmer_id": (88, 229, 180, 244),
                "year": (392, 200, 490, 216), "name": (390, 213, 490, 229),
                "id": (390, 226, 490, 242), "grade": (555, 200, 590, 216),
                "group": (555, 213, 590, 229), "sex": (555, 226, 590, 242),
            }
        else:
            left_keys = [subject.key for subject in config.subjects if subject.key in report_subject_groups(config)[0]]
            right_keys = [
                "english", "english_math", "english_science", "chinese",
                "computer", "techbot_coding", "project_based",
            ]
            left_bounds = [
                (300.73, 316.23), (316.23, 331.72), (331.72, 347.22),
                (347.22, 362.75), (362.75, 378.25), (378.25, 393.75),
                (393.75, 409.15), (409.15, 428.05), (428.05, 445.75),
                (445.75, 461.25), (461.25, 478.95), (478.95, 497.05),
            ]
            right_bounds = [
                (302.82, 318.30), (318.30, 333.80), (333.80, 349.20),
                (349.20, 364.80), (364.80, 380.20), (380.20, 399.20), (399.20, 418.55),
            ]
            left_cols = ((179.4, 224.0), (224.4, 260.0), (260.5, 296.0))
            right_cols = ((439.6, 486.4), (486.9, 525.5), (526.0, 565.1))
            left_average = ((497.05, 521.15), 179.4, (224.0, 260.0, 296.0))
            right_average = ((418.55, 445.85), 439.6, (486.4, 525.5, 565.1))
            summary_x = (224.1, 288.1)
            summary_tops = (529.0, 546.5, 564.0, 581.5, 599.0, 616.0)
            attendance_bounds = [
                (664.28, 681.57), (681.57, 698.98), (698.98, 716.37),
                (716.37, 733.67), (733.67, 751.08), (751.08, 768.38),
            ]
            attendance_x = (221.1, 284.9)
            metadata_rects = {
                "ref": (122, 180, 205, 198), "khmer_year": (74, 199, 200, 217),
                "khmer_name": (74, 214, 220, 232), "khmer_id": (74, 230, 190, 248),
                "year": (365, 204, 480, 220), "name": (355, 217, 480, 233),
                "id": (355, 230, 480, 246), "grade": (540, 204, 580, 220),
                "group": (540, 217, 580, 233), "sex": (540, 230, 580, 246),
            }

        if len(left_keys) != len(left_bounds) or len(right_keys) != len(right_bounds):
            grade_group = "G4-G6" if grade <= 6 else "G7-G9"
            raise ProcessingError(f"The {grade_group} PDF subject rows do not match the scoring configuration.")
        if any(key not in config.mapping_by_key for key in (*left_keys, *right_keys)):
            raise ProcessingError("The PDF template subject list does not match the scoring configuration.")

        summary_fields = (
            "OVERALL_AVERAGE", "OVERALL_GRADE", "GPA", "TOTAL_CREDITS", "RANK", "CLASS_SIZE",
        )
        attendance_fields = (
            "ATTENDANCE_TOTAL_SCHOOL_DAYS", "ATTENDANCE_EXCUSED_ABSENCES",
            "ATTENDANCE_UNEXCUSED_ABSENCES", "ATTENDANCE_TOTAL_ABSENCES",
            "ATTENDANCE_TIMES_TARDY", "ATTENDANCE_OVERALL_PRESENCE",
        )

        def data_box(row_bounds, x0, x1, *, font_size=9.5):
            top, bottom = row_bounds
            height = min(bottom - top, font_size + 3.0)
            return (x0, top + max(1.0, (bottom - top - height) / 2), x1, top + max(1.0, (bottom - top - height) / 2) + height)

        for index in range(student_count):
            card_started = time.perf_counter()
            values = report_values(index, uploads, academic_year, grade)
            output = reports_dir / f"{index + 1:02d}-{safe_filename(values.get('STUDENT_NAME', 'student'))}.pdf"
            document = fitz.open(template_path)
            page = document[0]
            if grade <= 6:
                # The PL G4-G6 artwork contains a sample "2" after Ref. No.
                # Remove only that printed digit before drawing the student's
                # actual reference number (the other branch templates are blank).
                page.draw_rect(
                    fitz.Rect(87.3, 184.5, 94.0, 198.0),
                    color=None, fill=(1, 1, 1), overlay=True,
                )
            for field, rect in metadata_rects.items():
                val = {
                    "ref": values.get("F1"), "khmer_year": academic_year,
                    "khmer_name": values.get("KHMER_NAME"), "khmer_id": values.get("STUDENT_ID"),
                    "year": academic_year, "name": values.get("STUDENT_NAME"),
                    "id": values.get("STUDENT_ID"), "grade": values.get("GRADE_LABEL", str(grade)),
                    "group": values.get("GROUP"), "sex": values.get("SEX"),
                }[field]
                metadata_y_shifts = {
                    # Match the label baselines measured from the supplied
                    # G7-G9 PDF. Textbox metrics put these values off-row when
                    # using the template's original tight rectangles.
                    "ref": 3.4,
                    "khmer_year": 1.36,
                    # insert_htmlbox adds the Khmer font's ascent/line-height
                    # inside the rectangle. Start the box lower so the name's
                    # shaped-text baseline matches the printed Khmer label.
                    "khmer_name": 1.25,
                    "khmer_id": 3.3,
                    "name": 0.7,
                } if grade >= 7 else {}
                rect = list(rect)
                if field == "ref" and grade >= 7:
                    rect[0] += 4.0
                draw_value(
                    page, val, rect, khmer=field == "khmer_name",
                    bold=field in {"year", "name", "id"}, size=10.5,
                    y_shift=metadata_y_shifts.get(field, 0),
                )

            for key, bounds in zip(left_keys, left_bounds):
                row_height = bounds[1] - bounds[0]
                for (x0, x1), suffix in zip(left_cols, ("SCORE", "GRADE", "CREDIT")):
                    draw_value(page, values.get(f"SUBJECT_{key}_{suffix}"), data_box(bounds, x0, x1, font_size=9.2), align="center", size=9.2)
            for key, bounds in zip(right_keys, right_bounds):
                for (x0, x1), suffix in zip(right_cols, ("SCORE", "GRADE", "CREDIT")):
                    draw_value(page, values.get(f"SUBJECT_{key}_{suffix}"), data_box(bounds, x0, x1, font_size=9.2), align="center", size=9.2)

            for bounds, start_x, boundaries, fields in (
                (left_average[0], left_average[1], left_average[2], ("AVERAGE_KHMER", "AVERAGE_GRADE_KHMER", "CREDITS_KHMER")),
                (right_average[0], right_average[1], right_average[2], ("AVERAGE_ENGLISH", "AVERAGE_GRADE_ENGLISH", "CREDITS_ENGLISH")),
            ):
                for x0, x1, field in zip((start_x, boundaries[0], boundaries[1]), boundaries, fields):
                    draw_value(
                        page, values.get(field), data_box(bounds, x0, x1, font_size=9.8),
                        align="center", bold=True, size=9.8, color=(1, 1, 1), y_shift=3,
                    )

            for top, field in zip(summary_tops, summary_fields):
                draw_value(
                    page, values.get(field), (summary_x[0], top, summary_x[1], top + 12),
                    align="center", bold=True, size=10,
                    y_shift=3 if field in {"OVERALL_AVERAGE", "OVERALL_GRADE", "GPA"} else 0,
                )
            for bounds, field in zip(attendance_bounds, attendance_fields):
                draw_value(page, values.get(field), data_box(bounds, attendance_x[0], attendance_x[1], font_size=9), align="center", size=9)

            document.save(output, garbage=1, deflate=True)
            document.close()
            del values
            release_memory()
            print(
                f"[report-card-timing] phase=student-card student={index + 1}/{student_count} "
                f"seconds={time.perf_counter() - card_started:.2f}",
                flush=True,
            )

        if teacher_comment_template:
            comment_dir = reports_dir / "teacher-comments"
            comment_dir.mkdir(parents=True, exist_ok=True)
            students = uploads[0].students
            comment_started = time.perf_counter()
            generate_teacher_comment_pdfs(teacher_comment_template, comment_dir, students, grade)
            print(
                f"[report-card-timing] phase=teacher-comments seconds={time.perf_counter() - comment_started:.2f}",
                flush=True,
            )
            merge_started = time.perf_counter()
            append_teacher_comments_to_report_cards(reports_dir, comment_dir, students)
            print(
                f"[report-card-timing] phase=append-comments seconds={time.perf_counter() - merge_started:.2f}",
                flush=True,
            )
        uploads.clear()
        archive_started = time.perf_counter()
        archive_base = job_dir / Path(reports_filename(grade, class_label)).stem
        archive = Path(shutil.make_archive(str(archive_base), "zip", reports_dir))
        print(
            f"[report-card-timing] phase=zip seconds={time.perf_counter() - archive_started:.2f}",
            flush=True,
        )
        return archive, student_count, "PDF", None

    left_keys = [subject.key for subject in config.subjects if subject.key in report_subject_groups(config)[0]]
    right_keys = [
        "english", "english_math", "english_science", "chinese",
        "computer", "robothink", "english_grammar", "arts",
    ]
    if len(left_keys) != len(left_rows) or any(key not in config.mapping_by_key for key in right_keys):
        raise ProcessingError("The G1-G3 PDF template does not match the configured subject list.")

    for index in range(student_count):
        card_started = time.perf_counter()
        values = report_values(index, uploads, academic_year, grade)
        output = reports_dir / f"{index + 1:02d}-{safe_filename(values.get('STUDENT_NAME', 'student'))}.pdf"
        document = fitz.open(template_path)
        page = document[0]

        # Student identifiers and academic details.
        draw_value(page, values.get("F1"), (78, 184, 128, 201), align="left", size=11)
        draw_value(page, academic_year, (88, 200, 190, 216), align="left", khmer=True, bold=True)
        draw_value(page, values.get("KHMER_NAME"), (88, 213, 230, 230), align="left", khmer=True, y_shift=-1.2)
        draw_value(page, values.get("STUDENT_ID"), (88, 227, 178, 244), align="left", size=11)
        draw_value(page, academic_year, (389, 199, 495, 216), align="left", bold=True)
        draw_value(page, values.get("STUDENT_NAME"), (389, 212, 495, 229), align="left", bold=True, y_shift=2.5)
        draw_value(page, values.get("STUDENT_ID"), (389, 225, 495, 242), align="left", bold=True)
        draw_value(page, values.get("GRADE_LABEL", str(grade)), (545, 199, 592, 216), align="left")
        draw_value(page, values.get("GROUP"), (545, 212, 592, 229), align="left")
        draw_value(page, values.get("SEX"), (545, 225, 592, 242), align="left")

        # Subject rows use the row labels and order printed on the PDF template.
        for key, (baseline, height) in zip(left_keys, left_rows):
            for x0, x1, suffix in ((171, 214, "SCORE"), (214, 256, "GRADE"), (256, 299, "CREDIT")):
                draw_value(
                    page, values.get(f"SUBJECT_{key}_{suffix}"),
                    row_box(baseline, height, x0, x1), align="center", size=10,
                )
        for key, (baseline, height) in zip(right_keys, right_rows):
            for x0, x1, suffix in ((454, 498, "SCORE"), (498, 537, "GRADE"), (537, 577, "CREDIT")):
                draw_value(
                    page, values.get(f"SUBJECT_{key}_{suffix}"),
                    row_box(baseline, height, x0, x1), align="center", size=10,
                )

        # Curriculum averages, overall results, and attendance.
        for baseline, height, start_x, fields in (
            (335.89, 11.07, 171, ("AVERAGE_KHMER", "AVERAGE_GRADE_KHMER", "CREDITS_KHMER")),
            (379.89, 11.07, 454, ("AVERAGE_ENGLISH", "AVERAGE_GRADE_ENGLISH", "CREDITS_ENGLISH")),
        ):
            for (x0, x1), field_name in zip(
                ((start_x, start_x + 43), (start_x + 43, start_x + 85), (start_x + 85, start_x + 128)), fields
            ):
                draw_value(
                    page, values.get(field_name), row_box(baseline, height, x0, x1),
                    align="center", bold=True, color=(1, 1, 1),
                )

        summary_rows = (
            (304.31, 9.96, "OVERALL_AVERAGE"), (286.72, 8.86, "OVERALL_GRADE"),
            (269.41, 9.96, "GPA"), (252.61, 9.96, "TOTAL_CREDITS"),
            (234.69, 9.96, "RANK"), (216.79, 9.96, "CLASS_SIZE"),
        )
        for baseline, height, field_name in summary_rows:
            draw_value(
                page, values.get(field_name), row_box(baseline, height, 208, 299),
                align="center", bold=True, size=10,
                y_shift=3 if field_name in {"OVERALL_AVERAGE", "OVERALL_GRADE", "GPA"} else 0,
            )

        attendance_rows = (
            (172.09, 9.96, "ATTENDANCE_TOTAL_SCHOOL_DAYS"),
            (157.58, 9.96, "ATTENDANCE_EXCUSED_ABSENCES"),
            (143.09, 9.96, "ATTENDANCE_UNEXCUSED_ABSENCES"),
            (128.58, 9.96, "ATTENDANCE_TOTAL_ABSENCES"),
            (114.09, 9.96, "ATTENDANCE_TIMES_TARDY"),
            (98.48, 9.96, "ATTENDANCE_OVERALL_PRESENCE"),
        )
        for baseline, height, field_name in attendance_rows:
            draw_value(page, values.get(field_name), row_box(baseline, height, 218, 281), align="center", size=9.5)

        document.save(output, garbage=1, deflate=True)
        document.close()
        del values
        release_memory()
        print(
            f"[report-card-timing] phase=student-card student={index + 1}/{student_count} "
            f"seconds={time.perf_counter() - card_started:.2f}",
            flush=True,
        )

    if teacher_comment_template:
        comment_dir = reports_dir / "teacher-comments"
        comment_dir.mkdir(parents=True, exist_ok=True)
        students = uploads[0].students
        comment_started = time.perf_counter()
        generate_teacher_comment_pdfs(teacher_comment_template, comment_dir, students, grade)
        print(
            f"[report-card-timing] phase=teacher-comments seconds={time.perf_counter() - comment_started:.2f}",
            flush=True,
        )
        merge_started = time.perf_counter()
        append_teacher_comments_to_report_cards(reports_dir, comment_dir, students)
        print(
            f"[report-card-timing] phase=append-comments seconds={time.perf_counter() - merge_started:.2f}",
            flush=True,
        )
    uploads.clear()
    archive_started = time.perf_counter()
    archive_base = job_dir / Path(reports_filename(grade, class_label)).stem
    archive = Path(shutil.make_archive(str(archive_base), "zip", reports_dir))
    print(
        f"[report-card-timing] phase=zip seconds={time.perf_counter() - archive_started:.2f}",
        flush=True,
    )
    return archive, student_count, "PDF", None


def generate_report_cards(
    template_path: Path,
    job_dir: Path,
    uploads: list[SubjectUpload],
    academic_year: str,
    period: str,
    grade: int = 6,
    teacher_comment_template: Path | None = None,
) -> tuple[Path, int, str, str | None]:
    if not template_path.exists():
        raise ProcessingError("The report-card template file could not be found.")
    class_label = report_class_label(uploads, grade)
    if template_path.suffix.lower() == ".pdf":
        return generate_pdf_report_cards(
            template_path, job_dir, uploads, academic_year, period, grade, teacher_comment_template
        )
    if not uploads or not uploads[0].students:
        raise ProcessingError("No students are available for report-card generation.")
    student_count = len(uploads[0].students)
    reports_dir = job_dir / "student-report-cards"
    # A user may regenerate the same job after a template update. Remove the
    # prior PDFs first so LibreOffice cannot leave/reuse stale outputs.
    shutil.rmtree(reports_dir, ignore_errors=True)
    reports_dir.mkdir(parents=True, exist_ok=True)
    # Resolve all score dictionaries while uploads are available, then release
    # the roster before LibreOffice starts. The dictionaries are much smaller
    # than retaining every subject's Student objects through PDF export.
    values_by_student = [
        report_values(index, uploads, academic_year, grade)
        for index in range(student_count)
    ]
    uploads.clear()
    release_memory()
    report_card_memory("after-score-values")
    report_format = "PDF"
    conversion_warning = None
    template_parts = read_docx_template_parts(template_path)
    with libreoffice_report_exporter(template_path) as export_one:
        for index, values in enumerate(values_by_student, start=1):
            stem = f"{index:02d}-{safe_filename(values.get('STUDENT_NAME', 'student'))}"
            docx_path = reports_dir / f"{stem}.docx"
            fill_merge_fields(template_path, docx_path, values, period, template_parts, grade)
            values_by_student[index - 1] = {}
            values = None
            release_memory()
            if export_one is None:
                continue
            export_one(docx_path)
            pdf_path = docx_path.with_suffix(".pdf")
            apply_report_card_branding(pdf_path, template_path, grade)
            release_memory()
            report_card_memory(f"after-pdf-branding:{pdf_path.name}")

    template_parts.clear()
    del template_parts
    del values_by_student
    release_memory()
    if not shutil.which("libreoffice") and not shutil.which("soffice"):
        convert_word_reports_to_pdf(reports_dir, template_path)
        for pdf_path in reports_dir.glob("*.pdf"):
            apply_report_card_branding(pdf_path, template_path, grade)
            release_memory()
            report_card_memory(f"after-pdf-branding:{pdf_path.name}")
    for docx_path in reports_dir.glob("*.docx"):
        docx_path.unlink()
    archive_base = job_dir / Path(reports_filename(grade, class_label)).stem
    archive = Path(shutil.make_archive(str(archive_base), "zip", reports_dir))
    return archive, student_count, report_format, conversion_warning


def build_subject_uploads(path: Path, filename: str, grade: int = 6) -> list[SubjectUpload]:
    config = load_grade_config(grade)
    mapping_by_source = config.mapping_by_source_subject

    def mapping_from_filename() -> SubjectMapping | None:
        normalized_filename = "".join(c for c in Path(filename).stem.casefold() if c.isalnum())
        candidates = []
        for subject_mapping in config.subjects:
            for label in (subject_mapping.label, subject_mapping.source_subject, *subject_mapping.source_aliases):
                normalized_label = "".join(c for c in label.casefold() if c.isalnum())
                if len(normalized_label) >= 5 and normalized_label in normalized_filename:
                    candidates.append((len(normalized_label), subject_mapping))
        return max(candidates, key=lambda item: item[0])[1] if candidates else None

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if "SETTINGS" not in workbook.sheetnames:
            raise ProcessingError(f"{filename}: an uploaded file does not contain a SETTINGS sheet.")
        settings_sheet = workbook["SETTINGS"]
        subject_name = str(settings_sheet["F23"].value or "").strip()
        setting_teacher = str(settings_sheet["F20"].value or "").strip()
        period_value = str(settings_sheet["F14"].value or "").strip()
        normalised_period = period_value.upper().replace("QUARTER", "Q").replace(" ", "")
        period = normalised_period if normalised_period in config.periods else None
        sheet_names = set(workbook.sheetnames)
        def read_single_subject(mapping: SubjectMapping) -> SubjectUpload:
            subject_labels = {
                "".join(c for c in label.casefold() if c.isalnum())
                for label in (mapping.label, mapping.source_subject, *mapping.source_aliases)
            }
            subject_sheet_name = next((
                name for name in workbook.sheetnames
                if name != "Scoring System"
                and "".join(c for c in name.casefold() if c.isalnum()) in subject_labels
            ), None)
            candidates: list[tuple[int, int, int, list[Student], str]] = []

            def add_candidate(sheet, sheet_name: str, *, standard_layout: bool, priority: int) -> None:
                try:
                    if standard_layout:
                        try:
                            candidate_students = _read_subject_students_sheet(sheet)
                            teacher = _read_teacher_name_column(sheet)
                        except ProcessingError:
                            candidate_students, teacher = _read_multi_subject_sheet(sheet, sheet_name)
                    else:
                        candidate_students, teacher = _read_multi_subject_sheet(sheet, sheet_name)
                except ProcessingError:
                    return
                populated_totals = sum(student.total is not None for student in candidate_students)
                candidates.append((populated_totals, len(candidate_students), priority, candidate_students, teacher))

            if subject_sheet_name:
                add_candidate(workbook[subject_sheet_name], subject_sheet_name, standard_layout=False, priority=1)
            if "Scoring System" in workbook.sheetnames:
                add_candidate(workbook["Scoring System"], "Scoring System", standard_layout=True, priority=0)
            if not candidates:
                raise ProcessingError(f"{filename}: no readable scoring sheet was found for {mapping.label}.")

            # Numbers can export both a blank subject duplicate and a populated
            # Scoring System tab (or vice versa). Use whichever has more cached
            # Total scores; prefer the explicitly named subject tab only on ties.
            _, _, _, students, sheet_teacher = max(candidates, key=lambda candidate: candidate[:3])
            return SubjectUpload(
                filename, subject_name or mapping.source_subject, setting_teacher or sheet_teacher,
                mapping, period, students,
            )

        mapping = mapping_by_source.get("".join(c for c in subject_name.casefold() if c.isalnum()))
        if mapping is not None:
            return [read_single_subject(mapping)]

        # Multi-subject workbooks: read every detected sheet from this one
        # already-open ZIP archive. Before this, a 19-subject file was opened
        # and parsed up to 20 times, which is the main avoidable delay.
        detected_by_key = {
            mapping_by_source["".join(c for c in sheet_name.casefold() if c.isalnum())].key: sheet_name
            for sheet_name in sheet_names
            if "".join(c for c in sheet_name.casefold() if c.isalnum()) in mapping_by_source
        }
        detected = [
            (detected_by_key[mapping.key], mapping)
            for mapping in config.subjects
            if mapping.key in detected_by_key
        ]
        if detected:
            results: list[SubjectUpload] = []
            for sheet_name, subject_mapping in detected:
                students, sheet_teacher = _read_multi_subject_sheet(workbook[sheet_name], sheet_name)
                results.append(SubjectUpload(filename, sheet_name, sheet_teacher or setting_teacher, subject_mapping, period, students))
            return results

        # Standalone subject workbooks sometimes leave SETTINGS!F23 blank or
        # put a generic label such as "Khmer" there. Use an explicit subject
        # name in the filename (for example, "...-KH-Math.xlsx") as a fallback.
        mapping = mapping_from_filename()
        if mapping is not None:
            return [read_single_subject(mapping)]
        raise ProcessingError(f"{filename}: subject was not recognized from SETTINGS!F23, its filename, or its worksheet names.")
    finally:
        workbook.close()


def build_report_uploads_from_scoring_workbook(
    workbook_path: Path,
    grade: int,
    period: str,
    attendance_workbook=None,
) -> tuple[list[SubjectUpload], list[str]]:
    """Read card inputs from the generated scoring workbook, the report source of truth."""
    config = load_grade_config(grade)
    sheet_name = config.period_sheets.get(period)
    if not sheet_name:
        raise ProcessingError(f"The scoring workbook has no sheet configured for {period}.")

    workbook = load_workbook(workbook_path, read_only=True, data_only=True, keep_vba=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ProcessingError(f"The scoring workbook is missing the {sheet_name} sheet.")
        sheet = workbook[sheet_name]
        grade_label = str(grade)
        # Scoring sheets identify the class/section in C9 (for example, 8A).
        # Carry that section onto the card instead of printing only the
        # numeric grade selected in the upload form.
        class_header = str(sheet["C9"].value or "").strip()
        # A copied scoring template can retain a stale numeric grade in C9
        # (for example, "4A" in a workbook uploaded for Grade 8). The chosen
        # grade is authoritative; reuse only the A/B section from that header.
        section_match = re.fullmatch(
            r"\s*(?:grade\s*)?\d*\s*[- ]?\s*([A-B])\s*",
            class_header,
            re.IGNORECASE,
        )
        if section_match:
            grade_label = f"{grade}{section_match.group(1).upper()}"
        header = next(sheet.iter_rows(min_row=13, max_row=13, values_only=True), ())
        credit_header = next(sheet.iter_rows(min_row=12, max_row=12, values_only=True), ())
        credit_values = next(sheet.iter_rows(min_row=14, max_row=14, values_only=True), ())

        def normalise(value: Any) -> str:
            return "".join(character for character in str(value or "").casefold() if character.isalnum())

        def header_matches(actual_value: Any, expected_names, *, allow_combined: bool = False) -> bool:
            actual = normalise(actual_value)
            expected = {
                normalise(name)
                for name in expected_names
                if name
            }
            return actual in expected or (
                allow_combined and any(len(candidate) >= 5 and candidate in actual for candidate in expected)
            )

        identity_fields = {
            "number": {"n", "no", "nº", "number"},
            "english_name": {"fullname"},
            "khmer_name": {"fullnameinkhmer"},
            "sex": {"sex"},
            "student_id": {"id"},
            "group": {"group"},
        }
        identity_columns: dict[str, int] = {}
        for index, value in enumerate(header):
            label = normalise(value)
            for field, expected in identity_fields.items():
                if label in expected and field not in identity_columns:
                    identity_columns[field] = index
        if not set(identity_fields).issubset(identity_columns):
            raise ProcessingError(f"{sheet_name}: student identity headers are incomplete.")

        score_columns: dict[str, int] = {}
        for subject in config.subjects:
            column = column_index_from_string(subject.target_score_column) - 1
            if not header_matches(
                header[column] if column < len(header) else None,
                (subject.label, subject.source_subject, *subject.source_aliases),
            ):
                raise ProcessingError(
                    f"{sheet_name}!{subject.target_score_column}13 is labeled "
                    f"{header[column] if column < len(header) else None!r}, not {subject.label!r}."
                )
            score_columns[subject.key] = column

        # Find grade columns from the workbook's own Khmer/English condition
        # section headers. Older valid scoring copies can shift this block.
        condition_starts: dict[str, int] = {}
        for column, value in enumerate(credit_header):
            label = normalise(value)
            if label == "khcondition":
                condition_starts["khmer"] = column
            elif label == "engcondition":
                condition_starts["english"] = column
        if not {"khmer", "english"}.issubset(condition_starts):
            raise ProcessingError(f"{sheet_name}: subject letter-grade sections are missing.")
        khmer_keys, english_keys = report_subject_groups(config)
        grade_columns: dict[str, int] = {}
        for group, keys, start in (
            ("khmer", khmer_keys, condition_starts["khmer"]),
            ("english", english_keys, condition_starts["english"]),
        ):
            subjects = [subject for subject in config.subjects if subject.key in keys]
            for offset, subject in enumerate(subjects):
                column = start + offset
                if not header_matches(
                    header[column] if column < len(header) else None,
                    (subject.label, subject.source_subject, *subject.source_aliases),
                    allow_combined=True,
                ):
                    raise ProcessingError(
                        f"{sheet_name} letter-grade column {column + 1} does not map to "
                        f"{subject.label} in the {group} section."
                    )
                grade_columns[subject.key] = column

        attendance_labels = {
            "totalschoolday": "days",
            "totaltardiness": "tardiness",
            "totalunexused": "unexcused",
            "totalexuse": "excused",
            "totalabsence": "absences",
            "overallpresence": "presence",
        }
        attendance_columns: dict[str, int] = {}
        for column, value in enumerate(header):
            label = normalise(value)
            for expected, key in attendance_labels.items():
                if label == expected:
                    attendance_columns[key] = column
        required_attendance = {"tardiness", "unexcused", "excused"}
        if not required_attendance.issubset(attendance_columns):
            raise ProcessingError(f"{sheet_name}: attendance headers are missing from the scoring workbook.")

        credit_starts: dict[str, int] = {}
        for column, value in enumerate(credit_header):
            label = normalise(value)
            if label == "khcredit":
                credit_starts["khmer"] = column
            elif label == "engcredit":
                credit_starts["english"] = column
        if not {"khmer", "english"}.issubset(credit_starts):
            raise ProcessingError(f"{sheet_name}: credit headers are missing from the scoring workbook.")

        actual_credits: dict[str, int | float] = {}
        for group, keys, start in (
            ("khmer", khmer_keys, credit_starts["khmer"]),
            ("english", english_keys, credit_starts["english"]),
        ):
            subjects = [subject for subject in config.subjects if subject.key in keys]
            for offset, subject in enumerate(subjects):
                column = start + offset
                if not header_matches(
                    header[column] if column < len(header) else None,
                    (subject.label, subject.source_subject, *subject.source_aliases),
                    allow_combined=True,
                ):
                    raise ProcessingError(
                        f"{sheet_name} credit column {column + 1} does not map to "
                        f"{subject.label} in the {group} credit section."
                    )
                credit = credit_values[column] if column < len(credit_values) else None
                if not isinstance(credit, (int, float)) or credit < 0:
                    raise ProcessingError(
                        f"{sheet_name} row 14, column {column + 1} has an invalid "
                        f"credit for {subject.label}."
                    )
                actual_credits[subject.key] = credit

        # Report card summaries come from the scoring workbook's calculated
        # cells. Locate each total section by its visible row-12 marker and
        # row-13 labels, so the same mapping works across G1-G9 layouts.
        summary_sections: dict[str, dict[str, int]] = {}
        section_markers = {"khgrandtotal": "khmer", "enggrandtotal": "english", "grandtotal": "overall"}
        section_starts = [
            (column, section_markers[normalise(value)])
            for column, value in enumerate(credit_header)
            if normalise(value) in section_markers
        ]
        for index, (start, section_name) in enumerate(section_starts):
            end = section_starts[index + 1][0] if index + 1 < len(section_starts) else len(header)
            labels: dict[str, int] = {}
            for column in range(start, min(end, len(header))):
                label = normalise(header[column])
                if label == "overallscoreaverage":
                    labels["average"] = column
                elif label == "accumulativelettergrade":
                    labels["letter"] = column
                elif label == "gpa":
                    labels["gpa"] = column
                elif label == "totalcredit":
                    labels["credits"] = column
                elif label == "rank":
                    labels["rank"] = column
                elif label == "count":
                    labels["class_size"] = column
            summary_sections[section_name] = labels
        if not {"khmer", "english", "overall"}.issubset(summary_sections):
            raise ProcessingError(f"{sheet_name}: report average sections are missing from the scoring workbook.")

        def display_value(value: Any) -> str:
            if value in (None, ""):
                return ""
            if isinstance(value, float) and value.is_integer():
                return str(int(value))
            return str(value).strip()

        def summary_value(row_values: tuple[Any, ...], section: str, key: str) -> str:
            column = summary_sections.get(section, {}).get(key)
            if column is None or column >= len(row_values):
                return ""
            value = row_values[column]
            if key in {"average", "gpa"} and isinstance(value, (int, float)):
                return f"{value:.2f}"
            return display_value(value)

        def read_score(row_values: tuple[Any, ...], key: str, student_name: Any) -> float | None:
            column = score_columns[key]
            value = row_values[column] if column < len(row_values) else None
            if value in (None, ""):
                return None
            if isinstance(value, (int, float)):
                return float(value)
            try:
                return float(str(value).replace(",", "").strip())
            except ValueError as error:
                subject_column = config.subjects[config.subject_score_keys.index(key)].target_score_column
                raise ProcessingError(
                    f"{sheet_name}!{subject_column} contains a non-numeric score for {student_name}."
                ) from error

        students: list[Student] = []
        attendance_warnings: list[str] = []
        scores_by_key: dict[str, list[float | None]] = {subject.key: [] for subject in config.subjects}
        first_student_row = 15
        for row_number, row_values in enumerate(
            sheet.iter_rows(min_row=first_student_row, values_only=True),
            start=first_student_row,
        ):
            name_index = identity_columns["english_name"]
            name = row_values[name_index] if name_index < len(row_values) else None
            if name in (None, ""):
                continue
            def identity_value(field: str):
                index = identity_columns[field]
                return row_values[index] if index < len(row_values) else None

            number = identity_value("number")
            if not isinstance(number, int):
                number = int(number) if isinstance(number, float) and number.is_integer() else None

            def numeric_attendance(key: str) -> float | None:
                column = attendance_columns.get(key)
                value = row_values[column] if column is not None and column < len(row_values) else None
                return float(value) if isinstance(value, (int, float)) else None

            days = numeric_attendance("days")
            excused = numeric_attendance("excused")
            unexcused = numeric_attendance("unexcused")
            tardiness = numeric_attendance("tardiness")
            total_absences = numeric_attendance("absences")
            presence_column = attendance_columns.get("presence")
            presence_value = row_values[presence_column] if presence_column is not None and presence_column < len(row_values) else None
            attendance_values = (
                display_value(days), display_value(excused), display_value(unexcused),
                display_value(total_absences), display_value(tardiness),
                display_value(presence_value),
            )
            card_fields: dict[str, str] = {"GRADE_LABEL": grade_label}
            for section, prefix in (("khmer", "AVERAGE_KHMER"), ("english", "AVERAGE_ENGLISH"), ("overall", "OVERALL")):
                labels = summary_sections[section]
                if "average" in labels:
                    card_fields[prefix] = summary_value(row_values, section, "average")
                if "letter" in labels:
                    key = "OVERALL_GRADE" if section == "overall" else f"AVERAGE_GRADE_{section.upper()}"
                    card_fields[key] = display_value(row_values[labels["letter"]]) if labels["letter"] < len(row_values) else ""
                if "gpa" in labels:
                    key = "GPA" if section == "overall" else f"GPA_{section.upper()}"
                    card_fields[key] = summary_value(row_values, section, "gpa")
                if "credits" in labels:
                    key = "TOTAL_CREDITS" if section == "overall" else f"CREDITS_{section.upper()}"
                    card_fields[key] = summary_value(row_values, section, "credits")
            overall_labels = summary_sections["overall"]
            for source_key, target_key in (("rank", "RANK"), ("class_size", "CLASS_SIZE")):
                column = overall_labels.get(source_key)
                card_fields[target_key] = summary_value(row_values, "overall", source_key) if column is not None else ""
            for subject in config.subjects:
                card_fields[f"SUBJECT_{subject.key}_GRADE"] = display_value(
                    row_values[grade_columns[subject.key]]
                    if grade_columns[subject.key] < len(row_values) else None
                )
            for subject in config.subjects:
                card_fields[f"SUBJECT_{subject.key}_CREDIT"] = display_value(actual_credits[subject.key])
            students.append(Student(
                source_row=row_number,
                number=number,
                english_name=str(name).strip(),
                khmer_name=str(identity_value("khmer_name") or "").strip(),
                student_id=str(identity_value("student_id") or "").strip(),
                sex=str(identity_value("sex") or "").strip(),
                group=str(identity_value("group") or "").strip(),
                total=None,
                comments=(None, None, None),
                attendance=attendance_values,
                card_fields=card_fields,
            ))
            for subject in config.subjects:
                # Read the saved mark from the scoring workbook without deriving
                # letter grades or aggregate results in the report-card flow.
                scores_by_key[subject.key].append(read_score(row_values, subject.key, name))
        if not students:
            raise ProcessingError(f"The {sheet_name} scoring sheet has no student rows.")

        # Comment Q sheets are part of the reviewed scoring workbook. Read the
        # exact teacher-entered text from those sheets and match it to students
        # by ID first, then by name; use row order only when the comment sheet's
        # identity formulas have no cached values.
        comment_sheet_name = config.comment_sheets.get(period)
        if comment_sheet_name and comment_sheet_name in workbook.sheetnames:
            comment_sheet = workbook[comment_sheet_name]
            identity = comment_identity_columns(comment_sheet)
            def cell_text(value: Any) -> str:
                return "" if value in (None, "") else str(value).strip()
            comment_rows = list(comment_sheet.iter_rows(min_row=9, values_only=True))
            identity_columns = {
                field: column_index_from_string(column)
                for field, column in identity.items()
            }
            comment_header = next(
                comment_sheet.iter_rows(min_row=8, max_row=8, values_only=True), ()
            )

            def normalise_comment_subject(value: Any) -> str:
                return "".join(character for character in str(value or "").casefold() if character.isalnum())

            def comment_cell(row_values, column_number: int | None) -> str:
                if column_number is None or column_number < 1 or column_number > len(row_values):
                    return ""
                return cell_text(row_values[column_number - 1])

            student_ids: dict[str, list[int]] = {}
            student_names: dict[str, list[int]] = {}
            for index, student in enumerate(students):
                normalized_id = normalize_student_id(student.student_id)
                if normalized_id:
                    student_ids.setdefault(normalized_id, []).append(index)
                for name in (student.english_name, student.khmer_name):
                    normalized_name = normalize_student_identity(name)
                    if normalized_name:
                        student_names.setdefault(normalized_name, []).append(index)

            comment_columns: dict[str, tuple[int, int, int]] = {}
            teacher_columns: dict[str, int] = {}
            extra_comment_aliases = {
                "khmer_dictation": {"khmerdictation"},
                "khmer_essays": {"khmeressays", "khmereassay"},
                "khmer_reading": {"khmerreading"},
                "khmer_calligraphy": {"khmercalligraphy"},
                "khmer_math": {"khmath"},
                "khmer_social_studies": {"khsocialstudies"},
                "khmer_science": {"khscience"},
                "khmer_physics": {"khphysics"},
                "khmer_chemistry": {"khchemistry"},
                "khmer_biology": {"khbiology"},
                "khmer_values_education": {"khvaluesedu"},
                "khmer_earth_science": {"khearthscience"},
                "khmer_geography": {"khgeography"},
                "khmer_history": {"khhistory"},
                "techbot_coding": {"techbotcoding"},
                "project_based": {"projectbased"},
            }
            for subject in config.subjects:
                configured = (
                    column_index_from_string(subject.comment_columns[0])
                    if subject.comment_columns else None
                )
                aliases = {
                    normalise_comment_subject(name)
                    for name in (subject.label, subject.source_subject, *subject.source_aliases)
                    if normalise_comment_subject(name)
                }
                aliases.update(extra_comment_aliases.get(subject.key, set()))
                candidates: list[tuple[int, int]] = []
                for column, raw_header in enumerate(comment_header, start=1):
                    header_value = normalise_comment_subject(raw_header)
                    if not header_value:
                        continue
                    matching_aliases = [
                        alias for alias in aliases
                        if alias == header_value or (len(alias) >= 6 and alias in header_value)
                    ]
                    if not matching_aliases:
                        continue
                    exact = int(header_value in matching_aliases)
                    candidates.append((exact, column))
                start_column = None
                if candidates:
                    best_score = max(score for score, _ in candidates)
                    best_columns = [column for score, column in candidates if score == best_score]
                    if configured in best_columns:
                        start_column = configured
                    elif len(best_columns) == 1:
                        start_column = best_columns[0]
                # Older scoring templates may have a stale Comment Q label;
                # retain the approved configured position as a compatibility fallback.
                if start_column is None:
                    start_column = configured
                if start_column:
                    comment_columns[subject.key] = (start_column, start_column + 1, start_column + 2)
                    teacher_columns[subject.key] = start_column + 3
            fallback_row_by_student = {
                index: 9 + (student.source_row - first_student_row)
                for index, student in enumerate(students)
            }
            for row_number, row_values in enumerate(comment_rows, start=9):
                row_id = comment_cell(row_values, identity_columns["student_id"])
                row_names = [
                    normalize_student_identity(comment_cell(row_values, identity_columns[field]))
                    for field in ("english_name", "khmer_name")
                ]
                if not normalize_student_id(row_id) and not any(row_names):
                    continue
                matched = student_ids.get(normalize_student_id(row_id), []) if row_id else []
                if len(matched) != 1:
                    matched = sorted({
                        index for name in row_names if name
                        for index in student_names.get(name, [])
                    })
                if len(matched) != 1:
                    continue
                student_index = matched[0]
                student = students[student_index]
                for subject in config.subjects:
                    columns = comment_columns.get(subject.key)
                    if not columns:
                        continue
                    teacher_column = teacher_columns.get(subject.key)
                    values = tuple(comment_cell(row_values, column) for column in columns)
                    teacher = comment_cell(row_values, teacher_column)
                    if any(values) or teacher:
                        student.teacher_comments[subject.key] = (*values, teacher)

            # Keep positional fallback for forms whose linked ID/name cells
            # are blank in cached workbook values, without replacing a match.
            for student_index, student in enumerate(students):
                row_number = fallback_row_by_student[student_index]
                row_offset = row_number - 9
                if row_offset < 0 or row_offset >= len(comment_rows):
                    continue
                row_values = comment_rows[row_offset]
                for subject in config.subjects:
                    if subject.key in student.teacher_comments or not subject.comment_columns:
                        continue
                    columns = [column_index_from_string(column) for column in subject.comment_columns]
                    values = tuple(comment_cell(row_values, column) for column in columns)
                    teacher_column = column_index_from_string(subject.teacher_name_column) if subject.teacher_name_column else None
                    teacher = comment_cell(row_values, teacher_column)
                    if any(values) or teacher:
                        student.teacher_comments[subject.key] = (*values, teacher)

        if attendance_workbook is not None:
            workbook.close()
            students, attendance_warnings = merge_attendance_upload(students, attendance_workbook)

        result: list[SubjectUpload] = []
        for subject in config.subjects:
            mapped_subject = replace(subject, credit=actual_credits[subject.key])
            subject_students = [
                replace(student, total=score)
                for student, score in zip(students, scores_by_key[mapped_subject.key])
            ]
            result.append(SubjectUpload(
                filename=workbook_path.name,
                subject_name=subject.source_subject,
                teacher_name="",
                mapping=mapped_subject,
                source_period=period,
                students=subject_students,
            ))
        return result, attendance_warnings
    finally:
        workbook.close()


def recalculate_scoring_workbook_if_needed(
    workbook_path: Path,
    job_dir: Path,
    grade: int,
    period: str,
) -> Path:
    """Refresh existing scoring formulas in a temporary copy when cached results are absent."""
    config = load_grade_config(grade)
    sheet_name = config.period_sheets.get(period)
    if not sheet_name:
        return workbook_path

    formulas = load_workbook(workbook_path, read_only=True, data_only=False, keep_vba=True)
    cached = load_workbook(workbook_path, read_only=True, data_only=True, keep_vba=True)
    needs_recalculation = False
    formula_rows = None
    cached_rows = None
    try:
        if sheet_name not in formulas.sheetnames or sheet_name not in cached.sheetnames:
            return workbook_path
        formula_sheet = formulas[sheet_name]
        cached_sheet = cached[sheet_name]
        header = next(formula_sheet.iter_rows(min_row=13, max_row=13, values_only=True), ())
        name_column = next(
            (index for index, value in enumerate(header)
             if "".join(c for c in str(value or "").casefold() if c.isalnum()) == "fullname"),
            None,
        )
        if name_column is None:
            return workbook_path

        formula_rows = formula_sheet.iter_rows(min_row=15, values_only=False)
        cached_rows = cached_sheet.iter_rows(min_row=15, values_only=False)
        for formula_row, cached_row in zip(formula_rows, cached_rows):
            if name_column >= len(cached_row) or cached_row[name_column].value in (None, ""):
                continue
            if any(
                formula_cell.data_type == "f" and cached_cell.value in (None, "")
                for formula_cell, cached_cell in zip(formula_row, cached_row)
            ):
                needs_recalculation = True
                break
    finally:
        # Read-only worksheet iterators own ZIP streams. Close them before the
        # workbook, otherwise Windows may keep the uploaded temp file locked.
        for row_iterator in (formula_rows, cached_rows):
            close_iterator = getattr(row_iterator, "close", None)
            if close_iterator is not None:
                close_iterator()
        formulas.close()
        cached.close()

    if not needs_recalculation:
        return workbook_path

    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not libreoffice:
        raise ProcessingError(
            "This scoring workbook has formulas without saved results. Open it in Excel, recalculate, "
            "save it, and upload it again."
        )

    calculation_dir = job_dir / f".scoring-calc-{uuid.uuid4().hex}"
    output_dir = calculation_dir / "output"
    profile_dir = calculation_dir / "profile"
    output_dir.mkdir(parents=True)
    profile_dir.mkdir()
    command = [
        libreoffice,
        f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
        "--headless", "--nologo", "--nofirststartwizard", "--norestore",
        "--convert-to", "xlsx:Calc MS Excel 2007 XML",
        "--outdir", str(output_dir), str(workbook_path),
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=120, check=False)
    except subprocess.TimeoutExpired as error:
        shutil.rmtree(calculation_dir, ignore_errors=True)
        raise ProcessingError(
            "Recalculating the scoring workbook formulas took too long. Open it in Excel, recalculate, "
            "save it, and upload it again."
        ) from error
    except OSError as error:
        shutil.rmtree(calculation_dir, ignore_errors=True)
        raise ProcessingError("Could not start the scoring workbook formula calculator.") from error
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)

    calculated_path = output_dir / f"{workbook_path.stem}.xlsx"
    if completed.returncode or not calculated_path.exists():
        detail = (completed.stderr or completed.stdout or "LibreOffice could not recalculate the workbook.").strip()
        shutil.rmtree(calculation_dir, ignore_errors=True)
        raise ProcessingError(f"Could not read calculated scoring results: {detail[:220]}")
    return calculated_path


def normalize_student_identity(value: Any) -> str:
    """Normalize an ID or name for matching an attendance roster."""
    return "".join(character for character in str(value or "").casefold() if character.isalnum())


def normalize_student_id(value: Any) -> str:
    if isinstance(value, (int, float)) and float(value).is_integer():
        value = str(int(value))
    elif isinstance(value, str) and re.fullmatch(r"\d+\.0+", value.strip()):
        value = value.strip().split(".", 1)[0]
    normalized = normalize_student_identity(value)
    if normalized.isdigit():
        normalized = normalized.lstrip("0") or "0"
    return normalized


def merge_attendance_upload(
    students: list[Student], attendance_workbook,
) -> tuple[list[Student], list[str]]:
    """Overlay attendance values from a class attendance workbook by student ID, then name."""
    if not is_xlsx_upload(attendance_workbook):
        raise ProcessingError("Attendance file must be a valid .xlsx workbook.")
    workbook = load_workbook(attendance_workbook, read_only=True, data_only=True)
    try:
        aliases = {
            "student_id": {"studentid", "id", "អត្តលេខ"},
            "english_name": {"studentsname", "studentname", "fullname", "englishname"},
            "khmer_name": {"khmername", "fullnameinkhmer", "គោតនាមនិងនាម"},
            "school_days": {"numberofschooldays", "numberoftotalschooldays", "totalschoolday", "totalschooldays", "schooldays", "ចំនួនថ្ងៃរៀនសរុប"},
            "excused": {"excusedabsences", "authorizedabsences", "totalexcuse", "totalexcused", "អវត្តមានមានច្បាប់"},
            "unexcused": {"unexcusedabsences", "unauthorizedabsences", "totalunexcused", "អវត្តមានអត់ច្បាប់"},
            "absences": {"totalabsences", "absencestotal", "អវត្តមានសរុប"},
            "tardiness": {"timestardy", "numberlate", "tardiness", "tardy", "ចំនួនយឺត"},
            "presence": {"totalpresence", "overallpresence", "dayspresent", "វត្តមានសរុប"},
        }
        found_records: list[dict[str, Any]] = []
        saw_valid_sheet = False
        required = {"school_days", "excused", "unexcused", "absences", "tardiness", "presence"}
        for sheet in workbook.worksheets:
            columns: dict[str, int] = {}
            header_row_number = None
            for row_number, row in enumerate(sheet.iter_rows(min_row=1, max_row=12, values_only=True), start=1):
                candidate: dict[str, int] = {}
                for index, value in enumerate(row):
                    label = normalize_student_identity(value)
                    for field_name, names in aliases.items():
                        if label in {normalize_student_identity(name) for name in names}:
                            candidate.setdefault(field_name, index)
                if required.issubset(candidate) and ({"student_id", "english_name", "khmer_name"} & candidate.keys()):
                    columns = candidate
                    header_row_number = row_number
                    break
            if header_row_number is None:
                continue
            saw_valid_sheet = True
            identity_columns = {key for key in ("student_id", "english_name", "khmer_name") if key in columns}
            if not identity_columns:
                continue
            for row in sheet.iter_rows(min_row=header_row_number + 1, values_only=True):
                def value_for(field_name: str):
                    index = columns.get(field_name)
                    return row[index] if index is not None and index < len(row) else None
                student_id = value_for("student_id")
                english_name = value_for("english_name")
                khmer_name = value_for("khmer_name")
                if not normalize_student_id(student_id) and not normalize_student_identity(english_name) and not normalize_student_identity(khmer_name):
                    continue
                found_records.append({
                    "student_id": student_id,
                    "english_name": english_name,
                    "khmer_name": khmer_name,
                    "school_days": value_for("school_days"),
                    "excused": value_for("excused"),
                    "unexcused": value_for("unexcused"),
                    "absences": value_for("absences"),
                    "tardiness": value_for("tardiness"),
                    "presence": value_for("presence"),
                })
        if not saw_valid_sheet:
            expected = "student ID/name, school days, excused/unexcused absences, total absences, tardiness, and presence"
            raise ProcessingError(f"Attendance workbook headers were not recognized. Include columns for {expected}.")
        if not found_records:
            raise ProcessingError("No student attendance rows were found in the uploaded workbook.")

        by_id: dict[str, list[int]] = {}
        by_name: dict[str, list[int]] = {}
        for index, student in enumerate(students):
            student_id = normalize_student_id(student.student_id)
            if student_id:
                by_id.setdefault(student_id, []).append(index)
            for name in (student.english_name, student.khmer_name):
                normalized_name = normalize_student_identity(name)
                if normalized_name:
                    by_name.setdefault(normalized_name, []).append(index)

        updated = list(students)
        matched_indexes: set[int] = set()
        unmatched_count = 0
        for record in found_records:
            student_id = normalize_student_id(record["student_id"])
            candidate_indexes = by_id.get(student_id, []) if student_id else []
            if not candidate_indexes:
                names = [normalize_student_identity(record[name]) for name in ("english_name", "khmer_name")]
                candidates = {index for name in names if name for index in by_name.get(name, [])}
                candidate_indexes = sorted(candidates)
            if len(candidate_indexes) != 1:
                unmatched_count += 1
                continue
            index = candidate_indexes[0]
            if index in matched_indexes:
                raise ProcessingError("Attendance workbook contains more than one row for the same student.")
            matched_indexes.add(index)
            values = [record[key] for key in ("school_days", "excused", "unexcused", "absences", "tardiness")]
            def attendance_text(value: Any) -> str:
                if value in (None, ""):
                    return ""
                if isinstance(value, float) and value.is_integer():
                    return str(int(value))
                return str(value).strip()
            attendance = tuple(attendance_text(value) for value in values) + (attendance_text(record["presence"]),)
            updated[index] = replace(updated[index], attendance=attendance)

        if not matched_indexes:
            raise ProcessingError("No students in the attendance workbook matched the scoring workbook by student ID or name.")
        warnings = []
        unmatched_students = len(students) - len(matched_indexes)
        if unmatched_count or unmatched_students:
            warnings.append(
                f"Attendance matched {len(matched_indexes)} of {len(students)} report-card students "
                f"from {len(found_records)} uploaded rows. {unmatched_count} uploaded row(s) did not match, "
                f"and {unmatched_students} report-card student(s) were not listed; those cards keep attendance "
                "from the scoring workbook."
            )
        return updated, warnings
    finally:
        workbook.close()


def print_stages(grade: int = 6) -> dict[str, dict[str, Any]]:
    config = load_grade_config(grade)
    return {
        "P1": {"period": "Q1", "label": "Print 1: Q1 and Teacher Comment", "report": True, "template": "quarter_report"},
        "P2": {"period": "Q2", "label": "Print 2: Q2, Exam 1, and Final SEM1", "report": False},
        "P3": {"period": "Q3", "label": "Print 3: Q3 and Teacher Comment", "report": True, "template": "quarter_report"},
        "P4": {"period": "Q4", "label": "Print 4: Q4, Exam 2, and Final SEM2", "report": False},
    }


def output_filename(grade: int = 6) -> str:
    config = load_grade_config(grade)
    extension = Path(config.scoring_template).suffix or ".xlsm"
    return f"G{config.grade} Scoring System Final 2026-2027-MLCIS{extension}"


def report_class_label(uploads: list[SubjectUpload], grade: int) -> str:
    if uploads and uploads[0].students:
        label = str(uploads[0].students[0].card_fields.get("GRADE_LABEL", "") or "").strip()
        match = re.fullmatch(r"(?:grade\s*)?\d*\s*[- ]?\s*([A-B])", label, re.IGNORECASE)
        if match:
            return f"{grade}{match.group(1).upper()}"
    return str(grade)


def scoring_download_filename(grade: int, class_label: str = "") -> str:
    config = load_grade_config(grade)
    section = re.fullmatch(r"(?:grade\s*)?\d*\s*[- ]?\s*([A-B])", str(class_label or ""), re.IGNORECASE)
    label = f"{grade}{section.group(1).upper()}" if section else str(grade)
    extension = Path(config.scoring_template).suffix or ".xlsm"
    return f"G{label} Scoring System Final 2026-2027-MLCIS{extension}"


def reports_filename(grade: int = 6, class_label: str = "") -> str:
    config = load_grade_config(grade)
    section = re.fullmatch(r"(?:grade\s*)?\d*\s*[- ]?\s*([A-B])", str(class_label or ""), re.IGNORECASE)
    label = f"{config.grade}{section.group(1).upper()}" if section else str(config.grade)
    return f"Report Card G{label}.zip"


def save_report_context(
    job_dir: Path, academic_year: str, period: str, grade: int, class_label: str = ""
) -> None:
    """Persist job metadata; student report data is read back from the scoring workbook."""
    payload = {
        "academic_year": academic_year,
        "period": period,
        "grade": grade,
        "class_label": class_label,
    }
    (job_dir / "report-context.json").write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")


def generate_reports_for_job(
    job_id: str,
    grade: int,
    branch: str = "",
    scoring_workbook=None,
    attendance_workbook=None,
) -> dict[str, Any]:
    """Generate report cards only after the teacher has reviewed scoring."""
    if not re.fullmatch(r"[0-9a-f]{32}", job_id or ""):
        raise ProcessingError("Scoring review session was not found.")
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    context_path = job_dir / "report-context.json"
    if not context_path.exists() or not output_path(job_id, "scoring", grade).exists():
        raise ProcessingError("Scoring review session has expired. Import the gradebooks again.")
    if not is_scoring_workbook_upload(scoring_workbook):
        raise ProcessingError("Upload the reviewed scoring workbook (.xlsm) before generating student cards.")
    context = json.loads(context_path.read_text(encoding="utf-8"))
    if context.get("grade") != grade:
        raise ProcessingError("The selected grade does not match this scoring review session.")
    academic_year = context["academic_year"]
    period = context["period"]
    config = load_grade_config(grade)
    if not branch:
        branch = next(iter(config.report_branches), "")
    template_relative_path = config.report_branches.get(branch)
    if not template_relative_path:
        choices = ", ".join(config.report_branches) or "none"
        raise ProcessingError(f"Unknown report-card branch. Available branch: {choices}.")
    stage = print_stages(grade).get(next((key for key, value in print_stages(grade).items() if value["period"] == period), ""))
    if not stage or not stage["report"]:
        raise ProcessingError("This print package uses the Final Semester sheet after the manual exam; student cards are not generated here.")
    template = Path(settings.BASE_DIR) / template_relative_path
    if not template.exists():
        raise ProcessingError(f"{config.label} has no verified report-card template yet.")
    comment_relative_path = config.teacher_comment_branches.get(branch)
    comment_template = Path(settings.BASE_DIR) / comment_relative_path if comment_relative_path else None
    if comment_template is not None and not comment_template.is_file():
        raise ProcessingError(f"The {branch} Teacher Comment template file cannot be found.")
    # Use the workbook the teacher downloaded, reviewed, and uploaded back.
    # The JSON file supplies job metadata only.
    del context
    reviewed_path = job_dir / f".reviewed-scoring-{uuid.uuid4().hex}.xlsm"
    calculated_path: Path | None = None
    try:
        with reviewed_path.open("wb") as destination:
            for chunk in scoring_workbook.chunks():
                destination.write(chunk)
        calculated_path = recalculate_scoring_workbook_if_needed(reviewed_path, job_dir, grade, period)
        uploads, attendance_warnings = build_report_uploads_from_scoring_workbook(
            calculated_path, grade, period, attendance_workbook
        )
    finally:
        try:
            reviewed_path.unlink(missing_ok=True)
        except PermissionError:
            # Preserve the useful ProcessingError (for example, missing saved
            # formula results) instead of masking it with a Windows file lock.
            logger.warning("Could not remove temporary reviewed scoring workbook: %s", reviewed_path,
                           exc_info=True)
        if calculated_path is not None and calculated_path != reviewed_path:
            shutil.rmtree(calculated_path.parent.parent, ignore_errors=True)
    release_memory()
    report_card_memory("after-scoring-workbook-read")
    class_label = report_class_label(uploads, grade)
    save_report_context(job_dir, academic_year, period, grade, class_label)
    archive, count, report_format, warning = generate_report_cards(
        template, job_dir, uploads, academic_year, period, grade, comment_template
    )
    return {
        "report_cards": {"available": True, "filename": archive.name, "count": count, "format": report_format,
                         "teacher_comments_included": bool(comment_template),
                         "branch": branch,
                         "download": f"/api/download/{job_id}/report_cards/"},
        "warnings": attendance_warnings + ([warning] if warning else []),
    }


def generate_reports_from_scoring_upload(
    scoring_workbook,
    grade: int,
    period: str,
    academic_year: str,
    branch: str,
    attendance_workbook=None,
) -> dict[str, Any]:
    """Create report cards directly from an existing, reviewed scoring workbook."""
    config = load_grade_config(grade)
    if period not in config.periods:
        raise ProcessingError(f"Choose one of these quarters: {', '.join(config.periods)}.")
    if not is_scoring_workbook_upload(scoring_workbook):
        raise ProcessingError("Choose a valid .xlsm scoring workbook.")
    if attendance_workbook is not None and not is_xlsx_upload(attendance_workbook):
        raise ProcessingError("Attendance file must be a valid .xlsx workbook.")
    if not academic_year.strip():
        raise ProcessingError("Enter the academic year shown on the report card.")
    if branch not in config.report_branches:
        raise ProcessingError("Choose a configured report-card branch for this grade.")

    job_id = uuid.uuid4().hex
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    saved_workbook = output_path_for_new_job(job_id, grade)
    try:
        with saved_workbook.open("wb") as destination:
            for chunk in scoring_workbook.chunks():
                destination.write(chunk)
        save_report_context(job_dir, academic_year.strip(), period, grade)
        result = generate_reports_for_job(job_id, grade, branch, scoring_workbook, attendance_workbook)
        result.update({
            "job_id": job_id,
            "grade": grade,
            "grade_label": config.label,
            "period": period,
            "student_count": result["report_cards"]["count"],
            "subjects": [
                {"name": subject.label, "source_subject": subject.source_subject, "source_period": period}
                for subject in config.subjects
            ],
            "report_branches": [{"value": name, "label": name} for name in config.report_branches],
            "warnings": result.get("warnings", []),
        })
        return result
    except Exception:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise


def output_path_for_new_job(job_id: str, grade: int) -> Path:
    """Return a scoring output path while a direct-upload job is being created."""
    return Path(settings.MLCIS_JOB_DIR) / job_id / output_filename(grade)


def process_gradebooks(
    uploads,
    period: str,
    scoring_workbook=None,
    print_stage: str = "",
    grade: int = 6,
) -> dict[str, Any]:
    started_at = time.monotonic()
    purge_expired_jobs()
    config = load_grade_config(grade)
    if period not in config.periods:
        raise ProcessingError(f"Choose Quarter {', '.join(str(i) for i in range(1, len(config.periods) + 1))}.")
    if not uploads:
        raise ProcessingError("Choose one or more .xlsx E-gradebook files.")
    if any(not is_xlsx_upload(upload) for upload in uploads):
        raise ProcessingError("Every selected file must be a valid .xlsx E-gradebook.")
    stages = print_stages(grade)
    stage = stages.get(print_stage)
    if print_stage and stage is None:
        raise ProcessingError("Choose a valid print package.")
    if stage and stage["period"] != period:
        raise ProcessingError(f"{stage['label']} must import into {stage['period']}.")
    if stage and stage["period"] in {"Q2", "Q3", "Q4"} and scoring_workbook is None:
        raise ProcessingError(f"{stage['label']} requires the scoring .xlsm downloaded from the previous print package.")
    if scoring_workbook is not None and not is_scoring_workbook_upload(scoring_workbook):
        raise ProcessingError("The continued scoring workbook must be the downloaded .xlsm file.")
    templates = configured_templates(grade)
    ensure_scoring_template_is_usable(templates["scoring"], grade)

    job_id = uuid.uuid4().hex
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    source_template = templates["scoring"]
    if scoring_workbook is not None:
        source_template = job_dir / "continued-scoring.xlsm"
        with source_template.open("wb+") as destination:
            for chunk in scoring_workbook.chunks():
                destination.write(chunk)
        try:
            ensure_scoring_template_is_usable(source_template, grade)
        except Exception:
            source_template.unlink(missing_ok=True)
            raise
    subject_uploads: list[SubjectUpload] = []
    uploads_by_subject: dict[str, SubjectUpload] = {}
    replacements: list[str] = []
    academic_year = ""
    class_label = ""
    for number, upload in enumerate(uploads, start=1):
        source_path = job_dir / f"source-{number}.xlsx"
        with source_path.open("wb+") as destination:
            for chunk in upload.chunks():
                destination.write(chunk)
        try:
            if not academic_year:
                academic_year = source_academic_year(source_path)
            if not class_label:
                class_label = _source_setting(source_path, "F17")
            for subject_upload in build_subject_uploads(source_path, upload.name, grade):
                if subject_upload.source_period and subject_upload.source_period != period:
                    raise ProcessingError(
                        f"{upload.name} / {subject_upload.mapping.label} is set to {subject_upload.source_period}; "
                        f"it cannot be imported into {period}."
                    )
                previous = uploads_by_subject.get(subject_upload.mapping.key)
                if previous is not None:
                    previous_totals = sum(student.total is not None for student in previous.students)
                    incoming_totals = sum(student.total is not None for student in subject_upload.students)
                    previous_comments = sum(any(student.comments) for student in previous.students)
                    incoming_comments = sum(any(student.comments) for student in subject_upload.students)
                    # Teachers may upload a full workbook plus a subject-specific
                    # workbook for the same class. Prefer the copy with more saved
                    # Total results so a later blank duplicate cannot erase scores.
                    keep_incoming = (incoming_totals, incoming_comments) >= (previous_totals, previous_comments)
                    if keep_incoming:
                        subject_uploads[subject_uploads.index(previous)] = subject_upload
                        uploads_by_subject[subject_upload.mapping.key] = subject_upload
                        replacements.append(
                            f"{subject_upload.mapping.label}: used {upload.name} ({incoming_totals} calculated totals) "
                            f"instead of {previous.filename} ({previous_totals} calculated totals)."
                        )
                    else:
                        replacements.append(
                            f"{subject_upload.mapping.label}: kept {previous.filename} ({previous_totals} calculated totals); "
                            f"ignored {upload.name} ({incoming_totals} calculated totals)."
                        )
                else:
                    subject_uploads.append(subject_upload)
                    uploads_by_subject[subject_upload.mapping.key] = subject_upload
        finally:
            source_path.unlink(missing_ok=True)

    subject_uploads, roster_notices = align_subject_rosters(subject_uploads)
    if not subject_uploads:
        raise ProcessingError("No supported subject data was found in the uploaded files.")

    scoring_output = job_dir / output_filename(grade)
    try:
        transferred_scores, transferred_comments = populate_scoring_template(
            source_template,
            scoring_output,
            period,
            subject_uploads,
            grade,
            clear_samples=scoring_workbook is None,
            class_label=class_label,
        )
    finally:
        if scoring_workbook is not None:
            source_template.unlink(missing_ok=True)
    with zipfile.ZipFile(scoring_output) as archive:
        vba_preserved = "xl/vbaProject.bin" in archive.namelist()
    if not vba_preserved:
        raise ProcessingError("Output validation failed: the copied scoring workbook has no VBA project.")

    first = subject_uploads[0]
    subjects_without_cached_totals = [
        item.mapping.label
        for item in subject_uploads
        if not any(student.total is not None for student in item.students)
    ]
    warnings = [
        ("The format workbook is used only as an output template. Sample data in all Q sheets is cleared."
         if scoring_workbook is None else
         "The uploaded scoring workbook is continued. Existing quarters, comments, and manual exam values are preserved."),
        f"Selected destination: {config.period_sheets[period]}; imported subjects: {', '.join(item.mapping.label for item in subject_uploads)}.",
        f"The class roster is taken from the subject with the most students ({len(first.students)}). Subject scores are matched by student ID, with English name as a fallback when an ID is missing; students absent from a subject receive 0 for that subject.",
        "Only cached numeric Total values are imported. Missing cached totals remain blank.",
        "Achievement, Attitude, Areas to improve, and Teacher's Name are imported into the matching Comment Q subject group when source comments are present.",
        "Existing #REF! formulas and external links in the format are preserved and not repaired.",
    ]
    warnings.extend(roster_notices)
    if subjects_without_cached_totals:
        warnings.append(
            "No cached Total values were found for: "
            + ", ".join(subjects_without_cached_totals)
            + ". Open those source sheets in Excel, recalculate, save, then upload again."
        )
    warnings.extend(replacements)
    save_report_context(job_dir, academic_year, period, grade, class_label)
    if stage and not stage["report"]:
        exam_label = "Exam 1" if period == "Q2" else "Exam 2"
        report_reason = f"Enter {exam_label} manually in the downloaded scoring workbook, then recalculate and print the Final Semester sheet."
    else:
        report_reason = "Download and review the scoring workbook, upload that .xlsm file below, then generate student cards."
    report_output = {"available": False, "reason": report_reason}
    return {
        "job_id": job_id,
        "print_stage": print_stage or None,
        "print_label": stage["label"] if stage else None,
        "period": period,
        "grade": grade,
        "grade_label": config.label,
        "report_branches": [{"value": name, "label": name} for name in config.report_branches],
        "student_count": len(first.students),
        "populated_students": len(first.students),
        "processing_seconds": round(time.monotonic() - started_at, 1),
        "subjects": [{"name": item.mapping.label, "source_subject": item.subject_name, "source_period": item.source_period} for item in subject_uploads],
        "warnings": warnings,
        "outputs": {
            "scoring": {"filename": scoring_download_filename(grade, class_label), "available": True, "download": f"/api/download/{job_id}/scoring/", "vba_preserved": vba_preserved, "fields_transferred": transferred_scores, "comments_transferred": transferred_comments},
            "report_cards": report_output,
        },
    }


def source_academic_year(path: Path) -> str:
    return _source_setting(path, "F11")


def output_path(job_id: str, kind: str, grade: int = 6) -> Path:
    if not job_id.isalnum():
        raise ProcessingError("Requested output was not found.")
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    context_path = job_dir / "report-context.json"
    try:
        context = json.loads(context_path.read_text(encoding="utf-8"))
        class_label = str(context.get("class_label", ""))
    except (OSError, ValueError):
        class_label = ""
    if kind == "scoring":
        filename = output_filename(grade)
    elif kind == "report_cards":
        filename = reports_filename(grade, class_label)
    else:
        raise ProcessingError("Requested output was not found.")
    path = job_dir / filename
    if not path.exists():
        raise ProcessingError("Requested output was not found.")
    return path


def consume_output(job_id: str, kind: str, grade: int = 6) -> tuple[bytes, str]:
    """Keep scoring temporarily for review; erase cards and job after delivery."""
    purge_expired_jobs()
    path = output_path(job_id, kind, grade)
    content = path.read_bytes()
    if kind == "scoring":
        context_path = path.parent / "report-context.json"
        try:
            class_label = json.loads(context_path.read_text(encoding="utf-8")).get("class_label", "")
        except (OSError, ValueError):
            class_label = ""
        filename = scoring_download_filename(grade, class_label)
    else:
        filename = path.name
    if kind == "report_cards":
        path.unlink(missing_ok=True)
        shutil.rmtree(path.parent / "student-report-cards", ignore_errors=True)
        shutil.rmtree(path.parent, ignore_errors=True)
    return content, filename
