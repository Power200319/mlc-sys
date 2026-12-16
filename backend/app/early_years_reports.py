"""Create K1--K3 Term 1 report cards from saved Score System values.

The supplied PDFs are used as the artwork. Existing example scores are removed
with transparent PDF redactions so the original rules, watermark, signatures,
and logos stay intact. Score System workbooks are opened data-only: formulas are
never recalculated or changed by this report-card flow.
"""

from __future__ import annotations

import re
import shutil
import uuid
import zipfile
from pathlib import Path

from django.conf import settings
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from .early_years import PROFILES, target_term_sheet_name, normalize
from .services import ProcessingError, safe_filename, pdf_report_font_archive


# Main data columns in the approved Term 1 Score System templates. Outcome
# scores and all available summary values are read directly from saved cells.
SCORE_LAYOUTS = {
    "K1": {
        "personal": ("G", "H", "I", "J", "K"),
        "English": ("L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W"),
        "Khmer": ("Y", "Z", "AA", "AB", "AC"),
        "Child Development": ("AE", "AF", "AG", "AH", "AI"),
        "Class Behavior": ("AK", "AL", "AM"),
        "attendance": ("AO", "AP", "AQ", "AR", "AS"),
        "averages": {"English": "X", "Khmer": "AD", "Child Development": "AJ", "Class Behavior": "AN"},
        "summary": ("AT", "AU"),
    },
    "K2": {
        "personal": ("G", "H", "I", "J", "K"),
        "English": ("L", "M", "N", "O", "P", "Q", "R"),
        "Mathematics": ("T", "U", "V", "W", "X", "Y", "Z"),
        "Science": ("AB", "AC", "AD", "AE", "AF", "AG"),
        "Khmer": ("AI", "AJ", "AK", "AL", "AM"),
        "Child Development": ("AP", "AQ", "AR", "AS", "AT"),
        "Class Behavior": ("AV", "AW", "AX"),
        "attendance": ("AZ", "BA", "BB", "BC", "BD"),
        "averages": {"English": "S", "Mathematics": "AA", "Science": "AH", "Khmer": "AO", "Child Development": "AU", "Class Behavior": "AY"},
        "summary": ("BE", "BF"),
    },
    "K3": {
        "personal": ("G", "H", "I", "J", "K"),
        "English": ("L", "M", "N", "O", "P", "Q", "R", "S", "T", "U"),
        "Mathematics": ("W", "X", "Y", "Z", "AA", "AB", "AC"),
        "Science": ("AE", "AF", "AG", "AH"),
        "Khmer": ("AJ", "AK", "AL", "AM", "AN", "AO"),
        "Child Development": ("AT", "AU", "AV", "AW", "AX"),
        "Class Behavior": ("AZ", "BA", "BB"),
        "attendance": ("BD", "BE", "BF", "BG", "BH"),
        "averages": {"English": "V", "Mathematics": "AD", "Science": "AI", "Khmer": "AS", "Child Development": "AY", "Class Behavior": "BC"},
        "summary": ("BI", "BJ"),
    },
}

SUBJECT_ALIASES = {
    "English": ("english",),
    "Mathematics": ("mathematics",),
    "Science": ("science",),
    "Khmer": ("khmer",),
    "Child Development": ("child development",),
    "Class Behavior": ("class behavior",),
    "Personal Care": ("personal care",),
}
PDF_REGIONS = {
    "K1": {
        "English": (0, (200, 245), (250, 290), (260, 738)),
        "Khmer": (0, (480, 520), (530, 570), (240, 386)),
        "Personal Care": (0, None, (510, 545), (440, 650)),
        "Child Development": (1, (200, 245), (245, 290), (78, 207)),
        "Class Behavior": (1, (470, 505), (520, 560), (78, 155)),
    },
    "K2": {
        "English": (0, (200, 245), (245, 285), (298, 720)),
        "Mathematics": (0, (470, 505), (520, 560), (270, 492)),
        "Personal Care": (0, None, (500, 535), (550, 735)),
        "Science": (1, (200, 245), (250, 290), (64, 256)),
        "Khmer": (1, (470, 510), (515, 555), (65, 225)),
        "Child Development": (1, (470, 510), (520, 560), (280, 446)),
        "Class Behavior": (1, (200, 245), (245, 285), (300, 444)),
    },
    "K3": {
        "English": (0, (215, 260), (260, 300), (278, 735)),
        "Mathematics": (0, (470, 520), (520, 565), (260, 517)),
        "Science": (0, (475, 525), (525, 570), (580, 738)),
        "Khmer": (1, (465, 515), (515, 560), (68, 223)),
        "Child Development": (1, (195, 245), (240, 290), (70, 208)),
        "Class Behavior": (1, (195, 245), (240, 285), (295, 400)),
        "Personal Care": (1, None, (510, 555), (290, 450)),
    },
}
GRADE_SCALE = ((9, "A"), (8, "B"), (7, "C"), (6, "D"), (5, "E"), (0, "F"))

REPORT_CARD_TEMPLATES = {
    "PL": "report-card-term1.pdf",
    "BMC": "report-card-term1-bmc.pdf",
    "CAR": "report-card-term1-car.pdf",
    "CKD": "report-card-term1-ckd.pdf",
    "GPP": "report-card-term1-gpp.pdf",
    "PPT": "report-card-term1-ppt.pdf",
}

# Header field boxes measured from the branch PDFs. K1 CAR has an A4 artwork
# variant; K2 also has both letter-size and A4 layouts.
BRANCH_HEADER_LAYOUTS = {
    "K1-a4": {
        "fields": {
            "km_year": (0, (70, 171, 125, 187)), "km_name": (0, (70, 189, 190, 204)), "km_id": (0, (70, 206, 125, 221)),
            "year": (0, (348, 172, 401, 188)), "name": (0, (347, 190, 495, 205)), "id": (0, (349, 207, 400, 221)),
            "grade": (0, (530, 172, 562, 188)), "group": (0, (531, 190, 550, 205)), "sex": (0, (530, 207, 544, 221)),
        },
        "baselines": {"km_year": 183.4, "km_name": None, "km_id": 217.1, "year": 183.8, "name": 200.7, "id": 217.5, "grade": 183.8, "group": 200.7, "sex": 217.5},
        "text_x": {"km_year": 72.4, "km_name": 72.4, "km_id": 72.4, "year": 350.4, "name": 351.0, "id": 351.0, "grade": 532.1, "group": 533.3, "sex": 532.8},
        # Match this artwork's 9 pt Khmer metadata labels. The HTML font's
        # glyph box begins above its layout box, so offset it onto the row.
        "offsets": {"km_name": 2.5},
        "khmer_name_font_size": 9,
    },
    "K1": {
        "fields": {
            "km_year": (0, (91, 157, 175, 178)), "km_name": (0, (91, 173, 180, 195)), "km_id": (0, (91, 190, 175, 211)),
            "year": (0, (354, 157, 487, 179)), "name": (0, (354, 174, 487, 195)), "id": (0, (354, 190, 487, 211)),
            "grade": (0, (525, 157, 558, 179)), "group": (0, (526, 174, 558, 195)), "sex": (0, (525, 190, 558, 211)),
        },
        "baselines": {"km_year": 173.0, "km_name": 0, "km_id": 204.6, "year": 174.5, "name": 190.5, "id": 206.5, "grade": 174.5, "group": 190.5, "sex": 206.5},
        "text_x": {"km_year": 94, "km_name": 94, "km_id": 94, "year": 356, "name": 356, "id": 356, "grade": 526, "group": 528, "sex": 527},
        # K1 letter-size Khmer labels are 8.46 pt. insert_htmlbox places the
        # glyphs ~2.7 pt above its box, so move the name down onto its row.
        "offsets": {"km_name": 7.1},
        "khmer_name_font_size": 8.46,
    },
    "K2-letter": {
        "fields": {
            "km_year": (0, (95, 180, 170, 202)), "km_name": (0, (95, 197, 175, 219)), "km_id": (0, (91, 216, 175, 239)),
            "year": (0, (359, 180, 487, 203)), "name": (0, (359, 197, 487, 220)), "id": (0, (361, 215, 487, 239)),
            "grade": (0, (526, 180, 558, 203)), "group": (0, (527, 197, 558, 220)), "sex": (0, (527, 215, 558, 239)),
        },
        "baselines": {"km_year": 194.3, "km_name": 0, "km_id": 228.6, "year": 196.5, "name": 213.5, "id": 230.5, "grade": 196.5, "group": 213.5, "sex": 230.5},
        "text_x": {"km_year": 98, "km_name": 98, "km_id": 94, "year": 361, "name": 362, "id": 364, "grade": 528, "group": 529, "sex": 529},
        "offsets": {"km_name": 5.5},
        "khmer_name_font_size": 9.42,
    },
    "K2-a4": {
        "fields": {
            "km_year": (0, (74, 191, 157, 215)), "km_name": (0, (73, 210, 160, 235)), "km_id": (0, (70, 228, 157, 253)),
            "year": (0, (354, 191, 492, 217)), "name": (0, (354, 210, 492, 235)), "id": (0, (356, 228, 492, 253)),
            "grade": (0, (531, 191, 566, 217)), "group": (0, (532, 210, 566, 235)), "sex": (0, (531, 228, 566, 253)),
        },
        "baselines": {"km_year": 206.1, "km_name": 0, "km_id": 242.5, "year": 207.5, "name": 224.5, "id": 241.5, "grade": 207.5, "group": 224.5, "sex": 241.5},
        "text_x": {"km_year": 77, "km_name": 76, "km_id": 72, "year": 356, "name": 357, "id": 359, "grade": 534, "group": 535, "sex": 534},
        "offsets": {"km_name": 5.1},
        "khmer_name_font_size": 9.42,
    },
    "K3-a4": {
        "fields": {
            "km_year": (0, (72, 183, 190, 201)), "km_name": (0, (72, 199, 200, 218)), "km_id": (0, (72, 216, 160, 234)),
            "year": (0, (350, 183, 480, 199)), "name": (0, (350, 200, 480, 215)), "id": (0, (350, 216, 480, 231)),
            "grade": (0, (526, 183, 565, 199)), "group": (0, (526, 200, 565, 216)), "sex": (0, (526, 217, 565, 233)),
        },
        "baselines": {"km_year": 197.0, "km_name": 0, "km_id": 231.0, "year": 197.5, "name": 214.3, "id": 228.5, "grade": 197.5, "group": 214.3, "sex": 231.2},
        "text_x": {"km_year": 74, "km_name": 74, "km_id": 74, "year": 351, "name": 350, "id": 350, "grade": 526, "group": 526, "sex": 526},
        "offsets": {"km_name": 3.0},
        "khmer_name_font_size": 8.46,
    },
    "K3": {
        "fields": {
            "km_year": (0, (91, 171, 172, 195)), "km_name": (0, (91, 187, 180, 211)), "km_id": (0, (91, 204, 172, 229)),
            "year": (0, (353, 171, 482, 195)), "name": (0, (352, 188, 482, 211)), "id": (0, (351, 204, 482, 229)),
            "grade": (0, (517, 171, 551, 195)), "group": (0, (518, 188, 551, 211)), "sex": (0, (518, 204, 551, 229)),
        },
        "baselines": {"km_year": 183.9, "km_name": 0, "km_id": 217.4, "year": 184.5, "name": 201.5, "id": 218.5, "grade": 184.5, "group": 201.5, "sex": 218.5},
        "text_x": {"km_year": 94, "km_name": 94, "km_id": 94, "year": 356, "name": 355, "id": 354, "grade": 520, "group": 521, "sex": 521},
        "offsets": {"km_name": 5.8},
        "khmer_name_font_size": 8.46,
    },
}


def _grade_letter(value):
    """Format numeric outcome scores using the scale printed on the K cards."""
    if value in (None, ""):
        return ""
    try:
        score = float(value)
    except (TypeError, ValueError):
        return ""
    for minimum, letter in GRADE_SCALE:
        if score >= minimum:
            return letter
    return "F"


def _score_students(workbook_path: Path, grade: str) -> tuple[list[dict], object, dict]:
    if workbook_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ProcessingError("Upload the saved K Score System workbook (.xlsx or .xlsm).")
    try:
        workbook = load_workbook(workbook_path, data_only=True, read_only=True, keep_vba=workbook_path.suffix.lower() == ".xlsm")
    except Exception as error:
        raise ProcessingError(f"Could not read the K Score System workbook: {error}") from error
    try:
        try:
            sheet_name = target_term_sheet_name(workbook, "T1")
        except ProcessingError as error:
            raise ProcessingError("The uploaded Score System has no Term 1 Score sheet.") from error
        sheet = workbook[sheet_name]
        columns = {}
        header_rows = list(sheet.iter_rows(min_row=9, max_row=11, values_only=True))
        for col in range(sheet.max_column):
            for row_values in header_rows:
                label = normalize(row_values[col] if col < len(row_values) else None)
                if label in {"fullname", "fullnameinenglish"}:
                    columns["name"] = col
                elif label in {"fullnameinkhmer", "khmername"}:
                    columns["khmer_name"] = col
                elif label in {"id", "studentid"}:
                    columns["id"] = col
                elif label in {"sex", "gender"}:
                    columns["sex"] = col
                elif label == "group":
                    columns["group"] = col
                elif label in {"n", "no", "number"}:
                    columns["ref"] = col
        if not {"name", "id"}.issubset(columns):
            raise ProcessingError("Could not locate student name and ID columns in the uploaded Score System.")
        class_label = ""
        top_rows = sheet.iter_rows(
            min_row=1, max_row=min(9, sheet.max_row),
            min_col=1, max_col=min(12, sheet.max_column), values_only=True,
        )
        for row_values in top_rows:
            for candidate_value in row_values:
                candidate = str(candidate_value or "").strip()
                if re.fullmatch(rf"{grade}\s*[-–]\s*[A-Z0-9]+", candidate, re.IGNORECASE):
                    class_label = candidate.replace(" ", "")
                    break
            if class_label:
                break
        students = []
        outcome_columns = {
            subject: [column_index_from_string(column) - 1 for column in score_columns]
            for subject, score_columns in SCORE_LAYOUTS[grade].items()
            if subject not in {"personal", "attendance", "averages", "summary"}
        }
        personal_columns = [column_index_from_string(column) - 1 for column in SCORE_LAYOUTS[grade]["personal"]]
        average_columns = {
            subject: column_index_from_string(column) - 1
            for subject, column in SCORE_LAYOUTS[grade]["averages"].items()
        }
        attendance_columns = [column_index_from_string(column) - 1 for column in SCORE_LAYOUTS[grade]["attendance"]]
        summary_columns = [column_index_from_string(column) - 1 for column in SCORE_LAYOUTS[grade]["summary"]]

        def value_at(row_values, column_index):
            return row_values[column_index] if column_index < len(row_values) else None

        for row, row_values in enumerate(
            sheet.iter_rows(min_row=13, max_row=sheet.max_row, values_only=True), start=13
        ):
            name = value_at(row_values, columns["name"])
            if not str(name or "").strip():
                continue
            student = {
                "row": row,
                "name": str(name).strip(),
                "khmer_name": value_at(row_values, columns["khmer_name"]) if "khmer_name" in columns else "",
                "id": value_at(row_values, columns["id"]),
                "sex": value_at(row_values, columns["sex"]) if "sex" in columns else "",
                "group": value_at(row_values, columns["group"]) if "group" in columns else "",
                "grade_label": class_label or grade,
                "ref": value_at(row_values, columns["ref"]) if "ref" in columns else len(students) + 1,
                "outcomes": {}, "averages": {}, "attendance": [], "summary": [],
            }
            sex_key = str(student["sex"] or "").strip().casefold()
            if sex_key in {"ប", "ប្រុស", "male", "m"}:
                student["sex"] = "M"
            elif sex_key in {"ស", "ស្រី", "female", "f"}:
                student["sex"] = "F"
            for subject, score_columns in outcome_columns.items():
                student["outcomes"][subject] = [value_at(row_values, column) for column in score_columns]
            student["personal"] = [value_at(row_values, column) for column in personal_columns]
            student["averages"] = {
                subject: value_at(row_values, column)
                for subject, column in average_columns.items()
            }
            student["attendance"] = [value_at(row_values, column) for column in attendance_columns]
            student["summary"] = [value_at(row_values, column) for column in summary_columns]
            students.append(student)
        if not students:
            raise ProcessingError("No students were found in the Term 1 Score System.")
        # Excel formula caches must be present because the report flow reads
        # only saved values and intentionally does not recalculate formulas.
        if all(student["summary"][0] in (None, "") for student in students):
            raise ProcessingError("The Score System has no saved summary results. Open it in Excel, recalculate and save, then upload it again.")
        return students, workbook, sheet
    except Exception:
        workbook.close()
        raise


def _pdf_layout(template_path: Path, grade: str, *, preserve_template_columns: bool = False):
    import fitz

    doc = fitz.open(template_path)
    placements = {}
    sections = {subject: True for subject in PDF_REGIONS[grade]}
    span_cache = {}

    def position_for(page, page_no, word, column_bounds=None):
        rect = fitz.Rect(word[:4])
        if column_bounds:
            box_width = column_bounds[1] - column_bounds[0]
            center = (word[0] + word[2]) / 2 if preserve_template_columns else sum(column_bounds) / 2
            rect.x0, rect.x1 = center - box_width / 2, center + box_width / 2
        color = (0, 0, 0)
        best_overlap = 0
        if page_no not in span_cache:
            span_cache[page_no] = [
                span for block in page.get_text("dict")["blocks"]
                for line in block.get("lines", []) for span in line.get("spans", [])
            ]
        for span in span_cache[page_no]:
            span_rect = fitz.Rect(span["bbox"])
            overlap = rect & span_rect
            if overlap.is_empty:
                continue
            ratio = overlap.get_area() / max(0.01, min(rect.get_area(), span_rect.get_area()))
            if ratio > best_overlap:
                best_overlap = ratio
                raw_color = span.get("color", 0)
                color = (((raw_color >> 16) & 255) / 255, ((raw_color >> 8) & 255) / 255, (raw_color & 255) / 255)
        return {"page": page_no, "rect": rect, "color": color}

    def blank_cell(page, page_no, bounds, top, bottom):
        left, right = bounds
        rect = fitz.Rect(left, top + 1.0, right, bottom - 1.0)
        return {
            "page": page_no,
            "rect": rect,
            "color": _pdf_text_color(page, rect),
            "baseline": (top + bottom) / 2 + 3.0,
        }

    def horizontal_edges(page, centers, lower, upper):
        values = []
        for drawing in page.get_drawings():
            for item in drawing["items"]:
                if item[0] == "re":
                    rect = item[1]
                    if any(rect.x0 - 1 <= center <= rect.x1 + 1 for center in centers):
                        values.extend((rect.y0, rect.y1))
                elif item[0] == "l":
                    first, second = item[1], item[2]
                    if abs(first.y - second.y) < 0.3 and any(
                        min(first.x, second.x) - 1 <= center <= max(first.x, second.x) + 1
                        for center in centers
                    ):
                        values.append(first.y)
        groups = []
        for value in sorted(value for value in values if lower <= value <= upper):
            if not groups or value - groups[-1][-1] > 1.5:
                groups.append([value])
            else:
                groups[-1].append(value)
        return [sum(group) / len(group) for group in groups]

    def blank_outcome_rows(page, page_no, score_x, letter_x, y_range, expected):
        centers = [sum(letter_x) / 2]
        if score_x:
            centers.append(sum(score_x) / 2)
        edges = horizontal_edges(page, centers, y_range[0] - 20, y_range[1] + 30)
        header_bottom = y_range[0]
        for word in page.get_text("words"):
            for column in (score_x, letter_x):
                if column and column[0] - 5 <= word[0] <= column[1] + 5 and y_range[0] - 25 <= word[1] <= y_range[1] + 10:
                    if word[4].strip().casefold() in {"percent", "letter", "grade"}:
                        header_bottom = max(header_bottom, word[3])
        body_start = max(y_range[0], header_bottom + 1.0)
        first_column_right = min(score_x[0] if score_x else letter_x[0], letter_x[0]) - 2
        first_column_left = max(0, first_column_right - 160)
        section_headers = (
            "reading comprehension", "writing skills", "speaking and listening skills",
            "pre-reading skills", "pre-writing skills",
        )
        rows = []
        for top, bottom in zip(edges, edges[1:]):
            midpoint = (top + bottom) / 2
            if midpoint < body_start or midpoint > y_range[1] or not 18 <= bottom - top <= 90:
                continue
            clipped = fitz.Rect(first_column_left, top + 0.3, first_column_right, bottom - 0.3)
            label = " ".join(word[4] for word in page.get_text("words", clip=clipped)).strip().casefold()
            if "overall grade" in label or any(label.startswith(header) for header in section_headers):
                continue
            rows.append((top, bottom))
        if len(rows) != expected:
            return []
        return [
            (blank_cell(page, page_no, score_x, top, bottom) if score_x else None,
             blank_cell(page, page_no, letter_x, top, bottom))
            for top, bottom in rows
        ]

    for subject, (page_no, score_x, letter_x, y_range) in PDF_REGIONS[grade].items():
        page = doc[page_no]
        words = page.get_text("words")
        in_y = lambda word: y_range[0] <= word[1] <= y_range[1]
        scores = []
        letters = []
        for word in words:
            token = word[4].strip()
            if score_x and in_y(word) and score_x[0] <= word[0] <= score_x[1] and re.fullmatch(r"\d+\.\d+", token):
                scores.append(position_for(page, page_no, word, score_x))
            if in_y(word) and letter_x[0] <= word[0] <= letter_x[1] and token.upper() in {"A", "B", "C", "D", "E", "F", "I"}:
                letters.append({**position_for(page, page_no, word, letter_x), "value": token.upper()})
        scores.sort(key=lambda position: (position["rect"].y0, position["rect"].x0))
        letters.sort(key=lambda position: (position["rect"].y0, position["rect"].x0))
        average = None
        average_letter = None
        if score_x:
            overall_blocks = [fitz.Rect(block[:4]) for block in page.get_text("blocks") if "overall grade" in block[4].lower()]
            overall_blocks.sort(key=lambda block: abs(block.y0 - y_range[1]))
            for block in overall_blocks:
                if not (y_range[0] - 25 <= block.y0 <= y_range[1] + 40):
                    continue
                in_left_lane = score_x[0] < page.rect.width / 2
                values = [
                    word for word in words
                    if block.y0 - 24 <= word[1] <= block.y1 + 8
                    and ((word[0] < page.rect.width / 2) == in_left_lane)
                    and score_x[0] - 2 <= word[0] <= score_x[1] + 4
                    and re.fullmatch(r"\d+\.\d+", word[4].strip())
                ]
                if values:
                    candidate = min(values, key=lambda word: abs((word[1] + word[3]) / 2 - (block.y0 + block.y1) / 2))
                    average = position_for(page, page_no, candidate, score_x)
                    grade_words = [
                        word for word in words
                        if abs((word[1] + word[3]) / 2 - (candidate[1] + candidate[3]) / 2) <= 4
                        and letter_x[0] - 2 <= word[0] <= letter_x[1] + 4
                        and ((word[0] < page.rect.width / 2) == in_left_lane)
                        and word[4].strip().upper() in {"A", "B", "C", "D", "E", "F", "I"}
                    ]
                    if grade_words:
                        grade_word = min(grade_words, key=lambda word: abs(word[0] - sum(letter_x) / 2))
                        average_letter = position_for(page, page_no, grade_word, letter_x)
                    break
            if average:
                scores = [position for position in scores if abs(position["rect"].y0 - average["rect"].y0) > 3]
                letters = [position for position in letters if abs(position["rect"].y0 - average["rect"].y0) > 3]

        expected = 5 if subject == "Personal Care" else len(SCORE_LAYOUTS[grade].get(subject, ()))
        if expected and (not scores if score_x else not letters):
            blank_rows = blank_outcome_rows(page, page_no, score_x, letter_x, y_range, expected)
            if len(blank_rows) == expected:
                if score_x:
                    scores = [score for score, _ in blank_rows]
                letters = [letter for _, letter in blank_rows]
        if score_x and average is None:
            in_left_lane = score_x[0] < page.rect.width / 2
            average_labels = [
                fitz.Rect(rect) for rect in page.search_for("Overall Grade")
                if y_range[0] - 25 <= rect.y0 <= y_range[1] + 40
                and ((rect.x0 < page.rect.width / 2) == in_left_lane)
            ]
            if average_labels:
                label = min(average_labels, key=lambda rect: abs(rect.y0 - y_range[1]))
                average = blank_cell(page, page_no, score_x, label.y0 - 1.0, label.y1 + 1.0)
                average_letter = blank_cell(page, page_no, letter_x, label.y0 - 1.0, label.y1 + 1.0)
        placements[subject] = {"scores": scores, "letters": letters, "average": average, "average_letter": average_letter}
    doc.close()
    return sections, placements

def _insert_text(page, rect, text, *, font="cardserif", fontfile=None, size=9, align=0, color=(0, 0, 0), archive=None, khmer=False, khmer_css="", baseline=None):
    import fitz
    if text in (None, ""):
        return
    box = fitz.Rect(rect)
    if khmer and archive:
        from html import escape
        # Khmer vowel and diacritic marks can extend above the nominal glyph
        # line. Give the HTML box extra headroom while keeping the visible text
        # at the same vertical position, so marks do not get clipped at the
        # top edge of the student-name field.
        box.y0 -= 3.0
        css = khmer_css + f"html,body,div{{margin:0;padding:0;font-family:KhmerCard;font-size:{size}pt;line-height:1.1;white-space:nowrap;color:#000;}}div{{padding-top:3pt;}}"
        page.insert_htmlbox(box, f"<div>{escape(str(text))}</div>", css=css, archive=archive, scale_low=0.7, overlay=True)
        return
    if fontfile:
        page.insert_font(fontname=font, fontfile=str(fontfile))
        measure = fitz.Font(fontfile=str(fontfile))
        width = measure.text_length(str(text), fontsize=size)
        if width > box.width:
            size *= max(0.4, box.width / width * 0.94)
            width = measure.text_length(str(text), fontsize=size)
        if align == 1:
            x = box.x0 + max(0, (box.width - width) / 2)
        elif align == 2:
            x = box.x1 - width
        else:
            x = box.x0
        page.insert_text((x, baseline if baseline is not None else box.y1 - 1.2), str(text), fontname=font, fontsize=size, color=color, overlay=True)


def _replace_cell(page, position, value, *, letter=False, font_name="cardserif", font_path=None, archive=None, khmer=False, number_format="2f", baseline_offset=0):
    import fitz
    rect = position["rect"]
    color = position.get("color")
    if color is None:
        color = _pdf_text_color(page, rect)
    page.add_redact_annot(rect, fill=None, cross_out=False)
    page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
    if value in (None, ""):
        return
    if letter:
        text = _grade_letter(value)
    elif isinstance(value, (float, int)):
        text = f"{float(value):.2f}" if number_format == "2f" else f"{float(value):g}"
    else:
        text = str(value)
    _insert_text(page, rect, text, font=font_name, fontfile=font_path, size=max(7, min(10, rect.height * 0.9)), align=1, color=color, archive=archive, khmer=khmer, baseline=position.get("baseline", rect.y1 - 1.2) + baseline_offset)


def _pdf_text_color(page, rect):
    import fitz
    rect = fitz.Rect(rect)
    best_overlap = 0
    color = (0, 0, 0)
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                span_rect = fitz.Rect(span["bbox"])
                overlap = rect & span_rect
                if overlap.is_empty:
                    continue
                ratio = overlap.get_area() / max(0.01, min(rect.get_area(), span_rect.get_area()))
                if ratio > best_overlap:
                    best_overlap = ratio
                    raw_color = span.get("color", 0)
                    color = (((raw_color >> 16) & 255) / 255, ((raw_color >> 8) & 255) / 255, (raw_color & 255) / 255)
    return color


def _make_student_pdf(template_path: Path, output_path: Path, student: dict, grade: str, sections, placements, year: str, branch: str = "PL"):
    import fitz
    document = fitz.open(template_path)
    font_archive, font_css, khmer_font, latin_font, latin_bold_font = pdf_report_font_archive()

    def blank_value_cell(page, label_rect):
        """Find the empty value cell to the right of a printed row label."""
        center_y = (label_rect.y0 + label_rect.y1) / 2
        x_edges = []
        for drawing in page.get_drawings():
            for item in drawing["items"]:
                if item[0] == "re":
                    rect = item[1]
                    if rect.y0 - 1 <= center_y <= rect.y1 + 1:
                        x_edges.extend((rect.x0, rect.x1))
                elif item[0] == "l":
                    first, second = item[1], item[2]
                    if abs(first.x - second.x) < 0.3 and min(first.y, second.y) - 1 <= center_y <= max(first.y, second.y) + 1:
                        x_edges.append(first.x)
        grouped_x = []
        for value in sorted(value for value in x_edges if value > label_rect.x1 + 4):
            if not grouped_x or value - grouped_x[-1][-1] > 2.0:
                grouped_x.append([value])
            else:
                grouped_x[-1].append(value)
        edges_x = [sum(group) / len(group) for group in grouped_x]
        if len(edges_x) < 2:
            return None
        left, right = edges_x[0], edges_x[1]
        if not 12 <= right - left <= 180:
            return None
        center_x = (left + right) / 2
        y_edges = []
        for drawing in page.get_drawings():
            for item in drawing["items"]:
                if item[0] == "re":
                    rect = item[1]
                    if rect.x0 - 1 <= center_x <= rect.x1 + 1:
                        y_edges.extend((rect.y0, rect.y1))
                elif item[0] == "l":
                    first, second = item[1], item[2]
                    if abs(first.y - second.y) < 0.3 and min(first.x, second.x) - 1 <= center_x <= max(first.x, second.x) + 1:
                        y_edges.append(first.y)
        y_edges = sorted(set(round(value, 1) for value in y_edges if label_rect.y0 - 14 <= value <= label_rect.y1 + 14))
        top_edges = [value for value in y_edges if value <= center_y]
        bottom_edges = [value for value in y_edges if value >= center_y]
        top = max(top_edges) if top_edges else label_rect.y0 - 1
        bottom = min(bottom_edges) if bottom_edges else label_rect.y1 + 1
        rect = fitz.Rect(left + 1, top + 1, right - 1, bottom - 1)
        return {"page": page.number, "rect": rect, "color": _pdf_text_color(page, rect), "baseline": (top + bottom) / 2 + 3.0}


    # Set the most visible content first: values are put in the original cell
    # boxes measured from the approved PDF template.
    for subject, subject_positions in placements.items():
        if subject == "Personal Care":
            source_values = student["personal"]
        else:
            source_values = student["outcomes"].get(subject, [])
        score_boxes = subject_positions["scores"]
        letter_boxes = subject_positions["letters"]
        # section letter boxes may include the score-column letters; only pair
        # letters with data rows by matching the y-coordinate of each score.
        if subject == "Personal Care":
            boxes = letter_boxes[-len(source_values):] if source_values else []
            for box, value in zip(boxes, source_values):
                # Personal Care is already stored as letter grades in columns
                # G:K of the Score System. Preserve those values as-is; the
                # regular subject columns contain numeric scores that need the
                # report-card scale conversion below.
                _replace_cell(document[box["page"]], box, value, font_path=latin_font)
            continue
        if len(score_boxes) != len(source_values):
            raise ProcessingError(f"{grade} {subject}: PDF has {len(score_boxes)} score cells but Score System has {len(source_values)} outcome columns. Check the approved template mapping.")
        for box, value in zip(score_boxes, source_values):
            _replace_cell(document[box["page"]], box, value, font_path=latin_font)
            grade_boxes = [item for item in letter_boxes if abs(item["rect"].y0 - box["rect"].y0) <= 3 and item["rect"].x0 > box["rect"].x0]
            if grade_boxes:
                _replace_cell(document[grade_boxes[0]["page"]], grade_boxes[0], value, letter=True, font_path=latin_font)
        average = student["averages"].get(subject)
        if subject_positions["average"]:
            _replace_cell(document[subject_positions["average"]["page"]], subject_positions["average"], average, font_path=latin_font)
            avg_letter = subject_positions.get("average_letter")
            if avg_letter:
                _replace_cell(document[avg_letter["page"]], avg_letter, average, letter=True, font_path=latin_font)

    # Replace attendance, overall summary, and reference values in place.
    for page in document:
        for block in page.get_text("blocks"):
            line = " ".join(str(block[4]).split())
            values = None
            if "Total School Days" in line:
                values = [student["attendance"][0]]
            elif "Excused Absences" in line:
                values = [student["attendance"][1]]
            elif "Unexcused Absence" in line:
                values = [student["attendance"][2]]
            elif "Times Tardy" in line:
                values = [student["attendance"][3]]
            elif "Overall Presence" in line:
                presence = student["attendance"][4]
                if isinstance(presence, (int, float)):
                    percent = presence * 100 if 0 <= float(presence) <= 1 else presence
                    presence = f"{percent:.2f}%"
                values = [presence]
            elif "Overall Average" in line:
                values = [student["summary"][0]]
            elif "Letter Grade" in line and "% Grade" not in line:
                values = [student["summary"][1]]
            if not values:
                continue
            words = [w for w in page.get_text("words") if w[5] == block[5] and block[0] - 2 <= w[0] <= block[2] + 2]
            candidates = [w for w in words if re.fullmatch(r"(?:\d+(?:\.\d+)?%?|[A-FI])", w[4].strip(), re.IGNORECASE)]
            if not candidates:
                if values[0] in (None, ""):
                    continue
                blank_cell = None
                if "Total School Days" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Total School Days") if blank_value_cell(page, rect)), None)
                elif "Excused Absences" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Excused Absences") if blank_value_cell(page, rect)), None)
                elif "Unexcused Absence" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Unexcused Absence") if blank_value_cell(page, rect)), None)
                elif "Times Tardy" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Times Tardy") if blank_value_cell(page, rect)), None)
                elif "Overall Presence" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Overall Presence") if blank_value_cell(page, rect)), None)
                elif "Overall Average" in line:
                    blank_cell = next((blank_value_cell(page, rect) for rect in page.search_for("Overall Average") if blank_value_cell(page, rect)), None)
                elif "Letter Grade" in line and "% Grade" not in line:
                    average_labels = page.search_for("Overall Average")
                    grade_labels = page.search_for("Letter Grade")
                    if average_labels and grade_labels:
                        average_label = min(average_labels, key=lambda rect: rect.y0)
                        related = [rect for rect in grade_labels if average_label.y1 < rect.y0 < average_label.y1 + 40 and abs(rect.x0 - average_label.x0) < 30]
                        if related:
                            blank_cell = blank_value_cell(page, min(related, key=lambda rect: rect.y0))
                if blank_cell:
                    is_attendance_count = any(label in line for label in (
                        "Total School Days", "Excused Absences", "Unexcused Absence", "Times Tardy",
                    ))
                    _replace_cell(page, blank_cell, values[0], font_path=latin_font,
                                  number_format="g" if is_attendance_count else "2f")
                continue
            target = candidates[-1]
            value_rect = fitz.Rect(target[:4])
            if grade in {"K1", "K2", "K3"} and any(label in line for label in (
                "Total School Days", "Excused Absences", "Unexcused Absence",
                "Times Tardy", "Overall Presence",
            )):
                # Use each template's full attendance value cell. The sample
                # percentage word box is too narrow, so longer values shrink
                # far below the surrounding text size.
                if page.rect.width > 600:
                    # Letter-size branch artwork uses a shifted attendance
                    # value column compared with PL's A4 layout.
                    attendance_cell_bounds = {
                        "K1": (209.9, 289.4),
                        "K2": (258.0, 296.8),
                        "K3": (253.2, 290.6),
                    }
                else:
                    # A4 PL/CAR/GPP/PPT artwork keeps the original value lane.
                    attendance_cell_bounds = {
                        "K1": (195.6, 280.1),
                        "K2": (246.8, 287.3),
                        "K3": (241.7, 282.2),
                    }
                value_rect.x0, value_rect.x1 = attendance_cell_bounds[grade]
            cell = {"page": page.number, "rect": value_rect}
            # Redact the template's example value even when the corresponding
            # Score System cell is blank; never present mock attendance or
            # summary values as if they belonged to this student.
            if values[0] in (None, ""):
                _replace_cell(page, cell, None, font_path=latin_font)
                continue
            is_attendance_count = any(label in line for label in (
                "Total School Days", "Excused Absences", "Unexcused Absence", "Times Tardy",
            ))
            number_format = "g" if is_attendance_count else "2f"
            presence_baseline_offset = 0
            if "Overall Presence" in line and branch != "PL":
                presence_baseline_offset = -2.0
            _replace_cell(page, cell, values[0], font_path=latin_font, number_format=number_format, baseline_offset=presence_baseline_offset)

        # K2 keeps its preprinted reference field and receives the student's
        # sequence. The K3 card has no reference field, so remove the sample
        # label and value from both pages instead of carrying it into output.
        if grade == "K2":
            ref_hits = [w for w in page.get_text("words") if w[4].strip() in {"20", "1"} and w[1] > page.rect.height - 100]
            for word in ref_hits:
                _replace_cell(page, {"page": page.number, "rect": fitz.Rect(word[:4])}, student["ref"], font_path=latin_font, number_format="g")
        elif grade == "K3":
            ref_blocks = [block for block in page.get_text("blocks") if "Ref. No." in block[4]]
            for block in ref_blocks:
                rect = fitz.Rect(block[:4])
                rect.x0 -= 1.5
                rect.y0 -= 1.5
                rect.x1 += 1.5
                rect.y1 += 1.5
                page.add_redact_annot(rect, fill=(1, 1, 1), cross_out=False)
            if ref_blocks:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)

    # Fixed field bounds were measured from the three approved Term 1 PDFs.
    # Clear existing example values only inside these boxes, then set metadata
    # directly from the uploaded Score System roster.
    header_fields = {
        "K1": {
            "km_year": (0, (70, 171, 125, 187)), "km_name": (0, (70, 189, 190, 204)), "km_id": (0, (70, 206, 125, 221)),
            "year": (0, (348, 172, 401, 188)), "name": (0, (347, 190, 495, 205)), "id": (0, (349, 207, 400, 221)),
            "grade": (0, (530, 172, 562, 188)), "group": (0, (531, 190, 550, 205)), "sex": (0, (530, 207, 544, 221)),
        },
        "K2": {
            "km_year": (0, (74, 194, 130, 210)), "km_name": (0, (74, 212, 145, 233)), "km_id": (0, (70, 231, 115, 246)),
            "year": (0, (354, 194, 408, 210)), "name": (0, (354, 212, 495, 229)), "id": (0, (357, 231, 405, 247)),
            "grade": (0, (531, 194, 562, 210)), "group": (0, (533, 212, 552, 229)), "sex": (0, (532, 231, 550, 247)),
        },
        "K3": {
            "km_year": (0, (70, 183, 125, 199)), "km_name": (0, (70, 200, 145, 220)), "km_id": (0, (70, 219, 120, 235)),
            "year": (0, (348, 183, 402, 199)), "name": (0, (347, 202, 490, 219)), "id": (0, (346, 219, 400, 237)),
            "grade": (0, (523, 183, 553, 199)), "group": (0, (524, 202, 543, 219)), "sex": (0, (524, 220, 542, 237)),
        },
    }
    field_values = {
        "km_year": year, "km_name": student.get("khmer_name"), "km_id": student.get("id"),
        "year": year, "name": student.get("name"), "id": student.get("id"),
        "grade": student.get("grade_label", grade),
        "group": student.get("group"), "sex": student.get("sex"),
    }
    header_baselines = {
        "K1": {"km_year": 183.4, "km_name": None, "km_id": 217.1, "year": 183.8, "name": 200.7, "id": 217.5, "grade": 183.8, "group": 200.7, "sex": 217.5},
        # insert_text extraction bounds extend ~1.9pt below the baseline, so
        # use the baseline that reproduces the original PDF's value row.
        "K2": {"km_year": 206.5, "km_name": None, "km_id": 242.6, "year": 206.5, "name": 225.3, "id": 243.1, "grade": 206.5, "group": 225.3, "sex": 243.1},
        "K3": {"km_year": 195.2, "km_name": None, "km_id": 230.8, "year": 195.6, "name": 213.4, "id": 228.5, "grade": 195.6, "group": 213.4, "sex": 231.2},
    }
    header_text_x = {
        "K1": {"km_year": 72.4, "km_name": 72.4, "km_id": 72.4, "year": 350.4, "name": 351.0, "id": 351.0, "grade": 532.1, "group": 533.3, "sex": 532.8},
        "K2": {"km_year": 76.7, "km_name": 76.4, "km_id": 72.4, "year": 356.0, "name": 357.5, "id": 359.1, "grade": 533.8, "group": 535.0, "sex": 534.5},
        "K3": {"km_year": 72.4, "km_name": 72.2, "km_id": 72.4, "year": 350.4, "name": 349.2, "id": 348.5, "grade": 525.4, "group": 526.6, "sex": 526.1},
    }
    branch_header_layout = None
    if branch != "PL":
        layout_key = grade
        if document[0].rect.height > 800 and grade in {"K1", "K2", "K3"}:
            layout_key = f"{grade}-a4"
        elif grade == "K2":
            layout_key = "K2-letter"
        layout = BRANCH_HEADER_LAYOUTS[layout_key]
        branch_header_layout = layout
        header_fields = layout["fields"]
        header_baselines = layout["baselines"]
        header_text_x = layout["text_x"]
    # Apply all header redactions together so a later overlapping redaction
    # cannot erase text inserted for an earlier field.
    header_bounds = {}
    active_header_fields = header_fields if branch_header_layout else header_fields[grade]
    for key, (page_no, rect) in active_header_fields.items():
        page = document[page_no]
        bounds = fitz.Rect(rect)
        page.add_redact_annot(bounds, fill=None, cross_out=False)
        header_bounds[key] = (page, bounds)
    header_pages = {page_no for page_no, _ in active_header_fields.values()}
    for page_no in header_pages:
        document[page_no].apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
    for key, (page, bounds) in header_bounds.items():
        value = field_values.get(key)
        if value in (None, ""):
            continue
        is_khmer = key.startswith("km_") and key == "km_name"
        font_path = khmer_font if is_khmer else latin_font
        font_name = "cardkhmer" if is_khmer else "cardserif"
        if branch_header_layout:
            bounds.x0 = header_text_x[key]
            vertical_offset = branch_header_layout.get("offsets", {}).get(key, 0)
            bounds.y0 += vertical_offset
            bounds.y1 += vertical_offset
            baseline = header_baselines[key] or None
        elif grade in header_text_x:
            bounds.x0 = header_text_x[grade][key]
            baseline = header_baselines[grade][key]
        else:
            baseline = None
        font_size = 9 if not is_khmer else 10
        if branch_header_layout and is_khmer:
            font_size = branch_header_layout.get("khmer_name_font_size", font_size)
        if is_khmer and grade == "K1" and not branch_header_layout:
            # The PL K1 label baseline is lower than the top-aligned HTML
            # baseline used for Khmer. Shift the name into the label row and
            # slightly reduce it so the glyphs do not collide with the ID row.
            bounds.y0 += 3.7
            bounds.y1 += 3.7
            font_size = 8.5
        elif is_khmer and grade == "K2" and not branch_header_layout:
            # K2 PL's Khmer name row is lower than the field box's HTML
            # baseline, and long names must remain on one line above the ID.
            bounds.y0 += 5.8
            bounds.y1 += 5.8
            font_size = 8.5
        elif is_khmer and grade == "K3" and not branch_header_layout:
            # Match the K3 PL name label's printed baseline and keep tall
            # Khmer marks clear of the ID row below.
            bounds.y0 += 5.9
            bounds.y1 += 5.9
            font_size = 8.5
        _insert_text(page, bounds, value, font=font_name, fontfile=font_path, size=font_size, archive=font_archive, khmer=is_khmer, khmer_css=font_css, baseline=baseline)
    document.save(output_path, garbage=3, deflate=True)
    document.close()


def generate_early_years_report_cards(upload, grade: str, academic_year: str, branch: str = "PL") -> dict:
    grade = (grade or "").strip().upper()
    if grade not in PROFILES:
        raise ProcessingError("Choose K1, K2, or K3.")
    branch = (branch or "").strip().upper()
    if branch not in REPORT_CARD_TEMPLATES:
        raise ProcessingError("Choose a supported report-card branch.")
    if not academic_year.strip():
        raise ProcessingError("Enter the Academic Year for the report cards.")
    if upload is None:
        raise ProcessingError("Choose a saved K Score System workbook.")
    job_id = uuid.uuid4().hex
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    source_path = job_dir / Path(upload.name).name
    with source_path.open("wb+") as output:
        for chunk in upload.chunks():
            output.write(chunk)
    workbook = None
    try:
        students, workbook, sheet = _score_students(source_path, grade)
        template_name = REPORT_CARD_TEMPLATES[branch]
        template_path = Path(settings.BASE_DIR) / f"templates/early-years/{grade.lower()}/{template_name}"
        if not template_path.is_file():
            raise ProcessingError(f"The approved {grade} Term 1 report-card PDF is not configured.")
        sections, placements = _pdf_layout(template_path, grade, preserve_template_columns=branch != "PL")
        missing = [subject for subject in SCORE_LAYOUTS[grade] if subject in SUBJECT_ALIASES and subject not in sections]
        if missing:
            raise ProcessingError(f"The {grade} report-card PDF is missing subject sections: {', '.join(missing)}.")
        report_dir = job_dir / "cards"
        report_dir.mkdir()
        for index, student in enumerate(students, start=1):
            name = safe_filename(student["name"])
            _make_student_pdf(template_path, report_dir / f"{index:02d}-{name}.pdf", student, grade, sections, placements, academic_year, branch)
        archive = job_dir / f"Report_Card_{grade}_{branch}_Term_1.zip"
        with zipfile.ZipFile(archive, "w", compression=zipfile.ZIP_DEFLATED) as zipped:
            for path in sorted(report_dir.glob("*.pdf")):
                zipped.write(path, arcname=path.name)
        return {
            "job_id": job_id,
            "grade": grade,
            "branch": branch,
            "template": template_name,
            "term": "T1",
            "student_count": len(students),
            "output": {"filename": archive.name, "download": f"/api/early-years/reports/download/{job_id}/"},
            "note": "Scores, saved averages, and attendance were read from the uploaded Score System. Per-outcome letter grades use the report card's printed scale. The uploaded workbook was not changed or recalculated.",
        }
    except Exception:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise
    finally:
        if workbook is not None:
            workbook.close()


def consume_early_years_reports(job_id: str) -> tuple[bytes, str]:
    if not re.fullmatch(r"[0-9a-f]{32}", job_id or ""):
        raise ProcessingError("Requested report-card output was not found.")
    job_dir = Path(settings.MLCIS_JOB_DIR) / job_id
    matches = list(job_dir.glob("Report_Card_K[1-3]*_Term_1.zip"))
    if len(matches) != 1:
        raise ProcessingError("Requested report-card output was not found.")
    output = matches[0]
    content = output.read_bytes()
    shutil.rmtree(job_dir, ignore_errors=True)
    return content, output.name
